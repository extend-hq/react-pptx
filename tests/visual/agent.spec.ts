import { createServer, type ServerResponse } from 'node:http';
import { expect, test, type Page } from '@playwright/test';

const chunk = (value: unknown, reason: string | null) =>
  'data: ' +
  JSON.stringify({
    id: 'response',
    object: 'chat.completion.chunk',
    model: 'local',
    choices: [{ index: 0, delta: value, finish_reason: reason }],
  }) +
  '\n\n';

async function openAssistant(page: Page, address?: string) {
  await page.goto('/');
  await page
    .locator('input[type=file]')
    .setInputFiles('tests/fixtures/generated/viewer-smoke.pptx');
  await expect(page.getByRole('contentinfo')).toContainText('Slide 1 of 2');
  await page.getByRole('button', { name: 'Open agent' }).click();
  const panel = page.getByRole('complementary', { name: 'Assistant', exact: true });
  await expect(panel.locator('[data-clippy-sprite] > div')).toBeVisible();
  await page.emulateMedia({ reducedMotion: 'reduce' });
  await expect(panel.locator('[data-clippy-first-frame]')).toBeVisible();
  await panel.getByRole('button', { name: 'Settings', exact: true }).click();
  await panel.getByRole('button', { name: /OpenAI SDK/ }).click();
  await panel.getByRole('button', { name: 'Advanced' }).click();
  await panel
    .getByRole('textbox', { name: 'API address' })
    .fill(address ?? new URL('/test-provider/v1', page.url()).href);
  await panel.getByRole('button', { name: 'Done', exact: true }).click();
  return panel;
}

const glassExpect = expect.configure({ timeout: 20_000 });

const skins = [
  ['glass', 'Liquid Glass'],
  ['win98', 'Windows 98'],
  ['aqua', 'Aqua'],
  ['terminal', 'Terminal'],
  ['material', 'Material You'],
  ['default', 'Default'],
] as const;

async function chooseTheme(page: Page, name: string) {
  await page.getByRole('button', { name: /^Theme,/ }).click();
  await page.getByRole('menuitemradio', { name, exact: true }).click();
}

test('the agent stays visible beside Read only as the default deck loads', async ({ page }) => {
  let ready!: () => void;
  const release = new Promise<void>((resolve) => {
    ready = resolve;
  });
  await page.route('**/samples/*.pptx', async (route) => {
    await release;
    await route.continue();
  });
  await page.goto('/', { waitUntil: 'domcontentloaded' });
  const ribbon = page
    .locator('[data-slot="tabs"]')
    .filter({ has: page.getByRole('switch', { name: 'Read only' }) });
  const open = ribbon.getByRole('button', { name: 'Open agent', exact: true });
  try {
    await expect(open).toBeInViewport();
    await expect(open).toBeDisabled();
    await expect(page.getByRole('button', { name: 'Next slide', exact: true })).toBeDisabled();
  } finally {
    ready();
  }
  await open.click();
  const composer = page.getByRole('textbox', { name: 'Message the assistant' });
  await expect(composer).toBeVisible();
  await expect(page).toHaveURL(/agent=1/);
  await page.reload();
  await expect(composer).toBeVisible();
  await page.getByRole('button', { name: 'Close agent', exact: true }).click();
  await expect(page).not.toHaveURL(/agent=1/);
});

test('all playground skins preserve the slide, agent draft and controls', async ({ page }) => {
  test.slow();
  await page.goto('/?agent=1');
  const composer = page.getByRole('textbox', { name: 'Message the assistant' });
  const readOnly = page.getByRole('switch', { name: 'Read only' });
  const slider = page.getByRole('slider', { name: 'Zoom level' });
  await page.getByRole('button', { name: 'Next slide', exact: true }).click();
  await expect(page.getByRole('contentinfo')).toContainText('Slide 2 of');
  await composer.fill('Keep this draft');
  await page.getByRole('button', { name: 'Switch to dark mode' }).click();
  await expect(page.locator('html')).toHaveClass(/dark/);
  for (const [id, name] of skins) {
    await chooseTheme(page, name);
    await expect(page.locator('html')).toHaveAttribute('data-skin', id);
    await expect(page.locator('html')).toHaveClass(id === 'default' ? /dark/ : /light/);
    expect(new URL(page.url()).searchParams.get('skin')).toBe(id === 'default' ? null : id);
    await expect(page.getByRole('contentinfo')).toContainText('Slide 2 of');
    await expect(composer).toHaveValue('Keep this draft');
    await expect(page.locator('[data-clippy-sprite]')).toHaveCount(id === 'default' ? 1 : 0);
    if (id !== 'default')
      await expect(page.locator('[data-agent-symbol="' + id + '"]')).toHaveCount(3);
    if (id === 'glass') {
      await expect(readOnly.locator('canvas[data-glass-control=switch]')).toBeAttached();
      await readOnly.click();
      await expect(readOnly).toBeChecked();
      await readOnly.press('Space');
      await expect(readOnly).not.toBeChecked();
      await page.getByRole('button', { name: 'Reset zoom to 100%' }).click();
      await slider.press('ArrowRight');
      await expect(slider).toHaveAttribute('aria-valuenow', '101');
      await page.getByRole('button', { name: 'Fit slide to current window' }).click();
    }
  }
});

test('Liquid Glass preserves the editor layout and keeps menus and selects interactive', async ({
  page,
}) => {
  test.slow();
  await page.emulateMedia({ reducedMotion: 'no-preference' });
  await page.goto('/?agent=1');
  await expect(page.getByRole('textbox', { name: 'Message the assistant' })).toBeVisible();
  await expect(page.getByRole('contentinfo')).toContainText('Slide 1 of');
  const layout = () =>
    page.locator('header, main, aside[aria-label="Assistant"], footer').evaluateAll((elements) =>
      elements.map((el) => {
        const { x, y, width, height } = el.getBoundingClientRect();
        return [x, y, width, height];
      }),
    );
  const normal = await layout();
  await chooseTheme(page, 'Liquid Glass');
  const picker = page.getByRole('button', { name: /^Theme,/ });
  await expect(picker).toHaveAttribute('data-glass-host', '');
  await glassExpect.poll(layout).toEqual(normal);
  await expect(page.getByRole('link', { name: 'Vanilla JS' })).toBeInViewport();
  await picker.click();
  const menu = page.locator('[data-theme-menu][data-glass-popup="grow"]');
  await expect(menu.locator(':scope > canvas')).toBeAttached();
  await expect(menu.locator('..')).toHaveCSS('position', 'fixed');
  await expect(menu.getByRole('menuitemradio')).toHaveCount(skins.length);
  await page.keyboard.press('Escape');
  await expect(menu).toBeHidden();

  await page.getByRole('button', { name: 'Close agent', exact: true }).click();
  await page.getByRole('button', { name: 'Blocks', exact: true }).click();
  const filter = page.getByRole('combobox', { name: 'Filter block type' });
  await filter.click();
  const list = page.locator('[data-glass-popup="stretch"][data-open]');
  await expect(list.locator(':scope > canvas')).toBeAttached();
  await expect(list.locator('..')).toHaveCSS('position', 'fixed');
  const triggerWidth = await filter.evaluate((el: HTMLElement) => el.offsetWidth);
  expect(await list.evaluate((el: HTMLElement) => el.offsetWidth)).toBe(triggerWidth);
  await list.getByRole('option', { name: 'text', exact: true }).click();
  await expect(list).toBeHidden();
  await expect(filter).toHaveText(/text/i);

  await page.getByRole('tab', { name: 'View', exact: true }).click();
  await page.getByRole('button', { name: 'Fit', exact: true }).click();
  const zoomMenu = page.locator('[data-glass-popup="grow"][data-open]');
  await zoomMenu.getByRole('menuitem', { name: '100%', exact: true }).click();
  await expect(page.getByRole('slider', { name: 'Zoom level' })).toHaveAttribute(
    'aria-valuenow',
    '100',
  );
});

test('narrow previews keep the assistant and theme switcher reachable', async ({ page }) => {
  test.slow();
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/?skin=glass&agent=1');
  const picker = page.getByRole('button', { name: /^Theme,/ });
  const panel = page.getByRole('complementary', { name: 'Assistant', exact: true });
  for (const [, name] of skins) {
    await expect(picker).toBeInViewport();
    await chooseTheme(page, name);
    const demo = page.getByRole('link', { name: 'Vanilla JS' });
    await expect(demo).toBeInViewport();
    await expect(demo).toHaveCSS('font-size', '0px');
    await page.getByRole('button', { name: 'Close agent', exact: true }).click();
    await expect(panel).toHaveCount(0);
    await page.getByRole('button', { name: 'Open agent', exact: true }).click();
    await expect(panel.getByRole('button', { name: 'Propose edits' })).toBeInViewport();
  }
});

test('Glass respects reduced motion and keeps mobile settings and popups in the viewport', async ({
  page,
}) => {
  test.slow();
  await page.setViewportSize({ width: 390, height: 844 });
  await page.emulateMedia({ reducedMotion: 'no-preference' });
  await page.goto('/?skin=glass&agent=1');
  const orb = page.locator('[data-slot="tabs"] [data-agent-symbol="glass"] canvas');
  const frame = () => orb.evaluate((el: HTMLCanvasElement) => el.toDataURL());
  const initial = await frame();
  await glassExpect.poll(async () => (await frame()) !== initial).toBe(true);
  const panel = page.getByRole('complementary', { name: 'Assistant', exact: true });
  await panel.getByRole('button', { name: 'Settings', exact: true }).click();
  const stream = panel.getByRole('switch', { name: /Stream edits/ });
  await expect(stream.locator('canvas[data-glass-control=switch]')).toBeAttached();
  await stream.scrollIntoViewIfNeeded();
  const viewport = panel.locator('.overflow-y-auto');
  await glassExpect.poll(() => viewport.evaluate((el) => el.scrollWidth - el.clientWidth)).toBe(0);
  await page.emulateMedia({ reducedMotion: 'reduce' });
  await page.evaluate(
    () =>
      new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
      ),
  );
  const still = await frame();
  const picker = page.getByRole('button', { name: /^Theme,/ });
  await picker.click();
  await expect(page.getByRole('menuitemradio')).toHaveCount(skins.length);
  expect(
    await page.evaluate(() => {
      const root = document.documentElement;
      return [root.scrollWidth - root.clientWidth, root.scrollHeight - root.clientHeight];
    }),
  ).toEqual([0, 0]);
  await page.keyboard.press('Escape');
  await expect(picker).toHaveAttribute('aria-expanded', 'false');
  expect((await frame()) === still).toBe(true);
});

test('Clippy proposes a slide edit through the configured harness and shares undo with the editor', async ({
  page,
}) => {
  const title = 'Reviewed slide heading';
  let calls = 0;
  await page.route('**/test-provider/v1/chat/completions', async (route) => {
    const payload = route.request().postDataJSON();
    expect(payload.tools.map((t: { function: { name: string } }) => t.function.name)).toEqual([
      'pptx_read',
      'pptx_find',
      'pptx_edit',
    ]);
    const responses = payload.messages.filter((m: { role: string }) => m.role === 'tool');
    let delta: Record<string, unknown>;
    if (responses.length < 2) {
      const read = responses.length ? JSON.parse(responses[0].content) : undefined;
      const name = read ? 'pptx_edit' : 'pptx_read';
      const input = read
        ? {
            revision: read.revision,
            ops: [
              {
                op: 'addTextBox',
                slide: 1,
                text: title,
                bounds: { x: 200000, y: 200000, width: 3400000, height: 450000 },
              },
              {
                op: 'addTextBox',
                slide: 1,
                text: 'Rejected text',
                bounds: { x: 200000, y: 920000, width: 3400000, height: 450000 },
              },
            ],
          }
        : { slide: 1 };
      delta = {
        role: 'assistant',
        tool_calls: [
          {
            index: 0,
            id: 'call-' + responses.length,
            type: 'function',
            function: { name, arguments: JSON.stringify(input) },
          },
        ],
      };
    } else {
      expect(responses[1].content).toContain('Proposed 2 of 2 edits');
      delta = { role: 'assistant', content: 'The slide edit is ready to review.' };
    }
    calls++;
    await route.fulfill({
      contentType: 'text/event-stream',
      body:
        chunk(delta, null) +
        chunk({}, responses.length < 2 ? 'tool_calls' : 'stop') +
        'data: [DONE]\n\n',
    });
  });

  const panel = await openAssistant(page);
  await panel.getByRole('button', { name: 'Propose edits' }).click();
  await panel
    .getByRole('textbox', { name: 'Message the assistant' })
    .fill('Add a heading on this slide');
  await panel.getByRole('button', { name: 'Send', exact: true }).click();
  const preview = panel.getByRole('region', { name: 'Proposed edits' });
  await expect(preview).toContainText(title);
  const slide = page.locator('.slide-canvas');
  await expect(slide.getByText(title, { exact: true })).toHaveCount(0);
  await preview.getByRole('checkbox', { name: /Include edit 2/ }).click();
  await expect(preview).toContainText('Unchecked edits will be rejected');
  await preview.getByRole('button', { name: 'Accept selected (1)', exact: true }).click();
  await expect(panel).toContainText('Accepted 1 of 2 edits');
  await expect(slide.getByText('Rejected text')).toHaveCount(0);
  await expect(slide.getByText(title, { exact: true })).toBeVisible();
  await page.getByRole('button', { name: 'Close agent' }).click();
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(slide.getByText(title, { exact: true })).toHaveCount(0);
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(slide.getByText(title, { exact: true })).toBeVisible();
  await expect(slide.getByText('Rejected text')).toHaveCount(0);
  expect(calls).toBe(3);
});

for (const stop of [false, true]) {
  test(
    'Clippy previews partial tool input and ' +
      (stop ? 'removes it on stop' : 'commits the completed text once'),
    async ({ page }) => {
      let pending: ServerResponse | undefined;
      const server = createServer((req, res) => {
        res.setHeader('Access-Control-Allow-Origin', '*');
        res.setHeader(
          'Access-Control-Allow-Headers',
          req.headers['access-control-request-headers'] ?? '*',
        );
        res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
        if (req.method === 'OPTIONS') return res.end();
        res.setHeader('Content-Type', 'text/event-stream');
        if (pending)
          return res.end(
            chunk({ role: 'assistant', content: 'Done editing.' }, null) +
              chunk({}, 'stop') +
              'data: [DONE]\n\n',
          );
        pending = res;
        const args = JSON.stringify({
          revision: 0,
          ops: [
            {
              op: 'addTextBox',
              slide: 1,
              bounds: { x: 200000, y: 200000, width: 6400000, height: 650000 },
              text: 'Live heading complete',
            },
          ],
        });
        res.write(
          chunk(
            {
              role: 'assistant',
              tool_calls: [
                {
                  index: 0,
                  id: 'write',
                  type: 'function',
                  function: {
                    name: 'pptx_edit',
                    arguments: args.slice(0, args.indexOf('complete')),
                  },
                },
              ],
            },
            null,
          ),
        );
      });
      await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
      try {
        const address = server.address();
        if (!address || typeof address === 'string') throw new Error('No local address');
        const panel = await openAssistant(page, 'http://127.0.0.1:' + address.port + '/v1');
        await panel.getByRole('textbox', { name: 'Message the assistant' }).fill('Write a heading');
        await panel.getByRole('button', { name: 'Send', exact: true }).click();
        const slide = page.locator('.slide-canvas');
        const undo = page.getByLabel('Undo', { exact: true });
        await expect(slide.getByText('Live heading', { exact: true })).toBeVisible();
        await expect(undo).toBeDisabled();
        await expect(panel).toContainText('Writing on the slide');
        await expect(panel.getByRole('button', { name: 'Show', exact: true })).toBeVisible();
        if (stop) {
          await panel.getByRole('button', { name: 'Stop', exact: true }).click();
          await expect(slide.getByText('Live heading')).toHaveCount(0);
          await expect(undo).toBeDisabled();
        } else {
          pending!.end(
            chunk({ tool_calls: [{ index: 0, function: { arguments: 'complete"}]}' } }] }, null) +
              chunk({}, 'tool_calls') +
              'data: [DONE]\n\n',
          );
          await expect(panel).toContainText('Done editing.');
          await expect(slide.getByText('Live heading complete', { exact: true })).toBeVisible();
          await undo.click();
          await expect(slide.getByText('Live heading')).toHaveCount(0);
          await expect(undo).toBeDisabled();
        }
      } finally {
        server.close();
        server.closeAllConnections();
      }
    },
  );
}

test('Clippy keeps one review and its selection across follow-up turns', async ({ page }) => {
  test.slow();
  let round = 0;
  await page.route('**/test-provider/v1/chat/completions', async (route) => {
    const turn = Math.floor(round / 2);
    const calling = round++ % 2 === 0;
    const name = turn === 1 ? 'pptx_find' : 'pptx_edit';
    const labels = turn === 0 ? ['Initial heading', 'Proposed subtitle'] : ['Additional caption'];
    const input =
      turn === 1
        ? { query: 'Initial heading' }
        : {
            ops: labels.map((text, index) => ({
              op: 'addTextBox',
              slide: 1,
              text,
              bounds: {
                x: 200000,
                y: 200000 + (turn + index) * 500000,
                width: 3400000,
                height: 450000,
              },
            })),
          };
    if (!calling && turn === 1) {
      const { messages } = route.request().postDataJSON();
      expect(messages.at(-1).content).toContain('Initial heading');
    }
    const delta = calling
      ? {
          role: 'assistant',
          tool_calls: [
            {
              index: 0,
              id: 'request-' + turn,
              type: 'function',
              function: { name, arguments: JSON.stringify(input) },
            },
          ],
        }
      : { role: 'assistant', content: 'Finished request ' + turn };
    await route.fulfill({
      contentType: 'text/event-stream',
      body: chunk(delta, null) + chunk({}, calling ? 'tool_calls' : 'stop') + 'data: [DONE]\n\n',
    });
  });
  const panel = await openAssistant(page);
  await panel.getByRole('button', { name: 'Propose edits' }).click();
  const send = async (message: string, turn: number) => {
    await panel.getByRole('textbox', { name: 'Message the assistant' }).fill(message);
    await panel.getByRole('button', { name: 'Send', exact: true }).click();
    await expect(panel.getByText('Finished request ' + turn, { exact: true })).toBeVisible();
  };
  const card = panel.getByRole('region', { name: 'Proposed edits' });
  const first = card.getByRole('checkbox', { name: /Include edit 1/ });
  await send('Propose a heading and subtitle', 0);
  await first.click();
  await send('Find the proposed heading', 1);
  await expect(card).toHaveCount(1);
  await expect(first).not.toBeChecked();
  await send('Add a caption too', 2);
  await expect(card).toHaveCount(1);
  await expect(card).toContainText('Additional caption');
  await expect(first).not.toBeChecked();
  await expect(card.getByRole('checkbox', { name: /Include edit 3/ })).toBeChecked();
  await card.getByRole('button', { name: 'Accept selected (2)', exact: true }).click();
  await expect(panel.getByText('Accepted 2 of 3 edits', { exact: true })).toHaveCount(1);
  const slide = page.locator('.slide-canvas');
  await expect(slide.getByText('Proposed subtitle', { exact: true })).toBeVisible();
  await expect(slide.getByText('Additional caption', { exact: true })).toBeVisible();
  await expect(slide.getByText('Initial heading')).toHaveCount(0);
});

test('Clippy receives quoted context, adds shapes and can undo an earlier turn independently', async ({
  page,
}) => {
  let round = 0;
  let context = '';
  await page.route('**/test-provider/v1/chat/completions', async (route) => {
    const { messages } = route.request().postDataJSON();
    if (round === 0) context = JSON.stringify(messages);
    const turn = Math.floor(round / 2);
    const calling = round++ % 2 === 0;
    const input = {
      revision: turn,
      ops: [
        {
          op: 'addShape',
          slide: 1,
          preset: 'roundRect',
          fill: '244173',
          bounds: { x: 250000, y: 250000 + turn * 750000, width: 5000000, height: 600000 },
          text: turn === 0 ? 'First shape' : 'Second shape',
        },
      ],
    };
    const delta = calling
      ? {
          role: 'assistant',
          tool_calls: [
            {
              index: 0,
              id: 'shape-' + turn,
              type: 'function',
              function: { name: 'pptx_edit', arguments: JSON.stringify(input) },
            },
          ],
        }
      : { role: 'assistant', content: 'Finished turn ' + turn };
    await route.fulfill({
      contentType: 'text/event-stream',
      body: chunk(delta, null) + chunk({}, calling ? 'tool_calls' : 'stop') + 'data: [DONE]\n\n',
    });
  });
  const panel = await openAssistant(page);
  const canvas = page.locator('.slide-canvas');
  await canvas
    .locator('[data-rpv-source-start]')
    .filter({ hasText: 'deterministic' })
    .first()
    .evaluate((el) => {
      const range = document.createRange();
      range.selectNodeContents(el);
      const selection = window.getSelection()!;
      selection.removeAllRanges();
      selection.addRange(range);
      el.dispatchEvent(new Event('keyup', { bubbles: true }));
    });
  for (const turn of [0, 1]) {
    await panel.getByRole('textbox', { name: 'Message the assistant' }).fill('Add shape ' + turn);
    await panel.getByRole('button', { name: 'Send', exact: true }).click();
    await expect(panel).toContainText('Finished turn ' + turn);
  }
  expect(context).toContain('visibleBlocks');
  expect(context).toContain('deterministic');
  expect(context).toContain('occurrence');
  await expect(canvas.getByText('First shape', { exact: true })).toBeVisible();
  const undo = panel.getByRole('button', { name: 'Undo', exact: true });
  await expect(undo).toHaveCount(2);
  await undo.first().click();
  await expect(canvas.getByText('First shape', { exact: true })).toHaveCount(0);
  await expect(canvas.getByText('Second shape', { exact: true })).toBeVisible();
  await page.getByLabel('Undo', { exact: true }).click();
  await expect(canvas.getByText('First shape', { exact: true })).toBeVisible();
  await expect(undo).toHaveCount(2);
});

test('Clippy reviews native chart and table edits individually', async ({ page }) => {
  test.slow();
  let calls = 0;
  const bounds = { x: 500000, y: 1000000, width: 4600000, height: 1800000 };
  await page.route('**/test-provider/v1/chat/completions', async (route) => {
    const calling = calls++ === 0;
    const input = {
      ops: [
        {
          op: 'addChart',
          slide: 1,
          bounds,
          chartType: 'column',
          categories: ['Spring', 'Fall'],
          series: [{ name: 'Enrollment', values: [10, 15] }],
        },
        {
          op: 'insertTable',
          slide: 1,
          bounds,
          rows: [
            ['Term', 'Enrollment'],
            ['Spring cohort', '10'],
          ],
        },
      ],
    };
    const delta = calling
      ? {
          role: 'assistant',
          tool_calls: [
            {
              index: 0,
              id: 'chart-table',
              type: 'function',
              function: { name: 'pptx_edit', arguments: JSON.stringify(input) },
            },
          ],
        }
      : { role: 'assistant', content: 'Review both edits.' };
    await route.fulfill({
      contentType: 'text/event-stream',
      body: chunk(delta, null) + chunk({}, calling ? 'tool_calls' : 'stop') + 'data: [DONE]\n\n',
    });
  });
  const panel = await openAssistant(page);
  await panel.getByRole('button', { name: 'Propose edits' }).click();
  await panel
    .getByRole('textbox', { name: 'Message the assistant' })
    .fill('Add a chart and a table');
  await panel.getByRole('button', { name: 'Send', exact: true }).click();
  const review = panel.getByRole('region', { name: 'Proposed edits' });
  await expect(review).toContainText('Add chart');
  await expect(review).toContainText('Spring cohort');
  await chooseTheme(page, 'Liquid Glass');
  await expect(review).toHaveCSS('overflow', 'visible');
  const first = review.getByRole('checkbox', { name: /Include edit 1/ });
  await expect(first.locator('canvas[data-glass-control=checkbox]')).toBeAttached();
  await first.click();
  await expect(first).not.toBeChecked();
  await chooseTheme(page, 'Material You');
  await expect(first).not.toBeChecked();
  await review.getByRole('button', { name: 'Accept selected (1)', exact: true }).click();
  await expect(panel).toContainText('Accepted 1 of 2 edits');
  const value = page.locator('.slide-canvas').getByText('Spring cohort', { exact: true });
  await expect(value.first()).toBeVisible();
  await page.getByRole('button', { name: 'Close agent' }).click();
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(value).toHaveCount(0);
});
