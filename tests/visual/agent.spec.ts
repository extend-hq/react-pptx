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
      expect(JSON.parse(responses[1].content).proposed).toBe(true);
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
  let calls = 0;
  const bounds = { x: 500000, y: 1000000, width: 4600000, height: 1800000 };
  await page.route('**/test-provider/v1/chat/completions', async (route) => {
    const calling = calls++ === 0;
    const input = {
      revision: 0,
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
          op: 'addTable',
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
  await review.getByRole('checkbox', { name: /Include edit 1/ }).click();
  await review.getByRole('button', { name: 'Accept selected (1)', exact: true }).click();
  await expect(panel).toContainText('Accepted 1 of 2 edits');
  const value = page.locator('.slide-canvas').getByText('Spring cohort', { exact: true });
  await expect(value.first()).toBeVisible();
  await page.getByRole('button', { name: 'Close agent' }).click();
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(value).toHaveCount(0);
});
