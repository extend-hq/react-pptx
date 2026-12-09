import { expect, test } from '@playwright/test';

test('vanilla entry renders and controls the viewer without React', async ({ page }) => {
  const consoleErrors: string[] = [];
  const requests: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') consoleErrors.push(message.text());
  });
  page.on('request', (request) => requests.push(request.url()));

  await page.goto('/vanilla.html');
  await page
    .locator('input[type=file]')
    .setInputFiles('tests/fixtures/generated/viewer-smoke.pptx');
  await expect(page.getByRole('status')).toHaveText('PPTX · 2 slides');
  await expect(page.locator('#file-name')).toHaveText('viewer-smoke.pptx');
  await expect(page.getByText('A deterministic PowerPoint fixture').last()).toBeVisible();
  await expect(page.locator('#slide-count')).toHaveText('1 / 2');

  await page.getByRole('button', { name: 'Next slide' }).click();
  await expect(page.locator('#slide-count')).toHaveText('2 / 2');
  await expect(page.getByRole('button', { name: 'Next slide' })).toBeDisabled();

  await page.getByRole('button', { name: 'Zoom in' }).click();
  await expect(page.getByRole('button', { name: 'Fit' })).toHaveAttribute('aria-pressed', 'false');
  await page.getByRole('button', { name: 'Fit' }).click();
  await expect(page.getByRole('button', { name: 'Fit' })).toHaveAttribute('aria-pressed', 'true');

  await page.getByLabel('Thumbnails').check();
  await expect(page.getByRole('navigation', { name: 'Slide thumbnails' })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Go to slide 1' })).toBeVisible();

  await page.getByRole('searchbox', { name: 'Search slide text' }).fill('Measured');
  await expect(page.locator('#search-count')).toHaveText('1 match');

  await page.getByLabel('Highlight text').check();
  await expect(
    page.locator('.rpv-normalized-slide [data-rpv-block-highlight]').first(),
  ).toBeAttached();

  await page.getByRole('button', { name: 'Close' }).click();
  await expect(page.getByText('No presentation open')).toBeVisible();
  await expect(page.locator('[data-rpv-block-highlight]')).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Next slide' })).toBeDisabled();

  // The page must run on the bundled renderer; no React module may load.
  expect(
    requests.filter((url) => /\/react(?:-dom)?(?:[._/]|$)/.test(new URL(url).pathname)),
  ).toEqual([]);
  expect(consoleErrors).toEqual([]);
});
