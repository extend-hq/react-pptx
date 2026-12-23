import { expect, test } from '@playwright/test';

test('keeps a bullet wider than its indent on the line of its text', async ({ page }) => {
  await page.goto('/');
  await page.locator('input[type=file]').setInputFiles('tests/fixtures/generated/wide-bullet.pptx');
  await expect(page.getByRole('contentinfo')).toContainText('Slide 1 of 1');

  const paragraph = page
    .getByTestId('pptx-viewport')
    .locator('[data-rpv-text-paragraph]')
    .filter({ hasText: 'Second level' });
  const marker = paragraph.locator('[data-rpv-bullet]');
  await expect(marker).toHaveText('–');

  const layout = await marker.evaluate((element) => {
    const glyphs = document.createRange();
    glyphs.selectNodeContents(element);
    const text = document.createRange();
    text.selectNodeContents(element.nextElementSibling!);
    return {
      bulletLines: new Set([...glyphs.getClientRects()].map((rect) => Math.round(rect.top))).size,
      offset: Math.abs(glyphs.getBoundingClientRect().top - text.getBoundingClientRect().top),
      height: text.getBoundingClientRect().height,
    };
  });
  expect(layout.bulletLines).toBe(1);
  expect(layout.offset).toBeLessThan(layout.height / 2);
});
