import { expect, test } from './lib/l0';

/**
 * The editor entry can run after the frame's `load` event.
 *
 * A module in its graph awaits the lawyer's shell locale at top level, so the
 * graph evaluates asynchronously and the browser does not hold `load` for it. Locally those
 * chunks arrive at once and the entry wins the race; behind a CDN they do not.
 * Measured on a production CDN origin: `load` at 869 ms, the entry at 900 ms, and
 * the embedded frame then never registered its Service Worker nor prefetched
 * the editor bundles -- every open re-validated the vendored editor over the
 * network (about 4 s for a small workbook).
 *
 * Here the locale chunks are held back so the entry runs after `load`, as it
 * does in production, and the frame must still do both.
 */
test.describe('embedded editor whose entry runs after load', () => {
  test.describe.configure({ timeout: 120_000 });
  // A Chinese shell imports its locale chunk while the entry evaluates; English is bundled and never waits.
  test.use({ locale: 'zh-CN' });

  test('registers its Service Worker and prefetches the editor', async ({ page, context }) => {
    await context.route(/\/assets\/(?:de|es|ja|ko|pt|zh-CN)-[\w-]+\.js$/, async (route) => {
      await new Promise((resolve) => setTimeout(resolve, 1_500));
      await route.continue();
    });
    await page.goto('/embed-demo.html');
    await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });

    const editor = page.frames().find((frame) => /\/editor\?embed=1/.test(frame.url()));
    expect(editor, 'the demo page embeds the editor').toBeTruthy();
    const timing = await editor!.evaluate(() => {
      const navigation = performance.getEntriesByType('navigation')[0] as PerformanceNavigationTiming;
      // The entry module runs once every module it awaits has: after the last held-back locale chunk.
      const locales = performance
        .getEntriesByType('resource')
        .filter((item) => /\/assets\/(?:de|es|ja|ko|pt|zh-CN)-[\w-]+\.js$/.test(item.name))
        .map((item) => (item as PerformanceResourceTiming).responseEnd);
      return { load: navigation.loadEventStart, locales: locales.length, lastLocale: Math.max(0, ...locales) };
    });
    expect(timing.locales, 'the entry awaits the shell locales').toBeGreaterThan(0);
    expect(timing.lastLocale, 'the entry runs after load, as in production').toBeGreaterThan(timing.load);

    await expect
      .poll(
        () =>
          editor!.evaluate(async () =>
            (await navigator.serviceWorker.getRegistrations()).some((registration) => registration.active),
          ),
        { timeout: 60_000, message: 'the embedded editor registers its Service Worker' },
      )
      .toBe(true);
    await expect
      .poll(
        () =>
          editor!.evaluate(
            () =>
              performance.getEntriesByType('resource').filter((item) => /\/api\/documents\/api\.js/.test(item.name))
                .length,
          ),
        { timeout: 30_000, message: 'the warm frame prefetches the editor loader' },
      )
      .toBeGreaterThan(0);
  });
});
