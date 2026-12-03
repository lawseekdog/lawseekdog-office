import type { Frame, Page } from '@playwright/test';
import { expect } from './l0';

/**
 * Opens a file in the editor embedded the way the lawseekdog host embeds it (`ui=compact`, guard 19's chrome) and
 * returns the vendor editor frame. The page records every message the engine posts to it in `window.__engineMessages`.
 */
export async function openCompact(
  page: Page,
  name: string,
  bytes: Uint8Array,
  app: string,
  readonly = false,
  query = '',
): Promise<Frame> {
  await page.goto('/embed-demo.html');
  await page.evaluate(() => {
    document.body.replaceChildren();
    const seen: unknown[] = [];
    (window as unknown as { __engineMessages: unknown[] }).__engineMessages = seen;
    addEventListener('message', (e) => seen.push(e.data));
  });
  await page.evaluate((query) => {
    const f = document.createElement('iframe');
    f.id = 'f';
    f.style.cssText = 'position:fixed;inset:0;width:100vw;height:100vh;border:0';
    f.src = `/editor?embed=1&locale=zh-CN&ui=compact${query}`;
    document.body.appendChild(f);
  }, query);
  await page.waitForFunction(() => {
    const w = (document.getElementById('f') as HTMLIFrameElement | null)?.contentWindow as
      (Window & { __lsdEmbedReady?: boolean }) | null;
    return !!w && w.document.readyState === 'complete';
  });
  await page.waitForTimeout(1000);
  await page.evaluate(
    ([arr, n, ro]) =>
      new Promise<void>((resolve) => {
        addEventListener('message', (e) => {
          if ((e.data as { id?: string } | null)?.id === 'o1') resolve();
        });
        (document.getElementById('f') as HTMLIFrameElement).contentWindow!.postMessage(
          {
            id: 'o1',
            type: 'document:open-buffer',
            payload: { fileName: n, buffer: new Uint8Array(arr).buffer, readonly: ro },
          },
          '*',
        );
      }),
    [[...bytes], name, readonly] as const,
  );
  let frame: Frame | undefined;
  await expect
    .poll(
      async () => {
        frame = page.frames().find((f) => f.url().includes(app));
        // A readonly document is read without the toolbar: the chrome is ready once it has handed over from the skeleton.
        return frame
          ? frame
              .evaluate(
                (ro) =>
                  ro ? document.documentElement.dataset.lswReady === '1' : !!document.querySelector('#lsw .lsw-field'),
                readonly,
              )
              .catch(() => false)
          : false;
      },
      { timeout: 60_000 },
    )
    .toBe(true);
  return frame!;
}
