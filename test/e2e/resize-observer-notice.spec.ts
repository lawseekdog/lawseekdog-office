import { expect, test } from './lib/l0';

declare const XLSX: any;

/**
 * Guard 20. A host that resizes the embedded editor while it lays out makes the browser report
 * `ResizeObserver loop completed with undelivered notifications` in the editor frame. The SDK took
 * that notice for a defect of its own: "An error occurred during the work with the document", and
 * the workbook switched to view mode (lawseekdog's conversation page, toggling its workspace column
 * beside an open workbook). The notice is raised here in the editor frame as the browser raises it;
 * the L0 fixture fails the test on any asc_onError, and the workbook must still take edits.
 */
test.describe('ResizeObserver loop notice (real editor)', () => {
  test.describe.configure({ timeout: 120_000 });

  test('leaves the open workbook editable and raises no editor error', async ({ page, l0 }) => {
    // Raised on purpose below; the browser reports it as an uncaught error event, which is what it is.
    l0.allowFrameError(/^ResizeObserver loop/);
    await page.goto('/embed-demo.html');
    await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
    const result = await page.evaluate(async () => {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['notice', 1]]), 'S');
      const data = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      await post('document:open-buffer', {
        fileName: 'notice.xlsx',
        buffer: new Uint8Array(data).buffer,
        readonly: false,
      });
      const deadline = Date.now() + 30_000;
      let frame = window.__ooFrames.readyEditor();
      while (!frame && Date.now() < deadline) {
        await new Promise((resolve) => setTimeout(resolve, 100));
        frame = window.__ooFrames.readyEditor();
      }
      if (!frame) throw new Error('editor never became ready');
      const win = frame as Window & typeof globalThis;
      for (const message of [
        'ResizeObserver loop completed with undelivered notifications.',
        'ResizeObserver loop limit exceeded',
      ]) {
        win.dispatchEvent(new win.ErrorEvent('error', { message, cancelable: true }));
      }
      await new Promise((resolve) => setTimeout(resolve, 500));
      const api = (win as unknown as { Asc: { editor: { isViewMode?: boolean } } }).Asc.editor;
      return {
        viewMode: Boolean(api.isViewMode),
        dialog: /使用文档时出错|An error occurred during the work with the document/.test(win.document.body.innerText),
      };
    });
    expect(result.dialog, 'no "error during the work with the document" dialog').toBe(false);
    expect(result.viewMode, 'the workbook still takes edits').toBe(false);
  });
});
