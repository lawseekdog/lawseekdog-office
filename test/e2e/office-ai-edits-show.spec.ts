import { expect, test } from './lib/l0';
import { buildDocx, toBase64 } from './lib/ooxml';
import { waitForEditorReady } from './actions/editor';

/**
 * office:ai-edits-show against the real editor: the assistant's tracked change becomes the selection and the editor's own
 * review balloon (author, Accept / Reject) opens on it.
 */
const ASSISTANT = { id: 'assistant-e2e', name: 'Assistant' };

test('office:ai-edits-show opens the editor review balloon on the assistant change', async ({ page }) => {
  test.setTimeout(240_000);
  await page.goto('/embed-demo.html');
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  const text = Array.from({ length: 60 }, (_, i) => `Paragraph ${i} Party A pays the fee.`).join('\n');
  await page.evaluate(
    async ({ b64 }) => {
      await post('document:open-buffer', { fileName: 'show.docx', base64: b64, readonly: false });
    },
    { b64: toBase64(buildDocx(text)) },
  );
  await waitForEditorReady(page);
  await page.evaluate((assistant) => post('office:configure', { assistant, review: true }), ASSISTANT);
  const call = await page.evaluate(() =>
    post('office:call', {
      name: 'doc_replace_text',
      args: { find: 'Paragraph 50 Party A', replace: 'Paragraph 50 The client' },
    }),
  );
  expect(call.edit.status).toBe('pending');

  expect(await page.evaluate(() => post('office:ai-edits-show', { edit: 'e99' }))).toMatchObject({
    ok: false,
    code: 'NO_SUCH_EDIT',
  });
  expect(await page.evaluate(() => post('office:ai-edits-show', {}))).toEqual({
    ok: true,
    edit: call.edit.id,
    shown: true,
  });
  const editor = page.frameLocator('iframe').first().frameLocator('iframe[name="frameEditor"]');
  const balloon = editor.getByText('Deleted:');
  await expect(balloon).toBeVisible();
  await expect(editor.getByText('Assistant', { exact: true })).toBeVisible();

  await page.evaluate((id) => post('office:ai-edits-accept', { edit: id }), call.edit.id);
  expect(await page.evaluate(() => post('office:ai-edits-show', {}))).toMatchObject({ ok: false, code: 'NOT_TRACKED' });
});
