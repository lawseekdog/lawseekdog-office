import { expect, test } from './lib/l0';
import { buildDocx, buildPptx, toBase64, zipEntryText } from './lib/ooxml';
import { buildRedlineDocx } from './lib/redline-fixture';
import { buildXlsx } from './actions/fixtures';
import { waitForEditorReady } from './actions/editor';

/**
 * The office tool layer (lib/lawseekdog) through the embed protocol, against
 * the real editor: the host lists tools, calls them, and manages the
 * assistant's edits. Word edits are tracked changes owned by the assistant so
 * they can be undone without touching the lawyer's revisions.
 */

const ASSISTANT = { id: 'assistant-e2e', name: 'Assistant' };

async function open(page: import('@playwright/test').Page, fileName: string, bytes: Uint8Array) {
  await page.evaluate(
    async ({ fileName, b64 }) => {
      await post('document:open-buffer', { fileName, base64: b64, readonly: false });
    },
    { fileName, b64: toBase64(bytes) },
  );
  await waitForEditorReady(page);
  await page.evaluate((assistant) => post('office:configure', { assistant, review: true }), ASSISTANT);
}

const call = (page: import('@playwright/test').Page, name: string, args: Record<string, unknown> = {}) =>
  page.evaluate(([name, args]) => post('office:call', { name, args }), [name, args] as const);

test.describe('office tools (real editor)', () => {
  test.describe.configure({ timeout: 240_000 });

  test.beforeEach(async ({ page }) => {
    await page.goto('/embed-demo.html');
    await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  });

  test('word: read immediately after document:opened and apply one tracked change', async ({ page }) => {
    // Match the host. Waiting for the SDK in the test would hide a first-open race.
    const first = await page.evaluate(
      async ({ bytes, assistant }) => {
        await post('document:open-buffer', { fileName: 'warehouse.docx', base64: bytes, readonly: false });
        await post('office:configure', { assistant, review: true });
        await post('office:tools', {});
        return post('office:call', { name: 'doc_read', args: { from: 0, to: 400, maxChars: 20000 } });
      },
      { bytes: toBase64(buildDocx('North warehouse')), assistant: ASSISTANT },
    );
    expect(first, JSON.stringify(first)).toMatchObject({ ok: true, result: { items: [{ text: 'North warehouse' }] } });
    const edit = await call(page, 'doc_replace_text', { find: 'North warehouse', replace: 'South warehouse' });
    expect(edit, JSON.stringify(edit)).toMatchObject({ ok: true, edit: { status: 'pending' } });
    const edits = await page.evaluate(() => post('office:ai-edits', {}));
    expect(edits.edits).toHaveLength(1);
    expect((await call(page, 'doc_find', { text: 'South warehouse' })).result.count).toBe(1);
  });

  test('word: contract review colors live revisions and signs only new manual changes', async ({ page }) => {
    const body =
      '<w:p><w:r><w:t>Payment </w:t></w:r><w:del w:id="1" w:author="Prior"><w:r><w:delText>today</w:delText></w:r></w:del><w:ins w:id="2" w:author="Prior"><w:r><w:t>tomorrow</w:t></w:r></w:ins></w:p>';
    await open(page, 'review.docx', buildDocx('', body));
    const setup = await page.evaluate(() => post('office:word-review', {}));
    expect(setup, JSON.stringify(setup)).toMatchObject({ ok: true, tracking: true });
    expect(await page.evaluate(() => post('document:get-state', {}))).toMatchObject({ dirty: false });
    const colors = await page.evaluate(() => {
      const api = (window.__ooFrames.readyEditor() as any).Asc.editor;
      const p = api.WordControl.m_oLogicDocument.Content[0];
      return p.Content.filter((r: any) => r.GetReviewType?.()).map((r: any) => {
        const { r: red, g, b } = r.GetReviewColor();
        return [r.GetReviewType(), red, g, b];
      });
    });
    expect(colors).toContainEqual([1, 185, 28, 28]);
    expect(colors).toContainEqual([2, 4, 120, 87]);
    const setName = (reviewerName: string) =>
      page.evaluate((name) => post('office:word-review', { reviewerName: name }), reviewerName);
    expect(await setName('  ')).toMatchObject({ ok: false, code: 'BAD_ARGUMENT' });
    expect(await setName(' Counsel ')).toMatchObject({ ok: true, reviewerName: 'Counsel', tracking: true });
    await page.evaluate(() => (window.__ooFrames.readyEditor() as any).Asc.editor.asc_enterText('Before '));
    expect(await setName('Partner')).toMatchObject({ ok: true, reviewerName: 'Partner' });
    await page.evaluate(() => (window.__ooFrames.readyEditor() as any).Asc.editor.asc_enterText('After '));
    const bytes = await page.evaluate(async () => {
      const saved = await post('document:save', {});
      return Array.from(new Uint8Array(await saved.file.arrayBuffer()));
    });
    const xml = (await zipEntryText(Uint8Array.from(bytes), 'word/document.xml'))!;
    expect(xml).toContain('w:author="Counsel"');
    expect(xml).toContain('w:author="Partner"');
    expect(xml.match(/w:author="Prior"/g)).toHaveLength(2);
    expect(xml).not.toMatch(/w:color[^>]*w:val="(?:B91C1C|047857)"/i);
    await open(page, 'another.docx', buildDocx('A different contract.'));
    expect(await page.evaluate(() => post('office:word-review', {}))).toMatchObject({
      ok: true,
      reviewerName: setup.reviewerName,
    });
  });

  test('word: navigate imported revisions with identical text and inspect the native review balloon', async ({
    page,
  }) => {
    const stamp = '2026-01-23T09:17:00Z';
    const paragraph = (id: number) =>
      `<w:p><w:r><w:t>Fee </w:t></w:r><w:ins w:id="${id}" w:author="Reviewer" w:date="${stamp}"><w:r><w:t>due</w:t></w:r></w:ins></w:p>`;
    const filler = '<w:p><w:r><w:t>Unchanged</w:t></w:r></w:p>'.repeat(90);
    const removal = '<w:p><w:del w:id="3" w:author="Reviewer"><w:r><w:delText>today</w:delText></w:r></w:del></w:p>';
    await open(page, 'imported.docx', buildDocx('', paragraph(1) + filler + paragraph(2) + removal));
    const get = () => page.evaluate(() => post('office:revisions', {}));
    const revisions = await get();
    const entry = { kind: 'inserted', text: 'due', author: 'Reviewer', timestamp: Date.parse(stamp) };
    expect(revisions).toMatchObject({
      ok: true,
      total: 3,
      changes: [entry, entry, { kind: 'deleted', text: 'today', timestamp: null }],
    });
    const id = revisions.changes[1].id;
    expect(id).not.toBe(revisions.changes[0].id);
    expect(await page.evaluate(() => post('office:revisions', { offset: 1, limit: 1 }))).toEqual({
      ok: true,
      total: 3,
      changes: [revisions.changes[1]],
    });
    expect(await page.evaluate((id) => post('office:revision-show', { id }), id)).toEqual({ ok: true, shown: true });
    const editor = page.frameLocator('iframe').first().frameLocator('iframe[name="frameEditor"]');
    await expect(editor.getByText('Reviewer', { exact: true })).toBeVisible();
    expect(
      await page.evaluate(() => (window.__ooFrames.readyEditor() as any).Asc.editor.WordControl.m_dScrollY),
    ).toBeGreaterThan(500);
    expect(await get()).toEqual(revisions);
    expect(await page.evaluate(() => post('office:ai-edits', {}))).toEqual({ ok: true, edits: [] });
    expect(await page.evaluate(() => post('document:get-state', {}))).toMatchObject({ dirty: false });
  });

  test('word: read, edit as the assistant, undo only the assistant edit', async ({ page }) => {
    await open(page, 'tools.docx', buildDocx('Party A pays the fee. Party B signs the contract.'));

    const catalogue = await page.evaluate(() => post('office:tools', {}));
    expect(catalogue.open).toBe('doc');
    expect(catalogue.tools.length).toBeGreaterThan(40);

    const info = await call(page, 'doc_get_info');
    expect(info.ok).toBe(true);
    expect(info.result.paragraphs).toBeGreaterThan(0);

    const found = await call(page, 'doc_find', { text: 'Party' });
    expect(found.result.count).toBe(2);

    const replaced = await call(page, 'doc_replace_text', { find: 'Party A', replace: 'The client' });
    expect(replaced.ok).toBe(true);
    expect(replaced.edit.status).toBe('pending');
    expect(replaced.edit.revisions).toBeGreaterThan(0);

    const inserted = await call(page, 'doc_insert_paragraphs', {
      index: -1,
      paragraphs: [{ text: 'Claims', level: 2 }, { text: 'The respondent shall pay 100.' }],
    });
    expect(inserted.ok).toBe(true);

    const table = await call(page, 'doc_insert_table', {
      index: -1,
      rows: [
        ['Item', 'Amount'],
        ['Fee', '100'],
      ],
    });
    expect(table.ok).toBe(true);
    const read = await call(page, 'doc_get_table', { index: table.result.index });
    // The table is the assistant's pending insertion; the read marks it like doc_read does.
    expect(read.result.rows[1]).toEqual(['<ins>Fee</ins>', '<ins>100</ins>']);

    // Header/footer edits followed by a table of contents used to throw inside the
    // engine's layout cache (see recalculateFromStart in tools/doc.ts).
    expect((await call(page, 'doc_set_header_footer', { part: 'footer', text: 'Page {page} of {pages}' })).ok).toBe(
      true,
    );
    expect((await call(page, 'doc_insert_toc')).ok).toBe(true);
    // The table of contents must not replace the paragraph it is inserted before.
    expect((await call(page, 'doc_find', { text: 'Party B signs' })).result.count).toBe(1);

    const undo = await page.evaluate((edit) => post('office:ai-edits-undo', { edit }), replaced.edit.id);
    expect(undo, JSON.stringify(undo)).toMatchObject({ ok: true });
    expect(undo.edits[0].status).toBe('undone');
    const after = await call(page, 'doc_find', { text: 'The client' });
    expect(after.result.count).toBe(0);
    expect((await call(page, 'doc_find', { text: 'Party A' })).result.count).toBe(1);

    const bad = await call(page, 'doc_read', { from: 'zero' });
    expect(bad).toMatchObject({ ok: false, code: 'BAD_ARGUMENT' });
    const wrong = await call(page, 'sheet_get_info');
    expect(wrong).toMatchObject({ ok: false, code: 'WRONG_DOCUMENT_TYPE' });

    const saved = await page.evaluate(() => post('document:save', {}));
    expect(saved.size).toBeGreaterThan(0);
    expect(saved.losses).toEqual([]);
  });

  test('word: a rewrite changes only the words that differ and the read shows them as <del>/<ins>', async ({
    page,
  }) => {
    await open(
      page,
      'redline.docx',
      buildDocx(
        '',
        `<w:p><w:r><w:t>甲方应在十二个月内付款。</w:t></w:r></w:p><w:p><w:r><w:t>Party A pays the fee in June.</w:t></w:r></w:p>`,
      ),
    );
    const paragraphText = async (index: number) =>
      (await call(page, 'doc_read', { from: index, to: index + 1 })).result.items[0].text as string;

    const replaced = await call(page, 'doc_replace_text', { find: '十二个月', replace: '二十四个月' });
    expect(replaced, JSON.stringify(replaced)).toMatchObject({ ok: true, result: { replaced: 1, indices: [0] } });
    // Only the changed words are revisions; `内付款。` and the sentence before stay plain.
    expect(await paragraphText(0)).toBe('甲方应在<del>十二个</del><ins>二十四个</ins>月内付款。');
    const markdown = await call(page, 'doc_read_markdown');
    expect(markdown.result.markdown).toContain('甲方应在<del>十二个</del><ins>二十四个</ins>月内付款。');

    // Paragraph rewrite: the Latin sentence changes one word; a second rewrite builds on the first.
    const rewritten = await call(page, 'doc_set_paragraph', { index: 1, text: 'Party A pays the fee in July.' });
    expect(rewritten, JSON.stringify(rewritten)).toMatchObject({ ok: true });
    expect(await paragraphText(1)).toBe('Party A pays the fee in <del>June</del><ins>July</ins>.');
    await call(page, 'doc_set_paragraph', { index: 1, text: 'Party A pays the fee in August.' });
    expect(await paragraphText(1)).toBe('Party A pays the fee in <del>June</del><ins>August</ins>.');

    // One assistant edit per call: the host can undo the first rewrite alone.
    const edits = await page.evaluate(() => post('office:ai-edits', {}));
    expect(edits.edits.length).toBe(3);

    // The saved docx holds one w:del / w:ins pair per rewritten stretch, nothing around them.
    const bytes: number[] = await page.evaluate(async () => {
      const saved = await post('document:save', {});
      return Array.from(new Uint8Array(await saved.file.arrayBuffer()));
    });
    const xml = (await zipEntryText(Uint8Array.from(bytes), 'word/document.xml'))!;
    expect(xml.match(/<w:del /g)).toHaveLength(2);
    expect(xml.match(/<w:ins /g)).toHaveLength(2);
    expect(xml).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*十二个(?:(?!<\/w:del>).)*<\/w:del>/);
    expect(xml).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*二十四个(?:(?!<\/w:ins>).)*<\/w:ins>/);
    expect(xml).toMatch(/<w:t[^>]*>甲方应在<\/w:t>/);
  });

  test('word: find and replace match the text as it reads, across deleted revisions', async ({ page }) => {
    await open(
      page,
      'search.docx',
      buildDocx(
        '',
        '<w:p><w:r><w:t>贵司的行为已经严重违约了。</w:t></w:r></w:p><w:p><w:r><w:t>特此函告。</w:t></w:r></w:p>',
      ),
    );
    const read = async () => (await call(page, 'doc_read', { from: 0, to: 1 })).result.items[0].text as string;
    await call(page, 'doc_set_paragraph', { index: 0, text: '贵司的行为已构成违约。' });
    // The paragraph reads 「贵司的行为已构成违约。」 while deleted runs sit inside that text.
    expect(await read()).toMatch(/<del>/);
    const found = await call(page, 'doc_find', { text: '已构成违约。' });
    expect(found, JSON.stringify(found)).toMatchObject({ ok: true, result: { count: 1 } });
    expect(found.result.occurrences[0]).toMatchObject({ occurrence: 1, index: 0 });
    // Deleted text no longer reads, so it is not found.
    expect((await call(page, 'doc_find', { text: '经严重' })).result.count).toBe(0);
    const replaced = await call(page, 'doc_replace_text', { find: '已构成违约。', replace: '已构成根本违约。' });
    expect(replaced, JSON.stringify(replaced)).toMatchObject({ ok: true, result: { replaced: 1, indices: [0] } });
    expect(replaced.edit.status).toBe('pending');
    expect((await read()).replace(/<del>[^<]*<\/del>/g, '').replace(/<\/?ins>/g, '')).toBe(
      '贵司的行为已构成根本违约。',
    );
    const styled = await call(page, 'doc_set_text_style', { text: '根本违约', bold: true });
    expect(styled).toMatchObject({ ok: true, result: { formatted: 1 } });
    const commented = await call(page, 'doc_add_comment', { text: '根本违约', comment: '请核对违约程度' });
    expect(commented).toMatchObject({ ok: true, result: { added: true } });
    expect((await call(page, 'doc_find', { text: '特此函告' })).result.occurrences[0].index).toBe(1);
  });

  test('word: deleting paragraphs and rewriting cells and the footer are tracked, so undo brings the original back', async ({
    page,
  }) => {
    await open(
      page,
      'deletes.docx',
      buildDocx(
        '',
        '<w:p><w:r><w:t>首段保留。</w:t></w:r></w:p><w:p><w:r><w:t>第二段要删。</w:t></w:r></w:p>' +
          '<w:p><w:r><w:t>第三段要删。</w:t></w:r></w:p><w:p><w:r><w:t>末段。</w:t></w:r></w:p>',
      ),
    );
    const texts = async () =>
      ((await call(page, 'doc_read', { from: 0, to: 20 })).result.items as { text: string }[]).map((item) => item.text);

    // A deletion is a revision: the paragraphs stay, marked deleted, until it is accepted; undo restores them as they were.
    const deleted = await call(page, 'doc_delete_elements', { from: 1, to: 3 });
    expect(deleted, JSON.stringify(deleted)).toMatchObject({ ok: true, result: { deleted: 2 } });
    expect(deleted.edit.status).toBe('pending');
    expect(deleted.edit.revisions).toBeGreaterThan(0);
    expect(deleted.edit.diff.map((change: { kind: string }) => change.kind)).toContain('deleted');
    expect(await texts()).toEqual(['首段保留。', '<del>第二段要删。</del>', '<del>第三段要删。</del>', '末段。']);
    const undone = await page.evaluate((edit) => post('office:ai-edits-undo', { edit }), deleted.edit.id);
    expect(undone.edits[0].status).toBe('undone');
    expect(await texts()).toEqual(['首段保留。', '第二段要删。', '第三段要删。', '末段。']);

    // Accepted, the paragraphs and their marks are gone.
    const again = await call(page, 'doc_delete_elements', { from: 1, to: 3 });
    await page.evaluate((edit) => post('office:ai-edits-accept', { edit }), again.edit.id);
    expect(await texts()).toEqual(['首段保留。', '末段。']);

    // The document's last paragraph is deleted as a revision as well (a document keeps its final paragraph mark).
    const last = await call(page, 'doc_delete_elements', { from: 1, to: 2 });
    expect(last.edit.status).toBe('pending');
    expect(await texts()).toEqual(['首段保留。', '<del>末段。</del>']);
    await page.evaluate((edit) => post('office:ai-edits-undo', { edit }), last.edit.id);
    expect(await texts()).toEqual(['首段保留。', '末段。']);

    // A paragraph inserted next to a body paragraph takes its style; a heading anchor passes nothing on.
    await call(page, 'doc_set_paragraph', { index: 1, style: 'Quote' });
    await page.evaluate(() => post('office:ai-edits-accept', {}));
    const inserted = await call(page, 'doc_insert_paragraphs', {
      index: 1,
      paragraphs: [{ text: '新增一段。' }, { text: '新增标题', level: 2 }],
    });
    const styled = (await call(page, 'doc_read', { from: 1, to: 4 })).result.items as {
      style: string;
      level: number;
    }[];
    expect(styled.map((item) => [item.style, item.level])).toEqual([
      ['Quote', 0],
      ['Quote', 0],
      ['Heading 2', 2],
    ]);
    const removed = await page.evaluate((edit) => post('office:ai-edits-undo', { edit }), inserted.edit.id);
    expect(removed.edits[0].status).toBe('undone');
    expect(await texts()).toEqual(['首段保留。', '末段。']);

    // A rewritten cell keeps its original under the revision.
    const table = await call(page, 'doc_insert_table', {
      index: -1,
      rows: [
        ['项目', '金额'],
        ['货款', '386500元'],
      ],
    });
    await page.evaluate(() => post('office:ai-edits-accept', {}));
    const cells = await call(page, 'doc_set_table_cells', {
      index: table.result.index,
      cells: [{ row: 1, column: 1, text: '386,500元' }],
    });
    expect(cells.edit.status).toBe('pending');
    expect(cells.edit.revisions).toBeGreaterThan(0);
    expect((await call(page, 'doc_get_table', { index: table.result.index })).result.rows[1][1]).toMatch(/<del>|<ins>/);
    await page.evaluate((edit) => post('office:ai-edits-undo', { edit }), cells.edit.id);
    expect((await call(page, 'doc_get_table', { index: table.result.index })).result.rows[1]).toEqual([
      '货款',
      '386500元',
    ]);

    // The footer's earlier text is a tracked deletion too.
    await call(page, 'doc_set_header_footer', { part: 'footer', text: '第 {page} 页' });
    await page.evaluate(() => post('office:ai-edits-accept', {}));
    const footer = await call(page, 'doc_set_header_footer', { part: 'footer', text: '草稿' });
    expect(footer.edit.status).toBe('pending');
    expect(footer.edit.diff.map((change: { kind: string }) => change.kind)).toContain('deleted');

    const saved = await page.evaluate(() => post('document:save', {}));
    expect(saved.losses).toEqual([]);
  });

  test('word: rewrites keep unchanged runs and formatting, and work after earlier revisions and in tables', async ({
    page,
  }) => {
    const body =
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Party A</w:t></w:r><w:r><w:t xml:space="preserve"> shall pay within twelve months, and Party B within twelve months.</w:t></w:r></w:p>' +
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>Term</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>twelve months</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    await open(page, 'redline2.docx', buildDocx('', body));
    const read = async () => (await call(page, 'doc_read', { from: 0, to: 3 })).result.items as { text: string }[];

    // An earlier revision in the paragraph; the later edits must land on the right words.
    expect((await call(page, 'doc_replace_text', { find: 'shall pay', replace: 'must pay' })).ok).toBe(true);
    const both = await call(page, 'doc_replace_text', { find: 'twelve months', replace: 'twenty-four months' });
    expect(both, JSON.stringify(both)).toMatchObject({ ok: true, result: { replaced: 3 } });
    const items = await read();
    expect(items[0].text).toBe(
      'Party A <del>shall</del><ins>must</ins> pay within <del>twelve</del><ins>twenty-four</ins> months, and Party B within <del>twelve</del><ins>twenty-four</ins> months.',
    );
    expect(items[1].text).toBe('Term\t<del>twelve</del><ins>twenty-four</ins> months');

    // Whole-paragraph rewrite that deletes and inserts words.
    expect(
      (await call(page, 'doc_set_paragraph', { index: 0, text: 'Party A must pay within twenty-four months.' })).ok,
    ).toBe(true);
    expect((await read())[0].text).toBe(
      'Party A <del>shall</del><ins>must</ins> pay within <del>twelve</del><ins>twenty-four</ins> months<del>, and Party B within twelve months</del>.',
    );

    // The bold run is untouched by every edit.
    const bytes: number[] = await page.evaluate(async () => {
      const saved = await post('document:save', {});
      return Array.from(new Uint8Array(await saved.file.arrayBuffer()));
    });
    const xml = (await zipEntryText(Uint8Array.from(bytes), 'word/document.xml'))!;
    expect(xml).toMatch(/<w:b\/>[^]*?<w:t[^>]*>Party A<\/w:t>/);
  });

  test('word: reads and rewrites hold up around bookmarks, hyperlinks, images, fields and content controls', async ({
    page,
  }) => {
    await open(page, 'redline3.docx', buildRedlineDocx());
    const read = async () => (await call(page, 'doc_read', { from: 0, to: 5 })).result.items as { text: string }[];
    const visible = (text: string) => text.replace(/<del>.*?<\/del>/g, '').replace(/<\/?ins>/g, '');

    // Reading never fails and gives each paragraph's text (the image adds none).
    const before = await call(page, 'doc_read', { from: 0, to: 5 });
    expect(before, JSON.stringify(before)).toMatchObject({ ok: true });
    expect(before.result.items.map((i: { text: string }) => i.text)).toEqual([
      'Term is twelve months, then twelve months.',
      'See the twelve month policy for twelve months.',
      'Pay within twelve months  after signing, twelve months max.',
      'Page 3 of the twelve months plan.',
      'Start inside twelve months end.',
    ]);
    expect((await call(page, 'doc_read_markdown')).ok).toBe(true);

    const change = async (find: string, replace: string) => {
      const r = await call(page, 'doc_replace_text', { find, replace });
      expect(r, JSON.stringify(r)).toMatchObject({ ok: true, result: { replaced: 1 } });
    };
    // (a) a bookmark before the match
    await change('Term is twelve months', 'Term is twenty-four months');
    // (b) a hyperlink: a match inside it, then one after it
    await change('twelve month policy', 'twenty-four month policy');
    await change('for twelve months', 'for twenty-four months');
    // (c) an inline image between the runs; (d) a field before the match; (e) a content control around the match
    await change('signing, twelve months', 'signing, twenty-four months');
    await change('the twelve months plan', 'the twenty-four months plan');
    await change('inside twelve months', 'inside twenty-four months');

    const after = (await read()).map((i) => i.text);
    expect(after.map(visible)).toEqual([
      'Term is twenty-four months, then twelve months.',
      'See the twenty-four month policy for twenty-four months.',
      'Pay within twelve months  after signing, twenty-four months max.',
      'Page 3 of the twenty-four months plan.',
      'Start inside twenty-four months end.',
    ]);
    // Only the changed words are marked.
    expect(after[0]).toBe('Term is <del>twelve</del><ins>twenty-four</ins> months, then twelve months.');
    expect(after[2]).toBe(
      'Pay within twelve months  after signing, <del>twelve</del><ins>twenty-four</ins> months max.',
    );
    expect(after[4]).toBe('Start inside <del>twelve</del><ins>twenty-four</ins> months end.');

    // A paragraph rewrite around the image: a changed word lets the image stay, a rewrite across it replaces the whole text.
    expect(
      (
        await call(page, 'doc_set_paragraph', {
          index: 2,
          text: 'Pay within twelve months  after signing, twenty-four months only.',
        })
      ).ok,
    ).toBe(true);
    expect(visible((await read())[2].text)).toBe('Pay within twelve months  after signing, twenty-four months only.');
    expect((await call(page, 'doc_set_paragraph', { index: 2, text: 'Payment is due on signing.' })).ok).toBe(true);
    expect(visible((await read())[2].text)).toBe('Payment is due on signing.');

    const bytes: number[] = await page.evaluate(async () => {
      const saved = await post('document:save', {});
      return Array.from(new Uint8Array(await saved.file.arrayBuffer()));
    });
    const xml = (await zipEntryText(Uint8Array.from(bytes), 'word/document.xml'))!;
    expect(xml).toContain('_GoBack');
    expect(xml).toContain('<w:hyperlink');
    expect(xml).toContain('<w:sdt>');
    expect(xml).toMatch(/instrText[^>]*>\s*PAGE/);
    // The first clause kept its own run and holds one deletion and one insertion for the changed word.
    expect(xml).toMatch(/<w:t[^>]*>Term is <\/w:t>/);
    expect(xml).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*twenty-four(?:(?!<\/w:ins>).)*<\/w:ins>/);
  });

  test('word: the selection is pushed to the host', async ({ page }) => {
    await open(page, 'selection.docx', buildDocx('Select this sentence please.'));
    await page.evaluate(() => {
      (window as any).__selections = [];
      window.addEventListener('message', (event) => {
        if (event.data?.type === 'office:selection') (window as any).__selections.push(event.data.payload.selection);
      });
    });
    expect((await call(page, 'doc_goto', { text: 'this sentence' })).ok).toBe(true);
    await expect
      .poll(() => page.evaluate(() => ((window as any).__selections as { text: string }[]).map((s) => s.text)), {
        timeout: 15_000,
      })
      .toContain('this sentence');
  });

  test('spreadsheet: write formulas, format, chart, undo the last assistant edit', async ({ page }) => {
    await open(
      page,
      'tools.xlsx',
      buildXlsx([
        ['A1', 'Item'],
        ['B1', 'Amount'],
      ]),
    );
    const write = await call(page, 'sheet_write_range', {
      start: 'A2',
      values: [
        ['Court fee', 12000],
        ['Bond', 5000],
        ['Total', '=SUM(B2:B3)'],
      ],
    });
    expect(write.ok).toBe(true);
    const total = await call(page, 'sheet_read_range', { range: 'B4' });
    expect(Number(total.result.values[0][0])).toBe(17000);
    expect((await call(page, 'sheet_format_range', { range: 'B2:B4', numberFormat: '#,##0.00', bold: true })).ok).toBe(
      true,
    );
    expect((await call(page, 'sheet_add_chart', { range: 'A1:B3', type: 'bar', title: 'Costs' })).ok).toBe(true);
    expect((await call(page, 'sheet_freeze', { rows: 1, columns: 1 })).ok).toBe(true);
    const clear = await call(page, 'sheet_clear_range', { range: 'A2' });
    const undo = await page.evaluate((edit) => post('office:ai-edits-undo', { edit }), clear.edit.id);
    expect(undo.edits[0].status).toBe('undone');
    expect((await call(page, 'sheet_read_range', { range: 'A2' })).result.values[0][0]).toBe('Court fee');
  });

  test('presentation: add slides with title, body, table and chart', async ({ page }) => {
    await open(page, 'tools.pptx', buildPptx('Case summary'));
    const added = await call(page, 'slide_add', { title: 'Issues', body: 'Jurisdiction\nLimitation' });
    expect(added.ok).toBe(true);
    expect(
      (
        await call(page, 'slide_add_table', {
          slide: added.result.slide,
          rows: [
            ['Item', 'Amount'],
            ['Fee', '100'],
          ],
        })
      ).ok,
    ).toBe(true);
    expect(
      (
        await call(page, 'slide_add_chart', {
          slide: added.result.slide,
          series: ['Amount'],
          categories: ['Fee', 'Interest'],
          data: [[100, 5]],
        })
      ).ok,
    ).toBe(true);
    const slide = await call(page, 'slide_read', { slide: added.result.slide });
    expect(slide.result.shapes.map((s: { text: string }) => s.text).join('\n')).toContain('Jurisdiction');
    const info = await call(page, 'slide_get_info');
    expect(info.result.slides).toBe(2);
  });

  test('presentation: the layout check finds overflow, a shape off the slide and covering text, and passes a clean slide', async ({
    page,
  }) => {
    await open(page, 'layout.pptx', buildPptx('Layout'));
    const clean = await call(page, 'slide_check_layout', { slide: 1 });
    expect(clean.ok).toBe(true);
    expect(clean.result.issues).toBe(0);

    const long = Array.from({ length: 30 }, (_, i) => `Line ${i + 1} of the claim`).join('\n');
    expect(
      (await call(page, 'slide_add_text_box', { slide: 1, text: long, x: 20, y: 40, width: 80, height: 20 })).ok,
    ).toBe(true);
    expect(
      (await call(page, 'slide_add_text_box', { slide: 1, text: 'Covering', x: 30, y: 45, width: 60, height: 15 })).ok,
    ).toBe(true);
    const info = await call(page, 'slide_get_info');
    expect(
      (
        await call(page, 'slide_add_text_box', {
          slide: 1,
          text: 'Edge',
          x: info.result.widthMm - 10,
          y: 10,
          width: 40,
          height: 10,
        })
      ).ok,
    ).toBe(true);

    const checked = await call(page, 'slide_check_layout', { slide: 1 });
    const kinds = checked.result.slides[0].issues.map((issue: { kind: string }) => issue.kind);
    expect(kinds).toContain('text_overflow');
    expect(kinds).toContain('off_slide');
    expect(kinds).toContain('overlap');
    const tools = await page.evaluate(() => post('office:tools', { category: 'slide' }));
    expect(tools.tools.find((tool: { name: string }) => tool.name === 'slide_check_layout')?.effect).toBe('read');
  });

  test('word, read-only: highlight marks a cited passage and goes to it, clears, and says when it is absent', async ({
    page,
  }) => {
    const paragraphs = Array.from(
      { length: 80 },
      (_, i) => `<w:p><w:r><w:t>Paragraph ${i + 1} of the record.</w:t></w:r></w:p>`,
    );
    paragraphs.push('<w:p><w:r><w:t>The cited clause sits at the very end.</w:t></w:r></w:p>');
    await page.evaluate(
      async ({ b64 }) => {
        await post('document:open-buffer', { fileName: 'cited.docx', base64: b64, readonly: true });
      },
      { b64: toBase64(buildDocx('', paragraphs.join(''))) },
    );
    await waitForEditorReady(page);
    const marked = await page.evaluate(() =>
      post('office:highlight', { text: 'The cited clause sits at the very end.' }),
    );
    expect(marked).toMatchObject({ ok: true, count: 1 });
    const shown = await page.evaluate(() => {
      const win = window.__ooFrames.readyEditor() as any;
      return {
        selected: win.AscCommon.safePluginEval(
          '(function(){var r=Api.GetDocument().GetRangeBySelect();return r?r.GetText():""})()',
        ),
        scrollY: win.Asc.editor.WordControl.m_dScrollY,
        readonly: !!win.Asc.editor.isRestrictionView?.(),
      };
    });
    // The highlight is the only mark: the search's own selection, drawn as a second one over it, is taken back.
    expect(shown).toMatchObject({ selected: '', readonly: true });
    expect(shown.scrollY).toBeGreaterThan(500);
    // Where the match is drawn in the view, as a fraction of the view's height (0 = top edge, 1 = bottom edge).
    const inView = () =>
      page.evaluate(() => {
        const win = window.__ooFrames.readyEditor() as any;
        const control = win.Asc.editor.WordControl;
        const search = control.m_oLogicDocument.SearchEngine;
        const paragraph = search.Elements[search.CurId];
        const at = paragraph.Get_XYByContentPos(paragraph.SearchResults[search.CurId].StartPos);
        const drawn = control.m_oDrawingDocument.ConvertCoordsToCursor2(at.X, at.Y, at.PageNum);
        return drawn.Y / (control.m_oEditor.HtmlElement.height / win.AscCommon.AscBrowser.retinaPixelRatio);
      });
    const atEnd = await inView();
    expect(atEnd).toBeGreaterThan(0);
    expect(atEnd).toBeLessThan(1);
    // On the first page but below the view's lower edge: the editor's search selects it without scrolling at all.
    expect(await page.evaluate(() => post('office:highlight', { text: 'Paragraph 1 of the record.' }))).toMatchObject({
      ok: true,
    });
    expect(await page.evaluate(() => post('office:highlight', { text: 'Paragraph 34 of the record.' }))).toMatchObject({
      ok: true,
      count: 1,
    });
    const below = await inView();
    expect(below).toBeGreaterThan(0.1);
    expect(below).toBeLessThan(0.5);
    const absent = await page.evaluate(() =>
      post('office:highlight', { text: 'Nowhere in this record' }).catch((e) => e),
    );
    expect(JSON.stringify(absent)).toContain('NOT_FOUND');
    expect(await page.evaluate(() => post('office:highlight-clear', {}))).toMatchObject({ ok: true });
  });

  test('word: doc_batch applies mixed tracked edits in one pass and office:mark-clean resets dirty for later typing', async ({
    page,
  }) => {
    const body = [
      '<w:p><w:r><w:t>Agreement Title</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>Article 1 Penalty</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>The penalty is 50 percent.</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>Article 2 Termination</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>Either party may terminate anytime.</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>Signature:</w:t></w:r></w:p>',
    ].join('');
    await open(page, 'batch-review.docx', buildDocx('', body));
    expect(await page.evaluate(() => post('office:word-review', { reviewerName: 'Counsel' }))).toMatchObject({
      ok: true,
      reviewerName: 'Counsel',
      tracking: true,
    });

    const batched = await page.evaluate(() =>
      post('office:call', {
        name: 'doc_batch',
        author: 'reviewer',
        args: {
          continueOnError: true,
          operations: [
            { op: 'replace_text', find: '50 percent', replace: '20 percent', occurrence: 1, matchCase: true },
            { op: 'replace_text', find: 'does not exist', replace: 'ignored', occurrence: 1, matchCase: true },
            { op: 'delete_elements', from: 4 },
            {
              op: 'insert_paragraphs',
              index: 4,
              position: 'after',
              like: 2,
              paragraphs: [{ text: 'Notice shall be in writing.' }],
            },
            {
              op: 'insert_paragraphs',
              index: 4,
              position: 'after',
              like: 1,
              paragraphs: [{ text: 'Article 3 Notice' }],
            },
          ],
        },
      }),
    );
    expect(batched, JSON.stringify(batched)).toMatchObject({
      ok: true,
      result: { applied: 4, failed: 1 },
    });

    const read = await call(page, 'doc_read', { from: 0, to: 20 });
    const texts = (read.result.items as { text: string }[]).map((item) => item.text);
    expect(texts[2]).toContain('<del>50</del>');
    expect(texts[2]).toContain('<ins>20</ins>');
    expect(texts[4]).toContain('<del>');
    expect(texts[5]).toContain('Article 3 Notice');
    expect(texts[6]).toContain('Notice shall be in writing.');

    // Marking clean after batch prepare succeeds without running an x2t export.
    expect(await page.evaluate(() => post('office:mark-clean', {}))).toMatchObject({ ok: true, marked: true });
    expect(await page.evaluate(() => post('document:get-state', {}))).toMatchObject({ dirty: false });

    // A later manual edit flips dirty to true; office:mark-clean clears it cleanly and lets the next edit flip dirty again.
    await page.evaluate(() => (window.__ooFrames.readyEditor() as any).Asc.editor.asc_enterText('Reviewed '));
    await expect
      .poll(async () => (await page.evaluate(() => post('document:get-state', {}))).dirty, { timeout: 10_000 })
      .toBe(true);
    expect(await page.evaluate(() => post('office:mark-clean', {}))).toMatchObject({ ok: true, marked: true });
    expect(await page.evaluate(() => post('document:get-state', {}))).toMatchObject({ dirty: false });
    await page.evaluate(() => (window.__ooFrames.readyEditor() as any).Asc.editor.asc_enterText('More '));
    await expect
      .poll(async () => (await page.evaluate(() => post('document:get-state', {}))).dirty, { timeout: 10_000 })
      .toBe(true);
  });
});
