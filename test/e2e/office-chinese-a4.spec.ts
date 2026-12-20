import type { Page } from '@playwright/test';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { waitForEditorReady } from './actions/editor';
import { expect, test } from './lib/l0';
import { buildDocx, toBase64, zipEntryText } from './lib/ooxml';

// Synthetic two-page document. Use the same host messages and conversion
// pipeline as the editor, without a network service or a binary fixture.
const name = '设备验收与结算记录.docx';
const page1 = '设备交付确认单';
const page2 = '结算与复核意见';
const amount = '￥128,640.50';
const original = '待复核';
const edited = '复核通过';
const rows = [
  ['项目', '应付金额'],
  ['设备安装费', amount],
];

function sourceDocument() {
  const para = (s: string) =>
    '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Arial"/><w:sz w:val="24"/></w:rPr>' +
    '<w:t>' +
    s +
    '</w:t></w:r></w:p>';
  const table = rows
    .map(
      (row) =>
        '<w:tr>' +
        row.map((cell) => '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + para(cell) + '</w:tc>').join('') +
        '</w:tr>',
    )
    .join('');
  return buildDocx(
    '',
    [
      para(page1),
      para('编号：验收〔2026〕第 018 号｜地点：杭州'),
      '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>',
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>',
      table,
      '</w:tbl>',
      '<w:p><w:r><w:br w:type="page"/></w:r></w:p>',
      para(page2),
      para('核对结果：' + original + '。'),
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>',
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>',
    ].join(''),
  );
}

async function openFresh(page: Page, bytes: Uint8Array) {
  // Recreate the host on reopen so the assertions cannot read unsaved editor state.
  await page.goto('/embed-demo.html');
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  await page.evaluate(({ fileName, base64 }) => post('document:open-buffer', { fileName, base64, readonly: false }), {
    fileName: name,
    base64: toBase64(bytes),
  });
  await waitForEditorReady(page);
}

async function save(page: Page, targetExt: 'DOCX' | 'PDF') {
  const result = await page.evaluate(async (ext) => {
    const { file, losses, integrityCheck } = await post('document:save', { targetExt: ext, integrityCheck: 'v2' });
    const bytes = new Uint8Array(await file.arrayBuffer());
    let binary = '';
    for (let offset = 0; offset < bytes.length; offset += 32768) {
      binary += String.fromCharCode(...bytes.subarray(offset, offset + 32768));
    }
    return { losses, integrityCheck, data: btoa(binary) };
  }, targetExt);
  expect(result.integrityCheck).toBe('v2');
  expect(result.losses).toEqual([]);
  return Uint8Array.from(Buffer.from(result.data, 'base64'));
}

test('Chinese A4: edit, save, reopen and export both pages with the original table and page break', async ({
  page,
}) => {
  test.setTimeout(180_000);
  await openFresh(page, sourceDocument());
  const edit = await page.evaluate(
    ({ find, replace }) =>
      post('office:call', {
        name: 'doc_replace_text',
        args: { find, replace },
      }),
    { find: original, replace: edited },
  );
  expect(edit.ok).toBe(true);
  expect((await page.evaluate(() => post('office:ai-edits-accept', {}))).ok).toBe(true);
  const bytes = await save(page, 'DOCX');
  const xml = await zipEntryText(bytes, 'word/document.xml');
  expect(xml).toBeTruthy();
  const saved = await page.evaluate((source) => {
    const doc = new DOMParser().parseFromString(source, 'application/xml');
    const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const elements = (tag: string) => Array.from(doc.getElementsByTagNameNS(w, tag));
    const size = elements('pgSz')[0];
    return {
      width: Number(size?.getAttributeNS(w, 'w')),
      height: Number(size?.getAttributeNS(w, 'h')),
      breaks: elements('br').filter((el) => el.getAttributeNS(w, 'type') === 'page').length,
      text: elements('t')
        .map((el) => el.textContent)
        .join(''),
      cells: elements('tr').map((row) =>
        Array.from(row.getElementsByTagNameNS(w, 'tc'), (cell) => cell.textContent?.trim()),
      ),
    };
  }, xml!);
  // A4 in twentieths of a point. Permit one unit of conversion rounding.
  expect(Math.abs(saved.width - 11906)).toBeLessThanOrEqual(1);
  expect(Math.abs(saved.height - 16838)).toBeLessThanOrEqual(1);
  expect(saved.breaks).toBe(1);
  expect(saved.cells).toEqual(rows);
  expect(saved.text).toContain('编号：验收〔2026〕第 018 号｜地点：杭州');
  expect(saved.text).toContain('核对结果：' + edited + '。');
  expect(saved.text).not.toContain(original);

  await openFresh(page, bytes);
  const found = await page.evaluate((text) => post('office:call', { name: 'doc_find', args: { text } }), edited);
  expect(found.result.count).toBe(1);
  const table = await page.evaluate(async () => {
    const doc = await post('office:call', { name: 'doc_read', args: {} });
    const block = doc.result.items.find((item: { type: string }) => item.type === 'table');
    if (!block) throw new Error('Missing settlement table after reopen');
    return post('office:call', { name: 'doc_get_table', args: { index: block.index } });
  });
  expect(table.result.rows).toEqual(rows);

  const loading = getDocument({ data: await save(page, 'PDF'), useSystemFonts: false });
  try {
    const pdf = await loading.promise;
    expect(pdf.numPages).toBe(2);
    const texts: string[] = [];
    for (const n of [1, 2]) {
      const sheet = await pdf.getPage(n);
      const view = sheet.getViewport({ scale: 1 });
      expect(Math.abs(view.width - (210 * 72) / 25.4)).toBeLessThan(1);
      expect(Math.abs(view.height - (297 * 72) / 25.4)).toBeLessThan(1);
      const content = await sheet.getTextContent({ disableNormalization: true });
      texts.push(
        content.items
          .map((item) => ('str' in item ? item.str : ''))
          .join('')
          .replace(/\s/g, ''),
      );
    }
    expect(texts[0]).toContain(page1);
    expect(texts[0]).toContain('设备安装费');
    expect(texts[0]).toContain(amount);
    expect(texts[0]).not.toContain(page2);
    expect(texts[1]).toContain(page2);
    expect(texts[1]).toContain(edited);
    expect(texts[1]).not.toContain(original);
  } finally {
    await loading.destroy();
  }
});
