import { describe, expect, it } from 'vitest';
import { createZip, readZipEntries } from 'ranuts/utils';
import { compareOfficeSave, detectLosses } from '../../lib/lawseekdog/loss-check';

const office = (parts: Record<string, string>) =>
  createZip(Object.entries(parts).map(([name, data]) => ({ name, data })));
const word = (body: string, parts: Record<string, string> = {}) =>
  office({
    'word/document.xml':
      '<d:document xmlns:d="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><d:body>' +
      body +
      '</d:body></d:document>',
    ...parts,
  });
const blank = word('<d:p/>');
const sheet = office({ 'xl/workbook.xml': '<workbook/>' });
const unavailable = (before: number, after: number) => [{ kind: 'unchecked', before, after }];
const file = (name: string, data: Uint8Array) => new File([Uint8Array.from(data)], name);

describe('OOXML save review', () => {
  it('counts comment objects once, irrespective of range boundaries and author changes', async () => {
    const anchored = '<d:commentRangeStart d:id="1"/><d:commentRangeEnd d:id="1"/><d:commentReference d:id="1"/>';
    const old = word(anchored, { 'word/comments.xml': '<comments><comment author="A"/></comments>' });
    const edited = word(anchored, { 'word/comments.xml': '<comments><comment author="B"/></comments>' });
    expect(await detectLosses(old, edited)).toEqual([]);
    expect(await detectLosses(old, blank)).toEqual([{ kind: 'comment', before: 1, after: 0 }]);
  });

  it('reports decreases for review, not newly added tracked edits or duplicate markup inside comments', async () => {
    const revised = word('<d:ins d:id="1"/><d:del d:id="2"/><d:moveTo/><d:rPrChange/><!-- <d:del/> -->');
    expect(await detectLosses(blank, revised)).toEqual([]);
    expect(await detectLosses(revised, word('<d:ins d:id="10"/>'))).toEqual([
      { kind: 'revision', before: 4, after: 1 },
    ]);
  });

  it('keeps meaningful headers, footnotes and tables distinct and ignores empty header scaffolding', async () => {
    const old = word('<d:tbl/><d:footnoteReference d:id="1"/><d:endnoteReference d:id="2"/>', {
      'word/header1.xml': '<hdr><p/></hdr>',
      'word/footer1.xml': '<ftr><instrText>PAGE</instrText></ftr>',
      'word/header2.xml': '<hdr><t>Report</t></hdr>',
      'word/charts/chart1.xml': '<chartSpace/>',
      'word/embeddings/attachment.bin': 'asset',
    });
    expect(await detectLosses(old, old)).toEqual([]);
    expect(await detectLosses(old, blank)).toEqual([
      { kind: 'embedded_object', before: 1, after: 0 },
      { kind: 'chart', before: 1, after: 0 },
      { kind: 'table', before: 1, after: 0 },
      { kind: 'header_footer', before: 2, after: 0 },
      { kind: 'footnote', before: 2, after: 0 },
    ]);
  });

  it('examines Excel drawing parts, tables, classic and threaded comments', async () => {
    const old = office({
      'xl/workbook.xml': '<workbook/>',
      'xl/drawings/drawing1.xml': '<wsDr><oneCellAnchor/><twoCellAnchor/><absoluteAnchor/></wsDr>',
      'xl/tables/table1.xml': '<table/>',
      'xl/comments1.xml': '<comments><comment/></comments>',
      'xl/threadedComments/threadedComment1.xml': '<ThreadedComments><ThreadedComment/></ThreadedComments>',
    });
    expect(await detectLosses(old, sheet)).toEqual([
      { kind: 'drawing', before: 3, after: 0 },
      { kind: 'table', before: 1, after: 0 },
      { kind: 'comment', before: 2, after: 0 },
    ]);
  });

  it('inspects slide pictures, tables and comments despite prefix changes', async () => {
    const presentation = { 'ppt/presentation.xml': '<presentation/>' };
    const old = office({
      ...presentation,
      'ppt/slides/slide2.xml': '<sld><pic/><graphicFrame><tbl/></graphicFrame></sld>',
      'ppt/comments/comment1.xml': '<cmLst><cm/></cmLst>',
    });
    expect(await detectLosses(old, office(presentation))).toEqual([
      { kind: 'drawing', before: 2, after: 0 },
      { kind: 'table', before: 1, after: 0 },
      { kind: 'comment', before: 1, after: 0 },
    ]);
  });

  it('identifies the unreadable side for malformed, missing, corrupt or mismatched content', async () => {
    const corrupt = blank.slice();
    corrupt[readZipEntries(blank)[0].dataStart + 3] ^= 1;
    const partial = word('', { 'word/comments.xml': '<comments/>' });
    partial[readZipEntries(partial)[1].centralStart] = 0;
    for (const invalid of [
      partial,
      office({ 'word/document.xml': '<document/>' }),
      word('', { 'word/charts/chart1.xml': '<chart>' }),
      new Uint8Array(),
      blank.slice(0, -8),
      office({ 'word/styles.xml': '<styles/>' }),
      word('<d:p>'),
      word('', { 'word/comments.xml': '<' }),
      office({ 'word/document.xml': '<notDocument/>' }),
      corrupt,
    ]) {
      expect(await detectLosses(blank, invalid)).toEqual(unavailable(1, 0));
      expect(await detectLosses(invalid, blank)).toEqual(unavailable(0, 1));
    }
    expect(await detectLosses(blank, sheet)).toEqual(unavailable(1, 0));
  });

  it('does not silently pass an unreadable file, missing original, or two broken non-ZIP buffers', async () => {
    const good = file('input.docx', blank);
    const broken = file('output.docx', new Uint8Array([5]));
    const revoked = file('revoked.docx', blank);
    Object.defineProperty(revoked, 'arrayBuffer', {
      value: async () => {
        throw new Error('unavailable');
      },
    });
    expect(await compareOfficeSave(good, good.name, good, 'DOCX')).toEqual([]);
    expect(await compareOfficeSave(undefined, good.name, good, 'docx')).toEqual(unavailable(0, 1));
    expect(await compareOfficeSave(good, good.name, revoked)).toEqual(unavailable(1, 0));
    expect(await compareOfficeSave(broken, broken.name, broken)).toEqual(unavailable(0, 0));
  });

  it('leaves PDF export, CSV and legacy conversion alone', async () => {
    const old = file('input.docx', blank);
    const pdf = file('export.pdf', new TextEncoder().encode('%PDF'));
    expect(await compareOfficeSave(old, old.name, pdf, 'PDF')).toEqual([]);
    expect(await compareOfficeSave(old, old.name, pdf)).toEqual([]);
    expect(await compareOfficeSave(undefined, 'a.csv', old, 'xlsx')).toEqual([]);
    expect(await compareOfficeSave(undefined, 'a.doc', old, 'docx')).toEqual([]);
  });
});
