/**
 * Detect decreases in selected OOXML structures. This is a review prompt,
 * not a proof of fidelity: counts cannot establish intent or compare layout.
 * In particular, accepting edits and deleting comments can be intentional.
 */
import { crc32, readZipEntries, readZipEntry } from 'ranuts/utils';

const MAIN = {
  word: ['word/document.xml', 'document'],
  xl: ['xl/workbook.xml', 'workbook'],
  ppt: ['ppt/presentation.xml', 'presentation'],
} as const;
type Family = keyof typeof MAIN;

const EMPTY = {
  chartex: 0,
  content_control: 0,
  drawing: 0,
  macro: 0,
  embedded_object: 0,
  chart: 0,
  table: 0,
  header_footer: 0,
  footnote: 0,
  comment: 0,
  revision: 0,
};
type Counts = typeof EMPTY;

export interface ContentLoss {
  kind: keyof Counts | 'unchecked';
  before: number;
  after: number;
}

const REVIEW_PARTS =
  /^(?:word\/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)|xl\/(?:drawings\/drawing\d+|comments\d*|threadedComments\/threadedComment\d+|tables\/table\d+)|ppt\/(?:slides\/slide\d+|comments\/comment\d+))\.xml$/i;

const CHANGES = new Set([
  'ins',
  'del',
  'moveFrom',
  'moveTo',
  'rPrChange',
  'pPrChange',
  'tblPrChange',
  'trPrChange',
  'tcPrChange',
  'sectPrChange',
  'tblGridChange',
  'cellIns',
  'cellDel',
  'cellMerge',
]);

/** Count the objects, not the ranges and references that point to them. */
function inspect(part: string, doc: Document, counts: Counts): void {
  const word = part.startsWith('word/');
  const comments = /\/comments?\d*\.xml$|\/threadedComment\d+\.xml$/i.test(part);
  const headerFooter = /^word\/(?:header|footer)/i.test(part);
  let hasContent = false;
  const walker = doc.createTreeWalker(doc, NodeFilter.SHOW_ELEMENT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const el = node as Element;
    const tag = el.localName;
    if (comments && ['comment', 'ThreadedComment', 'cm'].includes(tag)) counts.comment++;
    if (tag === 'tbl' || (tag === 'table' && part.startsWith('xl/tables/'))) counts.table++;
    if (word) {
      if (tag === 'sdt') counts.content_control++;
      if (tag === 'drawing' || tag === 'pict') counts.drawing++;
      if (tag === 'footnoteReference' || tag === 'endnoteReference') counts.footnote++;
      if (CHANGES.has(tag)) counts.revision++;
      if (
        headerFooter &&
        (tag === 'drawing' ||
          tag === 'pict' ||
          tag === 'fldSimple' ||
          ((tag === 't' || tag === 'instrText') && el.textContent?.trim()))
      )
        hasContent = true;
    } else if (part.startsWith('xl/drawings/')) {
      if (['oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor'].includes(tag)) counts.drawing++;
    } else if (part.startsWith('ppt/slides/') && (tag === 'pic' || tag === 'graphicFrame')) counts.drawing++;
  }
  if (hasContent) counts.header_footer++;
}

async function measure(bytes: Uint8Array, expected?: Family): Promise<{ family: Family; counts: Counts } | null> {
  try {
    const directory = readZipEntries(bytes);
    // The ZIP helper can return a partial directory after an invalid record.
    // Require a matching end record before using any of those names as evidence.
    const end = directory.at(-1)?.centralEnd;
    if (!end || end + 22 > bytes.length) return null;
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (view.getUint32(end, true) !== 0x06054b50 || view.getUint16(end + 10, true) !== directory.length) return null;
    const entries = directory.filter((e) => !e.directory);
    const names = new Set(entries.map((e) => e.name));
    if (names.size !== entries.length) return null;
    const families = (Object.keys(MAIN) as Family[]).filter((family) => names.has(MAIN[family][0]));
    if (families.length !== 1 || (expected && families[0] !== expected)) return null;
    const family = families[0];
    const [main, root] = MAIN[family];
    const counts = { ...EMPTY };
    const parser = new DOMParser();
    const decoder = new TextDecoder('utf-8', { fatal: true });
    // Do not build an unbounded DOM on the editor thread. Oversize parts
    // are explicitly reported as unchecked, never silently skipped.
    let budget = 32 * 1024 * 1024;
    for (const entry of entries) {
      const { name } = entry;
      if (!name.startsWith(family + '/')) continue;
      const chart = /\/charts\/(chartEx|chart)\d*\.xml$/i.exec(name);
      if (chart) counts[chart[1].toLowerCase() === 'chartex' ? 'chartex' : 'chart']++;
      if (/\/vbaProject\.bin$/i.test(name)) counts.macro++;
      if (/\/embeddings\//i.test(name)) counts.embedded_object++;
      if (name !== main && !chart && !REVIEW_PARTS.test(name)) continue;
      budget -= entry.uncompressedSize;
      if (budget < 0 || entry.uncompressedSize > 8 * 1024 * 1024) return null;
      const raw = await readZipEntry(bytes, entry);
      if (!raw || raw.length !== entry.uncompressedSize || crc32(raw) !== entry.crc) return null;
      const xml = decoder.decode(raw);
      if (/<!DOCTYPE/i.test(xml)) return null;
      const doc = parser.parseFromString(xml, 'application/xml');
      if (doc.getElementsByTagNameNS('*', 'parsererror').length) return null;
      if (name === main && doc.documentElement.localName !== root) return null;
      if (name === MAIN.word[0] && !doc.getElementsByTagNameNS('*', 'body').length) return null;
      if (!chart) inspect(name, doc, counts);
    }
    return { family, counts };
  } catch {
    return null;
  }
}

/** For unchecked, 1 means the side was readable as the expected family, 0 means it could not be checked. */
export async function detectLosses(original: Uint8Array, saved: Uint8Array, expected?: Family): Promise<ContentLoss[]> {
  if (!expected && ![original, saved].some((bytes) => bytes[0] === 0x50 && bytes[1] === 0x4b)) return [];
  const before = await measure(original, expected);
  const after = await measure(saved, expected ?? before?.family);
  if (!before || !after) return [{ kind: 'unchecked', before: Number(!!before), after: Number(!!after) }];
  const losses: ContentLoss[] = [];
  for (const kind of Object.keys(EMPTY) as (keyof Counts)[]) {
    const a = before.counts[kind];
    const b = after.counts[kind];
    if (b < a) losses.push({ kind, before: a, after: b });
  }
  return losses;
}

function fileFamily(name: string): Family | undefined {
  if (/\.(doc|dot)[xm]$/i.test(name)) return 'word';
  if (/\.xl[st][xm]$/i.test(name)) return 'xl';
  if (/\.p(pt|ot|ps)[xm]$/i.test(name)) return 'ppt';
}

/** Compare same-format saves. PDF export and legacy format conversions are not OOXML round trips. */
export async function compareOfficeSave(
  original: File | undefined,
  fileName: string,
  saved: File,
  targetExt?: string,
): Promise<ContentLoss[]> {
  const family = fileFamily(fileName || original?.name || saved.name);
  if (!family || (targetExt && !fileFamily('.' + String(targetExt).replace(/^\./, '')))) return [];
  if (!targetExt && (/\.pdf$/i.test(saved.name) || saved.type === 'application/pdf')) return [];
  const read = async (file?: File) => {
    try {
      if (file) return new Uint8Array(await file.arrayBuffer());
    } catch {
      // An unreadable side must never become an empty list of warnings.
    }
    return new Uint8Array();
  };
  return detectLosses(await read(original), await read(saved), family);
}
