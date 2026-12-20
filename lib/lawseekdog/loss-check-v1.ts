// Preserve the pre-opt-in save protocol verbatim, including its counting and read-error behaviour.
import { getDocmentObj } from '@ranuts/shared/store';

/**
 * Names content a save left out compared with the file that was opened
 * (new-style charts, content controls, drawings, macros, embedded objects).
 * The engine cannot write some of these back; the lawyer may also have deleted
 * them. The host shows the list and asks before storing the saved bytes over
 * the original. Comments and revisions are not compared: they go away in
 * normal reviewing.
 */
import { readZipEntries, readZipEntry } from 'ranuts/utils';

export interface ContentLoss {
  kind: 'chartex' | 'content_control' | 'drawing' | 'macro' | 'embedded_object';
  before: number;
  after: number;
}

interface Counts {
  chartex: number;
  content_control: number;
  drawing: number;
  macro: number;
  embedded_object: number;
}

const MAIN_PARTS =
  /^(word\/document\.xml|word\/(header|footer)\d*\.xml|xl\/worksheets\/sheet\d+\.xml|ppt\/slides\/slide\d+\.xml)$/;

function count(text: string, pattern: RegExp): number {
  return (text.match(pattern) || []).length;
}

async function measure(bytes: Uint8Array): Promise<Counts> {
  const entries = readZipEntries(bytes);
  const names = entries.map((e) => e.name);
  const counts: Counts = {
    chartex: names.filter((n) => /\/charts\/chartEx\d*\.xml$/i.test(n)).length,
    content_control: 0,
    drawing: 0,
    macro: names.filter((n) => /vbaProject\.bin$/i.test(n)).length,
    embedded_object: names.filter((n) => /\/embeddings\//i.test(n)).length,
  };
  const decoder = new TextDecoder();
  for (const entry of entries) {
    if (!MAIN_PARTS.test(entry.name)) continue;
    const raw = await readZipEntry(bytes, entry);
    if (!raw) continue;
    const xml = decoder.decode(raw);
    counts.content_control += count(xml, /<w:sdt>/g);
    counts.drawing += count(
      xml,
      /<w:drawing>|<w:pict>|<xdr:twoCellAnchor|<xdr:oneCellAnchor|<p:pic>|<p:graphicFrame>/g,
    );
  }
  return counts;
}

function isZip(bytes: Uint8Array): boolean {
  return bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b;
}

/** Content present in `original` but fewer in `saved`; empty when nothing was lost or a side is not OOXML. */
export async function detectLosses(original: Uint8Array, saved: Uint8Array): Promise<ContentLoss[]> {
  if (!isZip(original) || !isZip(saved)) return [];
  const [a, b] = await Promise.all([measure(original), measure(saved)]);
  const losses: ContentLoss[] = [];
  for (const kind of Object.keys(a) as (keyof Counts)[]) {
    if (b[kind] < a[kind]) losses.push({ kind, before: a[kind], after: b[kind] });
  }
  return losses;
}

/** Content the saved bytes lack compared with the file that was opened. */
export async function savedLosses(saved: File): Promise<ContentLoss[]> {
  const original = getDocmentObj()?.file;
  if (!original) return [];
  try {
    return await detectLosses(new Uint8Array(await original.arrayBuffer()), new Uint8Array(await saved.arrayBuffer()));
  } catch {
    return [];
  }
}
