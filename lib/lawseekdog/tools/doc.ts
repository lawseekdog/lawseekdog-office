/**
 * Word tools (`doc_*`). Bodies run inside the editor realm with the Builder API;
 * see builder.ts for the realm rules. Elements of the body are addressed by
 * their index (as returned by doc_get_outline / doc_read); text is addressed by
 * a search string plus an optional occurrence number.
 */
import { runBuilder, type BuilderApi } from '../builder';
import { requireEditorContext } from '../../agent-plugin/editor-bridge';
import type { OfficeTool } from './types';

/** Editor-realm global (the engine's word-processing classes); exists only inside evaluated bodies. */
// oxlint-disable-next-line no-explicit-any
declare const AscWord: any;

/** Helpers shipped with every doc body (editor realm, self-contained). */
interface WordLogicDocument {
  EndHdrFtrEditing?: (moveToBody: boolean) => void;
  RecalculateFromStart?: (updateInterface: boolean) => void;
}

function logicDocument(): WordLogicDocument | undefined {
  return (requireEditorContext().api as unknown as { WordControl?: { m_oLogicDocument?: WordLogicDocument } })
    .WordControl?.m_oLogicDocument;
}

/** Return the editing position to the body (header/footer editing captures later inserts). */
export function leaveHeaderFooter(): void {
  logicDocument()?.EndHdrFtrEditing?.(true);
}

/**
 * Recalculate the whole document from the first page. Builder edits of headers and
 * footers leave the engine's saved header/footer layout stale; the next layout that
 * reloads it (a table of contents, page fields) then throws inside the engine.
 */
export function recalculateFromStart(): void {
  logicDocument()?.RecalculateFromStart?.(true);
}

export const docHelpers = (Api: BuilderApi) => {
  const doc = Api.GetDocument();
  const clip = (text: string, max: number) => (text.length > max ? text.slice(0, max) + '…' : text);
  const clean = (text: string) =>
    String(text || '')
      .replace(/\r\n?/g, '\n')
      .replace(/\n+$/, '');
  const fail = (code: string, message: string) => {
    throw { code, message };
  };
  const element = (index: number) => {
    const count = doc.GetElementsCount();
    if (!(index >= 0 && index < count)) fail('INDEX_OUT_OF_RANGE', `element ${index} does not exist (0..${count - 1})`);
    return doc.GetElement(index);
  };
  const kind = (el: { GetClassType(): string }) => el.GetClassType();
  /**
   * Delete elements `from`..`to` (exclusive) of the body, a table cell or a header the way the lawyer's Delete key does: the
   * elements are selected whole, paragraph marks included, and the editor removes the selection. With track changes on it
   * records the deletion (text, paragraph marks, table rows) and drops only an insertion of the same author that is still
   * pending, as Word does. The Builder's RemoveElement / Delete / RemoveAllElements take elements out directly and record
   * nothing, so a lawyer who rejected the assistant's change lost the original text. With `keepLastMark` the last element (a
   * paragraph) keeps its paragraph mark: only its text goes, and new text can be written into it.
   */
  const removeElements = (container: any, from: number, to: number, keepLastMark = false) => {
    if (to <= from) return;
    const content = container.Document;
    const logic = doc.Document;
    const state = logic.SaveDocumentState();
    content.RemoveSelection();
    content.Selection.Use = true;
    content.Selection.Start = false;
    content.Selection.Flag = 0; // selectionflag_Common
    content.Selection.StartPos = from;
    content.Selection.EndPos = to - 1;
    content.CurPos.ContentPos = to - 1;
    for (let i = from; i < to; i++) content.Content[i].SelectAll(1);
    const last = content.Content[to - 1];
    if (keepLastMark && last.IsParagraph()) last.Set_SelectionContentPos(last.Get_StartPos(), last.Get_EndPos(false));
    content.private_Remove(1, true, false, false, false);
    content.RemoveSelection();
    logic.LoadDocumentState(state);
  };
  const headingLevel = (p: { GetOutlineLvl?: () => number | null; GetStyle?: () => { GetName(): string } | null }) => {
    const lvl = typeof p.GetOutlineLvl === 'function' ? p.GetOutlineLvl() : null;
    if (typeof lvl === 'number' && lvl >= 0 && lvl <= 8) return lvl + 1;
    const name = p.GetStyle && p.GetStyle() ? p.GetStyle()!.GetName() : '';
    const m = /(?:heading|\u6807\u9898)\s*(\d)/i.exec(name || '');
    return m ? Number(m[1]) : 0;
  };
  const describe = (el: any, index: number, max: number) => {
    const type = kind(el);
    if (type === 'table') {
      return {
        index,
        type,
        rows: el.GetRowsCount(),
        text: clip(clean(markedBlock(el)), max),
      };
    }
    if (type === 'paragraph') {
      const style = el.GetStyle && el.GetStyle() ? el.GetStyle().GetName() : '';
      return { index, type, level: headingLevel(el), style, text: clip(clean(markedText(el)), max) };
    }
    return { index, type, text: clip(clean(el.GetRange ? el.GetRange().GetText() : ''), max) };
  };
  /** Every paragraph of the body in document order, including those in tables and content controls. */
  const bodyParagraphs = () => {
    const out: any[] = [];
    const walk = (content: any) => {
      for (let i = 0; i < content.GetElementsCount(); i++) {
        const el = content.GetElement(i);
        const type = kind(el);
        if (type === 'paragraph') out.push(el);
        else if (type === 'table') {
          for (let r = 0; r < el.GetRowsCount(); r++) {
            const row = el.GetRow(r);
            for (let c = 0; c < row.GetCellsCount(); c++) walk(row.GetCell(c).GetContent());
          }
        } else if (el.GetContent) walk(el.GetContent());
      }
    };
    walk(doc);
    return out;
  };
  /** Case-folded code units (one per unit, so indices stay those of the paragraph model). */
  const fold = (units: string[]) =>
    units
      .map((ch) => {
        const lower = ch.toLowerCase();
        return lower.length === 1 ? lower : ch;
      })
      .join('');
  /**
   * Occurrences of `text` in the document as it reads, tracked deletions left out (what doc_read shows without its marks): a text
   * that reads continuously matches even when a deleted run sits inside it. The editor's own search reads deleted runs too, so
   * 「已构成违约。」 written over 「已经严重违约了。」 was not found. Each hit carries its paragraph, its editor range and, where the
   * paragraph model maps it, its characters as model indices (deleted characters inside it included). A paragraph the model cannot map
   * (field codes, unusual runs) is searched by the editor's own paragraph search. A match does not run across paragraphs.
   */
  const occurrences = (text: string, matchCase: boolean) => {
    const hits: { paragraph: any; range: any; start?: number; end?: number; text: string }[] = [];
    const needle = matchCase ? text : fold(Array.from({ length: text.length }, (_, i) => text[i]));
    for (const p of bodyParagraphs()) {
      const m = paragraphModel(p);
      if (!m) {
        for (const r of p.Search(text, matchCase) || []) hits.push({ paragraph: p, range: r, text: r.GetText() });
        continue;
      }
      const shown: number[] = [];
      for (let i = 0; i < m.length; i++) if (m.types[i] !== 1) shown.push(i);
      const units = shown.map((i) => m.raw[i]);
      const hay = matchCase ? units.join('') : fold(units);
      for (let at = hay.indexOf(needle); at >= 0; at = hay.indexOf(needle, at + needle.length)) {
        const first = shown[at];
        const last = shown[at + needle.length - 1];
        hits.push({
          paragraph: p,
          range: p.GetRange(m.pos[first], m.pos[last] + 1),
          start: first,
          end: last + 1,
          text: m.raw.slice(first, last + 1),
        });
      }
    }
    return hits;
  };
  /** The n-th (1-based) occurrence of `text`, or all of them when n is 0/absent. */
  const find = (text: string, occurrence: number | undefined, matchCase: boolean) => {
    if (!text) fail('BAD_ARGUMENT', 'text is empty');
    const hits = occurrences(text, matchCase);
    if (!hits.length) fail('NOT_FOUND', `"${clip(text, 40)}" was not found`);
    if (occurrence === undefined || occurrence === 0) return hits;
    if (occurrence < 1 || occurrence > hits.length) {
      fail('NOT_FOUND', `occurrence ${occurrence} of "${clip(text, 40)}" does not exist (found ${hits.length})`);
    }
    return [hits[occurrence - 1]];
  };
  /**
   * Word segments of `text` (concatenating them gives `text` back). `Intl.Segmenter` is present in every browser the engine
   * supports (Chromium 87+, Safari 14.1+, Firefox 125+) and in the editor frame (verified in the real editor, 2026-11-22), so it is
   * used unconditionally: Chinese has no spaces and a character-level stand-in would make every rewrite look like a rewrite of
   * every character. A realm without it fails the edit loudly instead of degrading silently.
   */
  const segmentWords = (value: string): string[] => {
    if (typeof Intl === 'undefined' || typeof Intl.Segmenter !== 'function') {
      fail('UNSUPPORTED', 'Intl.Segmenter is missing in the editor: word-level tracked changes need it');
    }
    return Array.from(new Intl.Segmenter('zh', { granularity: 'word' }).segment(value), (part) => part.segment);
  };
  /**
   * Word-level diff of two texts (Myers over `segmentWords` segments after trimming the common head and tail). Returns the
   * changed stretches in OLD-text character offsets, in order: delete old[start, end) and insert `insert` there. Neighbouring
   * changes separated by a short unchanged bridge (semantic clean-up matching `OoxmlRedlineXmlOps.withoutFragments`) are merged
   * iteratively without swallowing an intact multi-word sentence, so rewritten clauses produce coherent tracked changes instead
   * of fragmented 1–4 character deletion balloons.
   */
  const wordDiff = (oldText: string, newText: string) => {
    const a = segmentWords(oldText);
    const b = segmentWords(newText);
    let head = 0;
    while (head < a.length && head < b.length && a[head] === b[head]) head++;
    let tail = 0;
    while (tail < a.length - head && tail < b.length - head && a[a.length - 1 - tail] === b[b.length - 1 - tail])
      tail++;
    const x = a.slice(head, a.length - tail);
    const y = b.slice(head, b.length - tail);
    const n = x.length;
    const m = y.length;
    // Myers: `trace[d]` is the furthest-reaching x per diagonal before round d, kept for diagonals -d-1..d+1.
    const max = n + m;
    const v = new Int32Array(2 * max + 3);
    const at = max + 1;
    const trace: Int32Array[] = [];
    search: for (let d = 0; d <= max; d++) {
      trace.push(v.slice(at - d - 1, at + d + 2));
      for (let k = -d; k <= d; k += 2) {
        let px = k === -d || (k !== d && v[at + k - 1] < v[at + k + 1]) ? v[at + k + 1] : v[at + k - 1] + 1;
        let py = px - k;
        while (px < n && py < m && x[px] === y[py]) {
          px++;
          py++;
        }
        v[at + k] = px;
        if (px >= n && py >= m) break search;
      }
    }
    // Walk back from (n, m) into one edit per segment: '=' keep, '-' delete x[i], '+' insert y[j].
    const ops: string[] = [];
    let cx = n;
    let cy = m;
    for (let d = trace.length - 1; d > 0; d--) {
      const snap = trace[d];
      const lo = -d - 1;
      const k = cx - cy;
      const down = k === -d || (k !== d && snap[k - 1 - lo] < snap[k + 1 - lo]);
      const pk = down ? k + 1 : k - 1;
      const px = snap[pk - lo];
      const py = px - pk;
      while (cx > px && cy > py) {
        ops.push('=');
        cx--;
        cy--;
      }
      ops.push(down ? '+' : '-');
      if (down) cy--;
      else cx--;
    }
    while (cx > 0 && cy > 0) {
      ops.push('=');
      cx--;
      cy--;
    }
    ops.reverse();
    const hunks: { start: number; end: number; insert: string }[] = [];
    let offset = a.slice(0, head).reduce((sum, part) => sum + part.length, 0);
    let i = 0;
    let j = 0;
    let open: { start: number; end: number; insert: string } | null = null;
    for (const op of ops) {
      if (op === '=') {
        offset += x[i].length;
        i++;
        j++;
        open = null;
      } else {
        if (!open) {
          open = { start: offset, end: offset, insert: '' };
          hunks.push(open);
        }
        if (op === '-') {
          offset += x[i].length;
          open.end = offset;
          i++;
        } else {
          open.insert += y[j];
          j++;
        }
      }
    }
    const merged: { start: number; end: number; insert: string }[] = [];
    const weight = (h: { start: number; end: number; insert: string }) => Math.max(h.end - h.start, h.insert.length);
    for (const h of hunks) {
      merged.push({ ...h });
      while (merged.length >= 2) {
        const after = merged[merged.length - 1];
        const before = merged[merged.length - 2];
        const gap = after.start - before.end;
        const kept = oldText.slice(before.end, after.start);
        // Never swallow an intact multi-word sentence separated by terminal punctuation.
        const crossesSentence = gap >= 8 && /[。！？\r\n]/u.test(kept);
        const semanticBridge = !crossesSentence && gap <= weight(before) && gap <= weight(after);
        if (gap > 1 && !semanticBridge) break;
        before.insert += kept + after.insert;
        before.end = after.end;
        merged.pop();
      }
    }
    return merged;
  };
  /**
   * A paragraph's characters with the review type of each (0 none, 1 tracked deletion, 2 tracked insertion; `reviewtype_*` in
   * sdkjs/word) and the position the editor's `ApiRange` calls know it by. Characters come from the paragraph's own `GetText()`
   * (a run reports a tab as a space); runs supply the review types. `ApiRange` offsets (`GetRange`, `GetStartPos`, `GetEndPos`)
   * count every content element of every run plus ONE extra position between two runs (empty runs, such as the ones around a
   * bookmark, included; the bookmark itself is not a position), so a character's offset is its index plus the number of runs
   * before its own: `pos[i]` below, `rawAt` the other way round. A run without text but with content (a drawing, a field
   * character, field code) takes its positions and is remembered in `opaque` (the character index it sits before). Returns
   * null when the paragraph holds anything else this mapping does not understand (a run whose text and content differ in
   * length, or a total that differs from `GetText()`): the caller then edits whole ranges.
   */
  const paragraphModel = (p: any) => {
    const raw: string = p.GetText();
    const types: number[] = [];
    const pos: number[] = [];
    const opaque: number[] = [];
    const starts = new Map<unknown, number>();
    let runs = 0;
    let elements = 0;
    let understood = true;
    // The paragraph mark's text ('\r\n', or a tab at the end of a table cell) closes GetText() but is not part of the paragraph's text.
    let endLength = 0;
    const walk = (content: any[]) => {
      for (const el of content) {
        if (!el) continue;
        if (el instanceof AscWord.Run) {
          const length = el.GetText().length;
          const type = el.GetReviewType();
          const isEnd =
            el.Content.length === 1 && typeof el.Content[0].IsParaEnd === 'function' && el.Content[0].IsParaEnd();
          if (isEnd) endLength = length;
          else if (length !== el.Content.length) {
            if (length === 0) opaque.push(types.length);
            else understood = false;
          }
          for (let i = 0; i < length; i++) {
            types.push(type);
            pos.push(elements + runs + i);
          }
          starts.set(el, elements + runs);
          elements += el.Content.length;
          runs++;
        } else if (Array.isArray(el.Content)) walk(el.Content);
      }
    };
    walk(p.Paragraph.Content);
    if (!understood || types.length !== raw.length) return null;
    /** The editor offset of a document position (`range.StartPos` / `range.EndPos`: the run it is in and the place inside it), or -1. */
    const offsetOf = (docPos: { Class: unknown; Position: number }[]) => {
      const last = docPos[docPos.length - 1];
      const start = starts.get(last.Class);
      return start === undefined ? -1 : start + last.Position;
    };
    /** Index of the first character at or after the editor offset `offset`: the start of a range, or the end of one (exclusive). */
    const rawAt = (offset: number) => {
      let i = 0;
      while (i < pos.length && pos[i] < offset) i++;
      return i;
    };
    return { raw, types, pos, opaque, rawAt, offsetOf, length: raw.length - endLength };
  };
  /**
   * A paragraph's text with tracked deletions as <del>…</del> and tracked insertions as <ins>…</ins>. Built from the runs alone
   * (no offset mapping, so reading cannot fail): every run, also those inside hyperlinks, content controls and fields, adds its
   * own text under its review type; elements without text (drawings, bookmarks, field characters) add nothing.
   */
  const markedText = (p: any) => {
    let out = '';
    let open = '';
    const walk = (content: any[]) => {
      for (const el of content) {
        if (!el) continue;
        if (el instanceof AscWord.Run) {
          const items: any[] = el.Content || [];
          if (items.length === 1 && typeof items[0].IsParaEnd === 'function' && items[0].IsParaEnd()) continue;
          let text: string = el.GetText();
          if (text.length === items.length) {
            text = Array.from(text, (ch: string, i: number) =>
              typeof items[i].IsTab === 'function' && items[i].IsTab() ? '\t' : ch,
            ).join('');
          }
          if (!text) continue;
          const type = typeof el.GetReviewType === 'function' ? el.GetReviewType() : 0;
          const tag = type === 1 ? 'del' : type === 2 ? 'ins' : '';
          if (tag !== open) {
            if (open) out += `</${open}>`;
            if (tag) out += `<${tag}>`;
            open = tag;
          }
          out += text;
        } else if (Array.isArray(el.Content)) walk(el.Content);
      }
    };
    walk(p.Paragraph.Content);
    return open ? out + `</${open}>` : out;
  };
  /** The blocks of a table cell (or any content holder) as marked text, one per line. */
  const markedContent = (content: any): string => {
    const blocks: string[] = [];
    for (let k = 0; k < content.GetElementsCount(); k++) blocks.push(markedBlock(content.GetElement(k)));
    return blocks.join('\n');
  };
  /** A block's text with revision marks: a paragraph, or a table as rows of tab-separated cells. */
  const markedBlock = (el: any): string => {
    const type = el.GetClassType();
    if (type === 'paragraph') return markedText(el);
    if (type === 'table') {
      const rows: string[] = [];
      for (let r = 0; r < el.GetRowsCount(); r++) {
        const row = el.GetRow(r);
        const cells: string[] = [];
        for (let c = 0; c < row.GetCellsCount(); c++) cells.push(markedContent(row.GetCell(c).GetContent()));
        rows.push(cells.join('\t'));
      }
      return rows.join('\n');
    }
    return el.GetRange ? el.GetRange().GetText() : '';
  };
  /**
   * Rewrite the characters [start, end) of paragraph `p` (indices of `paragraphModel`; an end below 0 means the paragraph's end)
   * as `newText`, changing only the words that differ: unchanged text is not touched and keeps its runs and formatting. The old
   * text is the VISIBLE text of the range (tracked deletions already in it are gone from the reader's view and are not compared
   * again). A changed stretch becomes a deletion of the old words and an insertion of the new ones right after them, which take
   * the formatting of the character before them (the one after, at the very start). Hunks are applied last to first so earlier
   * offsets hold.
   * Nothing is edited, and false is returned, unless the mapping checks out: the paragraph is understood, `expected` (the text the
   * caller has for the range: a search hit's own text; `true` takes the paragraph's own) equals the characters the mapping assigns
   * to the range, the editor's range at the mapped offsets reads the same text, and no deletion would span a drawing or field. The
   * caller then replaces the range as a whole.
   */
  const rewriteRange = (p: any, start: number, rangeEnd: number, newText: string, expected?: string | true) => {
    const m = paragraphModel(p);
    if (!m) return false;
    const end = rangeEnd < 0 ? m.length : rangeEnd;
    if (expected !== undefined) {
      const want = expected === true ? m.raw.slice(start, end) : expected;
      if (m.raw.slice(start, end) !== want) return false;
      if (end > start) {
        const range = p.GetRange(m.pos[start], m.pos[end - 1] + 1);
        if (!range || range.GetText() !== want) return false;
      }
    }
    const visible: number[] = [];
    for (let i = start; i < end; i++) if (m.types[i] !== 1) visible.push(i);
    const oldText = visible.map((i) => m.raw[i]).join('');
    const next = String(newText).replace(/\r\n?|\n/g, '\r');
    const hunks = visible.length ? wordDiff(oldText, next) : [];
    for (const hunk of hunks) {
      if (hunk.end <= hunk.start) continue;
      const first = visible[hunk.start];
      const last = visible[hunk.end - 1];
      if (m.opaque.some((at) => at > first && at <= last)) return false;
    }
    /** The editor range of characters first..last (indices of `m`). */
    const span = (first: number, last: number) => p.GetRange(m.pos[first], m.pos[last] + 1);
    if (!visible.length) {
      if (!next) return true;
      if (end > start) span(end - 1, end - 1).AddText(next, 'after');
      else if (m.length === 0) p.AddText(next);
      else if (start > 0) span(start - 1, start - 1).AddText(next, 'after');
      else span(0, 0).AddText(next, 'before');
      return true;
    }
    for (let h = hunks.length - 1; h >= 0; h--) {
      const hunk = hunks[h];
      if (hunk.insert) {
        if (hunk.end > hunk.start) {
          const last = visible[hunk.end - 1];
          span(last, last).AddText(hunk.insert, 'after');
        } else if (hunk.start > 0) {
          const before = visible[hunk.start - 1];
          span(before, before).AddText(hunk.insert, 'after');
        } else {
          span(visible[0], visible[0]).AddText(hunk.insert, 'before');
        }
      }
      if (hunk.end > hunk.start) span(visible[hunk.start], visible[hunk.end - 1]).Delete();
    }
    return true;
  };
  const paragraphIndexOf = (range: any) => {
    const paras = range.GetAllParagraphs ? range.GetAllParagraphs() : [];
    const p = paras[0];
    return p && p.GetPosInParent ? p.GetPosInParent() : -1;
  };
  /**
   * Give new paragraph `p` the look of its neighbour `like`: indents, spacing and alignment, and the font of its longest run.
   * Contracts carry these on the paragraph itself, not in a style. The neighbour's own number is not taken.
   */
  const dress = (p: any, like: any) => {
    const settings = like.Paragraph.Pr.Copy();
    settings.NumPr = undefined;
    settings.PageBreakBefore = undefined;
    p.Paragraph.SetPr(settings);
    let longest: any = null;
    const walk = (content: any[]) => {
      for (const el of content || []) {
        if (el instanceof AscWord.Run) {
          if (!longest || el.GetText().length > longest.GetText().length) longest = el;
        } else if (el && Array.isArray(el.Content)) walk(el.Content);
      }
    };
    walk(like.Paragraph.Content);
    if (longest) for (const el of p.Paragraph.Content) if (el instanceof AscWord.Run) el.SetPr(longest.Pr.Copy());
  };
  const newParagraph = (text: string, style: string | undefined, level: number | undefined) => {
    const p = Api.CreateParagraph();
    const lines = String(text || '').split('\n');
    lines.forEach((line: string, i: number) => {
      if (i > 0) p.AddLineBreak();
      if (line) p.AddText(line);
    });
    const styleName = level ? `Heading ${level}` : style;
    if (styleName) {
      const s = doc.GetStyle(styleName);
      if (s) p.SetStyle(s);
    }
    return p;
  };
  return {
    doc,
    clip,
    clean,
    fail,
    element,
    kind,
    removeElements,
    headingLevel,
    describe,
    occurrences,
    find,
    paragraphIndexOf,
    newParagraph,
    dress,
    wordDiff,
    markedText,
    markedBlock,
    markedContent,
    paragraphModel,
    rewriteRange,
  };
};

type H = ReturnType<typeof docHelpers>;

const text = (description: string) => ({ type: 'string' as const, description });
const int = (description: string) => ({ type: 'integer' as const, description });
const bool = (description: string) => ({ type: 'boolean' as const, description });

const occurrence = int('Which occurrence (1-based). Omit to act on every occurrence.');

const setHeaderFooterBody = (a: { part: 'header' | 'footer'; text: string; align?: string }, Api: BuilderApi, H: H) => {
  const sections = H.doc.GetSections();
  for (const s of sections) {
    const content = a.part === 'header' ? s.GetHeader('default', true) : s.GetFooter('default', true);
    // The earlier text is deleted as a tracked change and the new text written into the last paragraph, which keeps its mark:
    // no paragraph leaves the header/footer, so its recalculation cache keeps pointing at live paragraphs (replacing them made
    // the next full recalculation, e.g. a table of contents, throw).
    let p = content.GetElement(content.GetElementsCount() - 1);
    if (!p || H.kind(p) !== 'paragraph') {
      H.removeElements(content, 0, content.GetElementsCount());
      p = Api.CreateParagraph();
      content.Push(p);
    } else {
      H.removeElements(content, 0, content.GetElementsCount(), true);
    }
    const parts = a.text.split(/(\{page\}|\{pages\})/);
    for (const part of parts) {
      if (part === '{page}') p.AddPageNumber();
      else if (part === '{pages}') p.AddPagesCount();
      else if (part) p.AddText(part);
    }
    p.SetJc(a.align ?? 'center');
  }
  return { sections: sections.length };
};

const insertTocBody = (a: { index?: number }, Api: BuilderApi, H: H) => {
  const index = a.index ?? -1;
  if (index >= 0) H.element(index);
  // The engine replaces the selection with the table of contents: give it an empty
  // paragraph of its own so no content (or the revisions in it) is lost.
  const at = index >= 0 ? index + 1 : 0;
  const placeholder = Api.CreateParagraph();
  H.doc.AddElement(at, placeholder);
  placeholder.Select();
  H.doc.AddTableOfContents({ ShowPageNums: true });
  return { inserted: true, index: at };
};

type DocBatchOp =
  | { op: 'replace_text'; find: string; replace: string; occurrence?: number; matchCase?: boolean }
  | {
      op: 'insert_paragraphs';
      index: number;
      position?: 'before' | 'after';
      like?: number;
      paragraphs: { text: string; level?: number; style?: string }[];
    }
  | { op: 'delete_elements'; from: number; to?: number };

const docBatchBody = (a: { operations: DocBatchOp[]; continueOnError?: boolean }, _Api: BuilderApi, H: H) => {
  const results: Record<string, unknown>[] = [];
  let applied = 0;
  let failed = 0;
  for (const step of a.operations) {
    try {
      if (step.op === 'replace_text') {
        if (typeof step.find !== 'string' || typeof step.replace !== 'string')
          H.fail('BAD_ARGUMENT', 'replace_text requires string find and replace');
        const hits = H.find(step.find, step.occurrence, Boolean(step.matchCase));
        const indices: number[] = [];
        for (let i = hits.length - 1; i >= 0; i--) {
          const hit = hits[i];
          indices.push(H.paragraphIndexOf(hit.range));
          if (
            hit.start !== undefined &&
            hit.end !== undefined &&
            H.rewriteRange(hit.paragraph, hit.start, hit.end, step.replace, hit.text)
          )
            continue;
          if (hit.range.SetText) hit.range.SetText(step.replace);
          else {
            hit.range.Delete();
            hit.range.AddText(step.replace);
          }
        }
        results.push({ ok: true, op: step.op, replaced: hits.length, indices: indices.reverse() });
        applied++;
      } else if (step.op === 'insert_paragraphs') {
        if (typeof step.index !== 'number' || !Array.isArray(step.paragraphs))
          H.fail('BAD_ARGUMENT', 'insert_paragraphs requires numeric index and paragraphs array');
        const count = H.doc.GetElementsCount();
        let at = step.index < 0 ? count : step.position === 'before' ? step.index : step.index + 1;
        const anchor = step.index >= 0 ? H.element(step.index) : count ? H.doc.GetElement(count - 1) : null;
        const inherited =
          anchor && H.kind(anchor) === 'paragraph' && !H.headingLevel(anchor) && anchor.GetStyle && anchor.GetStyle()
            ? anchor.GetStyle().GetName()
            : undefined;
        const like = step.like === undefined ? undefined : H.element(step.like);
        if (like && H.kind(like) !== 'paragraph')
          H.fail('NOT_A_PARAGRAPH', `element ${step.like} is a ${H.kind(like)}`);
        const first = at;
        for (const p of step.paragraphs) {
          const created = H.newParagraph(p.text, p.style ?? (p.level ? undefined : inherited), p.level);
          if (like) H.dress(created, like);
          H.doc.AddElement(at, created);
          at++;
        }
        results.push({ ok: true, op: step.op, inserted: step.paragraphs.length, from: first, to: at });
        applied++;
      } else if (step.op === 'delete_elements') {
        if (typeof step.from !== 'number') H.fail('BAD_ARGUMENT', 'delete_elements requires numeric from');
        const to = step.to ?? step.from + 1;
        H.element(step.from);
        H.element(to - 1);
        H.removeElements(H.doc, step.from, to);
        results.push({ ok: true, op: step.op, deleted: to - step.from });
        applied++;
      } else {
        H.fail('BAD_ARGUMENT', `unknown batch op ${String((step as { op?: unknown }).op)}`);
      }
    } catch (error) {
      if (!a.continueOnError) throw error;
      const err = error as { code?: unknown; message?: unknown } | null;
      results.push({
        ok: false,
        op: step.op,
        code: typeof err?.code === 'string' ? err.code : 'ENGINE_ERROR',
        message: typeof err?.message === 'string' ? err.message : String(error),
      });
      failed++;
      // A failed insertion changes the element count expected by later operations; stop rather than shift indices.
      if (step.op === 'insert_paragraphs') break;
    }
  }
  return { applied, failed, results };
};

export const docTools: OfficeTool<any, any>[] = [
  {
    name: 'doc_get_info',
    category: 'doc',
    effect: 'read',
    summary: 'Page, paragraph, table and word counts; whether track changes is on.',
    description: 'Overview of the open Word document. Call first to size later reads.',
    params: { type: 'object', properties: {}, additionalProperties: false },
    body: (_a: Record<string, never>, _Api, H: H) => {
      const stats = H.doc.GetStatistics ? H.doc.GetStatistics() : null;
      return {
        elements: H.doc.GetElementsCount(),
        paragraphs: H.doc.GetAllParagraphs().length,
        tables: H.doc.GetAllTables().length,
        pages: H.doc.GetPageCount ? H.doc.GetPageCount() : null,
        words: stats ? stats.WordsCount : null,
        characters: stats ? stats.CharactersWithSpaceCount : null,
        trackChanges: H.doc.IsTrackRevisions ? H.doc.IsTrackRevisions() : null,
        comments: H.doc.GetAllComments().length,
      };
    },
  },
  {
    name: 'doc_get_outline',
    category: 'doc',
    effect: 'read',
    summary: 'Headings with their element index and level.',
    description: 'Headings of the body (level 1-9) with the element index to pass to other doc tools.',
    params: { type: 'object', properties: {}, additionalProperties: false },
    body: (_a: Record<string, never>, _Api, H: H) => {
      const out: { index: number; level: number; text: string }[] = [];
      const count = H.doc.GetElementsCount();
      for (let i = 0; i < count; i++) {
        const el = H.doc.GetElement(i);
        if (H.kind(el) !== 'paragraph') continue;
        const level = H.headingLevel(el);
        if (level) out.push({ index: i, level, text: H.clip(H.clean(el.GetText()), 120) });
      }
      return { headings: out, elements: count };
    },
  },
  {
    name: 'doc_read',
    category: 'doc',
    effect: 'read',
    summary: 'Read body elements (paragraphs, tables) by index range.',
    description:
      'Read the body from element `from` (inclusive) to `to` (exclusive). Each item has its index, type, heading level, style and text. Tracked changes appear in the text: deleted text as <del>…</del>, inserted text as <ins>…</ins>; the text without those tags is the document as it stands.',
    params: {
      type: 'object',
      properties: {
        from: int('First element index (default 0).'),
        to: int('End element index, exclusive (default from + 60).'),
        maxChars: int('Per-element text limit (default 2000).'),
      },
      additionalProperties: false,
    },
    body: (a: { from?: number; to?: number; maxChars?: number }, _Api, H: H) => {
      const count = H.doc.GetElementsCount();
      const from = Math.max(0, a.from ?? 0);
      const to = Math.min(count, a.to ?? from + 60);
      const items = [];
      for (let i = from; i < to; i++) items.push(H.describe(H.doc.GetElement(i), i, a.maxChars ?? 2000));
      return { from, to, elements: count, items };
    },
  },
  {
    name: 'doc_read_markdown',
    category: 'doc',
    effect: 'read',
    summary: 'Whole document as Markdown (headings, lists, tables).',
    description:
      'Convert the document to Markdown. Long documents are cut at maxChars; use doc_read for exact indices. Tracked changes appear as <del>…</del> (deleted) and <ins>…</ins> (inserted).',
    params: { type: 'object', properties: { maxChars: int('Limit (default 60000).') }, additionalProperties: false },
    body: (a: { maxChars?: number }, _Api, H: H) => {
      const lines: string[] = [];
      const count = H.doc.GetElementsCount();
      for (let i = 0; i < count; i++) {
        const el = H.doc.GetElement(i);
        const type = H.kind(el);
        if (type === 'paragraph') {
          const text = H.clean(H.markedText(el)).replace(/\n/g, '  \n');
          if (!text) continue;
          const level = H.headingLevel(el);
          const numbered = el.GetNumbering && el.GetNumbering() ? '- ' : '';
          lines.push(level ? `${'#'.repeat(Math.min(level, 6))} ${text}` : numbered + text);
        } else if (type === 'table') {
          const rows: string[][] = [];
          for (let r = 0; r < el.GetRowsCount(); r++) {
            const row = el.GetRow(r);
            const cells: string[] = [];
            for (let c = 0; c < row.GetCellsCount(); c++) {
              cells.push(
                H.clean(H.markedContent(row.GetCell(c).GetContent()))
                  .replace(/\n/g, ' ')
                  .replace(/\|/g, '\\|'),
              );
            }
            rows.push(cells);
          }
          if (rows.length) {
            const width = Math.max(...rows.map((r) => r.length));
            const line = (r: string[]) => `| ${Array.from({ length: width }, (_, k) => r[k] ?? '').join(' | ')} |`;
            lines.push([line(rows[0]), `|${' --- |'.repeat(width)}`, ...rows.slice(1).map(line)].join('\n'));
          }
        }
      }
      const md = lines.join('\n\n');
      const max = a.maxChars ?? 60000;
      return { markdown: H.clip(md, max), truncated: md.length > max, length: md.length };
    },
  },
  {
    name: 'doc_find',
    category: 'doc',
    effect: 'read',
    summary: 'Find text; returns each occurrence with its element index and context.',
    description:
      'Search the body as it reads (tracked deletions left out, so text split by a deleted revision still matches; deleted text is not found). Each occurrence lies within one paragraph; its context shows revisions as <del>/<ins> like doc_read. Use the returned occurrence numbers with doc_replace_text, doc_set_text_style or doc_add_comment.',
    params: {
      type: 'object',
      properties: { text: text('Text to find.'), matchCase: bool('Case sensitive (default false).') },
      required: ['text'],
      additionalProperties: false,
    },
    body: (a: { text: string; matchCase?: boolean }, _Api, H: H) => {
      if (!a.text) H.fail('BAD_ARGUMENT', 'text is empty');
      const hits = H.occurrences(a.text, Boolean(a.matchCase));
      return {
        count: hits.length,
        occurrences: hits.slice(0, 50).map((hit, i: number) => ({
          occurrence: i + 1,
          index: H.paragraphIndexOf(hit.range),
          context: H.clip(H.clean(H.markedText(hit.paragraph)), 200),
        })),
      };
    },
  },
  {
    name: 'doc_get_selection',
    category: 'doc',
    effect: 'read',
    summary: "The lawyer's current selection (text and element index).",
    description: 'What is selected in the editor right now. Empty text means nothing is selected.',
    params: { type: 'object', properties: {}, additionalProperties: false },
    body: (_a: Record<string, never>, _Api, H: H) => {
      const r = H.doc.GetRangeBySelect();
      if (!r) return { text: '', index: -1 };
      return { text: H.clip(H.clean(r.GetText()), 8000), index: H.paragraphIndexOf(r) };
    },
  },
  {
    name: 'doc_goto',
    category: 'doc',
    effect: 'read',
    summary: 'Scroll to and select an element or an occurrence of text.',
    description: 'Show the lawyer a place in the document: selects element `index`, or occurrence of `text`.',
    params: {
      type: 'object',
      properties: {
        index: int('Element index.'),
        text: text('Text to select instead of a whole element.'),
        occurrence: int('Which occurrence of text (default 1).'),
      },
      additionalProperties: false,
    },
    body: (a: { index?: number; text?: string; occurrence?: number }, _Api, H: H) => {
      if (a.text) {
        const hit = H.find(a.text, a.occurrence ?? 1, false)[0];
        hit.range.Select();
        return { index: H.paragraphIndexOf(hit.range) };
      }
      if (a.index === undefined) H.fail('BAD_ARGUMENT', 'give index or text');
      H.element(a.index!).Select();
      return { index: a.index };
    },
  },
  {
    name: 'doc_get_comments',
    category: 'doc',
    effect: 'read',
    summary: 'All comments with author, quoted text and replies.',
    description: 'List comments in the document.',
    params: { type: 'object', properties: {}, additionalProperties: false },
    body: (_a: Record<string, never>, _Api, H: H) =>
      H.doc.GetAllComments().map((c: any) => ({
        id: c.GetId(),
        author: c.GetAuthorName(),
        text: c.GetText(),
        quote: H.clip(H.clean(c.GetQuoteText ? c.GetQuoteText() : ''), 300),
        solved: c.IsSolved ? c.IsSolved() : false,
        replies: c.GetRepliesCount ? c.GetRepliesCount() : 0,
      })),
  },
  {
    name: 'doc_get_table',
    category: 'doc',
    effect: 'read',
    summary: 'Read a table cell by cell.',
    description:
      'Read the table at element `index` as rows of cell texts. Tracked changes appear as in doc_read: deleted text as <del>…</del>, inserted text as <ins>…</ins>.',
    params: {
      type: 'object',
      properties: { index: int('Element index of the table.') },
      required: ['index'],
      additionalProperties: false,
    },
    body: (a: { index: number }, _Api, H: H) => {
      const t = H.element(a.index);
      if (H.kind(t) !== 'table') H.fail('NOT_A_TABLE', `element ${a.index} is a ${H.kind(t)}`);
      const rows = [];
      for (let r = 0; r < t.GetRowsCount(); r++) {
        const row = t.GetRow(r);
        const cells = [];
        for (let c = 0; c < row.GetCellsCount(); c++) cells.push(H.clean(H.markedContent(row.GetCell(c).GetContent())));
        rows.push(cells);
      }
      return { index: a.index, rows };
    },
  },
  {
    name: 'doc_replace_text',
    category: 'doc',
    effect: 'write',
    summary: 'Replace text (one occurrence or all).',
    description:
      'Replace found text with new text. Only the words that differ become tracked changes by the assistant (a deletion of the old words and an insertion of the new ones); unchanged words stay as they are. `find` matches the text as it reads, without <del>/<ins> marks and without deleted text, within one paragraph.',
    params: {
      type: 'object',
      properties: {
        find: text('Text to replace.'),
        replace: text('Replacement text (empty deletes).'),
        occurrence,
        matchCase: bool('Case sensitive (default false).'),
      },
      required: ['find', 'replace'],
      additionalProperties: false,
    },
    body: (a: { find: string; replace: string; occurrence?: number; matchCase?: boolean }, _Api, H: H) => {
      const hits = H.find(a.find, a.occurrence, Boolean(a.matchCase));
      const indices: number[] = [];
      // Last first: an edit moves nothing before it, so the earlier hits' model indices stay valid.
      for (let i = hits.length - 1; i >= 0; i--) {
        const hit = hits[i];
        indices.push(H.paragraphIndexOf(hit.range));
        // Word-level revisions where the paragraph model maps the hit and its text still checks out; otherwise (a drawing or
        // field in the way, a paragraph the model cannot map) the range is replaced as a whole.
        if (
          hit.start !== undefined &&
          hit.end !== undefined &&
          H.rewriteRange(hit.paragraph, hit.start, hit.end, a.replace, hit.text)
        )
          continue;
        if (hit.range.SetText) hit.range.SetText(a.replace);
        else {
          hit.range.Delete();
          hit.range.AddText(a.replace);
        }
      }
      return { replaced: hits.length, indices: indices.reverse() };
    },
  },
  {
    name: 'doc_insert_paragraphs',
    category: 'doc',
    effect: 'write',
    summary: 'Insert paragraphs (optionally headings) before or after an element.',
    description:
      'Insert one or more paragraphs at element `index` (position "after" by default). Use level 1-9 for headings; newlines inside a text become line breaks. For new content only: to reword an existing paragraph use doc_set_paragraph.',
    params: {
      type: 'object',
      properties: {
        index: int('Anchor element index; -1 appends at the end.'),
        position: { type: 'string', enum: ['before', 'after'], description: 'Default after.' },
        like: int('Element index of a paragraph whose indents, spacing and font the new ones take.'),
        paragraphs: {
          type: 'array',
          description: 'Paragraphs to insert.',
          items: {
            type: 'object',
            properties: {
              text: text('Paragraph text.'),
              level: int('Heading level 1-9; omit for body text.'),
              style: text(
                'Named style, e.g. "Normal" or "Quote". Omitted (and no level), a body paragraph takes the style of the body paragraph it is inserted next to, as a new paragraph does in Word.',
              ),
            },
          },
        },
      },
      required: ['index', 'paragraphs'],
      additionalProperties: false,
    },
    body: (
      a: {
        index: number;
        position?: 'before' | 'after';
        like?: number;
        paragraphs: { text: string; level?: number; style?: string }[];
      },
      _Api,
      H: H,
    ) => {
      const count = H.doc.GetElementsCount();
      let at = a.index < 0 ? count : a.position === 'before' ? a.index : a.index + 1;
      const anchor = a.index >= 0 ? H.element(a.index) : count ? H.doc.GetElement(count - 1) : null;
      // A new body paragraph takes the style of the body paragraph next to it, as pressing Enter does in Word; a heading passes
      // nothing on (the paragraph after a heading is body text, not another heading).
      const inherited =
        anchor && H.kind(anchor) === 'paragraph' && !H.headingLevel(anchor) && anchor.GetStyle && anchor.GetStyle()
          ? anchor.GetStyle().GetName()
          : undefined;
      const like = a.like === undefined ? undefined : H.element(a.like);
      if (like && H.kind(like) !== 'paragraph') H.fail('NOT_A_PARAGRAPH', `element ${a.like} is a ${H.kind(like)}`);
      const first = at;
      for (const p of a.paragraphs) {
        const created = H.newParagraph(p.text, p.style ?? (p.level ? undefined : inherited), p.level);
        if (like) H.dress(created, like);
        H.doc.AddElement(at, created);
        at++;
      }
      return { inserted: a.paragraphs.length, from: first, to: at };
    },
  },
  {
    name: 'doc_set_paragraph',
    category: 'doc',
    effect: 'write',
    summary: 'Rewrite a paragraph or change its style, level or alignment.',
    description:
      'Change the paragraph at element `index`. Text replaces the whole paragraph text; only the words that differ become tracked changes, unchanged words stay as they are.',
    params: {
      type: 'object',
      properties: {
        index: int('Element index of the paragraph.'),
        text: text('New text for the whole paragraph.'),
        level: int('Heading level 1-9, or 0 for body text.'),
        style: text('Named style.'),
        align: { type: 'string', enum: ['left', 'center', 'right', 'justify'], description: 'Alignment.' },
      },
      required: ['index'],
      additionalProperties: false,
    },
    body: (a: { index: number; text?: string; level?: number; style?: string; align?: string }, _Api, H: H) => {
      const p = H.element(a.index);
      if (H.kind(p) !== 'paragraph') H.fail('NOT_A_PARAGRAPH', `element ${a.index} is a ${H.kind(p)}`);
      if (typeof a.text === 'string' && !H.rewriteRange(p, 0, -1, a.text, true)) {
        // Not a plain-text paragraph (or the mapping does not hold): the whole text is replaced as one range.
        const r = p.GetRange();
        if (r.SetText) r.SetText(a.text);
        else {
          r.Delete();
          p.AddText(a.text);
        }
      }
      const styleName = a.level !== undefined ? (a.level ? `Heading ${a.level}` : 'Normal') : a.style;
      if (styleName) {
        const s = H.doc.GetStyle(styleName);
        if (!s) H.fail('NO_SUCH_STYLE', `style "${styleName}" does not exist`);
        p.SetStyle(s);
      }
      if (a.align) p.SetJc(a.align === 'justify' ? 'both' : a.align);
      return { index: a.index, text: H.clip(H.clean(p.GetText()), 200) };
    },
  },
  {
    name: 'doc_delete_elements',
    category: 'doc',
    effect: 'write',
    summary: 'Delete paragraphs or tables by index range.',
    description:
      'Delete body elements from `from` (inclusive) to `to` (exclusive). The deletion is a tracked change by the assistant: the elements stay in the document marked deleted (a read shows their text as <del>…</del>) until the lawyer accepts it. Use it to remove content; to reword a paragraph use doc_set_paragraph instead, since deleting and inserting again shows the whole paragraph as replaced and hides which words changed.',
    params: {
      type: 'object',
      properties: { from: int('First element index.'), to: int('End index, exclusive (default from + 1).') },
      required: ['from'],
      additionalProperties: false,
    },
    body: (a: { from: number; to?: number }, _Api, H: H) => {
      const to = a.to ?? a.from + 1;
      H.element(a.from);
      H.element(to - 1);
      H.removeElements(H.doc, a.from, to);
      return { deleted: to - a.from };
    },
  },
  {
    name: 'doc_insert_table',
    category: 'doc',
    effect: 'write',
    summary: 'Insert a table filled with rows of text.',
    description: 'Insert a table after element `index` (-1 appends). The first row is bold when header is true.',
    params: {
      type: 'object',
      properties: {
        index: int('Anchor element index; -1 appends.'),
        rows: {
          type: 'array',
          description: 'Rows of cell texts.',
          items: { type: 'array', items: { type: 'string' } },
        },
        header: bool('First row is a header (default true).'),
      },
      required: ['index', 'rows'],
      additionalProperties: false,
    },
    body: (a: { index: number; rows: string[][]; header?: boolean }, Api, H: H) => {
      const rowCount = a.rows.length;
      const colCount = Math.max(1, ...a.rows.map((r) => r.length));
      if (!rowCount) H.fail('BAD_ARGUMENT', 'rows is empty');
      const t = Api.CreateTable(colCount, rowCount);
      t.SetWidth('percent', 100);
      const style = H.doc.GetStyle('Table Grid');
      if (style) t.SetStyle(style);
      a.rows.forEach((row, r) =>
        row.forEach((value, c) => {
          const p = t.GetCell(r, c).GetContent().GetElement(0);
          p.AddText(String(value ?? ''));
          if (r === 0 && a.header !== false) p.SetBold(true);
        }),
      );
      const at = a.index < 0 ? H.doc.GetElementsCount() : a.index + 1;
      H.doc.AddElement(at, t);
      return { index: at, rows: rowCount, columns: colCount };
    },
  },
  {
    name: 'doc_set_table_cells',
    category: 'doc',
    effect: 'write',
    summary: 'Write texts into table cells; can add rows.',
    description:
      'Set cell texts of the table at element `index`. Rows beyond the table are appended. Only the words that differ become tracked changes by the assistant.',
    params: {
      type: 'object',
      properties: {
        index: int('Element index of the table.'),
        cells: {
          type: 'array',
          description: 'Cells to write.',
          items: {
            type: 'object',
            properties: { row: int('Row (0-based).'), column: int('Column (0-based).'), text: text('Cell text.') },
          },
        },
      },
      required: ['index', 'cells'],
      additionalProperties: false,
    },
    body: (a: { index: number; cells: { row: number; column: number; text: string }[] }, Api, H: H) => {
      const t = H.element(a.index);
      if (H.kind(t) !== 'table') H.fail('NOT_A_TABLE', `element ${a.index} is a ${H.kind(t)}`);
      for (const cell of a.cells) {
        while (cell.row >= t.GetRowsCount()) t.AddRow(t.GetRow(t.GetRowsCount() - 1).GetCell(0), false);
        const target = t.GetCell(cell.row, cell.column);
        if (!target) H.fail('INDEX_OUT_OF_RANGE', `cell ${cell.row},${cell.column} does not exist`);
        // The cell's first paragraph is rewritten word by word and whatever follows it is deleted, both as tracked changes.
        const content = target.GetContent();
        const value = String(cell.text ?? '');
        const first = content.GetElement(0);
        if (first && H.kind(first) === 'paragraph') {
          H.removeElements(content, 1, content.GetElementsCount());
          if (!H.rewriteRange(first, 0, -1, value, true)) {
            const r = first.GetRange();
            if (r && r.GetText()) r.Delete();
            if (value) first.AddText(value);
          }
        } else {
          H.removeElements(content, 0, content.GetElementsCount());
          const p = Api.CreateParagraph();
          p.AddText(value);
          content.Push(p);
        }
      }
      return { written: a.cells.length, rows: t.GetRowsCount() };
    },
  },
  {
    name: 'doc_set_text_style',
    category: 'doc',
    effect: 'write',
    summary: 'Bold, italic, underline, colour, highlight, font or size on found text.',
    description: 'Format occurrences of `text`.',
    params: {
      type: 'object',
      properties: {
        text: text('Text to format.'),
        occurrence,
        bold: bool('Bold.'),
        italic: bool('Italic.'),
        underline: bool('Underline.'),
        color: text('Font colour as hex, e.g. "C00000".'),
        highlight: {
          type: 'string',
          enum: ['yellow', 'green', 'cyan', 'magenta', 'red', 'none'],
          description: 'Highlight.',
        },
        font: text('Font family.'),
        size: { type: 'number', description: 'Font size in points.' },
      },
      required: ['text'],
      additionalProperties: false,
    },
    body: (
      a: {
        text: string;
        occurrence?: number;
        bold?: boolean;
        italic?: boolean;
        underline?: boolean;
        color?: string;
        highlight?: string;
        font?: string;
        size?: number;
      },
      _Api,
      H: H,
    ) => {
      const hits = H.find(a.text, a.occurrence, false);
      for (const { range: r } of hits) {
        if (a.bold !== undefined) r.SetBold(a.bold);
        if (a.italic !== undefined) r.SetItalic(a.italic);
        if (a.underline !== undefined) r.SetUnderline(a.underline);
        if (a.color) {
          const hex = a.color.replace('#', '');
          r.SetColor(
            parseInt(hex.slice(0, 2), 16),
            parseInt(hex.slice(2, 4), 16),
            parseInt(hex.slice(4, 6), 16),
            false,
          );
        }
        if (a.highlight) r.SetHighlight(a.highlight);
        if (a.font) r.SetFontFamily(a.font);
        if (a.size) r.SetFontSize(Math.round(a.size * 2));
      }
      return { formatted: hits.length };
    },
  },
  {
    name: 'doc_add_comment',
    category: 'doc',
    effect: 'write',
    summary: 'Add a comment on found text or on a whole paragraph.',
    description: 'Comment on an occurrence of `text`, or on element `index` when no text is given.',
    params: {
      type: 'object',
      properties: {
        comment: text('Comment text.'),
        text: text('Text to attach the comment to.'),
        occurrence: int('Which occurrence (default 1).'),
        index: int('Element index when commenting a whole paragraph.'),
      },
      required: ['comment'],
      additionalProperties: false,
    },
    body: (
      a: {
        comment: string;
        text?: string;
        occurrence?: number;
        index?: number;
        __assistant?: { id: string; name: string };
      },
      _Api,
      H: H,
    ) => {
      const target = a.text ? H.find(a.text, a.occurrence ?? 1, false)[0].range : H.element(a.index ?? -1);
      const who = a.__assistant ?? { id: 'assistant', name: 'Assistant' };
      const c = target.AddComment(a.comment, who.name, who.id);
      return { added: Boolean(c), id: c && c.GetId ? c.GetId() : null };
    },
  },
  {
    name: 'doc_set_header_footer',
    category: 'doc',
    effect: 'write',
    summary: 'Set header or footer text, optionally with page numbers.',
    description:
      'Replace the header or footer of every section. Use "{page}" and "{pages}" inside text for page numbers.',
    params: {
      type: 'object',
      properties: {
        part: { type: 'string', enum: ['header', 'footer'], description: 'Which part.' },
        text: text('Text; {page} inserts the page number, {pages} the page count.'),
        align: { type: 'string', enum: ['left', 'center', 'right'], description: 'Alignment (default center).' },
      },
      required: ['part', 'text'],
      additionalProperties: false,
    },
    run: async (a: { part: 'header' | 'footer'; text: string; align?: string }) => {
      const result = await runBuilder(setHeaderFooterBody, a, true, docHelpers);
      leaveHeaderFooter();
      recalculateFromStart();
      return result;
    },
  },
  {
    name: 'doc_insert_toc',
    category: 'doc',
    effect: 'write',
    summary: 'Insert a table of contents at the start or after an element.',
    description: 'Insert a table of contents built from the headings.',
    params: {
      type: 'object',
      properties: { index: int('Insert after this element; -1 inserts at the beginning (default).') },
      additionalProperties: false,
    },
    run: async (a: { index?: number }) => {
      leaveHeaderFooter();
      // The engine fails to build a TOC while tracking when tracked changes exist in
      // headers/footers; a TOC is a field, so it is inserted untracked.
      const api = requireEditorContext().api as unknown as {
        asc_IsTrackRevisions(): boolean;
        asc_SetTrackRevisions(on: boolean): void;
      };
      const tracking = api.asc_IsTrackRevisions();
      if (tracking) api.asc_SetTrackRevisions(false);
      try {
        return await runBuilder(insertTocBody, a, true, docHelpers);
      } finally {
        if (tracking) api.asc_SetTrackRevisions(true);
      }
    },
  },
  {
    name: 'doc_insert_page_break',
    category: 'doc',
    effect: 'write',
    summary: 'Start a new page after an element.',
    description: 'Insert a page break after element `index`.',
    params: {
      type: 'object',
      properties: { index: int('Element index.') },
      required: ['index'],
      additionalProperties: false,
    },
    body: (a: { index: number }, Api, H: H) => {
      H.element(a.index);
      const p = Api.CreateParagraph();
      p.AddPageBreak();
      H.doc.AddElement(a.index + 1, p);
      return { index: a.index + 1 };
    },
  },
  {
    name: 'doc_insert_image',
    category: 'doc',
    effect: 'write',
    summary: 'Insert an image (URL or data URL) after an element.',
    description: 'Insert an inline image in its own paragraph after element `index`. Size in millimetres.',
    params: {
      type: 'object',
      properties: {
        index: int('Anchor element index; -1 appends.'),
        url: text('Image URL or data: URL.'),
        width: { type: 'number', description: 'Width in mm (default 120).' },
        height: { type: 'number', description: 'Height in mm (default 80).' },
      },
      required: ['index', 'url'],
      additionalProperties: false,
    },
    body: (a: { index: number; url: string; width?: number; height?: number }, Api, H: H) => {
      const emu = (mm: number) => Math.round(mm * 36000);
      const p = Api.CreateParagraph();
      p.AddDrawing(Api.CreateImage(a.url, emu(a.width ?? 120), emu(a.height ?? 80)));
      p.SetJc('center');
      const at = a.index < 0 ? H.doc.GetElementsCount() : a.index + 1;
      H.doc.AddElement(at, p);
      return { index: at };
    },
  },
  {
    name: 'doc_replace_selection',
    category: 'doc',
    effect: 'write',
    summary: "Replace the lawyer's current selection with new text.",
    description: 'Rewrite exactly what is selected in the editor. Fails when nothing is selected.',
    params: {
      type: 'object',
      properties: { text: text('Replacement text.') },
      required: ['text'],
      additionalProperties: false,
    },
    // The Builder range of a selection cannot be rewritten in place; the editor's own
    // input replaces the selection and is tracked like typing.
    run: async (a: { text: string }) => {
      const selected = await runBuilder(
        (_args: Record<string, never>, Api: BuilderApi) => {
          const r = Api.GetDocument().GetRangeBySelect();
          const paras = r && r.GetAllParagraphs ? r.GetAllParagraphs() : [];
          return { text: r ? String(r.GetText() || '') : '', index: paras[0] ? paras[0].GetPosInParent() : -1 };
        },
        {},
        false,
      );
      if (!selected.text.replace(/\s+/g, '')) {
        throw Object.assign(new Error('nothing is selected'), { code: 'NO_SELECTION' });
      }
      const api = requireEditorContext().api as unknown as {
        _beforeEvalCommand(): void;
        _afterEvalCommand(done: () => void): void;
        pluginMethod_InputText(text: string): void;
      };
      api._beforeEvalCommand();
      api.pluginMethod_InputText(a.text);
      await new Promise<void>((resolve) => {
        api._afterEvalCommand(resolve);
        setTimeout(resolve, 1500);
      });
      return { index: selected.index, replaced: selected.text.length };
    },
  },
  {
    name: 'doc_set_track_changes',
    category: 'doc',
    effect: 'write',
    summary: 'Turn track changes on or off for everyone.',
    description: 'Switch the document-wide track changes mode.',
    params: {
      type: 'object',
      properties: { enabled: bool('On or off.') },
      required: ['enabled'],
      additionalProperties: false,
    },
    body: (a: { enabled: boolean }, _Api, H: H) => {
      H.doc.SetTrackRevisions(a.enabled);
      return { enabled: H.doc.IsTrackRevisions() };
    },
  },
  {
    name: 'doc_batch',
    category: 'doc',
    effect: 'write',
    summary: 'Apply multiple text replacements, paragraph insertions and element deletions in one layout pass.',
    description:
      'Execute an ordered list of replace_text, insert_paragraphs and delete_elements operations in a single command and layout pass.',
    params: {
      type: 'object',
      properties: {
        operations: {
          type: 'array',
          description: 'Ordered list of write operations to run in one layout pass.',
          items: { type: 'object' },
        },
        continueOnError: bool('Record a failed step and continue instead of aborting the batch (default false).'),
      },
      required: ['operations'],
      additionalProperties: false,
    },
    run: async (a: { operations: DocBatchOp[]; continueOnError?: boolean }) => {
      if (!a.operations.length) return { applied: 0, failed: 0, results: [] };
      return runBuilder(docBatchBody, a, true, docHelpers);
    },
  },
];
