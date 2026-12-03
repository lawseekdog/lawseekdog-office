/**
 * Watches the lawyer's selection in the open document and reports it to the
 * host (`office:selection`), so the assistant's input can show it as a chip and
 * send it with the next turn.
 */
import { getEditorApi, type EditorApi } from '../agent-plugin/editor-bridge';
import { runBuilder } from './builder';
import { openCategory } from './tools/index';
import type { OfficeCategory } from './tools/types';

export interface SelectionSnapshot {
  category: OfficeCategory;
  /** Selected text (cells joined by tabs and newlines for sheets); empty when nothing is selected. */
  text: string;
  /** Where the selection is: Word element index, sheet + A1 address, or slide number. */
  location: { index?: number; sheet?: string; address?: string; slide?: number };
  at: number;
}

const EVENTS = ['asc_onSelectionEnd', 'asc_onSelectionChanged', 'asc_onFocusObject', 'asc_onActiveSheetChanged'];
const MAX_TEXT = 8000;

let attached: EditorApi | null = null;
let attachedDocument: Document | null = null;
const INPUT_EVENTS = ['mouseup', 'keyup', 'touchend'];
let timer: ReturnType<typeof setTimeout> | undefined;
let last = '';
let current: SelectionSnapshot | null = null;
let listener: ((snapshot: SelectionSnapshot) => void) | null = null;

const docBody = (a: { max: number }, Api: any) => {
  const doc = Api.GetDocument();
  const r = doc.GetRangeBySelect();
  const text = r
    ? String(r.GetText() || '')
        .replace(/\r\n?/g, '\n')
        .replace(/\n+$/, '')
    : '';
  const paras = r && r.GetAllParagraphs ? r.GetAllParagraphs() : [];
  const index = paras[0] && paras[0].GetPosInParent ? paras[0].GetPosInParent() : -1;
  return { text: text.slice(0, a.max), index };
};

const sheetBody = (a: { max: number }, Api: any) => {
  const sel = Api.GetSelection();
  if (!sel) return { text: '', sheet: Api.GetActiveSheet().GetName(), address: '' };
  const values = sel.GetValue2();
  const rows = Array.isArray(values) ? (Array.isArray(values[0]) ? values : [values]) : [[values]];
  const text = rows
    .map((row: unknown[]) => row.map((v) => (v === null || v === undefined ? '' : String(v))).join('\t'))
    .join('\n');
  return { text: text.slice(0, a.max), sheet: Api.GetActiveSheet().GetName(), address: sel.GetAddress(false, false) };
};

const slideBody = (_a: { max: number }, Api: any) => {
  const pres = Api.GetPresentation();
  return { slide: (pres.GetCurSlideIndex ? pres.GetCurSlideIndex() : 0) + 1 };
};

async function read(category: OfficeCategory, api: EditorApi): Promise<SelectionSnapshot> {
  const at = Date.now();
  if (category === 'doc') {
    const r = await runBuilder(docBody, { max: MAX_TEXT }, false);
    return { category, text: r.text, location: { index: r.index }, at };
  }
  if (category === 'sheet') {
    const r = await runBuilder(sheetBody, { max: MAX_TEXT }, false);
    return { category, text: r.text, location: { sheet: r.sheet, address: r.address }, at };
  }
  const r = await runBuilder(slideBody, { max: MAX_TEXT }, false);
  let text = '';
  try {
    text = String(api.pluginMethod_GetSelectedText({ TabSymbol: '\t', Numbering: false }) || '');
  } catch {
    // Nothing selectable (e.g. a picture) reads as an empty selection.
  }
  return { category, text: text.slice(0, MAX_TEXT), location: { slide: r.slide }, at };
}

function schedule(): void {
  clearTimeout(timer);
  timer = setTimeout(() => void refresh(), 300);
}

async function refresh(): Promise<void> {
  const api = getEditorApi();
  const category = openCategory();
  if (!api || !category) return;
  let snapshot: SelectionSnapshot;
  try {
    snapshot = await read(category, api);
  } catch {
    return;
  }
  const key = JSON.stringify([snapshot.category, snapshot.text, snapshot.location]);
  if (key === last) return;
  last = key;
  current = snapshot;
  listener?.(snapshot);
}

function editorDocument(api: EditorApi | null): Document | null {
  if (!api || typeof document === 'undefined') return null;
  for (const frame of document.querySelectorAll<HTMLIFrameElement>('iframe')) {
    try {
      const win = frame.contentWindow as (Window & { editor?: unknown; Asc?: { editor?: unknown } }) | null;
      if ((win?.editor ?? win?.Asc?.editor) === api && frame.contentDocument) return frame.contentDocument;
    } catch {
      // Cross-origin frames are not the editor.
    }
  }
  return null;
}

/** Re-read the selection soon (after a tool moved it, for instance). */
export function refreshSelectionSoon(): void {
  schedule();
}

/** Attach to the current editor instance (call after every document open). */
export function watchSelection(onChange: (snapshot: SelectionSnapshot) => void): void {
  listener = onChange;
  const api = getEditorApi();
  if (api === attached) return;
  if (attached?.asc_unregisterCallback) for (const name of EVENTS) attached.asc_unregisterCallback(name, schedule);
  attached = api;
  last = '';
  current = null;
  // Programmatic selections and some engine builds do not raise the selection
  // callbacks; pointer and key input in the editor frame always refresh.
  if (attachedDocument) for (const name of INPUT_EVENTS) attachedDocument.removeEventListener(name, schedule, true);
  attachedDocument = editorDocument(api);
  if (attachedDocument) for (const name of INPUT_EVENTS) attachedDocument.addEventListener(name, schedule, true);
  if (!api?.asc_registerCallback) return;
  for (const name of EVENTS) {
    try {
      api.asc_registerCallback(name, schedule);
    } catch {
      // Not every editor emits every event.
    }
  }
}

export function currentSelection(): SelectionSnapshot | null {
  return current;
}
