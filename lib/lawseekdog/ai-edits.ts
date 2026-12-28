/**
 * The assistant's edits to the open document, so the lawyer (and the assistant)
 * can list, accept and undo them.
 *
 * Word: every assistant write runs with track changes on and with the editor's
 * author switched to the assistant, so its changes are revisions owned by the
 * assistant's user id. The revisions created by one tool call are remembered
 * and can be accepted or rejected as a batch without touching the lawyer's own
 * revisions.
 *
 * Spreadsheets and presentations have no track changes in the engine. Their
 * edits are undone through the editor history, which is only safe while the
 * assistant's edit is the most recent one; otherwise undo is refused.
 */
import { requireEditorContext } from '../agent-plugin/editor-bridge';
import type { OfficeCategory } from './tools/types';

export interface Assistant {
  id: string;
  name: string;
}

export interface AiEditView {
  id: string;
  tool: string;
  category: OfficeCategory;
  at: number;
  summary: string;
  /** pending: revisions open; accepted/undone: by the assistant API; reviewed: closed in the editor; applied: untracked. */
  status: 'pending' | 'accepted' | 'undone' | 'reviewed' | 'applied';
  /** Tracked revisions still open for this edit (Word only). */
  revisions?: number;
  /**
   * What each open revision changed, in document order (Word only): the assistant checks its edit against the original from these, as an
   * editing agent reviews the diff of its changes (Harvey's `get_diff`), without reading the paragraphs again.
   */
  diff?: AiEditChange[];
}

/** One open revision of an assistant edit: its kind and its text (a revision's own text, bounded). */
export interface AiEditChange {
  kind: 'inserted' | 'deleted' | 'paragraph_inserted' | 'paragraph_deleted' | 'formatting';
  text: string;
}

/** The text of one revision in a list of changes: enough to recognise the change, not the whole paragraph. */
const CHANGE_TEXT_LIMIT = 400;

interface RevisionChange {
  IsValid(): boolean;
  GetType(): number;
  GetDateTime(): number;
  GetValue(): unknown;
  /** The paragraph (or table) the change is in, and where in it: what the editor orders changes by. */
  GetElement(): { GetId(): string; GetDocumentPositionFromObject(): { Class?: unknown; Position: number }[] } | null;
  GetUserId(): string;
  GetUserName(): string;
  get_StartPos(): { Compare(other: unknown): number } | number | null;
}

interface AiEdit extends AiEditView {
  /** Signatures of the revisions this edit created (change objects are rebuilt after every review action). */
  changes: string[];
  historyBefore?: number;
  historyAfter?: number;
}

interface BodyBlock {
  IsParagraph(): boolean;
  IsEmpty(): boolean;
  GetReviewType(): number;
  GetReviewInfo(): { GetUserName(): string };
}

/** AscDFH.historydescription_Document_RejectRevisionChange */
const REJECT_REVISION = 298;

interface LogicDocument {
  Content: BodyBlock[];
  StartAction(description: number): void;
  FinalizeAction(): void;
  Internal_Content_Remove(at: number, count: number): void;
  Recalculate(): void;
  TrackRevisionsManager: {
    Get_AllChanges(): Record<string, RevisionChange[]>;
    SetCurrentChange(change: RevisionChange): void;
  };
  ContinueTrackRevisions(): void;
  private_SelectRevisionChange(change: RevisionChange): void;
  RemoveSelection(): void;
  UpdateSelection(scroll?: boolean): void;
  UpdateInterface(force?: boolean): void;
  HideCurrentComment(): void;
  AcceptRevisionChange(change: RevisionChange): void;
  RejectRevisionChange(change: RevisionChange): void;
  IsTrackRevisions?(): boolean;
}

interface UserInfo {
  get_Id(): string;
  get_FullName(): string;
  put_Id(id: string): void;
  put_FullName(name: string): void;
}

interface WordApi {
  WordControl?: { m_oLogicDocument?: LogicDocument };
  DocInfo?: { get_UserInfo?(): UserInfo; UserInfo?: UserInfo };
  asc_SetTrackRevisions?(on: boolean): void;
  asc_IsTrackRevisions?(): boolean;
  Undo?(): void;
}

interface HistoryLike {
  Index: number;
}

const edits: AiEdit[] = [];
let sequence = 0;
// An imported revision may share author, date and text with any number of others.
// Never locate it by those fields or by a row number. Rebuilt objects expire.
let revisionIds = new WeakMap<RevisionChange, string>();
let revisionSequence = 0;

/** Forget all edits (a different document was opened). */
export function resetAiEdits(): void {
  edits.length = 0;
  revisionIds = new WeakMap();
}

function logicDocument(): LogicDocument | null {
  return (requireEditorContext().api as unknown as WordApi).WordControl?.m_oLogicDocument ?? null;
}

function history(): HistoryLike | null {
  const common = requireEditorContext().AscCommon as unknown as { History?: HistoryLike } | undefined;
  return common?.History ?? null;
}

function signature(change: RevisionChange): string {
  // Paragraph ids are not stable (a table of contents inserted at a paragraph
  // rebuilds it); author, kind, timestamp (ms) and text identify a revision.
  const value = change.GetValue();
  return [change.GetUserId(), change.GetType(), change.GetDateTime(), typeof value === 'string' ? value : ''].join('|');
}

/** Open revisions of `edit`, read fresh from the document. */
function openChanges(doc: LogicDocument, edit: AiEdit): RevisionChange[] {
  const wanted = new Set(edit.changes);
  return allChanges(doc).filter((c) => c.IsValid() && wanted.has(signature(c)));
}

/**
 * Accept or reject the edit's revisions one at a time, last in the document first, re-reading after each. Accepting a deleted
 * paragraph mark joins the paragraph with the next one, and the joined paragraph keeps the first one's mark: settled front to
 * back, the second deleted paragraph of a deletion lost its own mark revision and stayed behind as an empty paragraph. Back to
 * front, every join takes in content that is already settled.
 */
function settle(doc: LogicDocument, edit: AiEdit, accept: boolean): void {
  for (let guard = 0; guard < 2000; guard++) {
    const open = openChanges(doc, edit).sort(compareChanges);
    const next = open[open.length - 1];
    if (!next) return;
    if (accept) doc.AcceptRevisionChange(next);
    else doc.RejectRevisionChange(next);
  }
}

function allChanges(doc: LogicDocument): RevisionChange[] {
  const out: RevisionChange[] = [];
  const map = doc.TrackRevisionsManager.Get_AllChanges();
  for (const key of Object.keys(map)) for (const change of map[key]) out.push(change);
  return out;
}

/**
 * Run `write` as the assistant: tracked revisions authored by the assistant
 * (Word), history bounds recorded (sheet/slide). Returns the recorded edit.
 */
export async function asAssistant<R>(
  category: OfficeCategory,
  tool: string,
  summary: string,
  assistant: Assistant,
  review: boolean,
  write: () => Promise<R>,
): Promise<{ result: R; edit: AiEditView }> {
  const api = requireEditorContext().api as unknown as WordApi;
  const edit: AiEdit = {
    id: `e${++sequence}`,
    tool,
    category,
    at: Date.now(),
    summary,
    status: 'applied',
    changes: [],
  };
  if (category === 'doc') {
    const doc = logicDocument();
    const info = api.DocInfo?.get_UserInfo?.() ?? api.DocInfo?.UserInfo;
    const before = new Set(doc ? allChanges(doc).map(signature) : []);
    const wasTracking = api.asc_IsTrackRevisions?.() ?? false;
    const previous = info ? { id: info.get_Id(), name: info.get_FullName() } : null;
    if (review) api.asc_SetTrackRevisions?.(true);
    info?.put_Id(assistant.id);
    info?.put_FullName(assistant.name);
    let result: R;
    try {
      result = await write();
    } finally {
      if (info && previous) {
        info.put_Id(previous.id);
        info.put_FullName(previous.name);
      }
      if (review && !wasTracking) api.asc_SetTrackRevisions?.(false);
    }
    if (doc) {
      edit.changes = allChanges(doc)
        .filter((c) => c.GetUserId() === assistant.id)
        .map(signature)
        .filter((sig) => !before.has(sig));
      if (edit.changes.length) edit.status = 'pending';
    }
    edits.push(edit);
    return { result, edit: view(edit) };
  }
  edit.historyBefore = history()?.Index;
  const result = await write();
  edit.historyAfter = history()?.Index;
  edits.push(edit);
  return { result, edit: view(edit) };
}

/** A revision as the assistant reads it back: the editor's change type named (`Asc.c_oAscRevisionsChangeType`), and its text. */
function describeChange(change: RevisionChange): AiEditChange {
  const types = (requireEditorContext().Asc as unknown as { c_oAscRevisionsChangeType: Record<string, number> })
    .c_oAscRevisionsChangeType;
  const type = change.GetType();
  const value = change.GetValue();
  const kind: AiEditChange['kind'] =
    type === types.TextAdd
      ? 'inserted'
      : type === types.TextRem
        ? 'deleted'
        : type === types.ParaAdd
          ? 'paragraph_inserted'
          : type === types.ParaRem
            ? 'paragraph_deleted'
            : 'formatting';
  // A text revision's value is the list the editor collects while it walks the runs (ParaRun.CheckRevisionsChanges: `Add_Text`
  // pieces, with object-type markers for drawings and equations); a formatting revision's value is not text.
  const text = Array.isArray(value)
    ? value.filter((piece): piece is string => typeof piece === 'string').join('')
    : typeof value === 'string'
      ? value
      : '';
  return { kind, text: text.slice(0, CHANGE_TEXT_LIMIT) };
}

function view(edit: AiEdit): AiEditView {
  const doc = edit.category === 'doc' && edit.changes.length ? logicDocument() : null;
  const open = doc ? openChanges(doc, edit) : [];
  const { id, tool, category, at, summary } = edit;
  let status = edit.status;
  if (status === 'pending' && edit.changes.length && open.length === 0) status = 'reviewed';
  return {
    id,
    tool,
    category,
    at,
    summary,
    status,
    ...(edit.category === 'doc'
      ? { revisions: open.length, diff: [...open].sort(compareChanges).map(describeChange) }
      : {}),
  };
}

export function listAiEdits(): AiEditView[] {
  return edits.map(view);
}

export class AiEditError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
    this.name = 'AiEditError';
  }
}

function find(id: string): AiEdit {
  const edit = edits.find((e) => e.id === id);
  if (!edit) throw new AiEditError(`edit ${id} does not exist`, 'NO_SUCH_EDIT');
  return edit;
}

/** Accept the open revisions of one edit (or of every edit when id is omitted). */
export function acceptAiEdit(id?: string): AiEditView[] {
  const targets = id ? [find(id)] : edits.filter((e) => e.category === 'doc');
  const doc = logicDocument();
  for (const edit of targets) {
    if (edit.category !== 'doc' || !doc) continue;
    settle(doc, edit, true);
    edit.status = 'accepted';
  }
  return targets.map(view);
}

/**
 * Undo one edit (or every undoable one when id is omitted, newest first).
 * Word rejects the edit's own revisions; sheet/slide undo through history only
 * while nothing was changed after the edit.
 */
export function undoAiEdit(id?: string): AiEditView[] {
  const targets = id ? [find(id)] : [...edits].reverse().filter((e) => e.status !== 'undone');
  const api = requireEditorContext().api as unknown as WordApi;
  const doc = logicDocument();
  for (const edit of targets) {
    if (edit.category === 'doc') {
      if (!doc) continue;
      const open = openChanges(doc, edit);
      if (!open.length && edit.changes.length) {
        throw new AiEditError(`edit ${edit.id} was already accepted; edit the text instead`, 'ALREADY_ACCEPTED');
      }
      if (!edit.changes.length) {
        throw new AiEditError(
          `edit ${edit.id} was applied without track changes and cannot be undone here`,
          'NOT_TRACKED',
        );
      }
      settle(doc, edit, false);
      edit.status = 'undone';
      continue;
    }
    const h = history();
    if (!h || edit.historyAfter === undefined || edit.historyBefore === undefined || h.Index !== edit.historyAfter) {
      throw new AiEditError(
        `the document changed after edit ${edit.id}; undo it in the editor instead`,
        'CHANGED_SINCE',
      );
    }
    while (h.Index > edit.historyBefore) {
      const index = h.Index;
      api.Undo?.();
      if (h.Index === index) break;
    }
    edit.status = 'undone';
  }
  return targets.map(view);
}

/** Document order of two changes: the element's path from the document root, then the start inside the element. */
function compareChanges(a: RevisionChange, b: RevisionChange): number {
  const pa = a.GetElement()?.GetDocumentPositionFromObject() ?? [];
  const pb = b.GetElement()?.GetDocumentPositionFromObject() ?? [];
  for (let i = 0; i < Math.min(pa.length, pb.length); i++) {
    if (pa[i].Position !== pb[i].Position) return pa[i].Position - pb[i].Position;
  }
  if (pa.length !== pb.length) return pa.length - pb.length;
  const start = a.get_StartPos();
  const other = b.get_StartPos();
  if (typeof start === 'number' && typeof other === 'number') return start - other;
  if (start && other && typeof start === 'object' && typeof other === 'object') return start.Compare(other);
  return 0;
}

function wordDocument(): LogicDocument {
  const doc = logicDocument();
  if (!doc?.TrackRevisionsManager) throw new AiEditError('open a Word document first', 'NOT_WORD');
  return doc;
}

/** List Word's outstanding tracked changes, including those already present on import. */
export function listRevisions(offset: unknown = 0, limit: unknown = 100) {
  if (
    typeof offset !== 'number' ||
    !Number.isSafeInteger(offset) ||
    offset < 0 ||
    typeof limit !== 'number' ||
    !Number.isSafeInteger(limit) ||
    limit < 1 ||
    limit > 200
  )
    throw new AiEditError('expected offset >= 0 and limit from 1 to 200', 'BAD_ARGUMENT');
  const open = allChanges(wordDocument())
    .filter((change) => change.IsValid())
    .sort(compareChanges);
  const changes = open.slice(offset, offset + limit).map((change) => {
    let id = revisionIds.get(change);
    if (!id) {
      id = `r${++revisionSequence}`;
      revisionIds.set(change, id);
    }
    const time = Number(change.GetDateTime());
    return {
      id,
      ...describeChange(change),
      author: change.GetUserName()?.trim().slice(0, 128) ?? '',
      timestamp: Number.isSafeInteger(time) && time > 0 && time <= 8.64e15 ? time : null,
    };
  });
  return { total: open.length, changes };
}

/** Navigate without recording, accepting or rejecting anything. Recheck the live collection even for a valid element. */
export function showRevision(id: unknown): void {
  if (typeof id !== 'string' || !id || id.length > 32) throw new AiEditError('revision id is required', 'BAD_ARGUMENT');
  const doc = wordDocument();
  const change = allChanges(doc).find((item) => revisionIds.get(item) === id);
  if (!change?.IsValid()) throw new AiEditError('revision is no longer available', 'NO_SUCH_REVISION');
  selectRevision(doc, change);
}

/**
 * Take back the open revisions in the body elements `from`..`to` (exclusive), however they came into the document: a review
 * reopened from its saved file has no edit ids any more. Only the named authors' revisions go; the counterparty's stay.
 */
export function rejectRevisions(from: unknown, to: unknown, authors: unknown): { rejected: number } {
  if (
    typeof from !== 'number' ||
    typeof to !== 'number' ||
    !Number.isSafeInteger(from) ||
    !Number.isSafeInteger(to) ||
    from < 0 ||
    to <= from ||
    !Array.isArray(authors) ||
    !authors.length ||
    !authors.every((name) => typeof name === 'string')
  )
    throw new AiEditError('expected from < to and at least one author', 'BAD_ARGUMENT');
  const doc = wordDocument();
  const { ParaAdd } = (requireEditorContext().Asc as unknown as { c_oAscRevisionsChangeType: Record<string, number> })
    .c_oAscRevisionsChangeType;
  const inRange = () =>
    allChanges(doc)
      .filter((change) => {
        if (!change.IsValid() || change.GetType() === ParaAdd || !authors.includes(change.GetUserName())) return false;
        const root = change.GetElement()?.GetDocumentPositionFromObject()[0];
        return root !== undefined && root.Class === doc && root.Position >= from && root.Position < to;
      })
      .sort(compareChanges);
  let rejected = 0;
  // Text first, last in the document first and read afresh each time, for the reasons given at `settle`.
  for (let guard = 0; guard < 2000; guard++) {
    const next = inRange().pop();
    if (!next) break;
    doc.RejectRevisionChange(next);
    rejected++;
  }
  // An inserted paragraph is empty now and goes as a whole. Rejecting its mark would join it to the next paragraph and lose
  // that one's mark, so the next suggestion could no longer be taken back.
  for (let at = Math.min(to, doc.Content.length) - 1; at >= from && doc.Content.length > 1; at--) {
    const paragraph = doc.Content[at];
    if (!paragraph.IsParagraph() || paragraph.GetReviewType() !== 2 || !paragraph.IsEmpty()) continue;
    if (!authors.includes(paragraph.GetReviewInfo().GetUserName())) continue;
    doc.StartAction(REJECT_REVISION);
    doc.Internal_Content_Remove(at, 1);
    doc.Recalculate();
    doc.UpdateInterface(true);
    doc.FinalizeAction();
    rejected++;
  }
  return { rejected };
}

function selectRevision(doc: LogicDocument, change: RevisionChange): void {
  // The same steps as CDocument.GetNextRevisionChange, with our change instead of the one after the current.
  doc.ContinueTrackRevisions();
  doc.TrackRevisionsManager.SetCurrentChange(change);
  doc.RemoveSelection();
  doc.private_SelectRevisionChange(change);
  doc.UpdateSelection(false);
  doc.UpdateInterface(true);
  doc.HideCurrentComment();
}

/**
 * Bring the lawyer to the first open revision of one assistant edit (the newest edit that still has open revisions when
 * `id` is omitted) the way the editor's own "next change" does: the revision becomes the selection and the editor's review
 * balloon (Accept / Reject) opens on it, scrolled into view. It reads nothing else and changes no document content.
 */
export function showAiEdit(id?: string): { edit: string } {
  const doc = logicDocument();
  const target = id
    ? find(id)
    : [...edits].reverse().find((e) => e.category === 'doc' && doc !== null && openChanges(doc, e).length > 0);
  if (!target) throw new AiEditError('no assistant edit has open revisions', 'NOT_TRACKED');
  const open = target.category === 'doc' && doc ? openChanges(doc, target) : [];
  if (!doc || !open.length) {
    throw new AiEditError(`edit ${target.id} has no open revisions to show`, 'NOT_TRACKED');
  }
  selectRevision(doc, [...open].sort(compareChanges)[0]);
  return { edit: target.id };
}
