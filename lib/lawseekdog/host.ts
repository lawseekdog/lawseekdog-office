/**
 * The `office:*` side of the embed protocol: the host page lists and calls the
 * engine's tools, manages the assistant's edits and receives selection changes.
 * Requests carry an `id`; every request is answered with one `office:result`
 * message carrying the same id and either `{ ok: true, ... }` or
 * `{ ok: false, code, message }`.
 *
 * Pushed events (no id): `office:selection`, `office:ai-edits-changed`.
 */
import {
  acceptAiEdit,
  listAiEdits,
  listRevisions,
  rejectRevisions,
  showRevision,
  showAiEdit,
  resetAiEdits,
  undoAiEdit,
  AiEditError,
  type Assistant,
} from './ai-edits';
import { configureWordReview, currentReviewer } from './word-review';
import { callTool, listTools, openCategory, toolSchema, ToolCallError } from './tools/index';
import { currentSelection, refreshSelectionSoon, watchSelection } from './selection';
import type { OfficeCategory } from './tools/types';
import { clearHighlight, highlightTextWhenReady } from './highlight';
import {
  getDocumentLifetimeSignal,
  isDocumentContentReady,
  waitForDocumentContentReady,
} from '../onlyoffice/open-state';
import { asHostTheme, setHostTheme } from '../editor-theme';
import { setHostEmbedUser } from '../onlyoffice-editor';
import { captureSavePoint, commitSavePoint } from '../onlyoffice/save-point';
import { markDocumentSaved } from '../unsaved-guard';
import { requireEditorContext } from '../agent-plugin/editor-bridge';

type Post = (type: string, payload: Record<string, unknown>, id?: string) => void;

let post: Post = () => {};
let assistant: Assistant = { id: 'assistant', name: 'Assistant' };
let review = true;

export function setOfficePoster(poster: Post): void {
  post = poster;
}

function errorPayload(error: unknown): Record<string, unknown> {
  if (error instanceof ToolCallError || error instanceof AiEditError)
    return { ok: false, code: error.code, message: error.message };
  return { ok: false, code: 'ENGINE_ERROR', message: error instanceof Error ? error.message : String(error) };
}

function asString(value: unknown): string | undefined {
  return typeof value === 'string' && value ? value : undefined;
}

/** The lawyer asked the assistant about the selected passage (the editor's "AI 编辑"). */
/**
 * "AI 编辑": the passage the lawyer picked, and what they asked for it (润色, 精简… or their own words). Without an
 * instruction the host only opens the assistant with the passage; with one, the lawyer has sent the request.
 */
export function postAskAssistant(text: string, instruction?: string): void {
  post('office:ask-assistant', instruction === undefined ? { text } : { text, instruction });
}

/**
 * The lawyer pressed Cmd/Ctrl+S. The engine's own save has no host request to answer, so it would download the file to
 * the lawyer's disk; the host saves instead, where it keeps the file (its library).
 */
export function postSaveRequested(): void {
  post('office:save-requested', {});
}

/** Called by the embed API after every successful open. */
export function onDocumentOpened(): void {
  resetAiEdits();
  watchSelection((selection) => post('office:selection', { selection }));
}

export function isOfficeMessage(type: string): boolean {
  return type.startsWith('office:');
}

export async function handleOfficeMessage(type: string, payload: Record<string, unknown>, id?: string): Promise<void> {
  const reply = (body: Record<string, unknown>) => post('office:result', body, id);
  try {
    switch (type) {
      case 'office:configure': {
        const a = payload.assistant as Partial<Assistant> | undefined;
        if (a && asString(a.id) && asString(a.name)) assistant = { id: a.id!, name: a.name! };
        if (typeof payload.review === 'boolean') review = payload.review;
        reply({ ok: true, assistant, review });
        return;
      }
      case 'office:tools':
        reply({
          ok: true,
          open: openCategory(),
          tools: listTools(asString(payload.category) as OfficeCategory | undefined),
        });
        return;
      case 'office:schema':
        reply({ ok: true, schema: toolSchema(String(payload.name || '')) });
        return;
      case 'office:call': {
        const { result, edit } = await callTool(String(payload.name || ''), payload.args ?? {}, {
          assistant: payload.author === 'reviewer' ? currentReviewer() : assistant,
          review: typeof payload.review === 'boolean' ? payload.review : review,
        });
        reply({ ok: true, result, ...(edit ? { edit } : {}) });
        if (edit) post('office:ai-edits-changed', { edits: listAiEdits() });
        refreshSelectionSoon();
        return;
      }
      case 'office:word-review':
      case 'office:revisions': {
        const signal = getDocumentLifetimeSignal();
        await waitForDocumentContentReady(15000, signal);
        if (signal.aborted || !isDocumentContentReady()) {
          reply({ ok: false, code: 'NOT_READY', message: 'document content unavailable' });
          return;
        }
        const result =
          type === 'office:word-review'
            ? configureWordReview(payload.reviewerName, signal, assistant.id, payload.reauthorFrom)
            : listRevisions(payload.offset, payload.limit);
        reply({ ok: true, ...result });
        return;
      }
      case 'office:revisions-reject': {
        const { rejected } = rejectRevisions(payload.from, payload.to, payload.authors);
        reply({ ok: true, rejected });
        if (rejected) post('office:ai-edits-changed', { edits: listAiEdits() });
        return;
      }
      case 'office:revision-show':
        clearHighlight();
        showRevision(payload.id);
        reply({ ok: true, shown: true });
        return;
      case 'office:ai-edits':
        reply({ ok: true, edits: listAiEdits() });
        return;
      case 'office:ai-edits-accept':
        reply({ ok: true, edits: acceptAiEdit(asString(payload.edit)) });
        post('office:ai-edits-changed', { edits: listAiEdits() });
        return;
      case 'office:ai-edits-undo':
        reply({ ok: true, edits: undoAiEdit(asString(payload.edit)) });
        post('office:ai-edits-changed', { edits: listAiEdits() });
        return;
      case 'office:ai-edits-show':
        reply({ ok: true, ...showAiEdit(asString(payload.edit)), shown: true });
        return;
      case 'office:highlight': {
        const text = asString(payload.text);
        if (!text) {
          reply({ ok: false, code: 'BAD_ARGUMENT', message: 'text is required' });
          return;
        }
        const count = await highlightTextWhenReady(text);
        reply(
          count > 0
            ? { ok: true, count }
            : { ok: false, code: 'NOT_FOUND', message: 'the text is not in the document' },
        );
        return;
      }
      case 'office:highlight-clear':
        clearHighlight();
        reply({ ok: true });
        return;
      case 'office:selection':
        reply({ ok: true, selection: currentSelection() });
        return;
      case 'office:theme': {
        const theme = asHostTheme(payload.theme);
        if (!theme) {
          reply({ ok: false, code: 'BAD_ARGUMENT', message: 'theme must be light or dark' });
          return;
        }
        setHostTheme(theme);
        reply({ ok: true, theme });
        return;
      }
      case 'office:user': {
        const raw = payload.name;
        if (raw !== undefined && raw !== null && typeof raw !== 'string') {
          reply({ ok: false, code: 'BAD_ARGUMENT', message: 'name must be a string or null' });
          return;
        }
        const user = setHostEmbedUser(raw);
        reply({ ok: true, user });
        return;
      }
      case 'office:mark-clean': {
        // Moves the editor's save point to the current undo position without running an x2t export,
        // so host-prepared changes count as the opened baseline and subsequent user edits still fire dirty=true.
        const marked = commitSavePoint(captureSavePoint());
        if (marked) markDocumentSaved();
        reply({ ok: true, marked });
        return;
      }
      case 'office:scroll-top': {
        // Returns the caret to offset 0 of the first paragraph and scrolls to the top of page 1 without selecting text,
        // clearing any revision popover opened during background prepare() writes.
        const control = (
          requireEditorContext().api as {
            WordControl?: {
              m_oLogicDocument?: {
                MoveCursorToStartPos?: (select: boolean) => void;
                Document_UpdateInterfaceState?: () => void;
              };
              m_oScrollVerApi?: { scrollToY?: (y: number, silent: boolean) => void };
              OnScroll?: () => void;
            };
          }
        ).WordControl;
        control?.m_oLogicDocument?.MoveCursorToStartPos?.(false);
        control?.m_oLogicDocument?.Document_UpdateInterfaceState?.();
        control?.m_oScrollVerApi?.scrollToY?.(0, false);
        control?.OnScroll?.();
        reply({ ok: true });
        return;
      }
      case 'office:markup-rail': {
        const frameWin = document.querySelector<HTMLIFrameElement>('iframe[name="frameEditor"]')?.contentWindow as
          (Window & { __lsdMarkupRail?: { isEnabled(): boolean; setEnabled(next: boolean): boolean } }) | null;
        const rail = frameWin?.__lsdMarkupRail;
        if (!rail) {
          reply({ ok: true, enabled: false });
          return;
        }
        const enabled = typeof payload.enabled === 'boolean' ? rail.setEnabled(payload.enabled) : rail.isEnabled();
        reply({ ok: true, enabled });
        return;
      }
      default:
        reply({ ok: false, code: 'UNKNOWN_MESSAGE', message: `unknown message ${type}` });
    }
  } catch (error) {
    reply(errorPayload(error));
  }
}
