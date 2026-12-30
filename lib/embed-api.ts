import { handleOfficeMessage, isOfficeMessage, onDocumentOpened, setOfficePoster } from './lawseekdog/host';
import { compareOfficeSave } from './lawseekdog/loss-check';
import { savedLosses as legacySavedLosses } from './lawseekdog/loss-check-v1';
import { clearActiveSource } from './active-document-source';
import { clearDocumentSession } from './history/autosave';
import { beginDocumentOpen, commitDocumentOpen, isMountedDocumentOpen } from './document-open';
import { getDocmentObj, setDocmentObj } from '@ranuts/shared/store';
import { handleDocumentOperation, loadEditorApi } from './converter';
import { openDocumentFromUrl } from './document';
import { prefetchEditorAssets, type EditorKind } from './prefetch';
import { getReadonlyMode, requestSaveDocument, setHostEmbedUser, setReadonlyMode } from './onlyoffice-editor';
import { captureSavePoint, commitSavePoint } from './onlyoffice/save-point';
import { hasUnsavedChanges, markDocumentSaved, onUnsavedChangesChange } from './unsaved-guard';
import { onPageLoad } from './page-load';

type EmbedMessageType =
  | 'document:open'
  | 'document:open-url'
  | 'document:open-file'
  | 'document:open-buffer'
  | 'document:set-readonly'
  | 'document:save'
  | 'document:get-state';

type EmbedMessage = {
  id?: string;
  type?: EmbedMessageType;
  payload?: Record<string, any>;
};

type EmbedResponsePayload = Record<string, any>;

const EMBED_QUERY_KEYS = ['embed', 'embedded'];

let initialized = false;
let parentOrigin = '*';
let acceptedParentOrigin: string | null = null;
let isEmbedMode = false;

function getQueryValue(key: string): string | null {
  return new URLSearchParams(window.location.search).get(key);
}

function detectEmbedMode(): boolean {
  if (window.parent !== window) {
    return true;
  }

  return EMBED_QUERY_KEYS.some((key) => {
    const value = getQueryValue(key);
    return value === '' || value === '1' || value === 'true';
  });
}

function normalizeTargetOrigin(origin: string): string {
  return origin && origin !== 'null' ? origin : '*';
}

function parseAllowedOrigins(raw: string | undefined): string[] {
  if (!raw) return [];
  return raw
    .split(',')
    .map((item) => item.trim())
    .filter(Boolean);
}

function configuredAllowedOrigins(): string[] {
  return parseAllowedOrigins(import.meta.env?.VITE_ALLOWED_EMBED_ORIGINS);
}

/**
 * Match a parent origin against a configured allowlist pattern:
 * - exact origin (`https://app.example.com`)
 * - wildcard subdomain (`https://*.example.com`)
 * - wildcard port on loopback (`http://localhost:*`, `http://127.0.0.1:*`)
 */
export function isAllowedEmbedOrigin(origin: string, patterns: readonly string[]): boolean {
  if (patterns.length === 0) return true;
  if (!origin || origin === 'null') return false;
  let parsed: URL;
  try {
    parsed = new URL(origin);
  } catch {
    return false;
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') return false;

  for (const rawPattern of patterns) {
    const pattern = rawPattern.trim().replace(/\/+$/, '');
    if (!pattern) continue;
    if (pattern === parsed.origin) return true;

    const portWildcard = /^(https?:)\/\/([a-z0-9.-]+):\*$/i.exec(pattern);
    if (portWildcard) {
      const [, proto, host] = portWildcard;
      if (parsed.protocol === proto.toLowerCase() && parsed.hostname.toLowerCase() === host.toLowerCase()) {
        return true;
      }
      continue;
    }

    const subWildcard = /^(https?:)\/\/\*\.([a-z0-9.-]+)(?::(\d+))?$/i.exec(pattern);
    if (subWildcard) {
      const [, proto, baseHost, port = ''] = subWildcard;
      const host = parsed.hostname.toLowerCase();
      const suffix = `.${baseHost.toLowerCase()}`;
      if (
        parsed.protocol === proto.toLowerCase() &&
        parsed.port === port &&
        host.endsWith(suffix) &&
        host.length > suffix.length
      ) {
        return true;
      }
    }
  }
  return false;
}

function isEmbedHostAuthorized(allowed: readonly string[]): boolean {
  if (allowed.length === 0) return true;
  const requested = getQueryValue('embedOrigin');
  if (requested) return isAllowedEmbedOrigin(requested, allowed);
  if (document.referrer) {
    try {
      return isAllowedEmbedOrigin(new URL(document.referrer).origin, allowed);
    } catch {
      return false;
    }
  }
  return true;
}

function shouldAcceptMessage(event: MessageEvent): boolean {
  if (event.source !== window.parent) return false;
  const allowedList = configuredAllowedOrigins();
  if (!isAllowedEmbedOrigin(event.origin, allowedList)) return false;
  const allowedOrigin = getQueryValue('embedOrigin');
  if (allowedOrigin && event.origin !== allowedOrigin) return false;
  return acceptedParentOrigin === null || event.origin === acceptedParentOrigin;
}

function postToParent(type: string, payload: EmbedResponsePayload = {}, id?: string): void {
  if (!isEmbedMode) {
    return;
  }

  window.parent.postMessage(
    {
      id,
      type,
      payload,
    },
    parentOrigin,
  );
}

// Some hosts (e.g. a Qt WebEngine app driving the page via
// QWebEngineView.page().runJavaScript()) can only inject JSON-serializable
// literals -- there is no way to hand over a real ArrayBuffer from the host
// language. Base64-encoding the file content is the standard workaround, so
// accept a base64 string alongside the binary forms below. Strips an optional
// data-URL prefix ("data:...;base64,") for convenience.
function decodeBase64ToUint8Array(base64: string): Uint8Array {
  const commaIndex = base64.indexOf(',');
  const raw = base64.startsWith('data:') && commaIndex !== -1 ? base64.slice(commaIndex + 1) : base64;
  const binaryString = atob(raw);
  const bytes = new Uint8Array(binaryString.length);
  for (let i = 0; i < binaryString.length; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes;
}

function makeFileFromPayload(payload: Record<string, any>): File {
  const fileName = payload.fileName || payload.name || 'document.xlsx';

  if (payload.file instanceof File) {
    return payload.file;
  }

  if (payload.blob instanceof Blob) {
    return new File([payload.blob], fileName, {
      type: payload.blob.type || payload.mimeType || 'application/octet-stream',
    });
  }

  const buffer = payload.buffer || payload.arrayBuffer || payload.bytes || payload.data || payload.base64;
  if (buffer instanceof ArrayBuffer) {
    return new File([buffer], fileName, {
      type: payload.mimeType || 'application/octet-stream',
    });
  }

  if (buffer instanceof Uint8Array) {
    const arrayBuffer = buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength) as ArrayBuffer;
    return new File([arrayBuffer], fileName, {
      type: payload.mimeType || 'application/octet-stream',
    });
  }

  if (typeof buffer === 'string') {
    const bytes = decodeBase64ToUint8Array(buffer);
    return new File([bytes.buffer as ArrayBuffer], fileName, {
      type: payload.mimeType || 'application/octet-stream',
    });
  }

  throw new Error('document:open requires url, file, blob, buffer, arrayBuffer, bytes, data, or base64');
}

async function openFile(file: File, readonly = false): Promise<void> {
  const opening = beginDocumentOpen();
  await loadEditorApi();
  opening.assertCurrent();
  await handleDocumentOperation({
    fileName: file.name,
    file,
    isNew: false,
    readonly,
    signal: opening.signal,
    isCurrent: opening.isCurrent,
  });
  if (!commitDocumentOpen(opening.id)) throw new DOMException('Document open superseded', 'AbortError');
  setDocmentObj({ fileName: file.name, file });
  clearDocumentSession();
  await clearActiveSource();
  if (!isMountedDocumentOpen(opening.id)) throw new DOMException('Document open superseded', 'AbortError');
}

async function handleOpen(payload: Record<string, any>): Promise<void> {
  const readonly = Boolean(payload.readonly);
  if (typeof payload.userName === 'string' || payload.userName === null) {
    setHostEmbedUser(payload.userName);
  }

  if (payload.url) {
    await openDocumentFromUrl(String(payload.url), payload.fileName, {
      readonly,
      fetchOptions: payload.fetchOptions,
    });
    return;
  }

  await openFile(makeFileFromPayload(payload), readonly);
}

async function handleMessage(event: MessageEvent): Promise<void> {
  const message = event.data as EmbedMessage;
  if (
    !message ||
    typeof message !== 'object' ||
    typeof message.type !== 'string' ||
    !(message.type.startsWith('document:') || isOfficeMessage(message.type))
  ) {
    return;
  }

  if (!shouldAcceptMessage(event)) {
    return;
  }

  acceptedParentOrigin ??= event.origin;
  parentOrigin = normalizeTargetOrigin(acceptedParentOrigin);
  const payload = message.payload || {};

  if (isOfficeMessage(message.type)) {
    await handleOfficeMessage(message.type, payload, message.id);
    return;
  }

  try {
    switch (message.type) {
      case 'document:open':
      case 'document:open-url':
      case 'document:open-file':
      case 'document:open-buffer':
        await handleOpen(payload);
        postToParent('document:opened', { readonly: getReadonlyMode() }, message.id);
        onDocumentOpened();
        break;

      case 'document:set-readonly':
        setReadonlyMode(Boolean(payload.readonly));
        postToParent('document:readonly-changed', { readonly: getReadonlyMode() }, message.id);
        break;

      case 'document:save': {
        // Default to the open document's own format: a bare document:save on
        // a docx/pptx used to ask x2t for XLSX, which fails (code 88) and
        // only surfaced as a save timeout.
        // Legacy binary formats (and HTML-as-xls, opened as XLSX) cannot be
        // written back by x2t; their natural target is the OOXML sibling.
        // Capture the source before awaiting export. A second open can replace
        // the store while the editor is still producing the first file.
        const original = getDocmentObj();
        const currentExt = (original?.fileName || '').split('.').pop()?.toUpperCase() || '';
        const LEGACY_TARGET: Record<string, string> = { XLS: 'XLSX', DOC: 'DOCX', PPT: 'PPTX' };
        const defaultExt = LEGACY_TARGET[currentExt] || currentExt || 'XLSX';
        const returnOriginalOnTimeout = Boolean(payload.returnOriginalOnTimeout);
        // Taken before the export starts: edits made while it runs are not in
        // the bytes the host receives, so they must keep the document dirty.
        const savePoint = captureSavePoint();
        const targetExt = payload.targetExt || defaultExt;
        const file = await requestSaveDocument(targetExt, {
          returnOriginalOnTimeout,
        });
        // The host now holds the edited bytes. A timeout fallback may have
        // handed it the original file instead, which saves nothing -- the
        // request cannot tell the two apart, so that mode never clears the flag.
        // A shared engine can serve hosts from different releases. Negotiate
        // per save so an old host never receives new warnings or response keys.
        const integrityV2 = payload.integrityCheck === 'v2';
        const losses = integrityV2
          ? await compareOfficeSave(original?.file, original?.fileName ?? '', file, targetExt)
          : await legacySavedLosses(file);
        if (!returnOriginalOnTimeout && commitSavePoint(savePoint)) {
          markDocumentSaved();
        }
        postToParent(
          'document:saved',
          {
            file,
            fileName: file.name,
            mimeType: file.type,
            size: file.size,
            dirty: hasUnsavedChanges(),
            losses,
            ...(integrityV2 ? { integrityCheck: 'v2' } : {}),
          },
          message.id,
        );
        break;
      }

      case 'document:get-state':
        postToParent(
          'document:state',
          { readonly: getReadonlyMode(), hasDocument: Boolean(window.editor), dirty: hasUnsavedChanges() },
          message.id,
        );
        break;

      default:
        break;
    }
  } catch (error) {
    postToParent(
      'document:error',
      {
        message: error instanceof Error ? error.message : String(error),
      },
      message.id,
    );
  }
}

const VALID_PREFETCH_KINDS = new Set<EditorKind>(['docx', 'xlsx', 'pptx']);

/**
 * Resolves which editor bundles an embedded frame should prefetch on idle boot.
 * Defaults to `['docx']` so opening a Word document (e.g. contract review) does not saturate HTTP/2 bandwidth with
 * ~7.5 MB of unused spreadsheet/presentation SDKs; callers can override via `?prefetch=docx,xlsx` or `?prefetch=none`.
 */
export function resolveEmbedPrefetchKinds(search: string): EditorKind[] {
  const raw = new URLSearchParams(search).get('prefetch');
  if (raw === null) return ['docx'];
  const trimmed = raw.trim().toLowerCase();
  if (!trimmed || trimmed === 'none' || trimmed === 'off' || trimmed === '0') return [];
  const kinds: EditorKind[] = [];
  for (const token of trimmed.split(',')) {
    const kind = token.trim() as EditorKind;
    if (VALID_PREFETCH_KINDS.has(kind) && !kinds.includes(kind)) kinds.push(kind);
  }
  return kinds;
}

export function initEmbedApi(): void {
  if (initialized) {
    return;
  }

  initialized = true;
  isEmbedMode = detectEmbedMode();
  setOfficePoster((type, body, id) => postToParent(type, body as EmbedResponsePayload, id));
  const allowedList = configuredAllowedOrigins();
  const requestedOrigin = getQueryValue('embedOrigin');
  if (requestedOrigin && isAllowedEmbedOrigin(requestedOrigin, allowedList)) {
    acceptedParentOrigin = requestedOrigin;
    parentOrigin = normalizeTargetOrigin(acceptedParentOrigin);
  }

  if (!isEmbedMode) {
    return;
  }

  document.body.classList.add('embed-mode');
  if (!isEmbedHostAuthorized(allowedList)) {
    return;
  }
  // Pushed, not polled: the host needs it to decide when to save (a tab
  // switch, an idle timer) without exporting documents nobody touched.
  onUnsavedChangesChange((dirty) => {
    postToParent('document:dirty-changed', { dirty });
  });
  window.addEventListener('message', (event) => {
    void handleMessage(event);
  });

  onPageLoad(() => {
    postToParent('document:ready');
    // A host keeps one engine frame warm and opens files into it: fetch the editor loader and
    // the requested bundle(s) (defaulting to Word only) without competing for bandwidth with unused suites.
    void loadEditorApi().catch(() => {});
    for (const kind of resolveEmbedPrefetchKinds(window.location.search)) prefetchEditorAssets(kind);
  });
}
