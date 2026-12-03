/**
 * Runs Office JS (Builder) API code inside the editor realm.
 *
 * The editor exposes the Builder API (`Api.GetDocument()`, `Api.GetActiveSheet()`,
 * `Api.GetPresentation()`) only to code evaluated through its plugin evaluator,
 * `AscCommon.safePluginEval`, which passes `Api` in as a parameter. A plugin
 * command is bracketed by `_beforeEvalCommand` / `_afterEvalCommand`: the first
 * opens one history point, the second recalculates and redraws.
 *
 * A tool body is therefore a self-contained function `(args) => result` whose
 * source is shipped into the editor: it may use `Api` and its own locals only,
 * never module-scope helpers (they do not exist in the editor realm). The
 * result must be JSON-serialisable; it crosses the realm as a JSON string.
 */
import { requireEditorContext } from '../agent-plugin/editor-bridge';

/** `Api` exists only inside the evaluated code; declared for tool bodies' types. */
// oxlint-disable-next-line no-explicit-any
export type BuilderApi = any;

// oxlint-disable-next-line no-explicit-any
export type BuilderHelpers = any;

export type BuilderBody<A, R> = (args: A, Api: BuilderApi, H: BuilderHelpers) => R;

/** Shared helpers shipped with a body; same realm rules as bodies (self-contained). */
export type BuilderHelperFactory = (Api: BuilderApi) => Record<string, unknown>;

export class BuilderError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
    this.name = 'BuilderError';
  }
}

interface EvalApi {
  _beforeEvalCommand?: () => void;
  _afterEvalCommand?: (done: () => void) => void;
  /** A word processing editor's document (absent in the spreadsheet and presentation editors). */
  WordControl?: { m_oLogicDocument?: { Recalculate?: () => void } };
}

interface EvalCommon {
  safePluginEval?: (code: string) => unknown;
}

/** Errors a tool body throws on purpose: `throw { code: 'NOT_FOUND', message: '…' }`. */
const WRAP = (source: string, argsJson: string, helpers: string): string =>
  `(function(){try{var __h=(${helpers})(Api);var __r=(${source})(${argsJson},Api,__h);` +
  `return JSON.stringify({ok:true,value:__r===undefined?null:__r});}` +
  `catch(e){return JSON.stringify({ok:false,code:(e&&e.code)||'BUILDER_FAILED',message:String((e&&e.message)||e)});}})()`;

/**
 * Evaluate a tool body in the editor.
 * @param write - writes open one history point and wait for the recalculation,
 *   so the change is on screen (and in the next read) when this resolves.
 */
export async function runBuilder<A, R>(
  body: BuilderBody<A, R>,
  args: A,
  write: boolean,
  helpers?: BuilderHelperFactory,
): Promise<R> {
  const ctx = requireEditorContext();
  const api = ctx.api as unknown as EvalApi;
  const common = ctx.AscCommon as unknown as EvalCommon | undefined;
  if (typeof common?.safePluginEval !== 'function') {
    throw new BuilderError('The document engine is not ready', 'ENGINE_NOT_READY');
  }
  const code = WRAP(
    body.toString(),
    JSON.stringify(args ?? {}),
    helpers ? helpers.toString() : 'function(){return {};}',
  );
  let raw: unknown;
  if (write && typeof api._beforeEvalCommand === 'function' && typeof api._afterEvalCommand === 'function') {
    api._beforeEvalCommand();
    try {
      raw = common.safePluginEval(code);
    } finally {
      await new Promise<void>((resolve) => {
        let settled = false;
        const done = () => {
          if (!settled) {
            settled = true;
            resolve();
          }
        };
        try {
          api._afterEvalCommand!(done);
        } catch {
          done();
        }
        // An empty history point never calls back; do not hang on it.
        setTimeout(done, 1500);
      });
      // `_afterEvalCommand` lays out again only what the command's history point names: an assistant's tracked change (the
      // replaced text turned into a deletion beside the new insertion) stayed blank on screen, the rest of its paragraph with it,
      // until the next full layout (lawseekdog dev, 2026-11-22). Recalculating the document puts the change on screen by the time
      // the call answers.
      api.WordControl?.m_oLogicDocument?.Recalculate?.();
    }
  } else {
    raw = common.safePluginEval(code);
  }
  if (typeof raw !== 'string') {
    throw new BuilderError('The document engine returned no result', 'BUILDER_NO_RESULT');
  }
  const parsed = JSON.parse(raw) as { ok: true; value: R } | { ok: false; code: string; message: string };
  if (!parsed.ok) throw new BuilderError(parsed.message, parsed.code);
  return parsed.value;
}
