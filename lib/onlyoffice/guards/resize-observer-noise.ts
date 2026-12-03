/**
 * 20. Keep the browser's ResizeObserver loop notice away from the SDK's error handler.
 *
 * When an observer's callback changes a layout that other observers watch, the browser
 * delivers the rest on the next frame and reports `ResizeObserver loop completed with
 * undelivered notifications` (older Chromium: `ResizeObserver loop limit exceeded`) as an
 * error event on the window. Nothing failed; the spec defines it as a notice.
 *
 * The SDK's `window.onerror` takes every error event from a script of its own origin as a
 * defect of the editor, and this one carries no script URL, so it passes the SDK's filter:
 * it logs `changesError`, shows "An error occurred during the work with the document" and
 * switches the open document to view mode. A host that resizes the editor while it lays
 * out triggers it: lawseekdog's conversation page opening or closing its workspace column
 * beside an open workbook did, every time.
 *
 * A listener cannot get in front of it: Chromium runs a window's error listeners in the
 * order they were added, capturing or not, and the SDK's handler is there first. So the
 * handler itself is wrapped -- the one already assigned, and every one assigned later (the
 * SDK assigns a fresh one-shot handler each time an editor starts). The notice returns
 * `true` (handled) before the SDK sees it; every other error reaches it unchanged.
 */
const NOTICES = ['ResizeObserver loop completed with undelivered notifications', 'ResizeObserver loop limit exceeded'];

export function isResizeObserverNotice(message: unknown): boolean {
  return typeof message === 'string' && NOTICES.some((notice) => message.startsWith(notice));
}

type ErrorHandler = OnErrorEventHandler;

function quiet(handler: ErrorHandler): ErrorHandler {
  if (typeof handler !== 'function') return handler;
  return function (this: unknown, ...args: Parameters<NonNullable<ErrorHandler>>) {
    if (isResizeObserverNotice(args[0])) return true;
    return handler.apply(this as Window, args);
  } as ErrorHandler;
}

export function installResizeObserverNoiseGuard(frame: Window): boolean {
  const win = frame as Window & { __ooResizeObserverNoiseGuarded?: boolean };
  if (win.__ooResizeObserverNoiseGuarded) return true;
  const native =
    Object.getOwnPropertyDescriptor(win, 'onerror') ??
    Object.getOwnPropertyDescriptor(Object.getPrototypeOf(win) as object, 'onerror');
  if (!native?.get || !native.set) return false;
  const nativeGet = native.get;
  const nativeSet = native.set;
  // What the page assigned, as it reads it back; the browser holds the wrapped one.
  let assigned = nativeGet.call(win) as ErrorHandler;
  Object.defineProperty(win, 'onerror', {
    configurable: true,
    enumerable: native.enumerable ?? true,
    get: () => assigned,
    set: (handler: ErrorHandler) => {
      assigned = handler;
      nativeSet.call(win, quiet(handler));
    },
  });
  nativeSet.call(win, quiet(assigned));
  win.__ooResizeObserverNoiseGuarded = true;
  return true;
}
