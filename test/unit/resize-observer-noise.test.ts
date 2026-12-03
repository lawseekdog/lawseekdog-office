import { describe, expect, it, vi } from 'vitest';
import {
  installResizeObserverNoiseGuard,
  isResizeObserverNotice,
} from '../../lib/onlyoffice/guards/resize-observer-noise';

const NOTICE = 'ResizeObserver loop completed with undelivered notifications.';

function frame() {
  const iframe = document.createElement('iframe');
  document.body.append(iframe);
  return { win: iframe.contentWindow!, done: () => iframe.remove() };
}

/** As the browser reports an error: the window's onerror handler is called with the message first. */
const fire = (win: Window, message: string) =>
  win.dispatchEvent(new (win as unknown as typeof globalThis).ErrorEvent('error', { message, cancelable: true }));

describe('ResizeObserver loop notices (guard 20)', () => {
  it('knows the notice in both wordings and nothing else', () => {
    expect(isResizeObserverNotice(NOTICE)).toBe(true);
    expect(isResizeObserverNotice('ResizeObserver loop limit exceeded')).toBe(true);
    expect(isResizeObserverNotice('TypeError: cannot read properties of null')).toBe(false);
    expect(isResizeObserverNotice(undefined)).toBe(false);
  });

  it('keeps the notice from the SDK handler assigned before the guard, and from one assigned after it', () => {
    const { win, done } = frame();
    const before = vi.fn();
    win.onerror = before;
    installResizeObserverNoiseGuard(win);
    fire(win, NOTICE);
    expect(before).not.toHaveBeenCalled();
    // The SDK assigns a fresh one-shot handler each time an editor starts.
    const after = vi.fn();
    win.onerror = after;
    expect(win.onerror).toBe(after);
    fire(win, NOTICE);
    expect(after).not.toHaveBeenCalled();
    done();
  });

  it('lets every other error reach the SDK handler with its arguments, and installs once', () => {
    const { win, done } = frame();
    const sdk = vi.fn();
    win.onerror = sdk;
    expect(installResizeObserverNoiseGuard(win)).toBe(true);
    expect(installResizeObserverNoiseGuard(win)).toBe(true);
    fire(win, 'TypeError: x is undefined');
    expect(sdk).toHaveBeenCalledTimes(1);
    expect(sdk.mock.calls[0]![0]).toBe('TypeError: x is undefined');
    win.onerror = null;
    expect(win.onerror).toBeNull();
    done();
  });
});
