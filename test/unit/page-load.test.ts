import { describe, expect, it, vi } from 'vitest';
import { onPageLoad } from '../../lib/page-load';

function target() {
  const listeners: Array<() => void> = [];
  return {
    addEventListener: vi.fn((_type: string, listener: () => void) => listeners.push(listener)),
    fire: () => listeners.splice(0).forEach((listener) => listener()),
  };
}

describe('onPageLoad', () => {
  it('runs at once when the page has already loaded (an async module graph evaluates after load)', () => {
    const run = vi.fn();
    const win = target();
    onPageLoad(run, { readyState: 'complete' }, win as never);
    expect(run).toHaveBeenCalledTimes(1);
    expect(win.addEventListener).not.toHaveBeenCalled();
  });

  it('waits for load while the page is still loading, and runs once', () => {
    for (const readyState of ['loading', 'interactive'] as const) {
      const run = vi.fn();
      const win = target();
      onPageLoad(run, { readyState }, win as never);
      expect(run).not.toHaveBeenCalled();
      expect(win.addEventListener).toHaveBeenCalledWith('load', expect.any(Function), { once: true });
      win.fire();
      expect(run).toHaveBeenCalledTimes(1);
    }
  });
});
