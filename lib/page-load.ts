/**
 * Run once the page has loaded -- at once, when it already has.
 *
 * The editor entry does not always run before `load`. A module in its graph
 * awaits at top level (packages/shared/src/i18n.ts imports the shell locale's
 * chunk for a non-English page), which makes the whole graph evaluate
 * asynchronously, and the browser does not hold `load` for an async module
 * graph. A listener added after `load` never
 * fires: measured in an embedded frame, `load` at 869 ms and the entry at
 * 900 ms, so the frame registered no Service Worker and prefetched nothing, and
 * every open re-validated the vendored editor over the network.
 */
type LoadTarget = Pick<Window, 'addEventListener'>;
type ReadyState = Pick<Document, 'readyState'>;

export function onPageLoad(run: () => void, doc: ReadyState = document, win: LoadTarget = window): void {
  if (doc.readyState === 'complete') {
    run();
    return;
  }
  win.addEventListener('load', () => run(), { once: true });
}
