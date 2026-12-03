// Builds lib/onlyoffice/compact-icons.generated.ts: the embedded toolbar's icons, drawn from Lucide (ISC) and
// keyed by the vendor's icon class. Usage: node bin/compact-icons.mjs <path to lucide-react/dist/esm/icons>
import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { join } from 'node:path';

const dir = process.argv[2];
if (!dir) throw new Error('usage: node bin/compact-icons.mjs <lucide-react/dist/esm/icons>');

/** Vendor icon class -> Lucide icon name. */
const MAP = {
  // editing basics
  'btn-undo': 'undo-2',
  'btn-redo': 'redo-2',
  'btn-copystyle': 'paintbrush',
  'btn-clearstyle': 'eraser',
  'btn-print': 'printer',
  'btn-save': 'save',
  'btn-copy': 'copy',
  'btn-paste': 'clipboard',
  'btn-cut': 'scissors',
  'btn-edit': 'pencil',
  'btn-menu-search': 'search',
  'btn-replace': 'replace',
  'btn-select-all': 'square-dashed-mouse-pointer',
  // characters
  'btn-incfont': 'a-arrow-up',
  'btn-decfont': 'a-arrow-down',
  'btn-change-case': 'case-sensitive',
  'btn-bold': 'bold',
  'btn-italic': 'italic',
  'btn-underline': 'underline',
  'btn-strikeout': 'strikethrough',
  'btn-superscript': 'superscript',
  'btn-subscript': 'subscript',
  'btn-highlight': 'highlighter',
  'btn-fontcolor': 'baseline',
  'btn-paracolor': 'paint-bucket',
  'btn-border-out': 'square-dashed',
  // paragraphs
  'btn-setmarkers': 'list',
  'btn-numbering': 'list-ordered',
  'btn-multilevels': 'list-tree',
  'btn-decoffset': 'indent-decrease',
  'btn-incoffset': 'indent-increase',
  'btn-linespace': 'list-collapse',
  'btn-ltr': 'pilcrow-right',
  'btn-paragraph': 'pilcrow',
  'btn-align-left': 'align-left',
  'btn-align-center': 'align-center',
  'btn-align-right': 'align-right',
  'btn-align-just': 'align-justify',
  'btn-align-top': 'align-vertical-justify-start',
  'btn-align-middle': 'align-vertical-justify-center',
  'btn-align-bottom': 'align-vertical-justify-end',
  'btn-big-more': 'ellipsis',
  // insert
  'btn-blankpage': 'file-plus',
  'btn-pagebreak': 'separator-horizontal',
  'btn-inserttable': 'table',
  'btn-insertimage': 'image',
  'btn-insertshape': 'shapes',
  'btn-smart-art': 'network',
  'btn-insertchart': 'chart-column',
  'btn-big-add-comment': 'message-square-plus',
  'btn-big-inserthyperlink': 'link',
  'btn-editheader': 'panel-top',
  'btn-pagenum': 'hash',
  'btn-big-text': 'type',
  'btn-textart': 'wand-sparkles',
  'btn-dropcap': 'letter-text',
  'btn-datetime': 'calendar-clock',
  'btn-text-from-file': 'file-text',
  'btn-quick-field': 'braces',
  'btn-insertequation': 'sigma',
  'btn-symbol': 'omega',
  'btn-controls': 'text-cursor-input',
  'btn-recommended-chart': 'chart-no-axes-combined',
  'btn-sparkline': 'chart-spline',
  'btn-big-pivot-sum': 'table-properties',
  'btn-big-slicer': 'list-filter',
  // page / layout
  'btn-pagemargins': 'square-dashed',
  'btn-pageorient': 'rectangle-vertical',
  'btn-pagesize': 'file',
  'btn-columns': 'columns-2',
  'btn-line-numbering': 'list-ordered',
  'btn-hyphenation': 'minus',
  'btn-img-wrap': 'wrap-text',
  'btn-img-frwd': 'bring-to-front',
  'btn-img-bkwd': 'send-to-back',
  'btn-img-align': 'align-horizontal-justify-center',
  'btn-img-group': 'group',
  'btn-merge-shapes': 'combine',
  'btn-watermark': 'droplet',
  'btn-page-color': 'palette',
  'btn-big-colorschemas': 'swatch-book',
  'btn-print-area': 'printer-check',
  'btn-print-titles': 'heading',
  'btn-scale': 'scaling',
  'btn-sheet-rtl': 'arrow-right-left',
  // references
  'btn-big-contents': 'table-of-contents',
  'btn-contents': 'table-of-contents',
  'btn-add-text': 'text-cursor',
  'btn-update': 'refresh-cw',
  'btn-notes': 'footprints',
  'btn-bookmarks': 'bookmark',
  'btn-caption': 'captions',
  'btn-cross-reference': 'link-2',
  // review
  'btn-big-ic-review': 'file-pen-line',
  'btn-ic-reviewview': 'eye',
  'btn-review-prev': 'chevron-up',
  'btn-review-next': 'chevron-down',
  'btn-review-save': 'check',
  'btn-review-deny': 'x',
  'btn-compare': 'git-compare',
  'btn-combine': 'merge',
  'btn-rem-comment': 'message-square-x',
  'btn-resolve-all': 'check-check',
  'btn-mailmerge': 'mails',
  // view
  'btn-big-menu-navigation': 'list-tree',
  'btn-dark-mode': 'moon',
  'btn-day': 'sun',
  'btn-zoom-100': 'scan',
  'btn-ic-zoomtopage': 'maximize',
  'btn-ic-zoomtowidth': 'move-horizontal',
  'btn-ic-zoomtoslide': 'maximize',
  'btn-multiple-pages': 'book-open',
  'btn-macros': 'square-code',
  'btn-macros-record': 'circle-dot',
  'btn-macros-pause': 'circle-pause',
  'btn-gridlines': 'grid-3x3',
  'btn-guides': 'ruler',
  'btn-normal': 'presentation',
  'btn-normal-view': 'sheet',
  'btn-page-break-preview': 'file-scan',
  'btn-slide-master': 'layout-template',
  'btn-big-sheet-view': 'eye',
  'btn-sheet-view-new': 'plus',
  'btn-sheet-view-close': 'x',
  'btn-freeze-panes': 'snowflake',
  // draw
  'btn-select': 'mouse-pointer-2',
  'btn-pen-tool': 'pen-tool',
  'btn-highlighter-tool': 'highlighter',
  'btn-eraser': 'eraser',
  'btn-close-tab': 'x',
  // spreadsheet
  'btn-autofilter': 'filter',
  'btn-clear-filter': 'filter-x',
  'btn-sort-down': 'arrow-down-a-z',
  'btn-sort-up': 'arrow-up-z-a',
  'btn-addcell': 'between-horizontal-start',
  'btn-delcell': 'between-horizontal-end',
  'btn-menu-cell': 'square-pen',
  'btn-currency-style': 'japanese-yen',
  'btn-named-range': 'tag',
  'btn-fill': 'arrow-down-to-line',
  'btn-context': 'text-cursor',
  'btn-text-orient-ccw': 'rotate-ccw',
  'btn-comma': 'quote',
  'btn-cond-format': 'chart-bar-big',
  'btn-decdecimal': 'decimals-arrow-left',
  'btn-incdecimal': 'decimals-arrow-right',
  'btn-formula': 'sigma',
  'btn-autosum': 'sigma',
  'btn-menu-table': 'table-2',
  'btn-merge-and-center': 'table-cells-merge',
  'btn-percent-style': 'percent',
  'btn-wrap': 'wrap-text',
  'btn-ins-formula': 'function-square',
  'btn-recent': 'history',
  'btn-finance': 'banknote',
  'btn-logic': 'binary',
  'btn-func-text': 'type',
  'btn-lookup': 'search-code',
  'btn-func-math': 'calculator',
  'btn-big-named-range': 'tag',
  'btn-trace-precedents': 'arrow-left-to-line',
  'btn-trace-dependents': 'arrow-right-to-line',
  'btn-remove-trace-arrows': 'eraser',
  'btn-show-formulas': 'square-function',
  'btn-watch-window': 'scan-eye',
  'btn-calculation': 'calculator',
  'btn-import-data': 'file-down',
  'btn-edit-links': 'link',
  'btn-custom-sort': 'arrow-up-down',
  'btn-to-columns': 'columns-3',
  'btn-big-remove-duplicates': 'copy-minus',
  'btn-data-validation': 'shield-check',
  'btn-goal-seek': 'target',
  'btn-solver': 'puzzle',
  'btn-cell-group': 'group',
  'btn-cell-ungroup': 'ungroup',
  'btn-pivot-layout': 'layout-grid',
  'btn-blank-rows': 'rows-3',
  'btn-subtotals': 'sigma',
  'btn-grand-totals': 'sigma-square',
  'btn-select-pivot': 'square-mouse-pointer',
  'btn-calculated': 'calculator',
  'btn-expand-field': 'chevrons-up-down',
  'btn-collapse-field': 'chevrons-down-up',
  'btn-resize-table': 'scaling',
  'btn-rows-and-columns': 'rows-2',
  'btn-remove-duplicates': 'copy-minus',
  'btn-convert-to-range': 'table-cells-split',
  'btn-table-alt-text': 'text',
  // presentation
  'btn-addslide': 'square-plus',
  'btn-changeslide': 'layout-panel-top',
  'btn-preview': 'play',
  'btn-columns-two': 'columns-2',
  'btn-combine-shapes': 'combine',
  'btn-arrange-front': 'bring-to-front',
  'btn-shape-align-left': 'align-start-vertical',
  'btn-slidesize': 'ratio',
  'btn-add-animation': 'sparkles',
  'btn-animation-panel': 'panel-right',
  'btn-animation-parameters': 'sliders-horizontal',
  'btn-animation-preview-start': 'play',
  'btn-animation-repeat': 'repeat',
  'btn-animation-delay': 'timer',
  'btn-trigger': 'zap',
  'btn-arrow-up': 'arrow-up',
  'btn-arrow-down': 'arrow-down',
  'btn-play': 'play',
  'btn-transition-none': 'square',
  'btn-preview-transitions': 'play',
  'btn-transition-apply-all': 'copy-check',
  'btn-animation-duration': 'timer',
  'btn-add-layout': 'layout-template',
  // the chrome's own controls
  'lsw-menu': 'menu',
  'lsw-insert': 'circle-plus',
  'lsw-search': 'search',
  'lsw-print': 'printer',
  'lsw-more': 'ellipsis',
  'lsw-ai': 'sparkles',
  'lsw-outline': 'list-tree',
  'lsw-close': 'x',
  'lsw-paragraph-settings': 'pilcrow',
  'lsw-task-list': 'list-checks',
  // table tabs, the paragraph handle and its menu
  'lsw-row-above': 'between-horizontal-start',
  'lsw-row-below': 'between-horizontal-end',
  'lsw-col-left': 'between-vertical-start',
  'lsw-col-right': 'between-vertical-end',
  'lsw-merge': 'table-cells-merge',
  'lsw-split': 'table-cells-split',
  'lsw-delete': 'trash-2',
  'lsw-props': 'settings-2',
  'lsw-table-style': 'table-2',
  'lsw-borders': 'grid-3x3',
  'lsw-handle': 'grip-vertical',
  'lsw-comment': 'message-square-plus',
  'lsw-text': 'type',
  'lsw-h1': 'heading-1',
  'lsw-h2': 'heading-2',
  'lsw-h3': 'heading-3',
  'lsw-h4': 'heading-4',
  'lsw-h5': 'heading-5',
  'lsw-h6': 'heading-6',
  'lsw-bullets': 'list',
  'lsw-numbering': 'list-ordered',
  'lsw-todo': 'square-check',
  'lsw-align-left': 'align-left',
  'lsw-align-center': 'align-center',
  'lsw-align-right': 'align-right',
  'lsw-align-just': 'align-justify',
  'lsw-copy': 'copy',
  'lsw-cut': 'scissors',
  'lsw-ai-edit': 'wand-sparkles',
  'lsw-fill': 'paint-bucket',
  'btn-conditional-formatting': 'chart-bar-big',
  'btn-transition-fade': 'blend',
  'btn-colorschemas': 'palette',
  'btn-currency': 'japanese-yen',
  'btn-text-orient': 'rotate-cw-square',
  'lsw-font-settings': 'a-large-small',
  'lsw-quote': 'text-quote',
  'lsw-border-color': 'pen-line',
  'lsw-rows': 'rows-3',
  'lsw-cols': 'columns-3',
  'lsw-formula': 'sigma',
  'btn-add-slide-master': 'layout-dashboard',
  'btn-ins-content-placeholder': 'square-dashed',
};

const COLOR = '#464d5a';
// Compact toolbar glyphs sit in about 85% of the box with a 1.25-unit stroke;
// Lucide draws edge to edge at 2. Scaled to 0.85, a 1.5 line renders at 1.275 units: about 1px at 20px.
const SCALE = 0.85;
const STROKE = 1.5;
const out = {};
const missing = [];
for (const [cls, name] of Object.entries(MAP)) {
  const file = join(dir, `${name}.js`);
  if (!existsSync(file)) {
    missing.push(`${cls}:${name}`);
    continue;
  }
  // Some names are aliases that re-export another icon's module.
  let src = readFileSync(file, 'utf8');
  for (let hop = 0; !src.includes('const __iconNode = ') && hop < 3; hop++) {
    const target = /from '\.\/([^']+)'/.exec(src)?.[1];
    if (!target) break;
    src = readFileSync(join(dir, target), 'utf8');
  }
  const start = src.indexOf('const __iconNode = ');
  if (start < 0) {
    missing.push(`${cls}:${name}(no nodes)`);
    continue;
  }
  const nodeText = src.slice(start + 'const __iconNode = '.length, src.indexOf('];\nconst ', start) + 1);
  const nodes = Function(`return ${nodeText}`)();
  const body = nodes
    .map(
      ([tag, attrs]) =>
        `<${tag} ${Object.entries(attrs)
          .filter(([k]) => k !== 'key')
          .map(([k, v]) => `${k}="${v}"`)
          .join(' ')}/>`,
    )
    .join('');
  out[cls] =
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="${COLOR}" stroke-width="${STROKE}" stroke-linecap="round" stroke-linejoin="round"><g transform="translate(${(12 * (1 - SCALE)).toFixed(2)} ${(12 * (1 - SCALE)).toFixed(2)}) scale(${SCALE})">${body}</g></svg>`;
}
if (missing.length) {
  console.error('missing lucide icons:', missing.join(' '));
  process.exitCode = 1;
}
const ts = `// Generated by bin/compact-icons.mjs from Lucide ${'(ISC License, https://lucide.dev)'}; do not edit by hand.
/** The embedded toolbar's icons, keyed by the vendor's icon class (see guards/compact-chrome). */
export const COMPACT_ICONS: Readonly<Record<string, string>> = ${JSON.stringify(out, null, 1)};
`;
writeFileSync(new URL('../lib/onlyoffice/compact-icons.generated.ts', import.meta.url), ts);
// Run prettier --write on the output before committing (pnpm run format:check covers it).
console.log('icons', Object.keys(out).length);
