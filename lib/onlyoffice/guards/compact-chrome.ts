/**
 * Guard 19: the lawseekdog embed's own compact editor chrome (`ui=compact`): a one-row
 * minimal toolbar, a ribbon with tabs, or none (Cmd/Ctrl+F1); compact menus, status bar, outline tab and
 * selection bar. It is our own DOM: the vendor's toolbar stays mounted off screen, where it keeps tracking state and
 * owns every command and menu; each control here is a proxy that mirrors one vendor control's state and presses it,
 * and a vendor menu opened through a proxy is placed under that proxy. The 开始 tab and the minimal row are laid out
 * by hand for compact mode; the other tabs are built from the vendor's panels, so no command is lost.
 *
 * Design tokens (compact UI): toolbar card white, 1px rgba(0,0,0,.12), radius 8, shadow 0 1px 4px
 * rgba(0,0,0,.08); minimal card 40 high with 7/11 padding, 12 above; ribbon 110 = 40 tab row + 70 card (8/11 padding);
 * buttons 24 with a 20 icon, 8 apart, hover and pressed rgba(0,0,0,.08), radius 2; caret 12 wide with a 6x4 triangle;
 * text 12/24 rgba(0,0,0,.88); divider 1x22 (1x52 in the ribbon) rgba(0,0,0,.08) with 8 each side; big buttons 36x48;
 * tabs 12/16, 32 high, active 600 with a 24x2 indicator; menus white, 1px rgba(0,0,0,.12), radius 4, shadow
 * 0 2px 12px 2px rgba(68,73,77,.16), items 12px with 9/16/9/28 padding, hover rgba(51,77,102,.06); status bar 32,
 * white, top rule rgba(0,0,0,.08), text rgba(0,0,0,.64); outline tab rgb(233,235,237) with a right radius of 4.
 */
import { isEmbedMode } from '../../embed-mode';
import { getEditorContext } from '../../agent-plugin/editor-bridge';
import { postAskAssistant, postSaveRequested } from '../../lawseekdog/host';
import { runBuilder } from '../../lawseekdog/builder';
import { COMPACT_ICONS } from '../compact-icons.generated';
import { FONT_FACES } from '../font-faces.generated';
import { installMarkupArea, type MarkupArea, type MarkupControl } from './markup-area';
import { installMarkupRail, type MarkupRailController } from './markup-rail';
import {
  connectorGeometry,
  installHiddenReviewParaMarksGuard,
  installReviewPopoverPolish,
  type ReviewPopoverPolish,
} from './review-polish';

type App = 'DE' | 'SSE' | 'PE';
type Mode = 'minimal' | 'ribbon' | 'hidden';

const STYLE_ID = 'lsd-compact-chrome-css';
const MODE_KEY = 'lsd-compact-toolbar-mode';
const FLAG = '__lsdCompactChrome';

/** A token of a hand-laid layout: a vendor slot id, a divider `|`, or one of the chrome's own controls. */
type Token = string;
/** A ribbon group: one row (big buttons) or two rows of small ones. */
type Group = readonly (readonly Token[])[];

interface Profile {
  readonly minimal: readonly Token[];
  /** 开始 laid out by hand; null builds it from the vendor's home panel too. */
  readonly start: readonly (Group | '|')[] | null;
  /** Ribbon tabs: vendor tab id and label, in order (contextual vendor tabs are added while they are shown). */
  readonly tabs: readonly (readonly [string, string])[];
  readonly contextButtons: readonly string[];
  readonly leftKeep: string | null;
  readonly writing: boolean;
  /** 表格样式 / 表格布局 while the cursor is in a table, built on the vendor's right-panel table settings. */
  readonly tables: boolean;
}

const SERVER_SLOTS = [
  'slot-btn-save',
  'slot-btn-copy',
  'slot-btn-paste',
  'slot-btn-cut',
  'slot-btn-sharing',
  'slot-btn-coauthmode',
  'slot-btn-chat',
  'slot-btn-history',
  'slot-btn-mailrecepients',
  'slot-btn-macros',
  'slot-btn-macro-start',
  'slot-btn-macro-pause',
  'slot-btn-interface-theme',
  'slot-chk-toolbar',
  'slot-chk-statusbar',
  'slot-chk-leftmenu',
  'slot-chk-rightmenu',
];

const PROFILES: Readonly<Record<App, Profile>> = {
  DE: {
    minimal: [
      'MENU',
      '|',
      'slot-btn-undo',
      'slot-btn-redo',
      'slot-btn-copystyle',
      'slot-btn-clearstyle',
      '|',
      'INSERT',
      '|',
      'HEADING',
      'FONT',
      'SIZE',
      'slot-btn-incfont',
      'slot-btn-decfont',
      'slot-btn-bold',
      'slot-btn-italic',
      'slot-btn-underline',
      'slot-btn-strikeout',
      'SUPSUB',
      'slot-btn-highlight',
      'slot-btn-paracolor',
      'slot-btn-fontcolor',
      'FONT-SET',
      '|',
      'slot-btn-markers',
      'slot-btn-numbering',
      'TODO',
      'slot-btn-decoffset',
      'slot-btn-incoffset',
      'ALIGN',
      'slot-btn-linespace',
      'PARA-SET',
      '|',
      'slot-btn-print@打印',
    ],
    start: [
      [
        ['slot-btn-undo', 'slot-btn-redo'],
        ['slot-btn-copystyle', 'slot-btn-clearstyle'],
      ],
      '|',
      [['BIG-INSERT']],
      '|',
      [
        ['FONT', 'SIZE', 'slot-btn-incfont', 'slot-btn-decfont', 'slot-btn-changecase'],
        [
          'slot-btn-bold',
          'slot-btn-italic',
          'slot-btn-underline',
          'slot-btn-strikeout',
          'slot-btn-superscript',
          'slot-btn-subscript',
          'slot-btn-paracolor',
          'slot-btn-fontcolor',
          'slot-btn-highlight',
        ],
      ],
      '|',
      [
        [
          'slot-btn-markers',
          'slot-btn-numbering',
          'slot-btn-multilevels',
          'slot-btn-decoffset',
          'slot-btn-incoffset',
          'slot-btn-linespace',
        ],
        [
          'slot-btn-align-left',
          'slot-btn-align-center',
          'slot-btn-align-right',
          'slot-btn-align-just',
          'slot-btn-hidenchars',
          'slot-btn-borders',
        ],
      ],
      '|',
      [['TILES']],
      '|',
      [['slot-btn-replace'], ['slot-btn-select-all']],
      '|',
      [['slot-btn-print']],
    ],
    tabs: [
      ['home', '开始'],
      ['ins', '插入'],
      ['layout', '页面'],
      ['links', '引用'],
      ['review', '审阅'],
      ['view', '视图'],
    ],
    contextButtons: [
      'id-right-menu-table',
      'id-right-menu-image',
      'id-right-menu-shape',
      'id-right-menu-chart',
      'id-right-menu-textart',
    ],
    leftKeep: 'left-btn-navigation',
    writing: true,
    tables: true,
  },
  SSE: {
    // Compact 简约工具栏 for sheets, in order.
    minimal: [
      'MENU',
      '|',
      'slot-btn-undo',
      'slot-btn-redo',
      'slot-btn-copystyle',
      'slot-btn-clear',
      '|',
      'INSERT',
      '|',
      'FONT',
      'SIZE',
      'BOLD-MORE',
      'slot-btn-fontcolor',
      'slot-btn-fillparag',
      'slot-btn-borders',
      '|',
      'slot-btn-table-tpl',
      'slot-btn-condformat',
      '|',
      'HALIGN',
      'VALIGN',
      'slot-btn-text-orient',
      'slot-btn-wrap',
      'slot-btn-merge',
      '|',
      'slot-btn-currency',
      'slot-btn-percents',
      'slot-btn-comma',
      'slot-btn-digit-dec',
      'slot-btn-digit-inc',
      '|',
      'FILTER',
      'slot-btn-freeze',
      'SORT',
      'slot-btn-formula',
      'DATA',
      '|',
      'slot-btn-print@打印',
    ],
    start: null,
    tabs: [
      ['home', '开始'],
      ['ins', '插入'],
      ['layout', '页面布局'],
      ['formula', '公式'],
      ['data', '数据'],
      ['review', '审阅'],
      ['view', '视图'],
    ],
    contextButtons: [
      'id-right-menu-image',
      'id-right-menu-shape',
      'id-right-menu-chart',
      'id-right-menu-textart',
      'id-right-menu-slicer',
      'id-right-menu-pivot',
    ],
    leftKeep: null,
    writing: false,
    tables: false,
  },
  PE: {
    // Compact 简约工具栏 for slides, in order.
    minimal: [
      'MENU',
      '|',
      'slot-btn-undo',
      'slot-btn-redo',
      'slot-btn-copystyle',
      'slot-btn-clearstyle',
      '|',
      'slot-addslide',
      'INSERT',
      '|',
      'FONT',
      'SIZE',
      'slot-btn-incfont',
      'slot-btn-decfont',
      'slot-btn-bold',
      'slot-btn-italic',
      'slot-btn-underline',
      'slot-btn-strikeout',
      'SUPSUB',
      'slot-btn-highlight',
      'slot-btn-fontcolor',
      '|',
      'slot-btn-markers',
      'slot-btn-numbering',
      'slot-btn-halign',
      'INDENT',
      'slot-btn-linespace',
      'slot-btn-valign',
      'slot-btn-columns',
      '|',
      'slot-btn-arrange-shape',
      'slot-btn-align-shape',
      '|',
      'TRANSITIONS',
      'ANIMATION',
      'SLIDE-SET',
      '|',
      'slot-preview',
      'slot-btn-print@打印',
    ],
    start: null,
    tabs: [
      ['home', '开始'],
      ['ins', '插入'],
      ['design', '美化'],
      ['transit', '切换'],
      ['animate', '动画'],
      ['view', '视图'],
    ],
    contextButtons: [
      'id-right-menu-shape',
      'id-right-menu-image',
      'id-right-menu-table',
      'id-right-menu-chart',
      'id-right-menu-textart',
    ],
    leftKeep: 'left-btn-thumbs',
    writing: false,
    tables: true,
  },
};

/**
 * Compact 表格样式 and 表格布局 tabs. A token is `id[#icon][@caption]`; T-* are the chrome's own table actions; a
 * group with one row has big buttons.
 */
const TABLE_TABS: Readonly<Record<string, readonly (Group | '|')[]>> = {
  'lsw-table-style': [
    [
      ['table-checkbox-header', 'table-checkbox-total', 'table-checkbox-banded'],
      ['table-checkbox-first', 'table-checkbox-last', 'table-checkbox-col-banded'],
    ],
    '|',
    [['table-btn-template#lsw-table-style@表格样式']],
    '|',
    [
      ['table-back-color-btn#lsw-fill@填充', 'T-BORDERS', 'table-border-color-btn#lsw-border-color@边框颜色'],
      ['table-combo-border-size@线宽'],
    ],
  ],
  'lsw-table-layout': [
    [['T-PROPS']],
    '|',
    [['T-DELETE']],
    '|',
    [
      ['T-ROW-ABOVE', 'T-ROW-BELOW'],
      ['T-COL-LEFT', 'T-COL-RIGHT'],
    ],
    '|',
    [['T-MERGE'], ['T-SPLIT']],
    '|',
    [['table-btn-distrub-rows#lsw-rows@平均分布行'], ['table-btn-distrub-cols#lsw-cols@平均分布列']],
    [['table-spin-cell-height@行高'], ['table-spin-cell-width@列宽']],
    '|',
    [
      ['table-checkbox-autofit', 'table-checkbox-repeat-row'],
      ['table-btn-convert-to-text#lsw-text@转换为文本', 'table-btn-add-formula#lsw-formula@公式'],
    ],
  ],
};
/** Big vendor buttons that the minimal row shows by their icon alone. */
const ICON_ONLY = [
  'slot-btn-freeze',
  'slot-btn-formula',
  'slot-btn-condformat',
  'slot-btn-table-tpl',
  'slot-btn-columns',
];
/** Compact labels for the table look checkboxes (the vendor says 标题 / 第一 / 最后). */
const CHECKBOX_LABELS: Readonly<Record<string, string>> = {
  'table-checkbox-header': '标题行',
  'table-checkbox-total': '汇总行',
  'table-checkbox-banded': '镶边行',
  'table-checkbox-first': '首列',
  'table-checkbox-last': '末列',
  'table-checkbox-col-banded': '镶边列',
  'table-checkbox-autofit': '自动调整',
  'table-checkbox-repeat-row': '重复标题行',
};
/** Items offered under 在下方插入, by the vendor's insert captions. */
const INSERT_BELOW = ['图片', '形状', '表格', '文本框', '链接', '书签', '方程式', '符号', '图表'];
const TABLE_TAB_LABELS: readonly (readonly [string, string])[] = [
  ['lsw-table-style', '表格样式'],
  ['lsw-table-layout', '表格布局'],
];

/** Word paragraph styles offered by 样式 and the ribbon tiles: the document's style name and how it is shown. */
const STYLES: readonly {
  readonly name: string;
  readonly label: string;
  readonly size: number;
  readonly weight: number;
}[] = [
  { name: 'Normal', label: '正文', size: 13, weight: 400 },
  { name: 'Heading 1', label: '标题 1', size: 16, weight: 600 },
  { name: 'Heading 2', label: '标题 2', size: 15, weight: 600 },
  { name: 'Heading 3', label: '标题 3', size: 14, weight: 600 },
  { name: 'Heading 4', label: '标题 4', size: 13, weight: 600 },
  { name: 'Heading 5', label: '标题 5', size: 13, weight: 600 },
  { name: 'Heading 6', label: '标题 6', size: 13, weight: 600 },
  { name: 'Title', label: '标题', size: 16, weight: 600 },
  { name: 'Subtitle', label: '副标题', size: 14, weight: 400 },
];

/** Font names as a Chinese lawyer reads them (the document stores the English family name). */
const CHINESE_FONT_NAMES: Readonly<Record<string, string>> = {
  SimSun: '宋体',
  NSimSun: '新宋体',
  SimHei: '黑体',
  KaiTi: '楷体',
  KaiTi_GB2312: '楷体_GB2312',
  FangSong: '仿宋',
  FangSong_GB2312: '仿宋_GB2312',
  'Microsoft YaHei': '微软雅黑',
  DengXian: '等线',
  STSong: '华文宋体',
  STKaiti: '华文楷体',
  STHeiti: '华文黑体',
  STFangsong: '华文仿宋',
  STZhongsong: '华文中宋',
  'PingFang SC': '苹方',
  LiSu: '隶书',
  YouYuan: '幼圆',
  'Noto Sans SC': '思源黑体',
  'Noto Serif SC': '思源宋体',
};
/** The Chinese faces a lawyer looks for first, in the order the font list shows them. */
const FONT_ORDER = [
  'SimSun',
  'SimHei',
  'KaiTi',
  'FangSong',
  'Microsoft YaHei',
  'DengXian',
  'NSimSun',
  'FangSong_GB2312',
  'KaiTi_GB2312',
  'STSong',
  'STZhongsong',
  'STKaiti',
  'STHeiti',
  'STFangsong',
  'LiSu',
  'YouYuan',
  'Noto Serif SC',
  'Noto Sans SC',
];
/** Faces documents name for bullets and symbols, never for text: not "used fonts" a lawyer would pick. */
const SYMBOL_FONTS = /^(Symbol|Wingdings( \d)?|Webdings|MT Extra|Marlett|OpenSymbol)$/i;

const FONT_STACK = '-apple-system, "PingFang SC", "Helvetica Neue", Helvetica, "Microsoft YaHei", sans-serif';
const INK = 'var(--lsw-ink)';
const RULE = 'var(--lsw-rule)';
const LINE = 'var(--lsw-line)';
/**
 * The chrome's colours, light (tokens above) and dark: the vendor marks its dark interface theme with
 * `theme-type-dark` on <body>, so the same chrome turns with it (the document page itself stays light). `--lsw-fg` is
 * the channel every translucent ink and hover is mixed from: black on light, white on dark.
 */
/** The canvas around the page and its scroll bars (painted by the engine, not CSS), light or dark with the interface. */
export function canvasLook(win: Window): { background: string; scroll: Record<string, string> } {
  const dark = !!win.document?.body?.classList.contains('theme-type-dark');
  const [bg, idle, over, active] = dark
    ? ['#1C1D20', '#4a4c52', '#5c5f66', '#6e7178']
    : ['#F3F5F7', '#dcdee2', '#c4c7cc', '#aeb2b8'];
  return {
    background: bg,
    scroll: {
      scrollerColor: idle,
      scrollerHoverColor: over,
      scrollerActiveColor: active,
      scrollBackgroundColor: bg,
      scrollBackgroundColorHover: bg,
      scrollBackgroundColorActive: bg,
      strokeStyleNone: idle,
      strokeStyleOver: over,
      strokeStyleActive: active,
    },
  };
}
const PALETTE_CSS = `
body { --lsw-fg: 0, 0, 0; --lsw-ink: rgba(0, 0, 0, 0.88); --lsw-rule: rgba(0, 0, 0, 0.08); --lsw-line: rgba(0, 0, 0, 0.12); --lsw-bg: rgb(243, 245, 247); --lsw-surface: #fff; --lsw-subtle: rgb(247, 248, 250); --lsw-tab: rgb(233, 235, 237); --lsw-hover: rgba(51, 77, 102, 0.06); --lsw-icon: rgb(70, 77, 90); --lsw-icon-filter: none; }
body.theme-type-dark { --lsw-fg: 255, 255, 255; --lsw-ink: rgba(255, 255, 255, 0.88); --lsw-rule: rgba(255, 255, 255, 0.1); --lsw-line: rgba(255, 255, 255, 0.14); --lsw-bg: #1c1d20; --lsw-surface: #2a2b2f; --lsw-subtle: #26272b; --lsw-tab: #2c2d31; --lsw-hover: rgba(255, 255, 255, 0.08); --lsw-icon: rgb(200, 204, 210); --lsw-icon-filter: invert(1) hue-rotate(180deg); }
`;
const BLUE = '#0d61f2';

const CSS = `
${PALETTE_CSS}body.lsd-compact #toolbar { height: auto !important; min-height: 0 !important; padding: 0 !important; --layout-padding-toolbar: 0 !important; background: var(--lsw-bg) !important; border: 0 !important; }
body.lsd-compact #toolbar > .toolbar { position: fixed !important; left: -40000px !important; top: 0 !important; width: 2800px !important; visibility: visible !important; }
/* Every vendor panel stays displayed off screen: a menu opened from a hidden panel would not show. */
body.lsd-compact #toolbar > .toolbar section.panel { display: flex !important; }
#lsw { font-family: ${FONT_STACK}; color: ${INK}; background: var(--lsw-bg); padding: 0 8px; user-select: none; -webkit-font-smoothing: antialiased; }
#lsw * { box-sizing: border-box; }
#lsw[data-mode="hidden"] { display: none; }
#lsw .lsw-card { background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 8px; box-shadow: rgba(0, 0, 0, 0.08) 0 1px 4px 0; }
#lsw .lsw-minimal { padding-top: 12px; }
#lsw .lsw-minimal > .lsw-card { height: 40px; padding: 7px 11px; display: flex; align-items: center; }
#lsw .lsw-row { display: flex; align-items: center; height: 24px; min-width: 0; }
#lsw .lsw-row.lsw-grow { flex: 1 1 auto; overflow: hidden; }
#lsw .lsw-right { display: flex; align-items: center; gap: 8px; height: 24px; margin-left: 12px; flex: 0 0 auto; }
#lsw .lsw-div { flex: 0 0 auto; width: 1px; height: 22px; background: ${RULE}; margin: 0 8px; }
#lsw .lsw-ribbon .lsw-div { height: 52px; }
#lsw .lsw-ribbon { height: 110px; display: flex; flex-direction: column; }
#lsw .lsw-tabs { height: 40px; display: flex; align-items: center; }
#lsw .lsw-tablist { display: flex; height: 32px; position: relative; margin: 0; padding: 0; list-style: none; }
#lsw .lsw-tab { display: flex; align-items: center; height: 32px; margin: 0 6px; padding: 0 4px; font-size: 12px; line-height: 16px; cursor: pointer; position: relative; white-space: nowrap; }
#lsw .lsw-tab:first-child { margin-left: 0; }
#lsw .lsw-tab[aria-selected="true"] { font-weight: 600; }
#lsw .lsw-tab[aria-selected="true"]::after { content: ""; position: absolute; left: 50%; bottom: 0; width: 24px; height: 2px; margin-left: -12px; background: ${BLUE}; }
#lsw .lsw-tab:not([aria-selected="true"]):hover::after { content: ""; position: absolute; left: 50%; bottom: 0; width: 24px; height: 2px; margin-left: -12px; background: ${RULE}; }
#lsw .lsw-ribbon > .lsw-card { height: 70px; padding: 8px 11px; display: flex; align-items: center; }
#lsw .lsw-panel { display: none; align-items: center; height: 52px; flex: 1 1 auto; min-width: 0; overflow: hidden; }
#lsw .lsw-panel[data-active="true"] { display: flex; }
#lsw .lsw-group { display: flex; flex-direction: column; justify-content: center; gap: 4px; flex: 0 0 auto; margin: 0 4px; }
#lsw .lsw-panel > .lsw-group:first-child { margin-left: 0; }
#lsw .lsw-group > .lsw-row { gap: 8px; }
#lsw .lsw-minimal .lsw-row.lsw-grow { gap: 8px; }
#lsw .lsw-minimal .lsw-row.lsw-grow > .lsw-div { margin: 0 4px; }

.lsw-btn { position: relative; display: inline-flex; align-items: center; flex: 0 0 auto; height: 24px; min-width: 24px; border-radius: 2px; cursor: pointer; color: ${INK}; font-size: 12px; line-height: 24px; white-space: nowrap; }
.lsw-btn:hover, .lsw-btn[data-open="true"] { background: ${RULE}; }
.lsw-btn[data-on="true"] { background: ${RULE}; }
.lsw-btn[data-off="true"] { opacity: .4; pointer-events: none; }
.lsw-btn .lsw-main { display: inline-flex; align-items: center; height: 24px; border-radius: 2px; min-width: 0; }
.lsw-btn .lsw-ico { width: 24px; height: 24px; padding: 2px; flex: 0 0 auto; display: inline-block; background-repeat: no-repeat; background-position: center; background-size: 20px 20px; }
.lsw-btn .lsw-txt { padding: 0 2px; margin-right: 2px; font-size: 12px; line-height: 24px; overflow: hidden; text-overflow: ellipsis; }
.lsw-btn .lsw-ico + .lsw-txt { padding-left: 0; }
/* The icons are drawn dark grey (and the odd coloured one): on the dark chrome they turn light, keeping their hue. */
.lsw-btn .lsw-ico, .lsw-menu .lsw-item .lsw-ico, #lsw-ai-card .lsw-ai-head .lsw-ico, .lsw-menu .lsw-item.lsw-sub::after, .lsw-font .lsw-font-search::before { filter: var(--lsw-icon-filter); }
.lsw-btn .lsw-caret { width: 12px; height: 24px; padding: 0 3px; display: inline-flex; justify-content: center; border-radius: 2px; flex: 0 0 auto; }
.lsw-btn .lsw-caret::before { content: ""; width: 6px; height: 4px; margin-top: 10px; background: var(--lsw-icon); clip-path: polygon(0 0, 100% 0, 50% 100%); }
.lsw-btn.lsw-split:hover { background: transparent; }
.lsw-btn.lsw-split .lsw-main:hover, .lsw-btn.lsw-split .lsw-caret:hover, .lsw-btn.lsw-split[data-open="true"] .lsw-caret { background: ${RULE}; }
.lsw-btn.lsw-split[data-open="true"] { background: transparent; }
.lsw-btn.lsw-split[data-on="true"] { background: transparent; }
.lsw-btn.lsw-split[data-on="true"] .lsw-main { background: ${RULE}; }
.lsw-btn .lsw-bar { position: absolute; left: 6px; bottom: 3px; width: 12px; height: 2px; border-radius: 1px; }
.lsw-btn.lsw-field { justify-content: space-between; padding-left: 4px; }
.lsw-ribbon .lsw-btn.lsw-field { border: 1px solid ${LINE}; }
.lsw-ribbon .lsw-btn.lsw-field:hover { background: transparent; border-color: rgba(var(--lsw-fg), 0.24); }
.lsw-btn.lsw-field .lsw-txt { flex: 1 1 auto; margin-right: 0; }
.lsw-btn.lsw-big { flex-direction: column; height: 48px; min-width: 36px; padding: 0 2px; }
.lsw-btn.lsw-big .lsw-main { flex-direction: column; height: 48px; }
.lsw-btn.lsw-big .lsw-txt { height: 16px; line-height: 16px; margin: 6px 0 2px; padding: 0 2px; display: inline-flex; align-items: center; overflow: visible; }
.lsw-btn.lsw-big .lsw-txt .lsw-caret { height: 16px; width: 12px; }
.lsw-btn.lsw-big .lsw-txt .lsw-caret::before { margin-top: 6px; }
.lsw-native { display: inline-flex; align-items: center; flex: 0 0 auto; font-size: 12px; }
.lsw-native .btn-toolbar, .lsw-native label, .lsw-native input { font-size: 12px !important; font-family: ${FONT_STACK} !important; }
#lsw .lsw-tiles { display: flex; height: 48px; padding: 0 1px; background: var(--lsw-bg); border-radius: 4px; align-items: center; }
#lsw .lsw-tile { width: 68px; height: 46px; display: flex; align-items: center; justify-content: center; border-radius: 4px; cursor: pointer; color: ${INK}; border: 1px solid transparent; white-space: nowrap; }
#lsw .lsw-tile:hover { background: rgba(var(--lsw-fg), 0.04); }
#lsw .lsw-tile[data-on="true"] { background: var(--lsw-surface); border-color: ${LINE}; }
#lsw .lsw-tiles .lsw-btn { height: 46px; }
#lsw .lsw-tiles .lsw-btn .lsw-caret { height: 46px; }
#lsw .lsw-tiles .lsw-btn .lsw-caret::before { margin-top: 21px; }

.lsw-menu { position: fixed; z-index: 2147483000; min-width: 160px; background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 4px; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16); padding: 8px 0; font-family: ${FONT_STACK}; color: ${INK}; max-height: calc(100vh - 16px); overflow: hidden auto; }
.lsw-menu .lsw-item { position: relative; display: flex; align-items: center; height: 12px; padding: 9px 16px 9px 28px; box-sizing: content-box; font-size: 12px; line-height: 12px; white-space: nowrap; cursor: pointer; }
.lsw-menu.lsw-plain .lsw-item { padding-left: 16px; }
.lsw-menu .lsw-item:hover, .lsw-menu .lsw-item[data-open="true"] { background: var(--lsw-hover); }
.lsw-menu .lsw-item[data-on="true"]::before { content: ""; position: absolute; left: 8px; top: 50%; width: 16px; height: 16px; transform: translateY(-50%); background: no-repeat center / 12px url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 12'%3E%3Cpath d='M2 6.2l2.6 2.6L10 3.4' fill='none' stroke='%230d61f2' stroke-width='1.5'/%3E%3C/svg%3E"); }
.lsw-menu .lsw-item .lsw-ico { width: 20px; height: 20px; margin: -4px 8px -4px 0; background-repeat: no-repeat; background-position: center; background-size: 20px 20px; flex: 0 0 auto; }
.lsw-menu .lsw-item .lsw-key { margin-left: auto; padding-left: 24px; color: rgba(var(--lsw-fg), 0.4); }
.lsw-menu .lsw-item.lsw-sub::after { content: ""; margin-left: auto; padding-left: 16px; width: 4px; height: 6px; background: no-repeat right center / 4px 6px url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='4' height='6'%3E%3Cpath d='M0 0l4 3-4 3z' fill='%23464d5a'/%3E%3C/svg%3E"); }
.lsw-menu hr { border: 0; border-top: 1px solid ${RULE}; margin: 4px 0; }
.lsw-pop { position: fixed; z-index: 2147483000; background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 8px; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16); padding: 7px 11px; display: flex; align-items: center; gap: 8px; font-family: ${FONT_STACK}; }
.lsw-pop .lsw-div { width: 1px; height: 22px; background: ${RULE}; }
.lsw-pop .lsw-group { display: flex; flex-direction: column; gap: 4px; }
.lsw-pop .lsw-group > .lsw-row { display: flex; align-items: center; gap: 8px; height: auto; min-height: 24px; }
.lsw-pop { align-items: center; }
.lsw-pop .lsw-group { justify-content: center; }
.lsw-pop .lsw-div { height: 40px; }
.lsw-pop .lsw-tiles { display: flex; }

/* 字体: compact font list -- a note on missing fonts, search, the document's fonts, then every font, as text. */
.lsw-font { position: fixed; z-index: 2147483000; width: 240px; background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 6px; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16); font-family: ${FONT_STACK}; color: ${INK}; display: flex; flex-direction: column; overflow: hidden; }
.lsw-font .lsw-font-note { display: flex; align-items: center; gap: 6px; height: 36px; padding: 0 12px; background: rgba(13, 97, 242, 0.06); font-size: 12px; color: rgba(var(--lsw-fg), 0.65); flex: 0 0 auto; }
.lsw-font .lsw-font-note::before { content: ""; width: 14px; height: 14px; flex: 0 0 auto; background: no-repeat center / 14px url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 14 14'%3E%3Ccircle cx='7' cy='7' r='7' fill='%230d61f2'/%3E%3Cpath d='M7 6v4' stroke='%23fff' stroke-width='1.4' stroke-linecap='round'/%3E%3Ccircle cx='7' cy='4' r='.9' fill='%23fff'/%3E%3C/svg%3E"); }
.lsw-font .lsw-font-note a { margin-left: auto; color: ${BLUE}; cursor: pointer; text-decoration: none; }
.lsw-font .lsw-font-search { margin: 10px 12px 4px; height: 32px; display: flex; align-items: center; gap: 6px; padding: 0 10px; border: 1px solid ${LINE}; border-radius: 6px; flex: 0 0 auto; }
.lsw-font .lsw-font-search:focus-within { border-color: ${BLUE}; }
.lsw-font .lsw-font-search::before { content: ""; width: 14px; height: 14px; flex: 0 0 auto; background: no-repeat center / 14px url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 14 14'%3E%3Ccircle cx='6' cy='6' r='4.3' fill='none' stroke='%23464d5a' stroke-width='1.2'/%3E%3Cpath d='M9.3 9.3 12.5 12.5' stroke='%23464d5a' stroke-width='1.2' stroke-linecap='round'/%3E%3C/svg%3E"); }
.lsw-font .lsw-font-search input { flex: 1 1 auto; min-width: 0; border: 0; outline: 0; background: transparent; font: 13px/20px ${FONT_STACK}; color: ${INK}; padding: 0; }
.lsw-font .lsw-font-list { overflow: hidden auto; padding: 0 0 6px; overscroll-behavior: contain; }
.lsw-font .lsw-font-head { padding: 10px 12px 4px; font-size: 12px; line-height: 16px; color: rgba(var(--lsw-fg), 0.45); }
.lsw-font .lsw-font-row { position: relative; height: 32px; padding: 0 12px 0 32px; font-size: 13px; line-height: 32px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; cursor: pointer; }
.lsw-font .lsw-font-row:hover, .lsw-font .lsw-font-row[data-active="true"] { background: var(--lsw-hover); }
.lsw-font .lsw-font-row[data-on="true"]::before { content: ""; position: absolute; left: 10px; top: 8px; width: 16px; height: 16px; background: no-repeat center / 12px url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 12'%3E%3Cpath d='M2 6.2l2.6 2.6L10 3.4' fill='none' stroke='%230d61f2' stroke-width='1.5'/%3E%3C/svg%3E"); }
.lsw-font .lsw-font-empty { padding: 16px 12px; font-size: 12px; color: rgba(var(--lsw-fg), 0.45); text-align: center; }
.lsw-dialog-mask { position: fixed; inset: 0; z-index: 2147483200; background: rgba(0, 0, 0, 0.32); display: flex; align-items: center; justify-content: center; }
.lsw-dialog { width: 400px; max-width: calc(100vw - 32px); max-height: calc(100vh - 32px); display: flex; flex-direction: column; background: var(--lsw-surface); border-radius: 8px; box-shadow: 0 6px 24px rgba(0, 0, 0, 0.16); font-family: ${FONT_STACK}; color: ${INK}; }
.lsw-dialog .lsw-dialog-title { display: flex; align-items: center; height: 52px; padding: 0 16px 0 20px; font-size: 15px; font-weight: 600; flex: 0 0 auto; }
.lsw-dialog .lsw-dialog-x { margin-left: auto; width: 24px; height: 24px; border: 0; border-radius: 4px; background: transparent no-repeat center / 12px url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 12'%3E%3Cpath d='M2 2l8 8M10 2l-8 8' stroke='%23464d5a' stroke-width='1.3' stroke-linecap='round'/%3E%3C/svg%3E"); cursor: pointer; }
.lsw-dialog .lsw-dialog-x:hover { background-color: var(--lsw-hover); }
.lsw-dialog .lsw-dialog-body { padding: 0 20px; overflow: auto; }
.lsw-dialog table { width: 100%; border-collapse: collapse; font-size: 13px; line-height: 20px; }
.lsw-dialog th { text-align: left; font-weight: 400; color: rgba(var(--lsw-fg), 0.45); font-size: 12px; padding: 8px 12px; background: var(--lsw-subtle); }
.lsw-dialog td { padding: 8px 12px; border-bottom: 1px solid ${RULE}; }
.lsw-dialog .lsw-dialog-foot { display: flex; justify-content: flex-end; padding: 16px 20px; flex: 0 0 auto; }
.lsw-dialog .lsw-dialog-ok { height: 32px; min-width: 72px; padding: 0 16px; border: 0; border-radius: 6px; background: ${BLUE}; color: #fff; font: 13px/32px ${FONT_STACK}; cursor: pointer; }

/* The vendor's own menus, dialogs and context menu, styled for compact chrome. */
body.lsd-compact .dropdown-menu { border: 1px solid ${LINE} !important; border-radius: 4px !important; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16) !important; padding: 8px 0 !important; background: var(--lsw-surface) !important; font-family: ${FONT_STACK} !important; }
body.lsd-compact .dropdown-menu > li > a { font-size: 12px !important; line-height: 16px !important; padding: 7px 16px 7px 28px !important; color: ${INK} !important; }
body.lsd-compact .dropdown-menu > li > a:hover, body.lsd-compact .dropdown-menu > li > a:focus, body.lsd-compact .dropdown-menu > li.over > a { background: var(--lsw-hover) !important; color: ${INK} !important; }
body.lsd-compact .dropdown-menu > li.divider { background: ${RULE} !important; margin: 4px 0 !important; }
body.lsd-compact .asc-window { border-radius: 8px !important; border: 1px solid ${LINE} !important; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16) !important; font-family: ${FONT_STACK} !important; }
body.lsd-compact .asc-window .header { background: var(--lsw-surface) !important; border-bottom: 1px solid ${RULE} !important; border-radius: 8px 8px 0 0 !important; font-size: 14px !important; font-weight: 600 !important; color: ${INK} !important; }
body.lsd-compact .asc-window .btn.primary { background: ${BLUE} !important; border-color: ${BLUE} !important; color: #fff !important; }
body.lsd-compact .asc-window .btn { border-radius: 4px !important; font-family: ${FONT_STACK} !important; }
body.lsd-compact .asc-window .body, body.lsd-compact .asc-window .box { font-family: ${FONT_STACK} !important; color: ${INK}; }
body.lsd-compact .asc-window label, body.lsd-compact .asc-window .input-label, body.lsd-compact .asc-window .settings-panel label { font-size: 12px !important; color: ${INK} !important; }
body.lsd-compact .asc-window .form-control, body.lsd-compact .asc-window input[type="text"] { height: 24px !important; border: 1px solid ${LINE} !important; border-radius: 2px !important; box-shadow: none !important; font-size: 12px !important; }
body.lsd-compact .asc-window .form-control:focus, body.lsd-compact .asc-window input[type="text"]:focus { border-color: ${BLUE} !important; }
body.lsd-compact .asc-window .footer .btn, body.lsd-compact .asc-window .footer button { height: 28px !important; min-width: 72px; font-size: 12px !important; border-radius: 4px !important; }
body.lsd-compact .asc-window .footer .btn:not(.primary) { background: var(--lsw-surface) !important; border: 1px solid ${LINE} !important; color: ${INK} !important; }
body.lsd-compact .asc-window .tool.close { opacity: .64; }
body.lsd-compact .tooltip .tooltip-inner { font-family: ${FONT_STACK}; font-size: 12px; border-radius: 4px; }

/* Status bar: 32 high, white, a hairline on top; pages, words and zoom. */
body.lsd-compact #statusbar { height: 32px !important; background: var(--lsw-surface) !important; border-top: 1px solid ${RULE} !important; font-family: ${FONT_STACK} !important; }
body.lsd-compact #statusbar, body.lsd-compact #statusbar label, body.lsd-compact #statusbar .label, body.lsd-compact #statusbar button { color: rgba(var(--lsw-fg), 0.64) !important; font-size: 12px !important; }
body.lsd-compact #statusbar .separator, body.lsd-compact [data-layout-name="statusBar-textLang"], body.lsd-compact [data-layout-name="statusBar-docLang"],
body.lsd-compact [data-layout-name="statusBar-actionStatus"], body.lsd-compact #label-action,
body.lsd-compact #btn-doc-spell, body.lsd-compact #btn-doc-lang, body.lsd-compact #btn-cnt-lang, body.lsd-compact #status-btn-select-tool,
body.lsd-compact #status-btn-hand-tool { display: none !important; }
body.lsd-compact #statusbar .btn-toolbar:hover { background: rgba(var(--lsw-fg), 0.04) !important; }
body.lsd-compact #box-doc-name, body.lsd-compact [data-layout-name="header-editMode"] { display: none !important; }
body.lsd-compact #about-menu-panel { left: 0 !important; padding-right: 0 !important; z-index: 2147482900 !important; background: var(--lsw-surface) !important; color: ${INK} !important; font-family: ${FONT_STACK} !important; overflow: auto !important; }
body.lsd-compact #about-menu-panel #oo-source-notice { max-width: 680px; margin: 16px auto 0; padding: 16px 24px !important; border-top: 1px solid ${RULE}; text-align: center; }
body.lsd-compact #about-menu-panel a { color: ${BLUE} !important; }
body.lsd-compact.lsd-compact-about-open #lsw-outline, body.lsd-compact.lsd-compact-about-open #lsw-thumbs-tab, body.lsd-compact.lsd-compact-about-open #lsw-left-collapse { display: none !important; }
#lsw-about-close { position: absolute; top: 14px; right: 16px; z-index: 10; height: 28px; padding: 0 12px; border: 1px solid ${LINE}; border-radius: 6px; background: var(--lsw-surface); color: ${INK}; font: 12px/26px ${FONT_STACK}; cursor: pointer; }
#lsw-about-close:hover { background: var(--lsw-hover); }
#lsw-about-btn { display: inline-flex; align-items: center; height: 22px; margin-left: 8px; padding: 0 6px; border: 0; border-radius: 4px; background: transparent; color: rgba(var(--lsw-fg), 0.56) !important; font: 12px/22px ${FONT_STACK}; cursor: pointer; white-space: nowrap; flex: 0 0 auto; }
#lsw-about-btn:hover { background: var(--lsw-hover); color: ${INK} !important; }

/* Side panels: unified chrome across Word/Slides/Sheets without a dedicated 40px left icon column. */
body.lsd-compact #left-menu .tool-menu-btns { position: fixed !important; left: -40000px !important; top: 0 !important; width: 40px !important; border: 0 !important; }
body.lsd-compact #left-menu .left-panel { padding: 6px 4px 8px 8px !important; --layout-padding-left-panel: 6px 4px 8px 8px !important; border-right: 0 none !important; background: var(--lsw-bg) !important; }
body.lsd-compact #left-panel-history { left: 0 !important; padding-left: 0 !important; }
body.lsd-compact:not(.lsd-compact-left-panel-open) #left-menu { width: 0 !important; min-width: 0 !important; border: 0 !important; overflow: hidden !important; }
body.lsd-compact:not(.lsd-compact-left-panel-open) #left-menu + .layout-resizer { display: none !important; }
body.lsd-compact #left-panel-navigation, body.lsd-compact #left-panel-search, body.lsd-compact #left-panel-comments, body.lsd-compact #left-panel-thumbnails, body.lsd-compact #left-panel-spellcheck { font-family: ${FONT_STACK}; }
body.lsd-compact #navigation-box #navigation-header { display: flex; align-items: center; gap: 4px; height: 40px !important; padding: 8px 10px 8px 14px !important; box-sizing: border-box; border-bottom: 1px solid ${RULE} !important; }
body.lsd-compact #navigation-box #navigation-header label { margin: 0 !important; flex: 1 1 auto; min-width: 0; font-size: 13px !important; font-weight: 600 !important; color: ${INK} !important; }
body.lsd-compact #navigation-box #navigation-header #navigation-btn-settings { order: 1; float: none !important; }
body.lsd-compact #navigation-box #navigation-header #navigation-btn-close { order: 2; float: none !important; margin-left: 2px !important; }
body.lsd-compact #navigation-box #navigation-list { top: 0 !important; padding-top: 40px !important; box-sizing: border-box !important; }
body.lsd-compact #navigation-box #navigation-list .treeview { padding: 6px 12px 12px 6px !important; box-sizing: border-box !important; font-family: ${FONT_STACK} !important; }
body.lsd-compact #navigation-box #navigation-list .treeview > .item { position: relative !important; border-radius: 6px !important; margin: 1px 0 !important; transition: background-color 120ms ease, color 120ms ease; }
body.lsd-compact #navigation-box #navigation-list .treeview > .item:hover,
body.lsd-compact #navigation-box #navigation-list .treeview > .item.over { background-color: var(--lsw-hover) !important; }
body.lsd-compact #navigation-box #navigation-list .treeview > .item.selected { background-color: rgba(13, 97, 242, 0.09) !important; color: ${BLUE} !important; }
body.lsd-compact #navigation-box #navigation-list .treeview > .item.selected .name,
body.lsd-compact #navigation-box #navigation-list .treeview > .item.selected .name.not-header { color: ${BLUE} !important; font-weight: 500 !important; }
body.lsd-compact #navigation-box #navigation-list .treeview .tree-item { min-height: 30px !important; padding-right: 10px !important; box-sizing: border-box !important; }
body.lsd-compact #navigation-box #navigation-list .treeview .tree-caret { top: 3px !important; opacity: 0.65; }
body.lsd-compact #navigation-box #navigation-list .treeview .tree-item .name { padding: 5px 0 !important; font-family: ${FONT_STACK} !important; font-size: 13px !important; line-height: 1.45 !important; letter-spacing: 0.01em; color: rgba(var(--lsw-fg), 0.78); }
body.lsd-compact #navigation-box #navigation-list .treeview .tree-item[style*="padding-left: 24px"] .name:not(.not-header) { font-weight: 500; color: ${INK}; }
body.lsd-compact #navigation-box #navigation-list.small .treeview .tree-item .name { font-size: 12px !important; }
body.lsd-compact #navigation-box #navigation-list.large .treeview .tree-item .name { font-size: 14px !important; }
body.lsd-compact #navigation-box #navigation-list .name.not-header { font-style: normal !important; font-size: 12px !important; font-weight: 400 !important; color: rgba(var(--lsw-fg), 0.5) !important; }
.lsw-edge-tab { position: fixed; left: 0; top: 50%; transform: translateY(-50%); z-index: 2147482000; display: flex; align-items: center; justify-content: center; width: 26px; min-height: 56px; padding: 10px 4px; box-sizing: border-box; background: var(--lsw-tab); border: 1px solid ${RULE}; border-left: 0; border-radius: 0 6px 6px 0; color: rgba(var(--lsw-fg), 0.56); font: 500 12px/16px ${FONT_STACK}; writing-mode: vertical-rl; text-orientation: upright; letter-spacing: 2px; cursor: pointer; user-select: none; box-shadow: 0 1px 3px rgba(0, 0, 0, 0.06); transition: background-color 140ms ease, border-color 140ms ease, color 140ms ease, box-shadow 140ms ease; }
.lsw-edge-tab:hover { background: var(--lsw-surface); border-color: ${LINE}; color: ${INK}; box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1); }
.lsw-edge-tab:focus-visible { outline: 2px solid ${BLUE}; outline-offset: -2px; }
body.lsd-compact.lsd-compact-outline-open #lsw-outline, body.lsd-compact.lsd-compact-left-panel-open #lsw-outline { display: none; }
body.lsd-compact.lsd-compact-thumbs-open #lsw-thumbs-tab, body.lsd-compact.lsd-compact-left-panel-open #lsw-thumbs-tab { display: none; }
#lsw-left-collapse { position: fixed; left: 0; top: 50%; transform: translateY(-50%); z-index: 2147482000; display: none; align-items: center; justify-content: center; width: 16px; height: 48px; padding: 0; box-sizing: border-box; background: var(--lsw-surface); border: 1px solid ${RULE}; border-left: 0; border-radius: 0 6px 6px 0; color: rgba(var(--lsw-fg), 0.48); cursor: pointer; user-select: none; box-shadow: 1px 1px 4px rgba(0, 0, 0, 0.06); transition: background-color 140ms ease, border-color 140ms ease, color 140ms ease, width 140ms ease; }
#lsw-left-collapse:hover { width: 20px; border-color: ${LINE}; color: ${INK}; }
#lsw-left-collapse:focus-visible { outline: 2px solid ${BLUE}; outline-offset: -2px; }
#lsw-left-collapse svg { width: 12px; height: 12px; pointer-events: none; }
#lsw-show { display: none; position: fixed; top: 8px; right: 12px; z-index: 2147483000; height: 24px; padding: 0 8px; border: 1px solid ${LINE}; background: var(--lsw-surface); border-radius: 4px; color: ${INK}; font: 12px/22px ${FONT_STACK}; cursor: pointer; box-shadow: rgba(0, 0, 0, 0.08) 0 1px 4px 0; }
body.lsd-compact.lsd-compact-hidden #lsw-show { display: block; }
body.lsd-compact.lsd-compact-readonly #lsw-show { display: none; }

#lsw-ai-card { position: fixed; z-index: 2147483100; display: none; width: 420px; padding: 12px; background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 8px; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16); font-family: ${FONT_STACK}; color: ${INK}; box-sizing: border-box; }
#lsw-ai-card .lsw-ai-head { display: flex; align-items: center; gap: 6px; font-size: 12px; font-weight: 600; line-height: 20px; margin-bottom: 8px; }
#lsw-ai-card .lsw-ai-head .lsw-ico { width: 16px; height: 16px; background: no-repeat center / 16px 16px; }
#lsw-ai-card .lsw-ai-title { flex: 0 0 auto; white-space: nowrap; }
#lsw-ai-card .lsw-ai-quote { font-weight: 400; color: rgba(var(--lsw-fg), 0.4); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; min-width: 0; }
#lsw-ai-card .lsw-ai-line { display: flex; align-items: center; gap: 8px; height: 32px; padding: 0 4px 0 10px; border: 1px solid ${LINE}; border-radius: 6px; }
#lsw-ai-card .lsw-ai-line:focus-within { border-color: ${BLUE}; }
#lsw-ai-card input { flex: 1 1 auto; min-width: 0; border: 0; outline: 0; font: 12px/20px ${FONT_STACK}; color: ${INK}; background: transparent; }
#lsw-ai-card .lsw-ai-send { width: 24px; height: 24px; border: 0; border-radius: 12px; background: ${BLUE} no-repeat center / 14px 14px url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 14 14'%3E%3Cpath d='M7 11.5V3M3.5 6.5 7 3l3.5 3.5' fill='none' stroke='%23fff' stroke-width='1.6' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E"); cursor: pointer; }
#lsw-ai-card .lsw-ai-send[disabled] { background-color: rgba(var(--lsw-fg), 0.16); cursor: default; }
#lsw-ai-card .lsw-ai-chips { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; }
#lsw-ai-card .lsw-ai-chip { height: 24px; padding: 0 10px; border: 1px solid ${LINE}; border-radius: 12px; background: var(--lsw-surface); font: 12px/22px ${FONT_STACK}; color: ${INK}; cursor: pointer; }
#lsw-ai-card .lsw-ai-chip:hover { background: var(--lsw-hover); }
#lsw-handle { position: fixed; z-index: 2147482500; display: none; width: 20px; height: 24px; border-radius: 4px; cursor: pointer; background: no-repeat center / 16px 16px; opacity: .55; }
#lsw-handle:hover, #lsw-handle[data-open="true"] { background-color: rgba(var(--lsw-fg), 0.06); opacity: 1; }
#lsw-comment { position: fixed; z-index: 2147482500; display: none; width: 24px; height: 24px; border-radius: 4px; cursor: pointer; background: no-repeat center / 16px 16px; opacity: .55; }
#lsw-comment:hover { background-color: rgba(var(--lsw-fg), 0.06); opacity: 1; }
#lsw-para-shade { position: fixed; z-index: 2147482400; display: none; pointer-events: none; background: rgba(var(--lsw-fg), 0.04); border-radius: 4px; }
.lsw-menu.lsw-block-menu { width: 198px; min-width: 0; }
.lsw-menu .lsw-menu-title { padding: 2px 16px 6px; font-size: 12px; line-height: 16px; color: rgba(var(--lsw-fg), 0.4); }
.lsw-menu .lsw-grid { display: grid; grid-template-columns: repeat(5, 28px); gap: 4px 6px; padding: 0 16px 4px; }
.lsw-menu .lsw-cell { width: 28px; height: 28px; border-radius: 2px; cursor: pointer; background: no-repeat center / 20px 20px; }
.lsw-menu .lsw-cell:hover { background-color: var(--lsw-hover); }
.lsw-menu .lsw-cell[data-on="true"] { background-color: rgba(var(--lsw-fg), 0.08); }
.lsw-labeled { display: inline-flex; align-items: center; gap: 6px; flex: 0 0 auto; font-size: 12px; line-height: 24px; }
.lsw-labeled .lsw-label { color: ${INK}; white-space: nowrap; }
.lsw-native .spinner, .lsw-native .spinner input { height: 24px !important; }
.lsw-native .checkbox-indeterminate { display: inline-flex; align-items: center; gap: 4px; margin: 0 4px 0 0; font-size: 12px; }

/* The comment card: compact card look; stands strictly right of the A4 page in the scrollable markup area. */
body.lsd-compact .asc-window.lsw-beside { width: var(--lsw-card) !important; }
body.lsd-compact .asc-window.lsw-beside #id-popover { border-radius: 6px !important; border: 1px solid ${LINE} !important; border-left: 2.5px solid var(--lsw-card-accent, ${LINE}) !important; box-shadow: 0 1px 6px rgba(15, 23, 42, 0.08) !important; }
body.lsd-compact .asc-window.lsw-beside .user-comment-item { padding: 8px 12px !important; }
body.lsd-compact .asc-window.lsw-beside .user-info { padding-right: 0 !important; }
body.lsd-compact .asc-window.lsw-beside .user-info > .color { display: none !important; }
body.lsd-compact .asc-window.lsw-beside .user-info .user-name { margin-right: 44px !important; }
body.lsd-compact .asc-window.lsw-beside .btn.normal { min-width: 0 !important; width: 58px !important; margin: 0 !important; }
body.lsd-compact .asc-window.lsw-beside .btn.normal + .btn.normal { margin-left: 6px !important; }
body.lsd-compact .asc-window.lsw-offscreen { pointer-events: none !important; }
#lsw-markup-connector { position: absolute; pointer-events: none; z-index: 9; overflow: hidden; display: none; }
#lsw-markup-rail-svg { position: absolute; pointer-events: none; z-index: 9; overflow: hidden; display: none; }
#lsw-markup-rail { position: absolute; pointer-events: none; z-index: 10; overflow: hidden; display: none; font-family: ${FONT_STACK}; }
#lsw-markup-rail .lsw-rail-card { position: absolute; pointer-events: auto; background: var(--lsw-surface); border: 1px solid ${LINE}; border-left: 2.5px solid var(--lsw-rail-accent, ${LINE}); border-radius: 6px; padding: 7px 9px; box-shadow: 0 1px 4px rgba(15, 23, 42, 0.06); cursor: pointer; transition: border-color 120ms ease, box-shadow 120ms ease; color: ${INK}; box-sizing: border-box; }
#lsw-markup-rail .lsw-rail-card:hover { box-shadow: 0 3px 10px rgba(15, 23, 42, 0.11); }
#lsw-markup-rail .lsw-rail-card.is-active { border-color: rgba(37, 99, 235, 0.45); border-left-color: ${BLUE}; box-shadow: 0 4px 12px rgba(37, 99, 235, 0.14); }
#lsw-markup-rail .lsw-rail-head { display: flex; align-items: center; justify-content: space-between; gap: 6px; margin-bottom: 4px; }
#lsw-markup-rail .lsw-rail-who { display: flex; align-items: center; gap: 6px; min-width: 0; }
#lsw-markup-rail .lsw-rail-avatar { width: 18px; height: 18px; border-radius: 999px; background: rgba(13, 97, 242, 0.12); color: ${BLUE}; font-size: 10px; font-weight: 600; display: inline-flex; align-items: center; justify-content: center; flex: 0 0 auto; }
#lsw-markup-rail .lsw-rail-meta { display: flex; align-items: baseline; gap: 5px; min-width: 0; }
#lsw-markup-rail .lsw-rail-author { font-size: 11px; font-weight: 600; color: ${INK}; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 96px; }
#lsw-markup-rail .lsw-rail-time { font-size: 10px; color: rgba(var(--lsw-fg), 0.45); white-space: nowrap; flex: 0 0 auto; }
#lsw-markup-rail .lsw-rail-actions { display: inline-flex; align-items: center; gap: 2px; flex: 0 0 auto; }
#lsw-markup-rail .lsw-rail-btn { width: 20px; height: 20px; border: 0; border-radius: 4px; background: transparent; color: rgba(var(--lsw-fg), 0.56); font-size: 12px; line-height: 20px; padding: 0; cursor: pointer; display: inline-flex; align-items: center; justify-content: center; }
#lsw-markup-rail .lsw-rail-btn:hover { background: var(--lsw-hover); }
#lsw-markup-rail .lsw-rail-btn.is-accept:hover { color: #047857; background: rgba(4, 120, 87, 0.1); }
#lsw-markup-rail .lsw-rail-btn.is-reject:hover { color: #b91c1c; background: rgba(185, 28, 28, 0.1); }
#lsw-markup-rail .lsw-rail-btn:focus-visible { outline: 2px solid ${BLUE}; outline-offset: -1px; }
#lsw-markup-rail .lsw-rail-body { font-size: 11.5px; line-height: 1.45; color: rgba(var(--lsw-fg), 0.78); display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; word-break: break-all; }
#lsw-markup-rail .lsw-rail-kind { font-weight: 600; color: var(--lsw-rail-accent, ${INK}); }
body.lsd-compact.lsw-rail-active .asc-window.lsw-beside:not(:focus-within) { display: none !important; }
body.lsd-compact.lsw-rail-active #lsw-markup-connector { display: none !important; }
body.lsd-compact #id-popover { border-radius: 8px !important; border: 1px solid ${LINE} !important; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16) !important; background: var(--lsw-surface) !important; font-family: ${FONT_STACK} !important; }
body.lsd-compact #id-popover .arrow { display: none !important; }
body.lsd-compact #id-popover textarea { border: 1px solid ${LINE} !important; border-radius: 4px !important; font: 12px/18px ${FONT_STACK} !important; color: ${INK} !important; padding: 6px 8px !important; box-shadow: none !important; }
body.lsd-compact #id-popover textarea:focus { border-color: ${BLUE} !important; }
body.lsd-compact #id-popover .btn { height: 28px !important; min-width: 64px; border-radius: 4px !important; font: 12px/26px ${FONT_STACK} !important; }
body.lsd-compact #id-popover .btn.primary, body.lsd-compact #id-popover .btn.btn-text-default.primary { background: ${BLUE} !important; border-color: ${BLUE} !important; color: #fff !important; }
body.lsd-compact #id-popover .btn:not(.primary) { background: var(--lsw-surface) !important; border: 1px solid ${LINE} !important; color: ${INK} !important; }
body.lsd-compact #id-popover .user-name, body.lsd-compact #id-popover .user-date { font-family: ${FONT_STACK} !important; font-size: 12px !important; }
body.lsd-compact #id-popover .user-date { color: rgba(var(--lsw-fg), 0.4) !important; }
#lsw-bubble { position: fixed; z-index: 2147483000; display: none; align-items: center; gap: 8px; height: 40px; padding: 7px 11px; background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 8px; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16); font-family: ${FONT_STACK}; }
#lsw-bubble .lsw-ai .lsw-txt { color: ${BLUE}; font-weight: 600; }
#lsw-bubble .lsw-div { width: 1px; height: 22px; background: ${RULE}; }
`;

const icon = (cls: string): string => {
  const svg = COMPACT_ICONS[cls];
  return svg ? `url("data:image/svg+xml,${encodeURIComponent(svg)}")` : 'none';
};
const CHEVRON_ICON = `url("data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 20"><path d="M6 8l4 4 4-4" fill="none" stroke="#464d5a" stroke-width="1.4"/></svg>')}")`;

interface Vendor {
  readonly slot: HTMLElement;
  readonly main: HTMLButtonElement | null;
  readonly toggle: HTMLButtonElement | null;
  readonly kind: 'button' | 'split' | 'menu' | 'native';
  readonly iconClass: string | null;
  readonly caption: string;
  readonly tip: string;
  readonly big: boolean;
}

interface Moved {
  readonly el: Element;
  readonly parent: Node;
  readonly next: Node | null;
}

/** A vendor control in a panel: a slot, or a button group / button carrying its own id. */
const CONTROL =
  '[id^="slot-"], .btn-slot[id], .btn-group[id]:not([id^="asc-gen"]), button[id].btn-toolbar:not([id^="asc-gen"])';

export function wantsCompactChrome(): boolean {
  return isEmbedMode() && new URLSearchParams(location.search).get('ui') === 'compact';
}

const EARLY_ID = 'lsd-compact-early-css';
const CHROME_HEIGHT: Readonly<Record<Mode, number>> = { minimal: 52, ribbon: 110, hidden: 0 };
const storedMode = (storage: Storage | undefined): Mode => {
  try {
    const stored = storage?.getItem(MODE_KEY);
    if (stored === 'ribbon' || stored === 'minimal' || stored === 'hidden') return stored;
  } catch {
    /* storage may be unavailable */
  }
  return 'minimal';
};
/** The toolbar's place and an empty card in its shape, from the vendor's loading skeleton until our chrome is in. */
const earlyCss = (mode: Mode): string => {
  const h = CHROME_HEIGHT[mode];
  const card =
    mode === 'hidden'
      ? 'display: none;'
      : `content: ""; display: block; box-sizing: border-box; margin: ${mode === 'ribbon' ? 40 : 12}px 8px 0; height: ${mode === 'ribbon' ? 70 : 40}px; background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 8px; box-shadow: rgba(0, 0, 0, 0.08) 0 1px 4px 0;`;
  return `${PALETTE_CSS}
#loading-mask > .brendpanel, #loading-mask > .sktoolbar { display: none !important; }
#loading-mask { background: var(--lsw-bg) !important; }
#loading-mask::before { ${card} }
#loading-mask > .placeholder { margin-top: ${h + 24}px !important; }
#toolbar { height: ${h}px !important; min-height: ${h}px !important; padding: 0 !important; --layout-padding-toolbar: 0 !important; overflow: hidden !important; background: var(--lsw-bg) !important; border: 0 !important; }
body:not(.lsd-compact) #toolbar::before { ${card} }
#toolbar > .toolbar { position: fixed !important; left: -40000px !important; top: 0 !important; width: 2800px !important; }
body:not(.lsd-compact-left-panel-open) #left-menu { width: 0 !important; min-width: 0 !important; border: 0 !important; overflow: hidden !important; }
body:not(.lsd-compact-left-panel-open) #left-menu + .layout-resizer { display: none !important; }
${SIDE_CSS}`;
};
/** The vendor's side strips never take room in compact mode; the panels stay mounted off screen. */
const SIDE_CSS = `
.layout-resizer.before:has(+ [data-layout-name="rightMenu"]) { display: none !important; pointer-events: none !important; }
[data-layout-name="rightMenu"] { width: 0 !important; min-width: 0 !important; overflow: visible !important; border: 0 !important; }
#right-menu { position: fixed !important; left: -40000px !important; top: 0 !important; }
body.lsd-compact.lsd-compact-side-open #right-menu { left: auto !important; right: 12px !important; width: 300px !important; top: var(--lsw-side-top, 64px) !important; bottom: 44px !important; height: auto !important; z-index: 2147482000; background: var(--lsw-surface); border: 1px solid ${LINE}; border-radius: 8px; box-shadow: 0 2px 12px 2px rgba(68, 73, 77, 0.16); overflow: hidden; }
`;

/**
 * Called by the host page as it mounts an editor: writes the toolbar's shape into the editor frame as soon as the
 * frame has a document, before its first paint, so loading shows our toolbar's place and never the vendor's ribbon.
 */
export function watchCompactChromeEarly(): void {
  if (!wantsCompactChrome()) return;
  const mode = storedMode(window.localStorage);
  // The vendor's yellow balloons about change tracking cover the text and say what the page already shows.
  for (const tip of ['de-track-changes-tip', 'de-new-changes']) window.localStorage.setItem(tip, '1');
  const until = Date.now() + 30_000;
  const tick = () => {
    for (const frame of document.querySelectorAll('iframe')) {
      try {
        const d = frame.contentDocument;
        if (!d || d.location.href === 'about:blank' || d.documentElement?.dataset.lswReady === '1') continue;
        if (d.getElementById(EARLY_ID)) continue;
        const style = d.createElement('style');
        style.id = EARLY_ID;
        // Never flash the vendor's 40px left icon rail on initial load across Word, Slides, or Sheets.
        style.textContent = earlyCss(mode);
        (d.head ?? d.documentElement).appendChild(style);
      } catch {
        /* a cross-origin frame is not the editor */
      }
    }
    if (Date.now() < until) requestAnimationFrame(tick);
  };
  tick();
}

export function installCompactChrome(win: Window): boolean {
  type Controllers = {
    getController?: (n: string) => {
      getView?: (n: string) => {
        vlayout?: { getItem?: (a: string) => { height?: number } | undefined; doLayout?: () => void };
        hlayout?: {
          getItem?: (a: string) => { width?: number; resize?: { min?: number } } | undefined;
          doLayout?: () => void;
        };
      };
    };
  };
  const w = win as Window & {
    [FLAG]?: boolean;
    DE?: Controllers;
    SSE?: Controllers;
    PE?: Controllers;
    Common?: { NotificationCenter?: { trigger(...a: unknown[]): void } };
  };
  if (w[FLAG]) return true;
  const app: App | null = w.DE ? 'DE' : w.SSE ? 'SSE' : w.PE ? 'PE' : null;
  if (!wantsCompactChrome() || app === null) return false;
  const doc = win.document;
  const toolbar = doc.getElementById('toolbar');
  const vendorBar = toolbar?.querySelector<HTMLElement>(':scope > .toolbar');
  // Installed only once the document has loaded: relayout and panel switches during the load break the open.
  const loaded =
    (getEditorContext()?.api as { isDocumentLoadComplete?: boolean } | undefined)?.isDocumentLoadComplete === true;
  if (!toolbar || !vendorBar || !loaded || !doc.getElementById('slot-btn-bold')?.querySelector('button')) {
    // The guard runner stops once the document is ready, which can be before the vendor has drawn its toolbar:
    // keep trying on our own until it has.
    const pending = w as unknown as { __lsdCompactPending?: boolean };
    if (!pending.__lsdCompactPending) {
      pending.__lsdCompactPending = true;
      let tries = 0;
      const retry = () => {
        pending.__lsdCompactPending = false;
        if (!installCompactChrome(win) && ++tries < 120) {
          pending.__lsdCompactPending = true;
          win.setTimeout(retry, 250);
        }
      };
      win.setTimeout(retry, 250);
    }
    return false;
  }
  w[FLAG] = true;
  const profile = PROFILES[app];
  const Observer = (win as unknown as { MutationObserver: typeof MutationObserver }).MutationObserver;

  const style = doc.createElement('style');
  style.id = STYLE_ID;
  style.textContent = CSS + SIDE_CSS;
  doc.head.appendChild(style);
  doc.body.classList.add('lsd-compact', `lsd-compact-${app.toLowerCase()}`);

  const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls = '', text = ''): HTMLElementTagNameMap[K] => {
    const node = doc.createElement(tag);
    if (cls) node.className = cls;
    if (text) node.textContent = text;
    return node;
  };
  const api = () => getEditorContext()?.api as Record<string, unknown> | undefined;

  // ---- vendor controls -------------------------------------------------------------------------------------------
  const vendor = (slotId: string): Vendor | null => {
    const slot = doc.getElementById(slotId);
    if (!slot) return null;
    const nativeSel = '.combobox, .spinner, input[type="checkbox"], input.form-control, .combo-dataview';
    if (slot.matches(nativeSel) || slot.querySelector(nativeSel)) {
      return { slot, main: null, toggle: null, kind: 'native', iconClass: null, caption: '', tip: '', big: false };
    }
    // A slot wraps its control; some vendor controls (tlbtn-*) are the control themselves.
    let root = (
      slotId.startsWith('slot-') || slot.classList.contains('btn-slot') ? slot.firstElementChild : slot
    ) as HTMLElement | null;
    // Panel controls (the right panel's) are placeholders holding the vendor's button group.
    if (root && root.tagName !== 'BUTTON' && !root.querySelector(':scope > button') && root.firstElementChild)
      root = root.firstElementChild as HTMLElement;
    if (!root) return null;
    const buttons = (
      root.tagName === 'BUTTON' ? [root] : [...root.querySelectorAll(':scope > button')]
    ) as HTMLButtonElement[];
    if (buttons.length === 0) return null;
    const first = buttons[0]!;
    const kind = buttons.length > 1 ? 'split' : first.classList.contains('dropdown-toggle') ? 'menu' : 'button';
    const iconClass =
      [...(root.querySelector('i.toolbar__icon')?.classList ?? [])].find((c) => c.startsWith('btn-')) ?? null;
    const caption = (root.querySelector('.caption')?.textContent ?? '').replace(/\s+/g, ' ').trim();
    const tip = (first.getAttribute('aria-label') ?? first.getAttribute('data-original-title') ?? caption).trim();
    return {
      slot,
      main: kind === 'menu' ? null : first,
      toggle: kind === 'split' ? buttons[1]! : kind === 'menu' ? first : null,
      kind,
      iconClass,
      caption,
      tip,
      big: first.classList.contains('x-huge'),
    };
  };

  // A vendor menu opened from one of our controls is placed under that control. Each vendor group remembers the
  // control that opened it; the vendor repositions some menus after they open, so the place is held for a moment.
  const anchors = new WeakMap<Element, HTMLElement>();
  let anchor: HTMLElement | null = null;
  // The vendor's own toolbar, and the inputs (combos, spinners) moved from it into our chrome or the ··· popover.
  const openVendorMenus = () => [
    ...doc.querySelectorAll<HTMLElement>(
      '#toolbar .btn-group.open > .dropdown-menu, #toolbar .input-group.open > .dropdown-menu, #toolbar .open > ul.dropdown-menu, .lsw-pop .open > .dropdown-menu',
    ),
  ];
  const placeMenu = (menu: HTMLElement, at: HTMLElement) => {
    const r = at.getBoundingClientRect();
    const width = menu.offsetWidth;
    const height = menu.offsetHeight;
    const vw = doc.documentElement.clientWidth;
    const vh = doc.documentElement.clientHeight;
    const left = Math.max(8, Math.min(r.left, vw - width - 8));
    const below = r.bottom + 4;
    const top =
      below + height > vh - 8 && r.top - height - 4 > 8
        ? r.top - height - 4
        : Math.max(8, Math.min(below, vh - height - 8));
    for (const [k, v] of [
      ['position', 'fixed'],
      ['left', `${left}px`],
      ['top', `${top}px`],
      ['right', 'auto'],
      ['bottom', 'auto'],
      ['transform', 'none'],
      ['margin', '0'],
    ] as const) {
      if (menu.style.getPropertyValue(k) !== v || menu.style.getPropertyPriority(k) !== 'important')
        menu.style.setProperty(k, v, 'important');
    }
  };
  const placeOpenMenu = () => {
    for (const menu of openVendorMenus()) {
      const group = menu.parentElement!;
      // A vendor input shown in our chrome opens its list under itself, above the card that would clip it.
      const at = anchors.get(group) ?? (group.closest('#lsw, .lsw-pop') ? group : undefined);
      if (at?.isConnected) placeMenu(menu, at);
    }
  };
  const markOpen = () => {
    const openAnchors = new Set(
      openVendorMenus()
        .map((m) => anchors.get(m.parentElement!))
        .filter(Boolean),
    );
    for (const b of doc.querySelectorAll('[data-open="true"]'))
      if (!openAnchors.has(b as HTMLElement) && b.closest('#lsw, #lsw-bubble, .lsw-pop'))
        b.removeAttribute('data-open');
    for (const a of openAnchors) a!.setAttribute('data-open', 'true');
    anchor = (openAnchors.values().next().value as HTMLElement | undefined) ?? null;
    for (const g of doc.querySelectorAll('.lsw-ghost')) if (!openAnchors.has(g as HTMLElement)) g.remove();
  };
  new Observer(() => {
    placeOpenMenu();
    markOpen();
  }).observe(toolbar, { subtree: true, attributes: true, attributeFilter: ['class', 'style'] });
  /** A stand-in anchor at a rectangle, for vendor menus opened from a row of our own menus (gone once its menu is). */
  const ghostAt = (r: DOMRect): HTMLElement => {
    const ghost = el('div', 'lsw-ghost');
    Object.assign(ghost.style, {
      position: 'fixed',
      left: `${r.left}px`,
      top: `${r.top}px`,
      width: `${r.width}px`,
      height: `${r.height}px`,
      pointerEvents: 'none',
    });
    doc.body.appendChild(ghost);
    win.setTimeout(() => {
      if (!anchors.has(ghost) && !openVendorMenus().length) ghost.remove();
    }, 4000);
    return ghost;
  };
  // Pressed after the click that asked for it has finished: the vendor's dropdowns close on any document click, and
  // that click is still bubbling when our handler runs.
  /** Vendor dropdowns open anywhere in the editor's chrome (toolbar, right panel). */
  const openVendorGroups = () => [
    ...doc.querySelectorAll<HTMLElement>(
      '#toolbar .btn-group.open, #toolbar .input-group.open, #right-menu .btn-group.open, #right-menu .input-group.open',
    ),
  ];
  /** Closed the way the vendor closes them: its toggle pressed again (a click on the page does not reach them). */
  const closeVendorMenus = () => {
    for (const g of openVendorGroups()) {
      const t = g.querySelector<HTMLElement>(
        ':scope > [data-toggle="dropdown"], :scope > button.dropdown-toggle, :scope > .form-control + button, :scope [data-toggle="dropdown"]',
      );
      if (t) t.click();
      else g.classList.remove('open');
    }
  };
  const openVendorMenu = (toggle: HTMLButtonElement, at: HTMLElement) => {
    const group = toggle.closest('.btn-group, .input-group') ?? toggle.parentElement;
    // Pressed again: closes, as every menu button does.
    if (group?.classList.contains('open')) {
      closeVendorMenus();
      return;
    }
    closeMenus();
    if (group) anchors.set(group, at);
    win.setTimeout(() => {
      toggle.click();
      const until = Date.now() + 600;
      const hold = () => {
        placeOpenMenu();
        if (Date.now() < until) win.requestAnimationFrame(hold);
      };
      hold();
    }, 0);
  };

  // ---- proxies ---------------------------------------------------------------------------------------------------
  interface Proxy {
    readonly node: HTMLElement;
    readonly sync: () => void;
  }
  const proxies: Proxy[] = [];
  /** Vendor icon classes with no drawing of ours yet (read in tests through the window). */
  const missingIcons = new Set<string>();
  (win as unknown as { __lsdMissingIcons?: Set<string> }).__lsdMissingIcons = missingIcons;
  const syncAll = () => {
    for (const p of proxies) if (p.node.isConnected) p.sync();
  };
  let syncQueued = false;
  const queueSync = () => {
    if (syncQueued) return;
    syncQueued = true;
    win.requestAnimationFrame(() => {
      syncQueued = false;
      syncAll();
    });
  };
  new Observer(queueSync).observe(vendorBar, {
    subtree: true,
    attributes: true,
    attributeFilter: ['class', 'disabled', 'style', 'fill'],
  });

  const colorOf = (v: Vendor): string | null => {
    const line = v.slot.querySelector<HTMLElement>('.btn-color-value-line, [class*="color-line"], .color-preview');
    if (!line) return null;
    const bg = win.getComputedStyle(line).backgroundColor;
    return bg && bg !== 'rgba(0, 0, 0, 0)' ? bg : null;
  };

  /** One of our buttons standing in for a vendor control. */
  const proxy = (
    slotId: string,
    opts: { big?: boolean; showCaption?: boolean; iconClass?: string; caption?: string } = {},
  ): HTMLElement | null => {
    if (SERVER_SLOTS.includes(slotId)) return null;
    const v = vendor(slotId);
    if (!v) return null;
    if (v.kind === 'native') return native(v);
    const big = opts.big ?? v.big;
    const node = el('div', `lsw-btn${big ? ' lsw-big' : ''}${v.kind === 'split' && !big ? ' lsw-split' : ''}`);
    node.dataset.slot = slotId;
    node.title = v.tip;
    const main = el('span', 'lsw-main');
    const ico = el('span', 'lsw-ico');
    const iconClass = opts.iconClass ?? v.iconClass ?? '';
    if (iconClass && !COMPACT_ICONS[iconClass]) missingIcons.add(iconClass);
    ico.style.backgroundImage = icon(iconClass);
    main.appendChild(ico);
    const caption = opts.caption ?? v.caption;
    const label = big || opts.showCaption || opts.caption ? caption : '';
    let txt: HTMLElement | null = null;
    if (label) {
      txt = el('span', 'lsw-txt', label);
      main.appendChild(txt);
    }
    node.appendChild(main);
    if (v.kind !== 'button') {
      const caret = el('span', 'lsw-caret');
      if (big && txt) txt.appendChild(caret);
      else if (big) main.appendChild(caret);
      else node.appendChild(caret);
      if (v.kind === 'split' && !big)
        caret.addEventListener('click', (e) => {
          e.stopPropagation();
          openVendorMenu(v.toggle!, node);
        });
    }
    const bar = el('span', 'lsw-bar');
    node.addEventListener('mousedown', (e) => e.preventDefault());
    node.addEventListener('click', () => {
      if (v.kind === 'menu' || (v.kind === 'split' && big)) openVendorMenu(v.toggle!, node);
      else {
        closeMenus();
        v.main?.click();
      }
    });
    const sync = () => {
      const ref = v.main ?? v.toggle;
      if (!ref) return;
      node.dataset.on = String(ref.classList.contains('active') && !ref.classList.contains('dropdown-toggle'));
      node.dataset.off = String(ref.disabled || ref.classList.contains('disabled'));
      const color = colorOf(v);
      if (color) {
        bar.style.background = color;
        if (!bar.parentNode) node.appendChild(bar);
      }
    };
    sync();
    proxies.push({ node, sync });
    return node;
  };

  /** A vendor input (combo, spinner, checkbox) shown as it is, moved back when the chrome is rebuilt. */
  const movedNatives: Moved[] = [];
  const native = (v: Vendor): HTMLElement => {
    const wrap = el('span', 'lsw-native');
    const word = CHECKBOX_LABELS[v.slot.id];
    const text = word ? v.slot.querySelector('[id$="-description"]') : null;
    if (text && word) text.textContent = word;
    movedNatives.push({ el: v.slot, parent: v.slot.parentNode!, next: v.slot.nextSibling });
    wrap.appendChild(v.slot);
    return wrap;
  };
  const returnNatives = () => {
    for (const m of movedNatives.splice(0).reverse()) m.parent.insertBefore(m.el, m.next);
  };

  /**
   * The font a lawyer reads in the field: in Chinese text the East Asian font (as desktop editors show it), by its
   * Chinese name.
   */
  const fontWatchers: (() => void)[] = [];
  // The font of the selection as the document holds it. The vendor's combo shows another catalog name sharing the
  // face's file in presentations (经典楷体简 for KaiTi -- the engine reports that name too), and the Latin font in
  // Chinese text in Word; the model has neither problem.
  const modelFont = (raw: string): string => {
    if (app === 'SSE') return raw;
    try {
      type TextPr = { RFonts?: { Ascii?: { Name?: string }; EastAsia?: { Name?: string } } };
      const ld = (api() as { WordControl?: { m_oLogicDocument?: Record<string, () => unknown> } } | undefined)
        ?.WordControl?.m_oLogicDocument;
      const pr = (ld?.GetCalculatedTextPr?.() ?? ld?.GetDirectTextPr?.()) as TextPr | undefined;
      const ascii = pr?.RFonts?.Ascii?.Name;
      const eastAsia = pr?.RFonts?.EastAsia?.Name;
      const para = ld?.GetCurrentParagraph?.() as { GetText?: () => string } | undefined;
      const chinese = /[\u3400-\u9fff]/.test(String(para?.GetText?.() ?? ''));
      if (eastAsia && chinese) return eastAsia;
      if (app === 'PE' && ascii) return ascii;
    } catch {
      /* the vendor's value stands */
    }
    return raw;
  };
  const fontLabel = (raw: string): string => {
    const name = modelFont(raw);
    return CHINESE_FONT_NAMES[name] ?? name;
  };
  try {
    (
      api() as { asc_registerCallback?: (n: string, f: (...a: never[]) => void) => void } | undefined
    )?.asc_registerCallback?.('asc_onFontFamily', () => win.setTimeout(() => fontWatchers.forEach((f) => f()), 0));
  } catch {
    /* the poll still updates the field */
  }

  /** 字体 / 字号: our field showing the vendor combo's value; its list opens under the field. */
  const field = (slotId: string, width: number): HTMLElement | null => {
    const slot = doc.getElementById(slotId);
    const input = slot?.querySelector<HTMLInputElement>('input');
    const toggle = slot?.querySelector<HTMLButtonElement>('button.dropdown-toggle') ?? null;
    if (!slot || !input) return null;
    const node = el('div', 'lsw-btn lsw-field');
    node.style.width = `${width}px`;
    const txt = el('span', 'lsw-txt');
    node.append(txt, el('span', 'lsw-caret'));
    node.addEventListener('mousedown', (e) => e.preventDefault());
    const isFont = slotId === 'slot-field-fontname';
    node.addEventListener('click', () => {
      if (isFont) openFontPicker(node, modelFont(input.value), txt.textContent ?? '');
      else if (toggle) openVendorMenu(toggle, node);
    });
    let shownFor = '';
    const sync = () => {
      shownFor = input.value;
      const label = isFont ? fontLabel(input.value) : input.value;
      txt.textContent = label;
      node.title = label;
      node.dataset.off = String(input.disabled);
    };
    input.addEventListener('change', sync);
    // The vendor writes the value without an event; watch it.
    win.setInterval(() => {
      if (node.isConnected && shownFor !== input.value) sync();
    }, 300);
    if (isFont) fontWatchers.push(sync);
    sync();
    proxies.push({ node, sync });
    return node;
  };

  // ---- 字体: compact font list -------------------------------------------------------------------------------------
  // The vendor's list draws every name as a bitmap tile (soft on any screen whose scale is not the tile's) inside a
  // dropdown our card clips. Ours is text: the fonts this document uses first, then every font, a search box, and the
  // fonts the catalog only stands in for, listed with what renders them.
  type FontsApi = {
    WordControl?: { m_oLogicDocument?: { Document_Get_AllFontNames?: () => Record<string, unknown> } };
    wbModel?: { generateFontMap?: () => string[] };
    put_TextPrFontName?: (name: string) => void;
    asc_setCellFontName?: (name: string) => void;
    asc_enableKeyEvents?: (on: boolean) => void;
  };
  type FontsWindow = {
    AscFonts?: { g_fontApplication?: { GetFontInfo?: (name: string) => { Name?: string } | undefined } };
  };
  const fontsApi = () => api() as FontsApi | undefined;
  const catalogFonts = (): string[] => {
    const store = (
      w[app]?.getController?.('Toolbar') as
        { toolbar?: { cmbFontName?: { store?: { models?: { attributes?: { name?: string } }[] } } } } | undefined
    )?.toolbar?.cmbFontName?.store?.models;
    const names = new Set<string>();
    for (const m of store ?? []) if (m.attributes?.name) names.add(m.attributes.name);
    return [...names];
  };
  const usedFonts = (current: string): string[] => {
    let names: string[] = [];
    try {
      const a = fontsApi();
      names =
        app === 'SSE'
          ? (a?.wbModel?.generateFontMap?.() ?? [])
          : Object.keys(a?.WordControl?.m_oLogicDocument?.Document_Get_AllFontNames?.() ?? {});
    } catch {
      /* the current font still counts */
    }
    const out = new Set<string>(current ? [current] : []);
    for (const n of names) if (n && !n.startsWith('+') && !SYMBOL_FONTS.test(n)) out.add(n);
    return [...out];
  };
  /** The face that renders `name` when it is not that face itself (a substitute name, or one the catalog lacks). */
  const replacementOf = (name: string): string | null => {
    let row = name;
    try {
      row = (win as unknown as FontsWindow).AscFonts?.g_fontApplication?.GetFontInfo?.(name)?.Name ?? name;
    } catch {
      /* the catalog row is the name itself */
    }
    const face = FONT_FACES[row] ?? row;
    return face === name ? null : face;
  };
  const fontRank = (name: string): number => {
    const twin = Object.keys(CHINESE_FONT_NAMES).find((k) => CHINESE_FONT_NAMES[k] === name);
    const i = FONT_ORDER.indexOf(twin ?? name);
    if (i >= 0) return i;
    return /[㐀-鿿]/.test(name) ? 100 : 200;
  };
  const fontText = (name: string) => CHINESE_FONT_NAMES[name] ?? name;
  /** One row per name a lawyer reads: the catalog carries 黑体 both as SimHei and as 黑体. */
  const sortFonts = (names: string[]) => {
    const seen = new Set<string>();
    return [...names]
      .sort((a, b) => fontRank(a) - fontRank(b) || a.localeCompare(b, 'en', { sensitivity: 'base' }))
      .filter((n) => !seen.has(fontText(n)) && seen.add(fontText(n)));
  };

  const showMissingFonts = (missing: [string, string][]) => {
    const mask = el('div', 'lsw-dialog-mask');
    const box = el('div', 'lsw-dialog');
    const title = el('div', 'lsw-dialog-title', '缺失字体列表');
    const x = el('button', 'lsw-dialog-x');
    x.type = 'button';
    x.setAttribute('aria-label', '关闭');
    title.appendChild(x);
    const body = el('div', 'lsw-dialog-body');
    const table = el('table');
    const head = el('tr');
    head.append(el('th', '', '缺失字体'), el('th', '', '替换字体'));
    table.appendChild(head);
    for (const [name, face] of missing) {
      const tr = el('tr');
      tr.append(el('td', '', CHINESE_FONT_NAMES[name] ?? name), el('td', '', CHINESE_FONT_NAMES[face] ?? face));
      table.appendChild(tr);
    }
    body.appendChild(table);
    const foot = el('div', 'lsw-dialog-foot');
    const ok = el('button', 'lsw-dialog-ok', '知道了');
    ok.type = 'button';
    foot.appendChild(ok);
    box.append(title, body, foot);
    mask.appendChild(box);
    const close = () => {
      mask.remove();
      doc.removeEventListener('keydown', onKey, true);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' || e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        close();
      }
    };
    doc.addEventListener('keydown', onKey, true);
    x.addEventListener('click', close);
    ok.addEventListener('click', close);
    mask.addEventListener('mousedown', (e) => {
      if (e.target === mask) close();
    });
    doc.body.appendChild(mask);
    ok.focus();
  };

  let fontPicker: HTMLElement | null = null;
  const closeFontPicker = () => {
    if (!fontPicker) return;
    fontPicker.remove();
    fontPicker = null;
    try {
      fontsApi()?.asc_enableKeyEvents?.(true);
    } catch {
      /* the editor takes keys back on its next click */
    }
  };
  const openFontPicker = (at: HTMLElement, current: string, shown: string) => {
    if (fontPicker) {
      closeFontPicker();
      at.removeAttribute('data-open');
      return;
    }
    closeMenus();
    closeVendorMenus();
    closePop();
    const used = sortFonts(usedFonts(current));
    const all = sortFonts(catalogFonts());
    const missing = used.flatMap((n): [string, string][] => {
      const face = replacementOf(n);
      return face ? [[n, face]] : [];
    });

    const box = el('div', 'lsw-font');
    if (missing.length) {
      const note = el('div', 'lsw-font-note', '部分字体尚未安装');
      const more = el('a', '', '详细');
      more.addEventListener('click', () => {
        closeFontPicker();
        at.removeAttribute('data-open');
        showMissingFonts(missing);
      });
      note.appendChild(more);
      box.appendChild(note);
    }
    const search = el('label', 'lsw-font-search');
    const query = el('input');
    query.type = 'text';
    query.setAttribute('aria-label', '搜索字体');
    search.appendChild(query);
    const list = el('div', 'lsw-font-list');
    box.append(search, list);

    const pick = (name: string) => {
      closeFontPicker();
      at.removeAttribute('data-open');
      try {
        const a = fontsApi();
        if (app === 'SSE') a?.asc_setCellFontName?.(name);
        else a?.put_TextPrFontName?.(name);
      } catch {
        /* nothing applied; the field keeps showing the font in place */
      }
      w.Common?.NotificationCenter?.trigger('edit:complete');
    };
    let rows: HTMLElement[] = [];
    let active = -1;
    const setActive = (i: number) => {
      rows[active]?.removeAttribute('data-active');
      active = Math.max(-1, Math.min(i, rows.length - 1));
      const row = rows[active];
      if (!row) return;
      row.dataset.active = 'true';
      row.scrollIntoView({ block: 'nearest' });
    };
    const row = (name: string) => {
      const r = el('div', 'lsw-font-row', fontText(name));
      r.title = name;
      if (fontText(name) === (shown || fontText(current))) r.dataset.on = 'true';
      r.addEventListener('mousedown', (e) => e.preventDefault());
      r.addEventListener('click', () => pick(name));
      rows.push(r);
      return r;
    };
    const render = () => {
      const q = query.value.trim().toLowerCase();
      const hit = (n: string) => !q || n.toLowerCase().includes(q) || (CHINESE_FONT_NAMES[n] ?? '').includes(q);
      list.replaceChildren();
      rows = [];
      active = -1;
      const usedHits = used.filter(hit);
      const allHits = all.filter(hit);
      if (usedHits.length) {
        list.appendChild(el('div', 'lsw-font-head', '已使用字体'));
        for (const n of usedHits) list.appendChild(row(n));
      }
      if (allHits.length) {
        list.appendChild(el('div', 'lsw-font-head', '所有字体'));
        for (const n of allHits) list.appendChild(row(n));
      }
      if (!usedHits.length && !allHits.length) list.appendChild(el('div', 'lsw-font-empty', '没有找到这个字体'));
      if (q) setActive(0);
    };
    query.addEventListener('input', render);
    query.addEventListener('keydown', (e) => {
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        setActive(active + (e.key === 'ArrowDown' ? 1 : -1));
      } else if (e.key === 'Enter') {
        e.preventDefault();
        const r = rows[Math.max(active, 0)];
        if (r?.title) pick(r.title);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        closeFontPicker();
        at.removeAttribute('data-open');
      }
      e.stopPropagation();
    });
    render();

    doc.body.appendChild(box);
    fontPicker = box;
    at.setAttribute('data-open', 'true');
    const r = at.getBoundingClientRect();
    const vw = doc.documentElement.clientWidth;
    const vh = doc.documentElement.clientHeight;
    const top = r.bottom + 4;
    box.style.left = `${Math.max(8, Math.min(r.left, vw - box.offsetWidth - 8))}px`;
    box.style.top = `${top}px`;
    box.style.maxHeight = `${Math.max(160, Math.min(560, vh - top - 8))}px`;
    try {
      fontsApi()?.asc_enableKeyEvents?.(false);
    } catch {
      /* typing still reaches the box: it has focus */
    }
    query.focus();
    list.querySelector<HTMLElement>('[data-on="true"]')?.scrollIntoView({ block: 'nearest' });
  };

  // ---- our own menus ---------------------------------------------------------------------------------------------
  interface Item {
    label: string;
    iconClass?: string;
    key?: string;
    on?: boolean;
    run?: (row: HTMLElement) => void;
    sub?: () => Item[];
    css?: string;
  }
  // ---- menu aim: the pointer's recent path, and whether it is heading into an open submenu -----------------------
  const AIM_MS = 260;
  let aimTimer: number | undefined;
  const trail: { x: number; y: number; t: number }[] = [];
  doc.addEventListener(
    'mousemove',
    (e) => {
      trail.push({ x: e.clientX, y: e.clientY, t: Date.now() });
      if (trail.length > 8) trail.shift();
    },
    true,
  );
  /** True while the pointer moves inside the triangle from where it just was to the submenu's near edge. */
  const heading = (sub: DOMRect): boolean => {
    // The path of the last moment only: a click elsewhere a while ago is no direction.
    const recent = trail.filter((q) => Date.now() - q.t < 150);
    if (recent.length < 2) return false;
    const p = recent[recent.length - 1]!;
    const o = recent[0]!;
    const toRight = sub.left >= o.x - 1;
    const edge = toRight ? sub.left : sub.right;
    if (toRight ? p.x >= edge : p.x <= edge) return false;
    if (Math.abs(p.x - o.x) < 1) return false;
    const a = { x: edge, y: sub.top - 8 };
    const b = { x: edge, y: sub.bottom + 8 };
    type Pt = { x: number; y: number };
    const side = (p1: Pt, p2: Pt, p3: Pt) => (p1.x - p3.x) * (p2.y - p3.y) - (p2.x - p3.x) * (p1.y - p3.y);
    const d1 = side(p, o, a);
    const d2 = side(p, a, b);
    const d3 = side(p, b, o);
    return !((d1 < 0 || d2 < 0 || d3 < 0) && (d1 > 0 || d2 > 0 || d3 > 0));
  };
  // The vendor's menus (Bootstrap rows hovered through jQuery's mouseover/mouseout): while the pointer heads into an
  // open submenu, the rows it crosses do not hear it; once it settles on a row, that row is told.
  let replaying = false;
  let replayTimer: number | undefined;
  const openSibling = (li: Element) =>
    [...(li.parentElement?.children ?? [])].find(
      (c) => c !== li && c.classList.contains('dropdown-submenu') && c.classList.contains('over'),
    );
  doc.addEventListener(
    'mouseover',
    (e) => {
      if (replaying) return;
      const li = (e.target as Element).closest?.('.dropdown-menu > li');
      if (!li) return;
      const openLi = openSibling(li);
      const sub = openLi?.querySelector(':scope > .dropdown-menu');
      if (!openLi || !sub || !heading(sub.getBoundingClientRect())) return;
      e.stopPropagation();
      win.clearTimeout(replayTimer);
      replayTimer = win.setTimeout(() => {
        const last = trail[trail.length - 1];
        const under = last ? doc.elementFromPoint(last.x, last.y) : null;
        if (!under || !li.contains(under)) return;
        replaying = true;
        const Mouse = (win as unknown as { MouseEvent: typeof MouseEvent }).MouseEvent;
        openLi.dispatchEvent(new Mouse('mouseout', { bubbles: true, relatedTarget: under }));
        under.dispatchEvent(new Mouse('mouseover', { bubbles: true, relatedTarget: openLi }));
        replaying = false;
      }, AIM_MS);
    },
    true,
  );
  doc.addEventListener(
    'mouseout',
    (e) => {
      if (replaying) return;
      const li = (e.target as Element).closest?.('.dropdown-menu > li.dropdown-submenu.over');
      const to = e.relatedTarget as Element | null;
      if (!li || (to && li.contains(to))) return;
      const sub = li.querySelector(':scope > .dropdown-menu');
      if (!sub || (to && sub.contains(to))) return;
      if (heading(sub.getBoundingClientRect())) e.stopPropagation();
    },
    true,
  );

  const menus: HTMLElement[] = [];
  function closeMenus(from = 0) {
    for (const m of menus.splice(from)) m.remove();
    if (from === 0) closeFontPicker();
    if (from === 0)
      for (const b of doc.querySelectorAll('#lsw [data-open="true"]')) if (b !== anchor) b.removeAttribute('data-open');
  }
  const openMenu = (at: HTMLElement, items: Item[], opts: { side?: boolean; level?: number } = {}) => {
    const level = opts.level ?? 0;
    if (level === 0 && menus.length && at.getAttribute('data-open') === 'true') {
      closeMenus();
      return;
    }
    if (level === 0) closeVendorMenus();
    closeMenus(level);
    if (level === 0) closePop();
    const menu = el('div', `lsw-menu${items.some((i) => i.on !== undefined) ? '' : ' lsw-plain'}`);
    for (const item of items) {
      if (item.label === '-') {
        menu.appendChild(el('hr'));
        continue;
      }
      const row = el('div', `lsw-item${item.sub ? ' lsw-sub' : ''}`);
      if (item.on) row.dataset.on = 'true';
      if (item.iconClass) {
        const i = el('span', 'lsw-ico');
        i.style.backgroundImage = icon(item.iconClass);
        row.appendChild(i);
      }
      const label = el('span', '', item.label);
      if (item.css) label.style.cssText = item.css;
      row.appendChild(label);
      if (item.key) row.appendChild(el('span', 'lsw-key', item.key));
      row.addEventListener('mousedown', (e) => e.preventDefault());
      // Moving from a row toward its open submenu crosses other rows: they wait until the pointer settles.
      const aimed = (enter: () => void) => () => {
        win.clearTimeout(aimTimer);
        const sub = menus[level + 1];
        if (sub && row.dataset.open !== 'true' && heading(sub.getBoundingClientRect())) {
          aimTimer = win.setTimeout(() => {
            if (row.matches(':hover')) enter();
          }, AIM_MS);
          return;
        }
        enter();
      };
      if (item.sub) {
        const openSub = () => {
          if (row.dataset.open === 'true' && menus[level + 1]) return;
          for (const r of menu.querySelectorAll('[data-open="true"]')) r.removeAttribute('data-open');
          row.dataset.open = 'true';
          openMenu(row, item.sub!(), { side: true, level: level + 1 });
        };
        row.addEventListener('mouseenter', aimed(openSub));
        row.addEventListener('click', openSub);
      } else {
        row.addEventListener(
          'mouseenter',
          aimed(() => {
            closeMenus(level + 1);
            for (const r of menu.querySelectorAll('[data-open="true"]')) r.removeAttribute('data-open');
          }),
        );
        row.addEventListener('click', () => {
          const run = item.run;
          // The row goes with its menu; whatever the action opens is placed where the row was.
          const ghost = ghostAt(row.getBoundingClientRect());
          closeMenus();
          run?.(ghost);
        });
      }
      menu.appendChild(row);
    }
    doc.body.appendChild(menu);
    const r = at.getBoundingClientRect();
    const vw = doc.documentElement.clientWidth;
    const vh = doc.documentElement.clientHeight;
    let left = opts.side ? r.right + 2 : r.left;
    if (left + menu.offsetWidth > vw - 8) left = opts.side ? r.left - menu.offsetWidth - 2 : vw - menu.offsetWidth - 8;
    const top = opts.side ? r.top - 9 : r.bottom + 4;
    menu.style.left = `${Math.max(8, left)}px`;
    menu.style.top = `${Math.max(8, Math.min(top, vh - menu.offsetHeight - 8))}px`;
    menus.push(menu);
    if (level === 0) at.setAttribute('data-open', 'true');
  };
  doc.addEventListener(
    'pointerdown',
    (e) => {
      const t = e.target as Element;
      if (
        !t.closest?.(
          '.lsw-menu, .lsw-pop, .lsw-font, .lsw-dialog-mask, #lsw .lsw-btn, #lsw-bubble, .dropdown-menu, .asc-window',
        )
      ) {
        closeMenus();
        closePop();
        closeVendorMenus();
      }
    },
    true,
  );
  // Cmd/Ctrl+S saves where the host keeps the file. The engine's own save, with no host request waiting, downloads the
  // file to the lawyer's disk. Window capture runs before the editor's own key handling.
  win.addEventListener(
    'keydown',
    (e) => {
      if (!(e.metaKey || e.ctrlKey) || e.altKey || e.shiftKey || e.key.toLowerCase() !== 's') return;
      e.preventDefault();
      e.stopImmediatePropagation();
      postSaveRequested();
    },
    true,
  );
  doc.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      closeMenus();
      closePop();
      closeVendorMenus();
    }
  });

  /** A vendor panel as menu rows: every button it holds, by its caption or tooltip. */
  const panelItems = (tab: string): Item[] => {
    const panel = vendorBar.querySelector(`section.panel[data-tab="${tab}"]`);
    if (!panel) return [];
    const items: Item[] = [];
    for (const slot of panel.querySelectorAll<HTMLElement>(CONTROL)) {
      if (SERVER_SLOTS.includes(slot.id) || slot.parentElement?.closest(CONTROL)) continue;
      const v = vendor(slot.id);
      if (!v || v.kind === 'native') continue;
      const label = (v.caption || v.tip).replace(/\s*[(（].*$/, '').trim();
      if (!label) continue;
      items.push({
        label,
        ...(v.iconClass ? { iconClass: v.iconClass } : {}),
        run: (row) => (v.kind === 'menu' ? openVendorMenu(v.toggle!, row) : v.main?.click()),
      });
    }
    return items;
  };

  // ---- the chrome's own controls --------------------------------------------------------------------------------
  const textButton = (
    label: string,
    iconClass: string | null,
    onClick: (node: HTMLElement) => void,
    width?: number,
  ): HTMLElement => {
    const node = el('div', 'lsw-btn');
    const main = el('span', 'lsw-main');
    if (iconClass) {
      const i = el('span', 'lsw-ico');
      i.style.backgroundImage = icon(iconClass);
      main.appendChild(i);
    }
    if (label) main.appendChild(el('span', 'lsw-txt', label));
    node.append(main, el('span', 'lsw-caret'));
    if (width) node.style.width = `${width}px`;
    node.addEventListener('mousedown', (e) => e.preventDefault());
    node.addEventListener('click', () => onClick(node));
    return node;
  };
  const iconButton = (image: string, title: string, onClick: (node: HTMLElement) => void): HTMLElement => {
    const node = el('div', 'lsw-btn');
    node.title = title;
    const i = el('span', 'lsw-ico');
    i.style.backgroundImage = image;
    node.appendChild(i);
    node.addEventListener('mousedown', (e) => e.preventDefault());
    node.addEventListener('click', () => onClick(node));
    return node;
  };

  let paraStyle = 'Normal';
  /** A paragraph style as the lawyer reads it: the built-in names in Chinese, a document's own style by its name. */
  /** A document's own style shown as the built-in style it derives from (LsdTitle based on Title reads 标题). */
  const baseStyle = (name: string): string => {
    try {
      type Style = { Name?: string; BasedOn?: string | null };
      const styles = (
        api() as
          | {
              WordControl?: {
                m_oLogicDocument?: {
                  Styles?: { Style?: Record<string, Style>; GetStyleIdByName?: (n: string) => string };
                };
              };
            }
          | undefined
      )?.WordControl?.m_oLogicDocument?.Styles;
      const all = styles?.Style ?? {};
      let id = styles?.GetStyleIdByName?.(name) ?? Object.keys(all).find((k) => all[k]?.Name === name);
      for (let depth = 0; id && depth < 8; depth++) {
        const st = all[id];
        if (!st) break;
        if (st.Name && STYLES.some((k) => k.name === st.Name)) return st.Name;
        id = st.BasedOn ?? undefined;
      }
    } catch {
      /* the name stands */
    }
    return name;
  };
  const styleLabel = () => {
    const known =
      STYLES.find((st) => st.name === paraStyle)?.label ?? STYLES.find((st) => st.name === baseStyle(paraStyle))?.label;
    if (known) return known;
    const heading = /heading\s*(\d)/i.exec(paraStyle);
    if (heading) return `标题 ${heading[1]}`;
    if (/^normal$|^body text$/i.test(paraStyle)) return '正文';
    return paraStyle;
  };
  const applyStyle = (name: string) => {
    try {
      (api()?.put_Style as ((n: string) => void) | undefined)?.call(api(), name);
    } catch {
      /* the vendor ignores unknown styles */
    }
  };
  const styleItems = (): Item[] =>
    STYLES.map((s) => ({
      label: s.label,
      on: s.name === paraStyle,
      css: `font-size:${s.size}px;font-weight:${s.weight};line-height:16px`,
      run: () => applyStyle(s.name),
    }));
  const headingButtons: HTMLElement[] = [];
  const tiles: HTMLElement[] = [];
  const syncStyle = () => {
    for (const b of headingButtons) {
      const t = b.querySelector('.lsw-txt');
      if (t) t.textContent = styleLabel();
    }
    for (const t of tiles) t.dataset.on = String(t.dataset.style === paraStyle);
  };
  try {
    const a = api() as { asc_registerCallback?: (n: string, f: (v: unknown) => void) => void } | undefined;
    a?.asc_registerCallback?.('asc_onParaStyleName', (name) => {
      paraStyle = String(name);
      syncStyle();
    });
  } catch {
    /* style tracking is cosmetic */
  }

  /** Compact 待办: the paragraphs of the selection as a checkbox list (☐ bullets). */
  const todoList = () =>
    void runBuilder(
      (_args: Record<string, never>, Api) => {
        const range = Api.GetDocument().GetRangeBySelect();
        const paras = range?.GetAllParagraphs?.() ?? [];
        for (const p of paras) p.SetBullet(Api.CreateBullet('☐'));
      },
      {},
      true,
    ).catch(() => {});
  /** The vendor's paragraph dialog (段落 / 字体 tabs), opened from its right-panel link, on the asked tab. */
  const openParagraphDialog = (tab?: string) => {
    openRightPane('id-right-menu-text');
    win.setTimeout(() => {
      doc.getElementById('paragraph-advanced-link')?.click();
      if (tab)
        win.setTimeout(() => {
          const t = [...doc.querySelectorAll<HTMLElement>('.asc-window .btn-category, .asc-window [role="tab"]')].find(
            (b) => b.textContent?.trim() === tab,
          );
          t?.click();
        }, 120);
    }, 60);
  };
  /** A vendor button found by its icon (some carry no stable id), pressed. */
  const pressIcon = (cls: string) =>
    vendorBar.querySelector<HTMLElement>(`button i.${cls}`)?.closest<HTMLButtonElement>('button')?.click();
  /** A vendor menu control opened under the given place. */
  const openVendor = (slot: string, at: HTMLElement) => {
    const v = vendor(slot);
    if (v?.toggle) openVendorMenu(v.toggle, at);
    else v?.main?.click();
  };
  /** An icon with an arrow: the icon of the current choice, the choices in a menu (e.g. 对齐 / 缩进). */
  const pickMenu = (title: string, options: readonly (readonly [string, string, string])[]): HTMLElement | null => {
    const present = options.filter(([slot]) => vendor(slot));
    if (!present.length) return null;
    const current = () => present.find(([slot]) => vendor(slot)?.main?.classList.contains('active')) ?? present[0]!;
    const node = el('div', 'lsw-btn');
    node.title = title;
    const ico = el('span', 'lsw-ico');
    node.append(ico, el('span', 'lsw-caret'));
    node.addEventListener('mousedown', (e) => e.preventDefault());
    node.addEventListener('click', () =>
      openMenu(
        node,
        present.map(([slot, label, iconClass]) => ({
          label,
          iconClass,
          on: current()[0] === slot,
          run: () => vendor(slot)?.main?.click(),
        })),
      ),
    );
    const sync = () => {
      ico.style.backgroundImage = icon(current()[2]);
      node.dataset.off = String(!!vendor(current()[0])?.main?.disabled);
    };
    sync();
    proxies.push({ node, sync });
    return node;
  };
  /** An icon with an arrow opening a menu of the chrome's own. */
  const iconMenu = (title: string, iconClass: string, items: (node: HTMLElement) => Item[]): HTMLElement => {
    const node = el('div', 'lsw-btn');
    node.title = title;
    const ico = el('span', 'lsw-ico');
    ico.style.backgroundImage = icon(iconClass);
    node.append(ico, el('span', 'lsw-caret'));
    node.addEventListener('mousedown', (e) => e.preventDefault());
    node.addEventListener('click', () => openMenu(node, items(node)));
    return node;
  };
  /** The ribbon on one of its tabs (切换 / 动画 from the minimal row). */
  const showTab = (tab: string) => {
    activeTab = tab;
    setMode('ribbon');
    activateVendorTab(tab);
    renderTabs();
  };
  const special = (token: Token, where: 'minimal' | 'ribbon'): HTMLElement | null => {
    switch (token) {
      case 'MENU':
        return textButton(
          '菜单',
          'lsw-menu',
          (n) =>
            openMenu(n, [
              ...profile.tabs.map(([tab, label]) => ({ label, sub: () => panelItems(tab) })),
              { label: '-' },
              { label: '关于文档引擎', run: () => openAboutPanel() },
            ]),
          73,
        );
      case 'INSERT':
        return textButton('插入', 'lsw-insert', (n) => openMenu(n, panelItems('ins')), 73);
      case 'BIG-INSERT': {
        const node = el('div', 'lsw-btn lsw-big');
        const main = el('span', 'lsw-main');
        const i = el('span', 'lsw-ico');
        i.style.backgroundImage = icon('lsw-insert');
        const txt = el('span', 'lsw-txt', '插入');
        txt.appendChild(el('span', 'lsw-caret'));
        main.append(i, txt);
        node.appendChild(main);
        node.addEventListener('mousedown', (e) => e.preventDefault());
        node.addEventListener('click', () => openMenu(node, panelItems('ins')));
        return node;
      }
      case 'HEADING': {
        if (app !== 'DE') return null;
        const node = textButton(styleLabel(), null, (n) => openMenu(n, styleItems()), 58);
        headingButtons.push(node);
        return node;
      }
      case 'FONT':
        return field('slot-field-fontname', 116);
      case 'SIZE':
        return field('slot-field-fontsize', where === 'ribbon' ? 56 : 44);
      case 'TODO':
        return iconButton(icon('lsw-todo'), '待办', todoList);
      case 'FONT-SET':
        return iconButton(icon('lsw-font-settings'), '字体设置', () => openParagraphDialog('字体'));
      case 'PARA-SET':
        return iconButton(icon('lsw-paragraph-settings'), '段落设置', () => openParagraphDialog());
      case 'BOLD-MORE': {
        // Compact sheet row: 加粗, with 斜体 / 下划线 / 删除线 under its arrow.
        const node = proxy('slot-btn-bold');
        if (!node) return null;
        node.classList.add('lsw-split');
        const caret = el('span', 'lsw-caret');
        caret.addEventListener('click', (e) => {
          e.stopPropagation();
          openMenu(
            node,
            (
              [
                ['slot-btn-italic', '斜体', 'btn-italic'],
                ['slot-btn-underline', '下划线', 'btn-underline'],
                ['slot-btn-strikeout', '删除线', 'btn-strikeout'],
              ] as const
            ).map(([slot, label, iconClass]) => ({
              label,
              iconClass,
              on: !!vendor(slot)?.main?.classList.contains('active'),
              run: () => vendor(slot)?.main?.click(),
            })),
          );
        });
        node.appendChild(caret);
        return node;
      }
      case 'HALIGN':
        return pickMenu('水平对齐', [
          ['slot-btn-align-left', '左对齐', 'lsw-align-left'],
          ['slot-btn-align-center', '居中对齐', 'lsw-align-center'],
          ['slot-btn-align-right', '右对齐', 'lsw-align-right'],
          ['slot-btn-align-just', '两端对齐', 'lsw-align-just'],
        ]);
      case 'VALIGN':
        return pickMenu('垂直对齐', [
          ['slot-btn-top', '顶端对齐', 'btn-align-top'],
          ['slot-btn-middle', '居中对齐', 'btn-align-middle'],
          ['slot-btn-bottom', '底端对齐', 'btn-align-bottom'],
        ]);
      case 'INDENT':
        return pickMenu('缩进', [
          ['slot-btn-decoffset', '减少缩进', 'btn-decoffset'],
          ['slot-btn-incoffset', '增加缩进', 'btn-incoffset'],
        ]);
      case 'FILTER':
        return iconMenu('筛选', 'btn-autofilter', () => [
          { label: '筛选数据', iconClass: 'btn-autofilter', run: () => pressIcon('btn-autofilter') },
          { label: '清空筛选条件', iconClass: 'btn-clear-filter', run: () => pressIcon('btn-clear-filter') },
        ]);
      case 'SORT':
        return iconMenu('排序', 'btn-sort-down', () => [
          { label: '升序', iconClass: 'btn-sort-down', run: () => pressIcon('btn-sort-down') },
          { label: '降序', iconClass: 'btn-sort-up', run: () => pressIcon('btn-sort-up') },
          { label: '自定义排序', iconClass: 'btn-custom-sort', run: () => pressIcon('btn-custom-sort') },
        ]);
      case 'DATA':
        return iconMenu('数据', 'btn-data-validation', (n) => [
          { label: '数据验证', iconClass: 'btn-data-validation', run: () => pressIcon('btn-data-validation') },
          {
            label: '条件格式',
            iconClass: 'btn-conditional-formatting',
            run: (row) => openVendor('slot-btn-condformat', row ?? n),
          },
          { label: '分列', iconClass: 'btn-to-columns', run: () => pressIcon('btn-to-columns') },
          {
            label: '删除重复项',
            iconClass: 'btn-big-remove-duplicates',
            run: () => pressIcon('btn-big-remove-duplicates'),
          },
          { label: '组合', iconClass: 'btn-cell-group', run: () => pressIcon('btn-cell-group') },
          { label: '取消组合', iconClass: 'btn-cell-ungroup', run: () => pressIcon('btn-cell-ungroup') },
        ]);
      case 'TRANSITIONS':
        return textButton('切换', 'btn-transition-fade', () => showTab('transit'));
      case 'ANIMATION':
        return textButton('动画', 'btn-animation-panel', () => showTab('animate'));
      case 'SLIDE-SET':
        return iconMenu('幻灯片设置', 'btn-slidesize', (n) => [
          { label: '幻灯片尺寸', iconClass: 'btn-slidesize', run: (row) => openVendor('slot-btn-slidesize', row ?? n) },
          {
            label: '配色方案',
            iconClass: 'btn-colorschemas',
            run: (row) => openVendor('slot-btn-colorschemas', row ?? n),
          },
          {
            label: '幻灯片母版',
            iconClass: 'btn-slide-master',
            run: () => vendor('slot-btn-slide-master')?.main?.click(),
          },
        ]);
      case 'SUPSUB': {
        const node = proxy('slot-btn-superscript');
        if (!node) return null;
        node.classList.add('lsw-split');
        const caret = el('span', 'lsw-caret');
        caret.addEventListener('click', (e) => {
          e.stopPropagation();
          openMenu(node, [
            { label: '上标', iconClass: 'btn-superscript', run: () => vendor('slot-btn-superscript')?.main?.click() },
            { label: '下标', iconClass: 'btn-subscript', run: () => vendor('slot-btn-subscript')?.main?.click() },
          ]);
        });
        node.appendChild(caret);
        return node;
      }
      case 'ALIGN': {
        const aligns = [
          ['left', '左对齐'],
          ['center', '居中'],
          ['right', '右对齐'],
          ['just', '两端对齐'],
        ] as const;
        const current = () =>
          aligns.find(([k]) => vendor(`slot-btn-align-${k}`)?.main?.classList.contains('active'))?.[0] ?? 'left';
        const node = el('div', 'lsw-btn');
        node.title = '对齐';
        const ico = el('span', 'lsw-ico');
        node.append(ico, el('span', 'lsw-caret'));
        node.addEventListener('mousedown', (e) => e.preventDefault());
        node.addEventListener('click', () =>
          openMenu(
            node,
            aligns.map(([k, label]) => ({
              label,
              iconClass: `lsw-align-${k}`,
              on: current() === k,
              run: () => vendor(`slot-btn-align-${k}`)?.main?.click(),
            })),
          ),
        );
        const sync = () => {
          ico.style.backgroundImage = icon(`lsw-align-${current()}`);
        };
        sync();
        proxies.push({ node, sync });
        return node;
      }
      case 'TILES': {
        if (app !== 'DE') return null;
        const box = el('div', 'lsw-tiles');
        for (const s of STYLES.slice(0, 5)) {
          const tile = el('div', 'lsw-tile', s.label);
          tile.dataset.style = s.name;
          tile.style.fontSize = `${s.size}px`;
          tile.style.fontWeight = String(s.weight);
          tile.addEventListener('mousedown', (e) => e.preventDefault());
          tile.addEventListener('click', () => applyStyle(s.name));
          tiles.push(tile);
          box.appendChild(tile);
        }
        const more = el('div', 'lsw-btn');
        more.appendChild(el('span', 'lsw-caret'));
        more.addEventListener('mousedown', (e) => e.preventDefault());
        more.addEventListener('click', () => openMenu(more, styleItems()));
        box.appendChild(more);
        return box;
      }
      default:
        return null;
    }
  };

  /** A button of the chrome's own that runs an editor command (no vendor control behind it). */
  const action = (
    label: string,
    iconClass: string,
    run: (node: HTMLElement) => void,
    opts: { big?: boolean; caret?: boolean; enabled?: () => boolean } = {},
  ): HTMLElement => {
    const node = el('div', `lsw-btn${opts.big ? ' lsw-big' : ''}`);
    node.title = label;
    const main = el('span', 'lsw-main');
    const ico = el('span', 'lsw-ico');
    ico.style.backgroundImage = icon(iconClass);
    const txt = el('span', 'lsw-txt', label);
    main.append(ico, txt);
    node.appendChild(main);
    if (opts.caret) (opts.big ? txt : node).appendChild(el('span', 'lsw-caret'));
    node.addEventListener('mousedown', (e) => e.preventDefault());
    node.addEventListener('click', () => {
      closeMenus();
      run(node);
    });
    if (opts.enabled) {
      const enabled = opts.enabled;
      const sync = () => {
        node.dataset.off = String(!enabled());
      };
      sync();
      proxies.push({ node, sync });
    }
    return node;
  };
  type TableApi = Record<string, ((...a: unknown[]) => unknown) | undefined>;
  const tableCall = (name: string, ...args: unknown[]) => {
    try {
      (api() as TableApi | undefined)?.[name]?.(...args);
    } catch {
      /* the vendor refuses outside a table */
    }
  };
  const tableCan = (name: string): boolean => {
    try {
      const f = (api() as TableApi | undefined)?.[name];
      return typeof f === 'function' ? f.call(api()) !== false : true;
    } catch {
      return true;
    }
  };
  /** A row of the vendor's 行和列 menu, pressed (拆分单元格 asks for rows and columns in the vendor's dialog). */
  const editMenuRow = (text: string) => {
    const row = [...doc.querySelectorAll<HTMLElement>('#table-btn-edit .dropdown-menu > li > a')].find(
      (a) => a.textContent?.trim() === text,
    );
    row?.click();
  };
  const tableAction = (token: string, big: boolean): HTMLElement | null => {
    switch (token) {
      case 'T-PROPS':
        return action('表格属性', 'lsw-props', () => doc.getElementById('table-advanced-link')?.click(), { big: true });
      case 'T-DELETE':
        return action(
          '删除',
          'lsw-delete',
          (n) =>
            openMenu(n, [
              { label: '删除行', run: () => tableCall('remRow') },
              { label: '删除列', run: () => tableCall('remColumn') },
              { label: '删除表格', run: () => tableCall('remTable') },
            ]),
          { big: true, caret: true },
        );
      case 'T-ROW-ABOVE':
        return action('在上方插入行', 'lsw-row-above', () => tableCall('addRowAbove'), { big });
      case 'T-ROW-BELOW':
        return action('在下方插入行', 'lsw-row-below', () => tableCall('addRowBelow'), { big });
      case 'T-COL-LEFT':
        return action('在左侧插入列', 'lsw-col-left', () => tableCall('addColumnLeft'), { big });
      case 'T-COL-RIGHT':
        return action('在右侧插入列', 'lsw-col-right', () => tableCall('addColumnRight'), { big });
      case 'T-MERGE':
        return action('合并单元格', 'lsw-merge', () => tableCall('MergeCells'), {
          big,
          enabled: () => tableCan('CheckBeforeMergeCells'),
        });
      case 'T-SPLIT':
        return action('拆分单元格', 'lsw-split', () => editMenuRow('拆分单元格'), {
          big,
          enabled: () => tableCan('CheckBeforeSplitCells'),
        });
      case 'T-BORDERS':
        return action(
          '边框',
          'lsw-borders',
          (n) =>
            openMenu(
              n,
              [...doc.querySelectorAll<HTMLElement>('[id^="table-button-border-"]')]
                .map((slot) => slot.querySelector<HTMLButtonElement>('button'))
                .filter((b): b is HTMLButtonElement => !!b)
                .map((b) => {
                  const cls = [...(b.querySelector('i')?.classList ?? [])].find((c) => c.startsWith('btn-'));
                  return {
                    label: b.getAttribute('aria-label') ?? b.getAttribute('data-original-title') ?? '',
                    ...(cls ? { iconClass: cls } : {}),
                    run: () => b.click(),
                  };
                })
                .filter((i) => i.label),
            ),
          { big, caret: true },
        );
      default:
        return null;
    }
  };

  const make = (token: Token, where: 'minimal' | 'ribbon', big?: boolean): HTMLElement | null => {
    if (token === '|') return el('span', 'lsw-div');
    if (/^T-[A-Z-]+$/.test(token)) return tableAction(token, big ?? false);
    if (/^[A-Z-]+$/.test(token)) return special(token, where);
    if (token.includes('#') || token.includes('@')) {
      const [head, caption] = token.split('@') as [string, string | undefined];
      const [id, iconClass] = head.split('#') as [string, string | undefined];
      if (vendor(id)?.kind === 'native') {
        const node = proxy(id);
        if (!node || !caption) return node;
        const wrap = el('span', 'lsw-labeled');
        wrap.append(el('span', 'lsw-label', caption), node);
        return wrap;
      }
      return proxy(id, {
        ...(iconClass ? { iconClass } : {}),
        ...(caption ? { caption } : {}),
        // The minimal row is one line: no big buttons there.
        ...(big !== undefined ? { big } : where === 'minimal' ? { big: false } : {}),
      });
    }
    if (where === 'minimal') {
      // Big vendor buttons keep their words in the row (插入, 打印), except those the compact row shows as an icon.
      const big = (vendor(token)?.big ?? false) && !ICON_ONLY.includes(token);
      return proxy(token, { big: false, showCaption: big });
    }
    return proxy(token);
  };

  // ---- layout ----------------------------------------------------------------------------------------------------
  const chrome = el('div');
  chrome.id = 'lsw';
  toolbar.insertBefore(chrome, vendorBar);

  let mode: Mode = 'minimal';
  let lastVisible: Mode = 'minimal';
  const settingsButtons: HTMLElement[] = [];
  const rightCluster = () => {
    const right = el('div', 'lsw-right');
    // 设置: the vendor's settings for the selected picture, shape, chart (or the slide), floating at the right.
    const settings = el('div', 'lsw-btn lsw-settings');
    settings.title = '设置';
    const sIco = el('span', 'lsw-ico');
    sIco.style.backgroundImage = icon('lsw-props');
    settings.append(sIco, el('span', 'lsw-txt', '设置'));
    settings.style.display = 'none';
    settings.addEventListener('mousedown', (e) => e.preventDefault());
    settings.addEventListener('click', () => toggleSide());
    settingsButtons.push(settings);
    right.appendChild(settings);
    right.appendChild(
      iconButton(icon('lsw-search'), '查找和替换', () => {
        const v = vendor('slot-btn-search');
        if (v?.main) v.main.click();
        else openLeftPanelByButton('left-btn-searchbar');
      }),
    );
    right.appendChild(
      iconButton(CHEVRON_ICON, '工具栏', (n) =>
        openMenu(n, [
          { label: '精简工具栏', on: mode === 'minimal', run: () => setMode('minimal') },
          { label: '完整工具栏', on: mode === 'ribbon', run: () => setMode('ribbon') },
          { label: '-' },
          {
            label: '隐藏工具栏',
            on: false,
            key: /Mac/.test(win.navigator.platform) ? '⌘+F1' : 'Ctrl+F1',
            run: () => setMode('hidden'),
          },
        ]),
      ),
    );
    return right;
  };

  // Minimal: one row in a card; what does not fit goes to the end's ··· popover.
  const minimal = el('div', 'lsw-minimal');
  const minimalCard = el('div', 'lsw-card');
  const row = el('div', 'lsw-row lsw-grow');
  const overflow = iconButton(icon('lsw-more'), '更多', (n) =>
    openPop(n, [...row.querySelectorAll<HTMLElement>(':scope > [data-overflow="true"]')]),
  );
  overflow.style.display = 'none';
  overflow.style.marginLeft = '8px';
  minimalCard.append(row, overflow, rightCluster());
  minimal.appendChild(minimalCard);

  // Ribbon: tab row, then the active tab's panel in a card.
  const ribbon = el('div', 'lsw-ribbon');
  const tabsRow = el('div', 'lsw-tabs');
  const tablist = el('ul', 'lsw-tablist');
  tablist.setAttribute('role', 'tablist');
  tabsRow.appendChild(tablist);
  const ribbonCard = el('div', 'lsw-card');
  const panels = el('div', 'lsw-row lsw-grow');
  panels.style.height = '52px';
  ribbonCard.append(panels, rightCluster());
  ribbon.append(tabsRow, ribbonCard);
  chrome.append(minimal, ribbon);

  // ··· popover (minimal row overflow).
  const pop = el('div', 'lsw-pop');
  pop.style.display = 'none';
  doc.body.appendChild(pop);
  // Inputs moved into the popover open their lists over it as well.
  new Observer(() => placeOpenMenu()).observe(pop, {
    subtree: true,
    attributes: true,
    attributeFilter: ['class', 'style'],
  });
  let popMoved: Moved[] = [];
  function closePop() {
    for (const m of popMoved.reverse()) {
      (m.el as HTMLElement).style.display = 'none';
      m.parent.insertBefore(m.el, m.next);
    }
    popMoved = [];
    pop.style.display = 'none';
    overflow.removeAttribute('data-open');
  }
  function openPop(at: HTMLElement, nodes: HTMLElement[]) {
    if (pop.style.display !== 'none' && at.getAttribute('data-open') === 'true') {
      closePop();
      return;
    }
    closePop();
    closeMenus();
    for (const n of nodes) {
      popMoved.push({ el: n, parent: n.parentNode!, next: n.nextSibling });
      n.style.display = '';
      pop.appendChild(n);
    }
    pop.style.display = 'flex';
    const r = at.getBoundingClientRect();
    pop.style.left = `${Math.max(8, Math.min(r.right - pop.offsetWidth, doc.documentElement.clientWidth - pop.offsetWidth - 8))}px`;
    pop.style.top = `${r.bottom + 6}px`;
    at.setAttribute('data-open', 'true');
  }

  const fillMinimal = () => {
    row.replaceChildren();
    for (const t of profile.minimal) {
      const n = make(t, 'minimal');
      if (n) row.appendChild(n);
    }
    fitMinimal();
  };
  const fitMinimal = () => {
    closePop();
    const items = [...row.children] as HTMLElement[];
    for (const n of items) {
      n.style.display = '';
      n.removeAttribute('data-overflow');
    }
    overflow.style.display = 'none';
    if (row.scrollWidth <= row.clientWidth + 1) return;
    overflow.style.display = '';
    for (let i = items.length - 1; i > 0 && row.scrollWidth > row.clientWidth + 1; i--) {
      const n = items[i]!;
      n.style.display = 'none';
      if (!n.classList.contains('lsw-div')) n.dataset.overflow = 'true';
    }
    // No divider at the row's end.
    for (let i = items.length - 1; i >= 0; i--) {
      const n = items[i]!;
      if (n.style.display === 'none') continue;
      if (n.classList.contains('lsw-div')) n.style.display = 'none';
      break;
    }
  };
  // Refit only when the width changes: opening the ··· popover moves controls and must not close it again.
  let minimalWidth = 0;
  new (win as unknown as { ResizeObserver: typeof ResizeObserver }).ResizeObserver(() => {
    if (mode !== 'minimal' || minimalCard.clientWidth === minimalWidth) return;
    minimalWidth = minimalCard.clientWidth;
    fitMinimal();
  }).observe(minimalCard);

  // Ribbon panels.
  const builtPanels = new Map<string, HTMLElement>();
  const buildGroup = (group: Group, bigWhenAlone = false): HTMLElement => {
    const g = el('div', 'lsw-group');
    for (const tokens of group) {
      const r = el('div', 'lsw-row');
      for (const t of tokens) {
        const n = make(t, 'ribbon', bigWhenAlone ? group.length === 1 : undefined);
        if (n) r.appendChild(n);
      }
      if (r.childElementCount) g.appendChild(r);
    }
    return g;
  };
  /** A vendor panel rebuilt with our controls, group by group, row by row. */
  const buildFromVendor = (tab: string): HTMLElement => {
    const out = el('div', 'lsw-panel');
    const panel = vendorBar.querySelector(`section.panel[data-tab="${tab}"]`);
    if (!panel) return out;
    for (const group of panel.querySelectorAll<HTMLElement>(':scope > .group')) {
      const collect = (container: HTMLElement) =>
        [...container.querySelectorAll<HTMLElement>(CONTROL)]
          .filter((s) => !s.parentElement?.closest(CONTROL) && !SERVER_SLOTS.includes(s.id))
          .map((s) => s.id);
      const elsets = [...group.querySelectorAll<HTMLElement>(':scope > .elset')];
      const rows = (elsets.length ? elsets.map(collect) : [collect(group)]).filter((r) => r.length);
      if (!rows.length) continue;
      const g = el('div', 'lsw-group');
      for (const ids of rows) {
        const r = el('div', 'lsw-row');
        for (const id of ids) {
          // 字体 / 字号 read as compact fields (the vendor combos keep their lists behind them).
          const n =
            id === 'slot-field-fontname'
              ? field(id, 140)
              : id === 'slot-field-fontsize'
                ? field(id, 56)
                : proxy(id, { showCaption: rows.length === 1 && !vendor(id)?.big });
          if (n) r.appendChild(n);
        }
        if (r.childElementCount) g.appendChild(r);
      }
      if (!g.childElementCount) continue;
      if (out.childElementCount) out.appendChild(el('span', 'lsw-div'));
      out.appendChild(g);
    }
    return out;
  };
  const panelFor = (tab: string): HTMLElement => {
    let p = builtPanels.get(tab);
    if (p) return p;
    const handLaid = TABLE_TABS[tab] ?? (tab === 'home' ? profile.start : null);
    if (TABLE_TABS[tab]) openRightPane('id-right-menu-table');
    if (handLaid) {
      p = el('div', 'lsw-panel');
      for (const part of handLaid) {
        if (part === '|') {
          if (p.lastElementChild && !p.lastElementChild.classList.contains('lsw-div'))
            p.appendChild(el('span', 'lsw-div'));
          continue;
        }
        const g = buildGroup(part, !!TABLE_TABS[tab]);
        if (g.childElementCount) p.appendChild(g);
      }
      if (p.lastElementChild?.classList.contains('lsw-div')) p.lastElementChild.remove();
    } else {
      p = buildFromVendor(tab);
      if (tab === 'home') {
        // Compact mode opens every 开始 with undo/redo over format painter/clear and a big 插入 (slides: 新建幻灯片 too).
        const lead: (Group | '|')[] = [
          [
            ['slot-btn-undo', 'slot-btn-redo'],
            ['slot-btn-copystyle', app === 'SSE' ? 'slot-btn-clear' : 'slot-btn-clearstyle'],
          ],
          '|',
          [['BIG-INSERT']],
          '|',
        ];
        if (app === 'PE') lead.push([['slot-addslide']], [['slot-preview']], '|');
        const first = p.firstChild;
        for (const part of lead) {
          if (part === '|') {
            p.insertBefore(el('span', 'lsw-div'), first);
            continue;
          }
          const g = buildGroup(part);
          if (g.childElementCount) p.insertBefore(g, first);
        }
        if (!first && p.lastElementChild?.classList.contains('lsw-div')) p.lastElementChild.remove();
      }
    }
    builtPanels.set(tab, p);
    panels.appendChild(p);
    return p;
  };
  let activeTab = 'home';
  /** The vendor fills some tabs only when they are shown (the spreadsheet's function lists); show its tab too. */
  const activateVendorTab = (tab: string) => {
    if (TABLE_TABS[tab]) {
      openRightPane('id-right-menu-table');
      win.setTimeout(queueSync, 50);
      return;
    }
    const a = vendorBar.querySelector<HTMLElement>(`.ribtab > a[data-tab="${tab}"]`);
    if (a && !a.parentElement!.classList.contains('active')) a.click();
    win.setTimeout(queueSync, 50);
  };
  const CONTEXTUAL = ['headerfooter', 'pivot', 'tabledesign'];
  const contextualTabs = (): (readonly [string, string])[] =>
    [...vendorBar.querySelectorAll<HTMLAnchorElement>('.ribtab > a[data-tab]')]
      .filter(
        (a) =>
          CONTEXTUAL.includes(a.getAttribute('data-tab') ?? '') &&
          !a.parentElement!.classList.contains('hidden') &&
          a.parentElement!.style.display !== 'none' &&
          win.getComputedStyle(a.parentElement!).display !== 'none',
      )
      .map((a) => [a.getAttribute('data-tab')!, a.textContent!.trim()] as const);
  const inTable = () => profile.tables && inContext('id-right-menu-table');
  /** Settings panes the selection has (tables have their own tabs; slides always have their background). */
  const sidePanes = () =>
    [...profile.contextButtons.filter((id) => id !== 'id-right-menu-table'), 'id-right-menu-slide'].filter(inContext);
  let sideOpen = false;
  function toggleSide(open = !sideOpen) {
    sideOpen = open && sidePanes().length > 0;
    if (sideOpen) {
      const top = chrome.getBoundingClientRect().bottom + 8;
      doc.body.style.setProperty('--lsw-side-top', `${Math.round(top)}px`);
      openRightPane(sidePanes()[0]!);
    }
    doc.body.classList.toggle('lsd-compact-side-open', sideOpen);
    if (sideOpen) for (const b of settingsButtons) b.dataset.on = 'true';
    else for (const b of settingsButtons) delete b.dataset.on;
  }
  let wasInTable = false;
  /** The selection moved into or out of a table (or onto a picture): the table tabs come and go. */
  function onContextChange() {
    const panes = sidePanes();
    for (const b of settingsButtons) b.style.display = panes.length ? '' : 'none';
    if (!panes.length && sideOpen) toggleSide(false);
    const now = inTable();
    if (now === wasInTable) return;
    wasInTable = now;
    if (now) openRightPane('id-right-menu-table');
    if (mode === 'ribbon') renderTabs();
  }
  let renderedTabs = '';
  const renderTabs = () => {
    const tabs = [...profile.tabs, ...contextualTabs(), ...(inTable() ? TABLE_TAB_LABELS : [])];
    if (!tabs.some(([t]) => t === activeTab)) activeTab = 'home';
    const key = tabs.map(([t]) => t).join(',') + '|' + activeTab;
    // The vendor's tab row changes class often; nothing to do unless our tabs or the active one changed.
    if (key === renderedTabs) return;
    {
      renderedTabs = key;
      tablist.replaceChildren();
      for (const [tab, label] of tabs) {
        const li = el('li', 'lsw-tab', label);
        li.setAttribute('role', 'tab');
        li.setAttribute('aria-selected', String(tab === activeTab));
        li.addEventListener('mousedown', (e) => e.preventDefault());
        li.addEventListener('click', () => {
          activeTab = tab;
          activateVendorTab(tab);
          renderTabs();
        });
        tablist.appendChild(li);
      }
    }
    panelFor(activeTab);
    for (const [tab, p] of builtPanels) p.dataset.active = String(tab === activeTab);
    fitRibbon();
  };
  const ribbonMore = iconButton(icon('lsw-more'), '更多', (n) => {
    const p = builtPanels.get(activeTab);
    if (p) openPop(n, [...p.querySelectorAll<HTMLElement>(':scope > [data-overflow="true"]')]);
  });
  ribbonMore.style.display = 'none';
  ribbonMore.style.marginLeft = '8px';
  ribbonCard.insertBefore(ribbonMore, ribbonCard.lastElementChild);
  /** Groups that do not fit go, from the right, into the ··· popover when collapsing the ribbon. */
  function fitRibbon() {
    closePop();
    const p = builtPanels.get(activeTab);
    ribbonMore.style.display = 'none';
    if (!p) return;
    const items = [...p.children] as HTMLElement[];
    for (const n of items) {
      n.style.display = '';
      n.removeAttribute('data-overflow');
    }
    if (p.scrollWidth <= p.clientWidth + 1) return;
    ribbonMore.style.display = '';
    for (let i = items.length - 1; i > 0 && p.scrollWidth > p.clientWidth + 1; i--) {
      const n = items[i]!;
      n.style.display = 'none';
      if (!n.classList.contains('lsw-div')) n.dataset.overflow = 'true';
    }
    for (let i = items.length - 1; i >= 0; i--) {
      const n = items[i]!;
      if (n.style.display === 'none') continue;
      if (n.classList.contains('lsw-div')) n.style.display = 'none';
      break;
    }
  }
  let ribbonWidth = 0;
  new (win as unknown as { ResizeObserver: typeof ResizeObserver }).ResizeObserver(() => {
    if (mode !== 'ribbon' || ribbonCard.clientWidth === ribbonWidth) return;
    ribbonWidth = ribbonCard.clientWidth;
    fitRibbon();
  }).observe(ribbonCard);

  // ---- modes -----------------------------------------------------------------------------------------------------
  try {
    const stored = win.localStorage.getItem(MODE_KEY);
    if (stored === 'ribbon' || stored === 'minimal' || stored === 'hidden') mode = stored;
  } catch {
    /* storage may be unavailable */
  }
  const relayout = () => {
    try {
      const viewport = w[app]?.getController?.('Viewport')?.getView?.('Viewport');
      const item = viewport?.vlayout?.getItem?.('toolbar');
      if (item) {
        // The mode's height, not a measurement: a frame laid out while hidden (a kept-mounted Sidebar tab) measures 0, and
        // the document area then overran the frame by the whole toolbar.
        const height = CHROME_HEIGHT[mode];
        toolbar.style.setProperty('height', `${height}px`, 'important');
        if (item.height !== height) item.height = height;
        viewport?.vlayout?.doLayout?.();
      }
    } catch {
      /* vendor layout is best effort */
    }
    try {
      w.Common?.NotificationCenter?.trigger('layout:changed', 'toolbar');
    } catch {
      /* vendor layout is best effort */
    }
    win.dispatchEvent(new (win as unknown as { Event: typeof Event }).Event('resize'));
  };
  // A frame shown again after being hidden, or resized, lays out anew with the mode's toolbar height.
  let relayoutQueued = false;
  const relayoutSoon = () => {
    if (relayoutQueued) return;
    relayoutQueued = true;
    win.requestAnimationFrame(() => {
      relayoutQueued = false;
      relayout();
    });
  };
  win.addEventListener('resize', () => {
    const item = w[app]?.getController?.('Viewport')?.getView?.('Viewport')?.vlayout?.getItem?.('toolbar');
    if (item && item.height !== CHROME_HEIGHT[mode]) relayoutSoon();
  });
  doc.addEventListener('visibilitychange', () => {
    if (doc.visibilityState === 'visible') relayoutSoon();
  });
  function setMode(next: Mode, remember = true) {
    closeMenus();
    closePop();
    if (next !== 'hidden') lastVisible = next;
    mode = next;
    chrome.dataset.mode = next;
    minimal.style.display = next === 'minimal' ? '' : 'none';
    ribbon.style.display = next === 'ribbon' ? '' : 'none';
    doc.body.classList.toggle('lsd-compact-hidden', next === 'hidden');
    // A vendor input lives in one place; the minimal row and the ribbon each get fresh controls.
    proxies.length = 0;
    headingButtons.length = 0;
    tiles.length = 0;
    returnNatives();
    builtPanels.clear();
    panels.replaceChildren();
    row.replaceChildren();
    renderedTabs = '';
    if (next === 'minimal') fillMinimal();
    if (next === 'ribbon') renderTabs();
    syncAll();
    syncStyle();
    if (remember) {
      try {
        win.localStorage.setItem(MODE_KEY, next);
      } catch {
        /* storage may be unavailable */
      }
    }
    relayout();
    win.setTimeout(relayout, 80);
  }
  // A readonly document is read without the toolbar: every control on it edits. The lawyer's own toolbar choice is not
  // touched (nothing is stored) and comes back when the document is unlocked.
  let beforeReadonly: Mode | null = null;
  const applyReadonly = (readonly: boolean) => {
    doc.body.classList.toggle('lsd-compact-readonly', readonly);
    if (readonly) {
      if (beforeReadonly === null) beforeReadonly = mode;
      if (mode !== 'hidden') setMode('hidden', false);
    } else if (beforeReadonly !== null) {
      const restored = beforeReadonly;
      beforeReadonly = null;
      setMode(restored, false);
    }
  };
  (win as unknown as { __lsdChromeReadonly?: (readonly: boolean) => void }).__lsdChromeReadonly = applyReadonly;
  const show = el('button', '', '显示工具栏');
  show.id = 'lsw-show';
  show.type = 'button';
  show.addEventListener('click', () => setMode(lastVisible));
  doc.body.appendChild(show);
  doc.addEventListener(
    'keydown',
    (e) => {
      if (e.key === 'F1' && (e.metaKey || e.ctrlKey)) {
        e.preventDefault();
        if (beforeReadonly !== null) return;
        setMode(mode === 'hidden' ? lastVisible : 'hidden');
      }
    },
    true,
  );
  // Contextual tabs (header/footer, pivot, table design) come and go with the selection.
  const tabBox = vendorBar.querySelector('.box-tabs');
  if (tabBox)
    new Observer(() => {
      if (mode === 'ribbon') win.requestAnimationFrame(renderTabs);
    }).observe(tabBox, { subtree: true, attributes: true, attributeFilter: ['class', 'style'] });

  // ---- AI 编辑 card: what the lawyer wants done with the passage --------------------------------------------------
  const AI_ASKS = ['润色', '精简', '扩写', '更正式', '改错别字', '译成英文'] as const;
  const aiCard = el('div');
  aiCard.id = 'lsw-ai-card';
  doc.body.appendChild(aiCard);
  const closeAiCard = () => {
    aiCard.style.display = 'none';
    aiCard.replaceChildren();
  };
  /** The card under the place it was asked from: a line to write in, compact quick asks, and send. */
  function openAiCard(at: DOMRect, text: string): void {
    closeMenus();
    closePop();
    aiCard.replaceChildren();
    const head = el('div', 'lsw-ai-head');
    const mark = el('span', 'lsw-ico');
    mark.style.backgroundImage = icon('lsw-ai');
    head.append(
      mark,
      el('span', 'lsw-ai-title', 'AI 编辑'),
      el('span', 'lsw-ai-quote', `「${text.length > 24 ? `${text.slice(0, 24)}…` : text}」`),
    );
    const line = el('div', 'lsw-ai-line');
    const input = el('input');
    input.type = 'text';
    input.placeholder = '告诉小简怎么改这段，回车发送';
    input.maxLength = 500;
    const send = el('button', 'lsw-ai-send');
    send.type = 'button';
    send.title = '发送';
    const go = (instruction: string) => {
      const ask = instruction.trim();
      if (!ask) return;
      closeAiCard();
      postAskAssistant(text, ask);
    };
    send.addEventListener('click', () => go(input.value));
    // The editor listens to keys on the whole page; typing here is the card's alone.
    for (const type of ['keydown', 'keypress', 'keyup', 'input', 'compositionstart', 'compositionend'] as const)
      input.addEventListener(type, (e) => e.stopPropagation());
    input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && !e.isComposing) {
        e.preventDefault();
        go(input.value);
      }
      if (e.key === 'Escape') closeAiCard();
    });
    input.addEventListener('input', () => send.toggleAttribute('disabled', !input.value.trim()));
    send.setAttribute('disabled', '');
    line.append(input, send);
    const chips = el('div', 'lsw-ai-chips');
    for (const ask of AI_ASKS) {
      const chip = el('button', 'lsw-ai-chip', ask);
      chip.type = 'button';
      chip.addEventListener('mousedown', (e) => e.preventDefault());
      chip.addEventListener('click', () => go(ask));
      chips.appendChild(chip);
    }
    aiCard.append(head, line, chips);
    aiCard.style.display = 'block';
    const vw = doc.documentElement.clientWidth;
    const vh = doc.documentElement.clientHeight;
    const width = aiCard.offsetWidth;
    aiCard.style.left = `${Math.max(8, Math.min(at.left, vw - width - 8))}px`;
    const below = at.bottom + 6;
    aiCard.style.top = `${below + aiCard.offsetHeight > vh - 8 ? Math.max(8, at.top - aiCard.offsetHeight - 6) : below}px`;
    win.setTimeout(() => input.focus(), 0);
  }
  doc.addEventListener(
    'pointerdown',
    (e) => {
      if (aiCard.style.display === 'block' && !aiCard.contains(e.target as Node)) closeAiCard();
    },
    true,
  );

  // ---- selection bar (Word) -------------------------------------------------------------------------------------
  if (profile.writing) installSelectionBar();
  function installSelectionBar(): void {
    const bubble = el('div');
    bubble.id = 'lsw-bubble';
    doc.body.appendChild(bubble);
    const selectedText = (): string => {
      try {
        const a = api() as { asc_GetSelectedText?: (b?: boolean) => string } | undefined;
        return String(a?.asc_GetSelectedText?.(false) ?? '').trim();
      } catch {
        return '';
      }
    };
    const ai = textButton('AI 编辑', 'lsw-ai', () => {
      const text = selectedText();
      if (text) openAiCard(bubble.getBoundingClientRect(), text);
    });
    ai.classList.add('lsw-ai');
    ai.querySelector('.lsw-caret')?.remove();
    bubble.append(ai, el('span', 'lsw-div'));
    const fill = () => {
      for (const n of bubble.querySelectorAll('[data-slot]')) n.remove();
      for (const id of [
        'slot-btn-incfont',
        'slot-btn-decfont',
        'slot-btn-bold',
        'slot-btn-italic',
        'slot-btn-underline',
        'slot-btn-strikeout',
        'slot-btn-highlight',
        'slot-btn-fontcolor',
      ]) {
        const n = proxy(id);
        if (n) bubble.appendChild(n);
      }
    };
    const hide = () => {
      bubble.style.display = 'none';
    };
    doc.addEventListener(
      'pointerup',
      (e) => {
        const target = e.target as Element | null;
        if (
          target?.closest?.(
            '#toolbar, #statusbar, #left-menu, #right-menu, #about-menu-panel, .lsw-menu, .lsw-pop, #lsw-bubble, .dropdown-menu, .asc-window, #id-popover, #lsw-comment, #lsw-handle, #lsw-ai-card, #lsw-outline, #lsw-thumbs-tab, #lsw-left-collapse',
          )
        )
          return;
        win.setTimeout(() => {
          if (!selectedText()) {
            hide();
            return;
          }
          fill();
          bubble.style.display = 'flex';
          const width = bubble.offsetWidth;
          bubble.style.left = `${Math.max(8, Math.min(e.clientX - width / 2, doc.documentElement.clientWidth - width - 8))}px`;
          bubble.style.top = `${Math.max(8, e.clientY - 56)}px`;
        }, 30);
      },
      true,
    );
    const area = doc.getElementById('editor_sdk') ?? doc.body;
    area.addEventListener(
      'pointerdown',
      (e) => {
        if (!bubble.contains(e.target as Node)) hide();
      },
      true,
    );
    doc.addEventListener('keydown', hide);
    area.addEventListener('wheel', hide, { passive: true });
  }

  // ---- paragraph handle (Word): compact block handle beside the current paragraph and its menu -- ---------------
  if (profile.writing) installBlockHandle();
  function installBlockHandle(): void {
    type Bounds = { Left: number; Top: number; Right: number; Bottom: number };
    type Para = {
      Pages?: { Y: number; FirstLine?: number }[];
      Lines?: { Y: number; Metrics?: { Ascent?: number; Descent?: number } }[];
      GetLineBounds?: (i: number) => Bounds;
      Get_PageBounds?: (i: number) => Bounds;
      GetAbsolutePage?: (i: number) => number;
      Get_AbsolutePage?: (i: number) => number;
      IsTableCellContent?: () => boolean;
      GetText?: () => string;
      SelectThisElement?: () => void;
      MoveCursorToEndPos?: (b: boolean) => void;
      IsEmpty?: () => boolean;
    };
    type Logic = {
      GetCurrentParagraph?: () => Para | null;
      StartAction?: (d: number) => void;
      FinalizeAction?: () => void;
      AddNewParagraph?: () => void;
      Remove?: (dir: number, a: boolean, b: boolean, c: boolean) => void;
      UpdateSelection?: () => void;
      UpdateInterface?: () => void;
      IsSelectionLocked?: (t: number) => boolean;
    };
    const word = () => {
      const a = api() as
        | {
            WordControl?: {
              m_oLogicDocument?: Logic;
              m_oDrawingDocument?: {
                ConvertCoordsToCursorWR?: (x: number, y: number, p: number) => { X: number; Y: number };
              };
            };
            Copy?: () => void;
            Cut?: () => void;
          }
        | undefined;
      return { a, ld: a?.WordControl?.m_oLogicDocument, dd: a?.WordControl?.m_oDrawingDocument };
    };
    const viewer = doc.getElementById('id_viewer') ?? doc.getElementById('editor_sdk');
    const handle = el('div');
    handle.id = 'lsw-handle';
    handle.title = '段落';
    handle.style.backgroundImage = icon('lsw-handle');
    const shade = el('div');
    shade.id = 'lsw-para-shade';
    // Compact 添加批注 at the page's right margin, level with the paragraph.
    const comment = el('div');
    comment.id = 'lsw-comment';
    comment.title = '添加批注';
    comment.style.backgroundImage = icon('lsw-comment');
    comment.addEventListener('mousedown', (e) => e.preventDefault());
    comment.addEventListener('click', () => {
      const add = doc.querySelector<HTMLElement>('#toolbar [id^="tlbtn-addcomment"]');
      (add?.tagName === 'BUTTON' ? add : add?.querySelector<HTMLButtonElement>('button'))?.click();
    });
    doc.body.append(shade, handle, comment);
    let current: { para: Para; box: { left: number; top: number; right: number; bottom: number } } | null = null;
    const toScreen = (b: Bounds, page: number) => {
      const { dd } = word();
      const v = viewer?.getBoundingClientRect();
      const tl = dd?.ConvertCoordsToCursorWR?.(b.Left, b.Top, page);
      const br = dd?.ConvertCoordsToCursorWR?.(b.Right, b.Bottom, page);
      if (!v || !tl || !br) return null;
      return { left: v.left + tl.X, top: v.top + tl.Y, right: v.left + br.X, bottom: v.top + br.Y };
    };
    const hideHandle = () => {
      handle.style.display = 'none';
      comment.style.display = 'none';
      if (!handle.hasAttribute('data-open')) shade.style.display = 'none';
    };
    const place = () => {
      if (handle.hasAttribute('data-open')) return;
      // The comment card stands where the handle and the margin button would: they wait until it closes.
      const card = doc.getElementById('id-popover');
      const look = card && win.getComputedStyle(card);
      if (
        card &&
        look &&
        card.getBoundingClientRect().width > 0 &&
        look.display !== 'none' &&
        look.visibility !== 'hidden'
      )
        return hideHandle();
      try {
        const { ld } = word();
        const para = ld?.GetCurrentParagraph?.();
        if (!para || para.IsTableCellContent?.()) return hideHandle();
        const page = para.GetAbsolutePage?.(0) ?? para.Get_AbsolutePage?.(0) ?? 0;
        const whole = para.Get_PageBounds?.(0);
        // The first line's text (baseline less ascent to baseline plus descent), not the line box with its spacing.
        const first = para.Pages?.[0];
        const l = first ? para.Lines?.[first.FirstLine ?? 0] : undefined;
        const line =
          first && l && whole
            ? {
                Left: whole.Left,
                Right: whole.Right,
                Top: first.Y + l.Y - (l.Metrics?.Ascent ?? 0),
                Bottom: first.Y + l.Y + (l.Metrics?.Descent ?? 0),
              }
            : para.GetLineBounds?.(0);
        const lineBox = line ? toScreen(line, page) : null;
        const wholeBox = whole ? toScreen(whole, page) : null;
        const v = viewer?.getBoundingClientRect();
        if (!lineBox || !wholeBox || !v || lineBox.top < v.top || lineBox.bottom > v.bottom) return hideHandle();
        current = { para, box: wholeBox };
        handle.style.left = `${Math.round(lineBox.left - 30)}px`;
        handle.style.top = `${Math.round((lineBox.top + lineBox.bottom) / 2 - 12)}px`;
        handle.style.display = 'block';
        const limits = (ld as { Get_PageLimits?: (p: number) => { XLimit: number } } | undefined)?.Get_PageLimits?.(
          page,
        );
        const edge = limits && line ? toScreen({ ...line, Left: limits.XLimit, Right: limits.XLimit }, page) : null;
        if (edge) {
          comment.style.left = `${Math.round(edge.left - 38)}px`;
          comment.style.top = handle.style.top;
          comment.style.display = 'block';
        }
      } catch {
        hideHandle();
      }
    };
    let placeTimer: number | undefined;
    const placeSoon = (ms = 60) => {
      win.clearTimeout(placeTimer);
      placeTimer = win.setTimeout(place, ms);
    };
    const area = doc.getElementById('editor_sdk') ?? doc.body;
    area.addEventListener('pointerup', () => placeSoon(), true);
    doc.addEventListener('keyup', () => placeSoon(150), true);
    area.addEventListener(
      'wheel',
      () => {
        hideHandle();
        placeSoon(250);
      },
      { passive: true },
    );
    win.addEventListener('resize', () => placeSoon(200));

    const run = (f: () => void) => {
      try {
        f();
      } catch {
        /* the vendor refuses in locked places */
      }
    };
    const vendorPress = (slot: string) => vendor(slot)?.main?.click();
    const todo = todoList;
    const cells: { icon: string; title: string; run: () => void; on?: () => boolean }[] = [
      { icon: 'lsw-text', title: '正文', run: () => applyStyle('Normal'), on: () => paraStyle === 'Normal' },
      ...[1, 2, 3, 4, 5, 6].map((n) => ({
        icon: `lsw-h${n}`,
        title: `标题 ${n}`,
        run: () => applyStyle(`Heading ${n}`),
        on: () => new RegExp(`heading\\s*${n}$`, 'i').test(paraStyle),
      })),
      { icon: 'lsw-bullets', title: '无序列表', run: () => vendorPress('slot-btn-markers') },
      { icon: 'lsw-numbering', title: '有序列表', run: () => vendorPress('slot-btn-numbering') },
      { icon: 'lsw-todo', title: '待办', run: todo },
      ...(
        [
          ['left', '左对齐'],
          ['center', '居中'],
          ['right', '右对齐'],
          ['just', '两端对齐'],
        ] as const
      ).map(([k, title]) => ({
        icon: `lsw-align-${k}`,
        title,
        run: () => vendorPress(`slot-btn-align-${k}`),
        on: () => !!vendor(`slot-btn-align-${k}`)?.main?.classList.contains('active'),
      })),
      { icon: 'lsw-quote', title: '引用', run: () => applyStyle('Quote'), on: () => /quote/i.test(paraStyle) },
    ];
    const insertBelow = (then: (row: HTMLElement) => void) => (row: HTMLElement) => {
      const { ld } = word();
      if (current) {
        run(() => {
          current!.para.MoveCursorToEndPos?.(false);
          ld?.StartAction?.(0);
          ld?.AddNewParagraph?.();
          ld?.FinalizeAction?.();
          ld?.UpdateSelection?.();
          ld?.UpdateInterface?.();
        });
      }
      then(row);
    };
    const selectPara = () => {
      if (!current) return false;
      run(() => {
        current!.para.SelectThisElement?.();
        word().ld?.UpdateSelection?.();
      });
      return true;
    };
    const openBlockMenu = () => {
      if (handle.hasAttribute('data-open')) {
        closeMenus();
        return;
      }
      closeMenus();
      closePop();
      closeVendorMenus();
      if (!current) place();
      if (!current) return;
      const menu = el('div', 'lsw-menu lsw-block-menu');
      menu.appendChild(el('div', 'lsw-menu-title', '样式'));
      const grid = el('div', 'lsw-grid');
      for (const c of cells) {
        const cell = el('div', 'lsw-cell');
        cell.title = c.title;
        cell.style.backgroundImage = icon(c.icon);
        if (c.on?.()) cell.dataset.on = 'true';
        cell.addEventListener('mousedown', (e) => e.preventDefault());
        cell.addEventListener('click', () => {
          closeMenus();
          c.run();
        });
        grid.appendChild(cell);
      }
      menu.append(grid, el('hr'));
      const rows: { label: string; icon: string; run?: () => void; sub?: () => Item[] }[] = [
        {
          label: 'AI 编辑',
          icon: 'lsw-ai-edit',
          run: () => {
            const text = String(current?.para.GetText?.() ?? '').trim();
            if (text) openAiCard(handle.getBoundingClientRect(), text);
          },
        },
        {
          label: '在下方插入',
          icon: 'lsw-insert',
          sub: () =>
            panelItems('ins')
              .filter((i) => INSERT_BELOW.includes(i.label))
              .map((i) => ({ ...i, run: insertBelow((row) => i.run?.(row)) })),
        },
        { label: '复制', icon: 'lsw-copy', run: () => selectPara() && run(() => word().a?.Copy?.()) },
        { label: '剪切', icon: 'lsw-cut', run: () => selectPara() && run(() => word().a?.Cut?.()) },
        {
          label: '删除',
          icon: 'lsw-delete',
          run: () => {
            if (!selectPara()) return;
            const { ld } = word();
            run(() => {
              ld?.StartAction?.(0);
              ld?.Remove?.(1, true, false, true);
              // The emptied paragraph goes too when removing the block.
              if (ld?.GetCurrentParagraph?.()?.IsEmpty?.()) ld?.Remove?.(1, true, false, true);
              ld?.FinalizeAction?.();
            });
          },
        },
      ];
      for (const r of rows) {
        const row = el('div', `lsw-item${r.sub ? ' lsw-sub' : ''}`);
        const i = el('span', 'lsw-ico');
        i.style.backgroundImage = icon(r.icon);
        row.append(i, el('span', '', r.label));
        row.addEventListener('mousedown', (e) => e.preventDefault());
        if (r.sub) {
          const openSub = () => {
            row.dataset.open = 'true';
            openMenu(row, r.sub!(), { side: true, level: 1 });
          };
          row.addEventListener('mouseenter', openSub);
          row.addEventListener('click', openSub);
        } else {
          row.addEventListener('mouseenter', () => {
            closeMenus(1);
            row.parentElement?.querySelector('[data-open="true"]')?.removeAttribute('data-open');
          });
          row.addEventListener('click', () => {
            closeMenus();
            r.run?.();
          });
        }
        menu.appendChild(row);
      }
      doc.body.appendChild(menu);
      const h = handle.getBoundingClientRect();
      const vw = doc.documentElement.clientWidth;
      const vh = doc.documentElement.clientHeight;
      let left = h.left - menu.offsetWidth - 6;
      if (left < 8) left = Math.min(h.right + 6, vw - menu.offsetWidth - 8);
      menu.style.left = `${left}px`;
      menu.style.top = `${Math.max(8, Math.min(h.top - 8, vh - menu.offsetHeight - 8))}px`;
      menus.push(menu);
      handle.setAttribute('data-open', 'true');
      const b = current.box;
      Object.assign(shade.style, {
        display: 'block',
        left: `${b.left - 6}px`,
        top: `${b.top}px`,
        width: `${b.right - b.left + 12}px`,
        height: `${b.bottom - b.top}px`,
      });
    };
    handle.addEventListener('mousedown', (e) => e.preventDefault());
    handle.addEventListener('click', openBlockMenu);
    // The handle's menu went (any way a menu goes): the handle and the shade return to rest.
    new Observer(() => {
      if (handle.hasAttribute('data-open') && !menus.some((m) => m.classList.contains('lsw-block-menu'))) {
        handle.removeAttribute('data-open');
        shade.style.display = 'none';
        placeSoon(30);
      }
    }).observe(doc.body, { childList: true });
  }

  // ---- About / legal notice entry (AGPL-3.0 Section 5(d) & 13, edit and read-only modes) -----------------------
  const aboutPanel = () => doc.getElementById('about-menu-panel') as HTMLElement | null;
  const isAboutOpen = () => {
    const panel = aboutPanel();
    return !!panel && panel.style.display !== 'none' && win.getComputedStyle(panel).display !== 'none';
  };
  const closeAboutPanel = () => {
    const btn = doc.getElementById('left-btn-about') as HTMLElement | null;
    if (btn?.classList.contains('active')) btn.click();
    const panel = aboutPanel();
    if (panel && isAboutOpen()) panel.style.display = 'none';
    win.setTimeout(syncAboutState, 0);
  };
  const ensureAboutCloseButton = () => {
    const panel = aboutPanel();
    if (!panel || !isAboutOpen() || panel.children.length === 0) return;
    if (doc.getElementById('lsw-about-close')) return;
    const closeBtn = el('button', '', '关闭');
    closeBtn.id = 'lsw-about-close';
    closeBtn.type = 'button';
    closeBtn.setAttribute('aria-label', '关闭关于文档引擎');
    closeBtn.addEventListener('mousedown', (e) => e.preventDefault());
    closeBtn.addEventListener('click', closeAboutPanel);
    panel.appendChild(closeBtn);
  };
  const syncAboutState = () => {
    const open = isAboutOpen();
    doc.body.classList.toggle('lsd-compact-about-open', open);
    if (open) ensureAboutCloseButton();
  };
  function openAboutPanel(): void {
    closeMenus();
    closePop();
    const btn = doc.getElementById('left-btn-about') as HTMLButtonElement | null;
    if (btn && !btn.classList.contains('active')) {
      const wasDisabled = btn.disabled;
      if (wasDisabled) btn.disabled = false;
      btn.click();
      if (wasDisabled) btn.disabled = true;
    }
    win.setTimeout(syncAboutState, 0);
    win.setTimeout(syncAboutState, 80);
  }
  const mountAboutStatusButton = () => {
    if (doc.getElementById('lsw-about-btn')) return;
    const target =
      (app === 'SSE'
        ? doc.getElementById('status-zoom-box')
        : doc.querySelector<HTMLElement>('#statusbar .statusbar > .status-group:last-of-type')) ??
      doc.querySelector<HTMLElement>('#statusbar .statusbar') ??
      doc.getElementById('statusbar');
    if (!target) return;
    const aboutBtn = el('button', '', '关于');
    aboutBtn.id = 'lsw-about-btn';
    aboutBtn.type = 'button';
    aboutBtn.title = '关于文档引擎与开源许可';
    aboutBtn.setAttribute('aria-label', '关于文档引擎与开源许可');
    aboutBtn.addEventListener('mousedown', (e) => e.preventDefault());
    aboutBtn.addEventListener('click', () => {
      if (isAboutOpen()) closeAboutPanel();
      else openAboutPanel();
    });
    target.appendChild(aboutBtn);
  };
  const aboutEl = aboutPanel();
  if (aboutEl) {
    new Observer(() => win.setTimeout(syncAboutState, 0)).observe(aboutEl, {
      attributes: true,
      childList: true,
      attributeFilter: ['style', 'class'],
    });
  }
  doc.addEventListener(
    'keydown',
    (e) => {
      if (e.key === 'Escape' && isAboutOpen()) {
        e.preventDefault();
        closeAboutPanel();
      }
    },
    true,
  );
  mountAboutStatusButton();

  // ---- side panels -----------------------------------------------------------------------------------------------
  const sideSwitch = (slot: string, on: boolean): boolean => {
    const box = doc.querySelector<HTMLInputElement>(`#${slot} input[type="checkbox"]`);
    if (!box) return false;
    if (box.checked !== on) box.click();
    return box.checked === on;
  };
  const leftMenu = doc.getElementById('left-menu') as HTMLElement | null;
  const navPanel = doc.getElementById('left-panel-navigation') as HTMLElement | null;
  const isLeftBoxVisible = (node: HTMLElement | null): boolean => {
    if (!node) return false;
    if (node.classList.contains('plugin-panel')) return node.classList.contains('active');
    return node.style.display !== 'none' && win.getComputedStyle(node).display !== 'none';
  };
  const leftMenuVisible = () =>
    !!leftMenu && leftMenu.style.display !== 'none' && win.getComputedStyle(leftMenu).display !== 'none';
  const leftPanelBoxes = () => [
    ...doc.querySelectorAll<HTMLElement>(
      '#left-menu .left-panel > .content-box, #left-menu .left-panel > .plugin-panel',
    ),
  ];
  const activeLeftBoxes = () => leftPanelBoxes().filter(isLeftBoxVisible);
  const leftPanelOpen = () => leftMenuVisible() && activeLeftBoxes().length > 0;
  const outlineOpen = () => leftMenuVisible() && isLeftBoxVisible(navPanel);
  const thumbsHost = () =>
    (doc.getElementById('id_panel_thumbnails') ?? doc.getElementById('id_thumbnails')) as HTMLElement | null;
  const thumbsOpen = () => {
    if (app !== 'PE') return false;
    const host = thumbsHost();
    return !!host && host.getBoundingClientRect().width > 16;
  };
  const relayoutLeft = () => {
    try {
      const viewport = w[app]?.getController?.('Viewport')?.getView?.('Viewport');
      const leftItem = viewport?.hlayout?.getItem?.('left');
      if (leftItem?.resize && typeof leftItem.resize.min === 'number' && leftItem.resize.min > 220) {
        leftItem.resize.min = 220;
      }
      viewport?.hlayout?.doLayout?.();
    } catch {
      /* vendor layout is best effort */
    }
    try {
      w.Common?.NotificationCenter?.trigger('layout:changed', 'leftmenu');
    } catch {
      /* vendor layout is best effort */
    }
    try {
      const a = api() as { asc_Resize?: () => void; WordControl?: { OnResize?: (b?: boolean) => void } } | undefined;
      if (app === 'SSE') a?.asc_Resize?.();
      else a?.WordControl?.OnResize?.(true);
    } catch {
      /* resize nudge is best effort */
    }
  };
  const setSlidesThumbs = (show: boolean) => {
    const a = api() as
      { ShowThumbnails?: (v: boolean) => void; WordControl?: { OnResize?: (b?: boolean) => void } } | undefined;
    if (typeof a?.ShowThumbnails === 'function') {
      a.ShowThumbnails(show);
    } else {
      const btn = doc.getElementById('left-btn-thumbs') as HTMLElement | null;
      if (btn && btn.classList.contains('active') !== show) btn.click();
    }
    win.setTimeout(() => {
      a?.WordControl?.OnResize?.(true);
      syncLeftChrome(true);
    }, 60);
  };
  const leftCollapse = el('button', '');
  leftCollapse.id = 'lsw-left-collapse';
  leftCollapse.type = 'button';
  leftCollapse.innerHTML =
    '<svg viewBox="0 0 12 12" fill="none" aria-hidden="true"><path d="M7.5 2.5 4 6l3.5 3.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  leftCollapse.addEventListener('mousedown', (e) => e.preventDefault());
  leftCollapse.addEventListener('click', () => {
    if (leftPanelOpen()) {
      if (outlineOpen()) {
        const closeBtn =
          doc.querySelector<HTMLElement>('#navigation-btn-close button') ??
          (doc.getElementById('left-btn-navigation') as HTMLElement | null);
        closeBtn?.click();
      } else {
        const activeBtn = doc.querySelector<HTMLElement>('#left-menu .tool-menu-btns .btn.active');
        if (activeBtn) activeBtn.click();
        else sideSwitch('slot-chk-leftmenu', false);
      }
      win.setTimeout(() => syncLeftChrome(true), 40);
      return;
    }
    if (thumbsOpen()) setSlidesThumbs(false);
  });
  doc.body.appendChild(leftCollapse);

  const positionLeftCollapse = () => {
    const panel = leftPanelOpen();
    if (panel && leftMenu) {
      const anchor = activeLeftBoxes().find((box) => box.getBoundingClientRect().width > 16) ?? leftMenu;
      const rect = anchor.getBoundingClientRect();
      if (rect.width > 16) {
        const label = outlineOpen() ? '收起大纲' : '收起侧栏';
        leftCollapse.title = label;
        leftCollapse.setAttribute('aria-label', label);
        leftCollapse.style.left = `${Math.round(rect.right)}px`;
        leftCollapse.style.display = 'flex';
        return;
      }
    }
    if (!panel && thumbsOpen()) {
      const rect = thumbsHost()!.getBoundingClientRect();
      if (rect.width > 16) {
        leftCollapse.title = '收起幻灯片缩略图';
        leftCollapse.setAttribute('aria-label', '收起幻灯片缩略图');
        leftCollapse.style.left = `${Math.round(rect.right)}px`;
        leftCollapse.style.display = 'flex';
        return;
      }
    }
    leftCollapse.style.display = 'none';
  };

  let lastLeftPanelOpen: boolean | null = null;
  let lastThumbsOpen: boolean | null = null;
  let openingLeftPanel = false;
  const syncLeftChrome = (forceRelayout = false) => {
    const panel = leftPanelOpen();
    const outline = outlineOpen();
    const thumbs = thumbsOpen();
    doc.body.classList.toggle('lsd-compact-left-panel-open', panel);
    doc.body.classList.toggle('lsd-compact-outline-open', outline);
    doc.body.classList.toggle('lsd-compact-thumbs-open', thumbs);
    if (app !== 'PE' && !panel && !openingLeftPanel) sideSwitch('slot-chk-leftmenu', false);
    const changed = forceRelayout || panel !== lastLeftPanelOpen || thumbs !== lastThumbsOpen;
    lastLeftPanelOpen = panel;
    lastThumbsOpen = thumbs;
    if (changed) {
      relayoutLeft();
      win.requestAnimationFrame(positionLeftCollapse);
      win.setTimeout(positionLeftCollapse, 90);
    } else {
      positionLeftCollapse();
    }
  };
  const openLeftPanelByButton = (buttonId: string, alreadyOpen?: () => boolean) => {
    openingLeftPanel = true;
    doc.getElementById(EARLY_ID)?.remove();
    sideSwitch('slot-chk-leftmenu', true);
    win.setTimeout(() => {
      try {
        if (!alreadyOpen?.()) (doc.getElementById(buttonId) as HTMLElement | null)?.click();
        if (leftMenu) {
          const widthKey = `${app.toLowerCase()}-mainmenu-width`;
          let storedWidth: string | null = null;
          try {
            storedWidth = win.localStorage.getItem(widthKey);
          } catch {
            /* storage may be unavailable */
          }
          if (!storedWidth && parseInt(leftMenu.style.width, 10) >= 295) {
            leftMenu.style.width = '256px';
          }
        }
      } finally {
        openingLeftPanel = false;
        syncLeftChrome(true);
      }
    }, 60);
  };
  if (profile.writing) {
    const outline = el('button', 'lsw-edge-tab', '大纲');
    outline.id = 'lsw-outline';
    outline.type = 'button';
    outline.title = '展开大纲';
    outline.setAttribute('aria-label', '展开大纲');
    outline.addEventListener('click', () => openLeftPanelByButton('left-btn-navigation', outlineOpen));
    doc.body.appendChild(outline);

    // Anchor clicked outline headings near the top of the viewport instead of leaving them at the bottom edge.
    type OutlineXY = { Y: number; PageNum: number };
    type OutlineManager = {
      get_CurrentPosition?: () => number;
      GetDestinationXY?: (index: number) => OutlineXY | null;
    };
    type WordScrollControl = {
      m_oLogicDocument?: {
        GetCurrentParagraph?: () => { GetStartPosXY?: () => OutlineXY | null } | null;
      };
      m_oDrawingDocument?: { m_lCountCalculatePages?: number };
      m_oEditor?: { HtmlElement?: { height?: number } };
      m_oScrollVerApi?: { scrollToY?: (y: number, silent: boolean) => void };
      m_dScrollY_max?: number;
      m_dDocumentHeight?: number;
      m_bIsUpdateTargetNoAttack?: boolean;
      GetVerticalScrollTo?: (y: number, page: number) => number;
      OnScroll?: () => void;
    };
    let anchorTimer: number | undefined;
    const scrollOutlineHeadingNearTop = (itemIndex: number, isBeginning: boolean, tries = 8) => {
      try {
        const editorApi = ((win as unknown as { Asc?: { editor?: unknown } }).Asc?.editor ?? api()) as
          | {
              asc_GetDocumentOutlineManager?: () => OutlineManager | null;
              WordControl?: WordScrollControl;
            }
          | undefined;
        const ctrl = editorApi?.WordControl;
        if (!ctrl || !ctrl.m_oScrollVerApi?.scrollToY) return;
        if (isBeginning) {
          ctrl.m_bIsUpdateTargetNoAttack = true;
          ctrl.m_oScrollVerApi.scrollToY(0, false);
          ctrl.OnScroll?.();
          return;
        }
        if (typeof ctrl.GetVerticalScrollTo !== 'function') return;
        const outlineMgr = editorApi.asc_GetDocumentOutlineManager?.() ?? null;
        const currentPos = outlineMgr?.get_CurrentPosition?.();
        const xy =
          (itemIndex >= 0 ? outlineMgr?.GetDestinationXY?.(itemIndex) : null) ??
          (typeof currentPos === 'number' && currentPos >= 0 ? outlineMgr?.GetDestinationXY?.(currentPos) : null) ??
          ctrl.m_oLogicDocument?.GetCurrentParagraph?.()?.GetStartPosXY?.() ??
          null;
        if (!xy || typeof xy.Y !== 'number' || !Number.isFinite(xy.Y)) {
          if (tries > 1) {
            anchorTimer = win.setTimeout(() => scrollOutlineHeadingNearTop(itemIndex, false, tries - 1), 80);
          }
          return;
        }
        const totalPages = ctrl.m_oDrawingDocument?.m_lCountCalculatePages ?? 0;
        if (totalPages > 0 && xy.PageNum >= totalPages) {
          if (tries > 1) {
            anchorTimer = win.setTimeout(() => scrollOutlineHeadingNearTop(itemIndex, false, tries - 1), 80);
          }
          return;
        }
        const ratio =
          (win as unknown as { AscCommon?: { AscBrowser?: { retinaPixelRatio?: number } } }).AscCommon?.AscBrowser
            ?.retinaPixelRatio ?? 1;
        const view = (ctrl.m_oEditor?.HtmlElement?.height ?? 0) / ratio;
        const docHeight = ctrl.m_dDocumentHeight ?? 0;
        const maxScroll = ctrl.m_dScrollY_max ?? 0;
        const range = docHeight - view;
        if (!(range > 0) || !(maxScroll > 0)) return;
        const topOffset = Math.min(96, Math.max(40, Math.round(view * 0.1)));
        const target = Math.max(0, Math.min(range, ctrl.GetVerticalScrollTo(xy.Y, xy.PageNum) - topOffset));
        ctrl.m_bIsUpdateTargetNoAttack = true;
        ctrl.m_oScrollVerApi.scrollToY(Math.round((target * maxScroll) / range), false);
        ctrl.OnScroll?.();
      } catch {
        /* outline anchor positioning is best effort */
      }
    };
    const bindOutlineAnchor = () => {
      const list = doc.getElementById('navigation-list') as (HTMLElement & { __lswAnchorBound?: boolean }) | null;
      if (!list || list.__lswAnchorBound) return;
      list.__lswAnchorBound = true;
      list.addEventListener(
        'click',
        (e) => {
          const target = e.target as Element | null;
          if (!target || target.closest('.tree-caret')) return;
          const item = target.closest('.item');
          if (!item) return;
          const items = Array.from(list.querySelectorAll('.treeview > .item'));
          const itemIndex = items.indexOf(item);
          const isBeginning = item.querySelector('.not-header') !== null;
          if (anchorTimer !== undefined) win.clearTimeout(anchorTimer);
          win.requestAnimationFrame(() => {
            anchorTimer = win.setTimeout(() => scrollOutlineHeadingNearTop(itemIndex, isBeginning), 50);
          });
        },
        true,
      );
    };
    bindOutlineAnchor();
    if (leftMenu) {
      new Observer(() => bindOutlineAnchor()).observe(leftMenu, { childList: true, subtree: true });
    }
  }
  if (app === 'PE') {
    const thumbsTab = el('button', 'lsw-edge-tab', '幻灯片');
    thumbsTab.id = 'lsw-thumbs-tab';
    thumbsTab.type = 'button';
    thumbsTab.title = '展开幻灯片缩略图';
    thumbsTab.setAttribute('aria-label', '展开幻灯片缩略图');
    thumbsTab.addEventListener('click', () => setSlidesThumbs(true));
    doc.body.appendChild(thumbsTab);
  }
  if (leftMenu) {
    new Observer(() => win.setTimeout(() => syncLeftChrome(), 0)).observe(leftMenu, {
      subtree: true,
      attributes: true,
      attributeFilter: ['style', 'class'],
    });
  }
  const RO = (win as unknown as { ResizeObserver?: typeof ResizeObserver }).ResizeObserver;
  if (RO) {
    const leftRo = new RO(() =>
      win.requestAnimationFrame(() => {
        syncLeftChrome();
        syncViewportWidth();
      }),
    );
    if (leftMenu) leftRo.observe(leftMenu);
    const editorContainer = doc.getElementById('editor-container');
    if (editorContainer) leftRo.observe(editorContainer);
    let observedThumbs: Element | null = null;
    const watchThumbs = () => {
      const host = thumbsHost();
      if (host && host !== observedThumbs) {
        if (observedThumbs) leftRo.unobserve(observedThumbs);
        observedThumbs = host;
        leftRo.observe(host);
        syncLeftChrome();
      }
    };
    watchThumbs();
    if (app === 'PE' && !observedThumbs) {
      const sdk = doc.getElementById('editor_sdk');
      if (sdk) {
        new Observer(() => watchThumbs()).observe(sdk, { childList: true, subtree: true });
      }
    }
  }
  // The vendor's right panel stays switched on but off screen (SIDE_CSS): opening it for a table or a picture moved
  // the page sideways. Its settings controls are what the table tabs show; they are drawn once a pane has opened.
  const keepRightMenu = () => {
    sideSwitch('slot-chk-rightmenu', true);
  };
  const inContext = (id: string) => {
    const b = doc.getElementById(id);
    return !!b && !b.classList.contains('disabled') && !b.hasAttribute('disabled') && b.offsetParent !== null;
  };
  const openRightPane = (id: string) => {
    keepRightMenu();
    const b = doc.getElementById(id);
    if (b && !b.classList.contains('active')) b.click();
  };
  const contextObserver = new Observer(() => win.setTimeout(onContextChange, 0));
  for (const id of [...profile.contextButtons, 'id-right-menu-slide']) {
    const b = doc.getElementById(id);
    if (b) contextObserver.observe(b, { attributes: true, attributeFilter: ['class', 'disabled', 'style'] });
  }

  // ---- the card of a comment or a tracked change ------------------------------------------------------------------
  // In Word (`DE`) the card stands strictly right of the A4 page (see markup-area) so the page area is never covered
  // and its fit-to-width zoom never changes for the card; when the card extends past the right edge of the editor,
  // horizontal scrolling brings it into view while clipping cleanly to the viewer bounds. Sheets and slides keep the
  // card inside the viewport so its buttons are not cut off.
  let markup: MarkupArea | undefined;
  let markupRail: MarkupRailController | undefined;
  let reviewPolish: ReviewPopoverPolish | undefined;
  let placeOpenCard: (refreshAccent?: boolean) => void = () => {};
  let placeCardRaf = 0;
  const schedulePlaceOpenCard = () => {
    markupRail?.refresh();
    if (placeCardRaf !== 0) return;
    placeCardRaf = win.requestAnimationFrame(() => {
      placeCardRaf = 0;
      placeOpenCard(false);
    });
  };
  let lastViewportWidth = win.innerWidth;
  let viewportWidthRaf = 0;
  const syncViewportWidth = () => {
    const currentWidth = win.innerWidth;
    if (!(currentWidth > 0) || Math.abs(currentWidth - lastViewportWidth) < 2) return;
    lastViewportWidth = currentWidth;
    if (viewportWidthRaf !== 0) return;
    viewportWidthRaf = win.requestAnimationFrame(() => {
      viewportWidthRaf = 0;
      relayoutLeft();
      if (app === 'DE') {
        const a = api() as
          | {
              zoomFitToWidth?: () => void;
              WordControl?: {
                m_nZoomType?: number;
                m_nZoomValue?: number;
                calculate_zoom_FitToWidth?: () => number;
              };
            }
          | undefined;
        const ctrl = a?.WordControl;
        if (ctrl?.m_nZoomType === 1 && typeof ctrl.calculate_zoom_FitToWidth === 'function') {
          const target = ctrl.calculate_zoom_FitToWidth();
          if (target > 0 && Math.abs((ctrl.m_nZoomValue ?? 0) - target) >= 2) {
            a?.zoomFitToWidth?.();
          }
        }
      }
      schedulePlaceOpenCard();
    });
  };
  win.addEventListener('resize', syncViewportWidth);
  const SVG_NS = 'http://www.w3.org/2000/svg';
  let lastSvgBox = '';
  let lastConnDisplay = '';
  let lastConnPath = '';
  let lastConnDot = '';
  let lastConnAccent = '';
  const ensureConnector = (
    viewerRect: DOMRect,
    hostRect: DOMRect,
    host: HTMLElement,
  ): { svg: SVGSVGElement; path: SVGPathElement; dot: SVGCircleElement } | null => {
    let svg = doc.getElementById('lsw-markup-connector') as SVGSVGElement | null;
    if (!svg) {
      svg = doc.createElementNS(SVG_NS, 'svg');
      svg.id = 'lsw-markup-connector';
      svg.setAttribute('aria-hidden', 'true');
      const path = doc.createElementNS(SVG_NS, 'path');
      path.setAttribute('data-lsw-connector', 'line');
      path.setAttribute('fill', 'none');
      path.setAttribute('stroke-width', '1.25');
      path.setAttribute('stroke-dasharray', '3 2');
      path.setAttribute('stroke-linecap', 'round');
      path.setAttribute('stroke-opacity', '0.62');
      const dot = doc.createElementNS(SVG_NS, 'circle');
      dot.setAttribute('data-lsw-connector', 'dot');
      dot.setAttribute('r', '2.5');
      dot.setAttribute('fill-opacity', '0.78');
      svg.appendChild(path);
      svg.appendChild(dot);
      // `#id_viewer` is a <canvas> element: children inside <canvas> are fallback content and never render.
      // Mount the SVG as a sibling on its container so it paints above the canvas and below `.asc-window`.
      host.appendChild(svg);
      lastSvgBox = '';
      lastConnDisplay = '';
      lastConnPath = '';
      lastConnDot = '';
      lastConnAccent = '';
    }
    const left = Math.round(viewerRect.left - hostRect.left);
    const top = Math.round(viewerRect.top - hostRect.top);
    const width = Math.round(viewerRect.width);
    const height = Math.round(viewerRect.height);
    const svgBox = `${left}|${top}|${width}|${height}`;
    if (svgBox !== lastSvgBox) {
      lastSvgBox = svgBox;
      svg.style.left = `${left}px`;
      svg.style.top = `${top}px`;
      svg.style.width = `${width}px`;
      svg.style.height = `${height}px`;
    }
    const path = svg.querySelector<SVGPathElement>('[data-lsw-connector="line"]');
    const dot = svg.querySelector<SVGCircleElement>('[data-lsw-connector="dot"]');
    return path && dot ? { svg, path, dot } : null;
  };
  const hideConnector = () => {
    if (lastConnDisplay === 'none') return;
    const svg = doc.getElementById('lsw-markup-connector') as SVGSVGElement | null;
    if (svg) {
      svg.style.display = 'none';
      lastConnDisplay = 'none';
    }
  };
  const cardAccentColor = (card: HTMLElement): string => {
    const dots = card.querySelectorAll<HTMLElement>('.user-info > .color');
    for (const dot of dots) {
      const item = dot.closest<HTMLElement>('.user-comment-item');
      if (item && (item.style.display === 'none' || win.getComputedStyle(item).display === 'none')) continue;
      const color = dot.style.backgroundColor || dot.style.borderColor;
      if (color && color !== 'transparent' && color !== 'rgba(0, 0, 0, 0)') return color;
    }
    return '#8c95a3';
  };
  const watchCommentCard = (commentCard: HTMLElement) => {
    const frame = commentCard.closest<HTMLElement>('.asc-window');
    let observer: MutationObserver | null = null;
    let lastClipPath = '';
    let lastBeside: boolean | null = null;
    let lastOffscreen: boolean | null = null;
    let lastLeft = '';
    let lastWidth = '';
    let lastAccent = '';
    let cachedAccent = '';
    const placeCard = (refreshAccent = true) => {
      // Phase 1: batch all DOM measurements before any style/class writes to prevent layout thrashing.
      const r = commentCard.getBoundingClientRect();
      if (r.width === 0 || r.height === 0) {
        if (frame) {
          if (lastBeside !== false) {
            lastBeside = false;
            frame.classList.remove('lsw-beside');
          }
          if (lastOffscreen !== false) {
            lastOffscreen = false;
            frame.classList.remove('lsw-offscreen');
          }
          if (lastClipPath !== '') {
            lastClipPath = '';
            frame.style.removeProperty('clip-path');
          }
        }
        hideConnector();
        observer?.takeRecords();
        return markup?.close();
      }
      const place = markup?.open() ?? null;
      const viewerEl = app === 'DE' && frame && place ? doc.getElementById('id_viewer') : null;
      const hostEl = viewerEl?.parentElement ?? null;
      const sdkEl = viewerEl ? doc.getElementById('editor_sdk') : null;
      const offsetParent = app === 'DE' && frame && place ? frame.offsetParent : null;
      const viewerRect = viewerEl?.getBoundingClientRect() ?? null;
      const hostRect = hostEl?.getBoundingClientRect() ?? null;
      const offsetParentRect = offsetParent?.getBoundingClientRect() ?? null;
      const sdkRect = sdkEl?.getBoundingClientRect() ?? null;
      const cardRect = app === 'DE' && frame && place ? frame.getBoundingClientRect() : null;
      const vw = !place ? doc.documentElement.clientWidth : 0;
      const accent =
        app === 'DE' && frame && place
          ? refreshAccent || !cachedAccent
            ? (cachedAccent = cardAccentColor(commentCard))
            : cachedAccent
          : '';
      const offscreen = place ? place.left >= place.viewWidth || place.left + place.width <= 0 : false;
      const livePoint =
        app === 'DE' && frame && place && !offscreen && viewerRect && hostRect && sdkRect && cardRect
          ? (reviewPolish?.liveAnchor() ?? null)
          : null;
      const fallbackAnchor = livePoint && !livePoint.live ? (reviewPolish?.anchor() ?? null) : null;
      const scrollY = livePoint && !livePoint.live ? (reviewPolish?.currentScrollY() ?? null) : null;

      let geom: ReturnType<typeof connectorGeometry> | null = null;
      if (place && livePoint && viewerRect && sdkRect && cardRect) {
        let anchorX: number;
        let anchorY: number;
        if (livePoint.live) {
          anchorX = livePoint.x + (sdkRect.left - viewerRect.left);
          anchorY = livePoint.y + (sdkRect.top - viewerRect.top);
        } else {
          anchorX =
            livePoint.x +
            (fallbackAnchor && fallbackAnchor.pageLeftAtSet !== null
              ? place.pageLeft - fallbackAnchor.pageLeftAtSet
              : 0) +
            (sdkRect.left - viewerRect.left);
          anchorY =
            livePoint.y -
            (fallbackAnchor && fallbackAnchor.scrollYAtSet !== null && scrollY !== null
              ? scrollY - fallbackAnchor.scrollYAtSet
              : 0) +
            (sdkRect.top - viewerRect.top);
        }
        geom = connectorGeometry({
          anchorX,
          anchorY,
          pageRight: place.pageRight,
          cardLeft: place.left,
          cardTop: cardRect.top - viewerRect.top,
          cardBottom: cardRect.bottom - viewerRect.top,
          viewWidth: viewerRect.width,
          viewHeight: viewerRect.height,
        });
      }

      // Phase 2: apply only changed DOM writes.
      if (app === 'DE' && frame) {
        const beside = place !== null;
        if (lastBeside !== beside) {
          lastBeside = beside;
          frame.classList.toggle('lsw-beside', beside);
        }
        if (place) {
          const left = `${Math.round(place.left + (viewerRect?.left ?? 0) - (offsetParentRect?.left ?? 0))}px`;
          if (lastLeft !== left || frame.style.left !== left) {
            lastLeft = left;
            frame.style.left = left;
          }
          const width = `${place.width}px`;
          if (lastWidth !== width) {
            lastWidth = width;
            frame.style.setProperty('--lsw-card', width);
          }
          if (lastAccent !== accent) {
            lastAccent = accent;
            frame.style.setProperty('--lsw-card-accent', accent);
          }
          const clipLeft = Math.max(0, Math.ceil(-place.left));
          const clipRight = Math.max(0, Math.ceil(place.left + place.width - place.viewWidth));
          if (lastOffscreen !== offscreen) {
            lastOffscreen = offscreen;
            frame.classList.toggle('lsw-offscreen', offscreen);
          }
          const clipPath = offscreen
            ? 'inset(0px 100% 0px 0px)'
            : clipLeft > 0 || clipRight > 0
              ? `inset(-16px ${clipRight}px -16px ${clipLeft}px)`
              : '';
          if (lastClipPath !== clipPath) {
            lastClipPath = clipPath;
            if (clipPath) frame.style.clipPath = clipPath;
            else frame.style.removeProperty('clip-path');
          }
          if (geom?.visible && viewerRect && hostRect && hostEl) {
            const conn = ensureConnector(viewerRect, hostRect, hostEl);
            if (conn) {
              if (lastConnPath !== geom.path) {
                lastConnPath = geom.path;
                conn.path.setAttribute('d', geom.path);
              }
              const dotPos = `${geom.startX}|${geom.startY}`;
              if (lastConnDot !== dotPos) {
                lastConnDot = dotPos;
                conn.dot.setAttribute('cx', String(geom.startX));
                conn.dot.setAttribute('cy', String(geom.startY));
              }
              if (lastConnAccent !== accent) {
                lastConnAccent = accent;
                conn.path.setAttribute('stroke', accent);
                conn.dot.setAttribute('fill', accent);
              }
              if (lastConnDisplay !== 'block') {
                lastConnDisplay = 'block';
                conn.svg.style.display = 'block';
              }
            } else {
              hideConnector();
            }
          } else {
            hideConnector();
          }
        } else {
          hideConnector();
        }
      }
      for (const id of ['lsw-bubble', 'lsw-comment', 'lsw-handle']) {
        const node = doc.getElementById(id);
        if (node && node.style.display !== 'none') node.style.display = 'none';
      }
      if (place) {
        if (commentCard.style.left !== '') commentCard.style.removeProperty('left');
      } else if (r.right > vw - 8) {
        commentCard.style.setProperty('left', `${Math.max(8, vw - r.width - 8)}px`, 'important');
      }
      // Discard mutations caused by our own style/class updates above so MutationObserver never self-loops.
      observer?.takeRecords();
    };
    placeOpenCard = placeCard;
    // When the lawyer actively focuses a comment input box, scroll horizontally to bring the card into view.
    commentCard.addEventListener('focusin', (event) => {
      const target = event.target;
      if (target instanceof HTMLElement && target.matches('textarea, input, [contenteditable="true"]')) {
        markup?.reveal();
      }
    });
    // At once, before the frame is drawn: the vendor's own place is never seen.
    observer = new Observer(() => placeCard(true));
    observer.observe(commentCard, {
      subtree: true,
      childList: true,
      attributes: true,
      attributeFilter: ['style', 'class'],
    });
    if (frame) observer.observe(frame, { attributes: true, attributeFilter: ['style'] });
    placeCard(true);
  };
  const existingCard = doc.getElementById('id-popover');
  if (existingCard) watchCommentCard(existingCard);
  else {
    const waitForCard = new Observer(() => {
      const card = doc.getElementById('id-popover');
      if (!card) return;
      waitForCard.disconnect();
      watchCommentCard(card);
    });
    waitForCard.observe(doc.body, { childList: true, subtree: true });
  }

  // ---- the page never scrolls ------------------------------------------------------------------------------------
  // The layout boxes around the toolbar are overflow-hidden, yet focusing the editor's hidden input (a click in the
  // document) can scroll one of them to bring that input into view: the toolbar then slid up out of sight with no scroll
  // bar to bring it back. Any scroll of the page or of a box that holds the toolbar is undone at once; lists, menus and
  // panels (which hold no toolbar) keep scrolling.
  doc.addEventListener(
    'scroll',
    (e) => {
      const target = e.target;
      const box = target === doc ? doc.scrollingElement : (target as Element);
      if (!box || !(box === doc.scrollingElement || box.contains(toolbar))) return;
      if (box.scrollTop !== 0) box.scrollTop = 0;
      if (box.scrollLeft !== 0) box.scrollLeft = 0;
    },
    true,
  );

  // ---- canvas: compact background and slim scroll bars -- -----------------------------------------------------
  const restyleCanvas = () => {
    try {
      type Scroll = { settings?: Record<string, unknown> };
      const a = api() as
        | {
            WordControl?: {
              m_oScrollVerApi?: Scroll;
              m_oScrollHorApi?: Scroll;
              m_oEditor?: { HtmlElement?: { fullRepaint?: boolean } };
              OnResize?: (b: boolean) => void;
              OnRePaintAttack?: () => void;
            };
          }
        | undefined;
      const skin = (win as unknown as { AscCommon?: { GlobalSkin?: Record<string, unknown> } }).AscCommon?.GlobalSkin;
      const look = canvasLook(win);
      if (skin) {
        skin.BackgroundColor = look.background;
        skin.ScrollBackgroundColor = look.background;
      }
      for (const scroll of [a?.WordControl?.m_oScrollVerApi, a?.WordControl?.m_oScrollHorApi]) {
        if (!scroll?.settings) continue;
        Object.assign(scroll.settings, SCROLL_LOOK());
      }
      a?.WordControl?.OnResize?.(true);
      // The ground around the page is painted once and kept: without this the vendor's grey stays under our toolbar's.
      const canvas = a?.WordControl?.m_oEditor?.HtmlElement;
      if (canvas) canvas.fullRepaint = true;
      a?.WordControl?.OnRePaintAttack?.();
    } catch {
      /* canvas styling is cosmetic */
    }
  };

  if (app === 'DE') {
    installHiddenReviewParaMarksGuard(win);
    const view = (api() as { WordControl?: MarkupControl } | undefined)?.WordControl;
    markup = installMarkupArea(win, view, () => schedulePlaceOpenCard());
    markupRail = installMarkupRail(win, doc, markup);
    reviewPolish = installReviewPopoverPolish(win, () => {
      placeOpenCard(true);
      markupRail?.refresh();
    });
  }

  // ---- zoom: Cmd/Ctrl with + - 0, Cmd/Ctrl + wheel (a trackpad pinch), and the desktop app's View menu ----------
  type ZoomApi = {
    zoomIn?: () => void;
    zoomOut?: () => void;
    zoom?: (v: number) => void;
    asc_getZoom?: () => number;
    asc_setZoom?: (v: number) => void;
  };
  const zoom = (how: 'in' | 'out' | 'reset'): boolean => {
    const a = api() as ZoomApi | undefined;
    if (!a) return false;
    if (app === 'SSE' && a.asc_getZoom && a.asc_setZoom) {
      const now = a.asc_getZoom();
      const steps = [0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 3, 4];
      const next =
        how === 'reset'
          ? 1
          : how === 'in'
            ? (steps.find((z) => z > now + 0.001) ?? now)
            : ([...steps].reverse().find((z) => z < now - 0.001) ?? now);
      a.asc_setZoom(next);
      return true;
    }
    if (how === 'in') a.zoomIn?.();
    else if (how === 'out') a.zoomOut?.();
    else a.zoom?.(100);
    return true;
  };
  (win as unknown as { __lsdZoom?: typeof zoom }).__lsdZoom = zoom;
  doc.addEventListener(
    'keydown',
    (e) => {
      if (!(e.metaKey || e.ctrlKey) || e.altKey) return;
      const how =
        e.key === '=' || e.key === '+' ? 'in' : e.key === '-' || e.key === '_' ? 'out' : e.key === '0' ? 'reset' : null;
      if (!how) return;
      e.preventDefault();
      e.stopPropagation();
      zoom(how);
    },
    true,
  );
  let wheelAt = 0;
  doc.addEventListener(
    'wheel',
    (e) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const target = e.target as Element | null;
      if (target?.closest?.('#toolbar, .lsw-menu, .lsw-pop, .dropdown-menu, .asc-window')) return;
      e.preventDefault();
      e.stopPropagation();
      const now = Date.now();
      if (now - wheelAt < 80 || Math.abs(e.deltaY) < 1) return;
      wheelAt = now;
      zoom(e.deltaY < 0 ? 'in' : 'out');
    },
    { capture: true, passive: false },
  );

  // Slim scroll bars everywhere: new scroll settings get the compact look, then the editor rebuilds its scroll bars.
  const SCROLL_LOOK = () => ({ showArrows: false, cornerRadius: 3, ...canvasLook(win).scroll });
  try {
    const common = (
      win as unknown as {
        AscCommon?: { ScrollSettings?: { new (): object; prototype: object }; __lsdScroll?: boolean };
      }
    ).AscCommon;
    if (common?.ScrollSettings && !common.__lsdScroll) {
      const Original = common.ScrollSettings;
      const Patched = function (this: object) {
        Original.call(this);
        Object.assign(this, SCROLL_LOOK());
      } as unknown as { new (): object; prototype: object };
      Patched.prototype = Original.prototype;
      common.ScrollSettings = Patched;
      common.__lsdScroll = true;
    }
    const a = api() as { asc_Resize?: () => void; WordControl?: { OnResize?: (b: boolean) => void } } | undefined;
    if (app === 'SSE') a?.asc_Resize?.();
    else a?.WordControl?.OnResize?.(true);
  } catch {
    /* scroll bars are cosmetic */
  }

  setMode(mode);
  // Locked before this chrome was built: readonly.ts marks the frame's root (`readonly-chrome`).
  if (doc.documentElement.classList.contains('readonly-chrome')) applyReadonly(true);
  syncLeftChrome(true);
  // Our toolbar now stands where the early skeleton reserved its place (the same height): hand over once the
  // vendor has laid out its side panels as we left them.
  doc.documentElement.dataset.lswReady = '1';
  win.setTimeout(() => doc.getElementById(EARLY_ID)?.remove(), 600);
  keepRightMenu();
  onContextChange();
  restyleCanvas();
  // The interface theme can turn while the document is open (the host's office:theme): the vendor repaints the canvas
  // in its own skin, then ours goes back on in the new theme's colours.
  let wasDark = doc.body.classList.contains('theme-type-dark');
  new MutationObserver(() => {
    const dark = doc.body.classList.contains('theme-type-dark');
    if (dark === wasDark) return;
    wasDark = dark;
    win.setTimeout(restyleCanvas, 0);
  }).observe(doc.body, { attributes: true, attributeFilter: ['class'] });
  for (const delay of [400, 1200, 3000, 6000])
    win.setTimeout(() => {
      mountAboutStatusButton();
      keepRightMenu();
      onContextChange();
      syncLeftChrome();
      syncAll();
    }, delay);
  return true;
}
