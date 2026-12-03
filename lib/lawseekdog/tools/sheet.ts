/**
 * Spreadsheet tools (`sheet_*`). Ranges use A1 notation ("A1", "B2:D20") on the
 * named sheet, or the active sheet when `sheet` is omitted.
 */
import type { BuilderApi } from '../builder';
import type { OfficeTool } from './types';

export const sheetHelpers = (Api: BuilderApi) => {
  const fail = (code: string, message: string) => {
    throw { code, message };
  };
  const sheet = (name?: string) => {
    if (!name) return Api.GetActiveSheet();
    const ws = Api.GetSheet(name);
    if (!ws) fail('NO_SUCH_SHEET', `sheet "${name}" does not exist`);
    return ws;
  };
  const range = (ws: any, address?: string) => {
    if (!address) {
      const used = ws.GetUsedRange();
      if (!used) fail('EMPTY_SHEET', 'the sheet has no data');
      return used;
    }
    const r = ws.GetRange(address);
    if (!r) fail('BAD_RANGE', `"${address}" is not a valid range`);
    return r;
  };
  const grid = (values: unknown) =>
    Array.isArray(values) ? (Array.isArray(values[0]) ? values : [values]) : [[values]];
  const color = (hex: string) => {
    const h = String(hex || '').replace('#', '');
    return Api.CreateColorFromRGB(
      parseInt(h.slice(0, 2), 16),
      parseInt(h.slice(2, 4), 16),
      parseInt(h.slice(4, 6), 16),
    );
  };
  return { fail, sheet, range, grid, color };
};

type H = ReturnType<typeof sheetHelpers>;

const text = (description: string) => ({ type: 'string' as const, description });
const int = (description: string) => ({ type: 'integer' as const, description });
const bool = (description: string) => ({ type: 'boolean' as const, description });
const sheetParam = text('Sheet name; omit for the active sheet.');
const rangeParam = text('A1 range, e.g. "A1:D20".');

export const sheetTools: OfficeTool<any, any>[] = [
  {
    name: 'sheet_get_info',
    category: 'sheet',
    effect: 'read',
    summary: 'Sheets with their used ranges; the active sheet and selection.',
    description: 'Overview of the open workbook.',
    params: { type: 'object', properties: {}, additionalProperties: false },
    body: (_a: Record<string, never>, Api) => {
      const active = Api.GetActiveSheet();
      const selection = Api.GetSelection();
      return {
        active: active.GetName(),
        selection: selection ? selection.GetAddress(false, false) : null,
        sheets: Api.GetSheets().map((ws: any) => {
          const used = ws.GetUsedRange();
          return {
            name: ws.GetName(),
            used: used ? used.GetAddress(false, false) : null,
            rows: used ? used.GetRowsCount() : 0,
            columns: used ? used.GetColumnsCount() : 0,
          };
        }),
      };
    },
  },
  {
    name: 'sheet_read_range',
    category: 'sheet',
    effect: 'read',
    summary: 'Read values (and optionally formulas) of a range.',
    description: 'Read cell values as rows. Omit range for the used range. At most maxCells cells are returned.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        formulas: bool('Also return formulas (default false).'),
        maxCells: int('Limit (default 5000).'),
      },
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range?: string; formulas?: boolean; maxCells?: number }, _Api, H: H) => {
      const ws = H.sheet(a.sheet);
      let r = H.range(ws, a.range);
      const rows = r.GetRowsCount();
      const cols = r.GetColumnsCount();
      const max = a.maxCells ?? 5000;
      const keepRows = Math.max(1, Math.min(rows, Math.floor(max / Math.max(1, cols))));
      if (keepRows < rows) r = r.Resize(keepRows, cols);
      return {
        sheet: ws.GetName(),
        address: r.GetAddress(false, false),
        rows,
        columns: cols,
        truncated: keepRows < rows,
        values: H.grid(r.GetValue2()),
        formulas: a.formulas ? H.grid(r.GetFormula()) : undefined,
      };
    },
  },
  {
    name: 'sheet_find',
    category: 'sheet',
    effect: 'read',
    summary: 'Find cells containing a text or number.',
    description: 'Search the used range of a sheet; returns addresses and values.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        text: text('What to look for.'),
        wholeCell: bool('Match whole cell (default false).'),
      },
      required: ['text'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; text: string; wholeCell?: boolean }, _Api, H: H) => {
      const ws = H.sheet(a.sheet);
      const r = H.range(ws);
      const values = H.grid(r.GetValue2());
      const row0 = r.GetRow();
      const col0 = r.GetCol();
      const hits: { address: string; value: unknown }[] = [];
      const needle = String(a.text).toLowerCase();
      values.forEach((row: unknown[], i: number) =>
        row.forEach((v, j) => {
          const s = String(v ?? '').toLowerCase();
          if (a.wholeCell ? s === needle : s.includes(needle)) {
            if (hits.length < 200)
              hits.push({ address: ws.GetCells(row0 + i, col0 + j).GetAddress(false, false), value: v });
          }
        }),
      );
      return { sheet: ws.GetName(), count: hits.length, hits };
    },
  },
  {
    name: 'sheet_write_range',
    category: 'sheet',
    effect: 'write',
    summary: 'Write values or formulas (strings starting with "=") from a top-left cell.',
    description: 'Write a 2-D array of values starting at `start`. Strings beginning with "=" are formulas.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        start: text('Top-left cell, e.g. "B2".'),
        values: { type: 'array', description: 'Rows of values.', items: { type: 'array' } },
      },
      required: ['start', 'values'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; start: string; values: unknown[][] }, _Api, H: H) => {
      const ws = H.sheet(a.sheet);
      const start = ws.GetRange(a.start);
      if (!start) H.fail('BAD_RANGE', `"${a.start}" is not a valid cell`);
      const rows = a.values.length;
      const cols = Math.max(1, ...a.values.map((r) => r.length));
      const target = start.Resize(rows, cols);
      const padded = a.values.map((r) => Array.from({ length: cols }, (_, i) => (r[i] === undefined ? '' : r[i])));
      target.SetValue(padded);
      return { address: target.GetAddress(false, false), values: H.grid(target.GetValue2()) };
    },
  },
  {
    name: 'sheet_clear_range',
    category: 'sheet',
    effect: 'write',
    summary: 'Clear contents (and optionally formats) of a range.',
    description: 'Clear a range.',
    params: {
      type: 'object',
      properties: { sheet: sheetParam, range: rangeParam, formats: bool('Also clear formats (default false).') },
      required: ['range'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range: string; formats?: boolean }, _Api, H: H) => {
      const r = H.range(H.sheet(a.sheet), a.range);
      if (a.formats) r.Clear();
      else r.SetValue('');
      return { cleared: r.GetAddress(false, false) };
    },
  },
  {
    name: 'sheet_format_range',
    category: 'sheet',
    effect: 'write',
    summary: 'Number format, bold, colours, alignment, wrap, borders of a range.',
    description: 'Format a range. Number format uses Excel codes, e.g. "#,##0.00" or "yyyy-mm-dd".',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        numberFormat: text('Excel number format code.'),
        bold: bool('Bold.'),
        fontColor: text('Hex colour.'),
        fillColor: text('Hex background colour.'),
        fontSize: { type: 'number', description: 'Points.' },
        align: { type: 'string', enum: ['left', 'center', 'right'], description: 'Horizontal alignment.' },
        wrap: bool('Wrap text.'),
        borders: bool('Thin borders on every cell.'),
      },
      required: ['range'],
      additionalProperties: false,
    },
    body: (
      a: {
        sheet?: string;
        range: string;
        numberFormat?: string;
        bold?: boolean;
        fontColor?: string;
        fillColor?: string;
        fontSize?: number;
        align?: string;
        wrap?: boolean;
        borders?: boolean;
      },
      _Api,
      H: H,
    ) => {
      const r = H.range(H.sheet(a.sheet), a.range);
      if (a.numberFormat) r.SetNumberFormat(a.numberFormat);
      if (a.bold !== undefined) r.SetBold(a.bold);
      if (a.fontColor) r.SetFontColor(H.color(a.fontColor));
      if (a.fillColor) r.SetFillColor(H.color(a.fillColor));
      if (a.fontSize) r.SetFontSize(a.fontSize);
      if (a.align) r.SetAlignHorizontal(a.align);
      if (a.wrap !== undefined) r.SetWrap(a.wrap);
      if (a.borders) {
        const black = H.color('000000');
        for (const side of ['Top', 'Bottom', 'Left', 'Right', 'InsideHorizontal', 'InsideVertical']) {
          r.SetBorders(side, 'Thin', black);
        }
      }
      return { formatted: r.GetAddress(false, false) };
    },
  },
  {
    name: 'sheet_set_size',
    category: 'sheet',
    effect: 'write',
    summary: 'Autofit or set column widths / row heights.',
    description: 'Size columns or rows of a range. Omit width/height to autofit.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        columnWidth: { type: 'number', description: 'Column width in characters.' },
        rowHeight: { type: 'number', description: 'Row height in points.' },
      },
      required: ['range'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range: string; columnWidth?: number; rowHeight?: number }, _Api, H: H) => {
      const ws = H.sheet(a.sheet);
      const r = H.range(ws, a.range);
      if (a.columnWidth === undefined && a.rowHeight === undefined) r.AutoFit(true, true);
      const c0 = r.GetCol();
      for (let c = 0; c < r.GetColumnsCount() && a.columnWidth !== undefined; c++)
        ws.SetColumnWidth(c0 + c, a.columnWidth);
      const r0 = r.GetRow();
      for (let i = 0; i < r.GetRowsCount() && a.rowHeight !== undefined; i++) ws.SetRowHeight(r0 + i, a.rowHeight);
      return { sized: r.GetAddress(false, false) };
    },
  },
  {
    name: 'sheet_merge',
    category: 'sheet',
    effect: 'write',
    summary: 'Merge or unmerge cells.',
    description: 'Merge (or unmerge) a range.',
    params: {
      type: 'object',
      properties: { sheet: sheetParam, range: rangeParam, unmerge: bool('Unmerge instead.') },
      required: ['range'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range: string; unmerge?: boolean }, _Api, H: H) => {
      const r = H.range(H.sheet(a.sheet), a.range);
      if (a.unmerge) r.UnMerge();
      else r.Merge(false);
      return { range: r.GetAddress(false, false) };
    },
  },
  {
    name: 'sheet_sort',
    category: 'sheet',
    effect: 'write',
    summary: 'Sort a range by one column.',
    description: 'Sort rows of `range` by the column `by` (a cell address inside the column, e.g. "C1").',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        by: text('A cell in the sort column.'),
        descending: bool('Descending (default false).'),
        header: bool('First row is a header (default true).'),
      },
      required: ['range', 'by'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range: string; by: string; descending?: boolean; header?: boolean }, _Api, H: H) => {
      const ws = H.sheet(a.sheet);
      const r = H.range(ws, a.range);
      r.SetSort(
        ws.GetRange(a.by),
        a.descending ? 'xlDescending' : 'xlAscending',
        null,
        null,
        null,
        null,
        a.header === false ? 'xlNo' : 'xlYes',
      );
      return { sorted: r.GetAddress(false, false) };
    },
  },
  {
    name: 'sheet_set_filter',
    category: 'sheet',
    effect: 'write',
    summary: 'Turn on an auto filter, optionally filtering one column.',
    description: 'Add an auto filter to `range`; give `field` (1-based column) and `values` to filter.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        field: int('Column number within the range (1-based).'),
        values: { type: 'array', items: { type: 'string' }, description: 'Values to keep.' },
      },
      required: ['range'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range: string; field?: number; values?: string[] }, _Api, H: H) => {
      const r = H.range(H.sheet(a.sheet), a.range);
      if (a.field && a.values) r.SetAutoFilter(a.field, a.values, 'xlFilterValues');
      else r.SetAutoFilter();
      return { filtered: r.GetAddress(false, false) };
    },
  },
  {
    name: 'sheet_conditional_format',
    category: 'sheet',
    effect: 'write',
    summary: 'Highlight cells greater/less/equal/between values, or duplicates.',
    description: 'Add a conditional formatting rule that fills matching cells.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        rule: { type: 'string', enum: ['greater', 'less', 'equal', 'between', 'duplicates'], description: 'Rule.' },
        value: text('Threshold (or lower bound for between).'),
        value2: text('Upper bound for between.'),
        fillColor: text('Hex fill colour (default FFC7CE).'),
      },
      required: ['range', 'rule'],
      additionalProperties: false,
    },
    body: (
      a: { sheet?: string; range: string; rule: string; value?: string; value2?: string; fillColor?: string },
      _Api,
      H: H,
    ) => {
      const r = H.range(H.sheet(a.sheet), a.range);
      const conditions = r.GetFormatConditions();
      const ops: Record<string, string> = {
        greater: 'xlGreater',
        less: 'xlLess',
        equal: 'xlEqual',
        between: 'xlBetween',
      };
      const condition =
        a.rule === 'duplicates'
          ? conditions.AddUniqueValues()
          : conditions.Add('xlCellValue', ops[a.rule], a.value, a.value2);
      if (!condition) H.fail('RULE_FAILED', 'the rule could not be created');
      if (a.rule === 'duplicates' && condition.SetDupeUnique) condition.SetDupeUnique('xlDuplicate');
      condition.SetFillColor(H.color(a.fillColor ?? 'FFC7CE'));
      return { range: r.GetAddress(false, false), rule: a.rule };
    },
  },
  {
    name: 'sheet_add_chart',
    category: 'sheet',
    effect: 'write',
    summary: 'Insert a chart (bar, line, pie, scatter, area…) from a data range.',
    description:
      'Chart types: bar, barStacked, horizontalBar, line, pie, doughnut, scatter, area. Placed below the data.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        type: text('Chart type (default bar).'),
        title: text('Chart title.'),
      },
      required: ['range'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range: string; type?: string; title?: string }, _Api, H: H) => {
      const ws = H.sheet(a.sheet);
      const r = H.range(ws, a.range);
      const chart = ws.AddChart(
        `'${ws.GetName()}'!${r.GetAddress(true, true)}`,
        true,
        a.type ?? 'bar',
        2,
        130 * 36000,
        80 * 36000,
        r.GetCol(),
        0,
        r.GetRow() + r.GetRowsCount() + 1,
        0,
      );
      if (!chart) H.fail('CHART_FAILED', `chart type "${a.type}" could not be created`);
      if (a.title) chart.SetTitle(a.title, 14);
      return { chart: true };
    },
  },
  {
    name: 'sheet_pivot',
    category: 'sheet',
    effect: 'write',
    summary: 'Create a pivot table on a new sheet.',
    description: 'Group by `rows` (header names) and summarise `values` (header names) from the data range.',
    params: {
      type: 'object',
      properties: {
        sheet: sheetParam,
        range: rangeParam,
        rows: { type: 'array', items: { type: 'string' }, description: 'Header names to group by.' },
        columns: { type: 'array', items: { type: 'string' }, description: 'Header names across columns.' },
        values: { type: 'array', items: { type: 'string' }, description: 'Header names to sum.' },
      },
      required: ['range', 'rows', 'values'],
      additionalProperties: false,
    },
    body: (a: { sheet?: string; range: string; rows: string[]; columns?: string[]; values: string[] }, Api, H: H) => {
      const r = H.range(H.sheet(a.sheet), a.range);
      const pivot = Api.InsertPivotNewWorksheet(r);
      if (!pivot) H.fail('PIVOT_FAILED', 'the pivot table could not be created');
      pivot.AddFields({ rows: a.rows, columns: a.columns ?? [] });
      for (const v of a.values) pivot.AddDataField(v);
      return { sheet: Api.GetActiveSheet().GetName() };
    },
  },
  {
    name: 'sheet_add_sheet',
    category: 'sheet',
    effect: 'write',
    summary: 'Add, rename or activate a sheet.',
    description: 'Add a sheet named `name` (or rename `from` to `name`); the sheet becomes active.',
    params: {
      type: 'object',
      properties: { name: text('Sheet name.'), from: text('Existing sheet to rename.') },
      required: ['name'],
      additionalProperties: false,
    },
    body: (a: { name: string; from?: string }, Api, H: H) => {
      if (a.from) H.sheet(a.from).SetName(a.name);
      else if (!Api.GetSheet(a.name)) Api.AddSheet(a.name);
      const ws = Api.GetSheet(a.name);
      ws.SetActive();
      return { sheet: ws.GetName() };
    },
  },
  {
    name: 'sheet_freeze',
    category: 'sheet',
    effect: 'write',
    summary: 'Freeze header rows and/or first columns.',
    description: 'Freeze panes above `rows` rows and left of `columns` columns (0 unfreezes).',
    params: {
      type: 'object',
      properties: { sheet: sheetParam, rows: int('Rows to freeze.'), columns: int('Columns to freeze.') },
      additionalProperties: false,
    },
    body: (a: { sheet?: string; rows?: number; columns?: number }, _Api, H: H) => {
      const ws = H.sheet(a.sheet);
      const panes = ws.GetFreezePanes();
      const rows = a.rows ?? 0;
      const cols = a.columns ?? 0;
      if (!rows && !cols) panes.Unfreeze();
      else if (!cols) panes.FreezeRows(rows);
      else if (!rows) panes.FreezeColumns(cols);
      // FreezeAt freezes right of and below the given range (a string argument hits a vendor bug).
      else panes.FreezeAt(ws.GetRangeByNumber(0, 0, rows - 1, cols - 1));
      return { rows, columns: cols };
    },
  },
];
