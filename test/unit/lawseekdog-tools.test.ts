import { describe, expect, it } from 'vitest';
import { createZip } from 'ranuts/utils';
import { OFFICE_TOOLS, listTools, toolSchema, validateArgs } from '../../lib/lawseekdog/tools/index';
import { docHelpers } from '../../lib/lawseekdog/tools/doc';
import { detectLosses } from '../../lib/lawseekdog/loss-check';

describe('office tool registry', () => {
  it('has unique names prefixed by their category', () => {
    const names = OFFICE_TOOLS.map((t) => t.name);
    expect(new Set(names).size).toBe(names.length);
    for (const tool of OFFICE_TOOLS) expect(tool.name.startsWith(`${tool.category}_`)).toBe(true);
  });

  it('gives every tool an implementation, a summary and a closed object schema', () => {
    for (const tool of OFFICE_TOOLS) {
      expect(Boolean(tool.body) !== Boolean(tool.run), tool.name).toBe(true);
      expect(tool.summary.length, tool.name).toBeGreaterThan(10);
      expect(tool.params.type).toBe('object');
      expect(tool.params.additionalProperties, tool.name).toBe(false);
      for (const key of tool.params.required ?? [])
        expect(tool.params.properties[key], `${tool.name}.${key}`).toBeDefined();
    }
  });

  it('covers the three document kinds', () => {
    expect(listTools('doc').length).toBeGreaterThanOrEqual(20);
    expect(listTools('sheet').length).toBeGreaterThanOrEqual(14);
    expect(listTools('slide').length).toBeGreaterThanOrEqual(12);
  });

  it('returns a schema per tool and refuses unknown tools', () => {
    expect(toolSchema('doc_find').params.required).toEqual(['text']);
    expect(() => toolSchema('doc_nope')).toThrow(/unknown tool/);
  });

  // Tool bodies are shipped into the editor as source text; a reference to a
  // module-scope helper would be undefined there.
  it('keeps tool bodies self-contained', () => {
    for (const tool of OFFICE_TOOLS) {
      if (!tool.body) continue;
      const source = tool.body.toString();
      expect(source, tool.name).not.toMatch(
        /\b(docHelpers|sheetHelpers|slideHelpers|runBuilder|requireEditorContext)\b/,
      );
    }
  });
});

describe('argument validation', () => {
  const find = OFFICE_TOOLS.find((t) => t.name === 'doc_find')!;
  const table = OFFICE_TOOLS.find((t) => t.name === 'doc_insert_table')!;

  it('accepts valid arguments', () => {
    expect(validateArgs(find, { text: 'a', matchCase: true })).toBeNull();
    expect(validateArgs(table, { index: -1, rows: [['a', 'b']] })).toBeNull();
  });

  it('names the problem', () => {
    expect(validateArgs(find, {})).toBe('text is required');
    expect(validateArgs(find, { text: 1 })).toBe('text must be string, got integer');
    expect(validateArgs(find, { text: 'a', extra: 1 })).toBe('unknown argument extra');
    expect(validateArgs(table, { index: 0, rows: [['a', 2]] })).toBe('rows[0][1] must be string, got integer');
    expect(validateArgs(find, 'text')).toBe('arguments must be an object');
  });

  it('checks enums', () => {
    const style = OFFICE_TOOLS.find((t) => t.name === 'doc_set_paragraph')!;
    expect(validateArgs(style, { index: 0, align: 'middle' })).toMatch(/align must be one of/);
  });

  it('validates doc_batch arguments', () => {
    const batch = OFFICE_TOOLS.find((t) => t.name === 'doc_batch')!;
    expect(
      validateArgs(batch, { operations: [{ op: 'replace_text', find: 'a', replace: 'b' }], continueOnError: true }),
    ).toBeNull();
    expect(validateArgs(batch, {})).toBe('operations is required');
    expect(validateArgs(batch, { operations: ['not-an-object'] })).toBe('operations[0] must be object, got string');
  });
});

describe('detectLosses', () => {
  const docx = (body: string, extra: { name: string; data: string }[] = []) =>
    createZip([
      {
        name: 'word/document.xml',
        data: `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`,
      },
      ...extra,
    ]);

  it('reports nothing for an identical file', async () => {
    const a = docx('<w:sdt><w:p/></w:sdt><w:drawing>x</w:drawing><w:ins w:id="1"/>');
    expect(await detectLosses(a, a)).toEqual([]);
  });

  it('reports dropped content controls, charts and macros', async () => {
    const before = docx('<w:sdt><w:p/></w:sdt><w:sdt><w:p/></w:sdt>', [
      { name: 'word/charts/chartEx1.xml', data: '<cx/>' },
      { name: 'word/vbaProject.bin', data: 'x' },
    ]);
    const after = docx('<w:sdt><w:p/></w:sdt>');
    expect(await detectLosses(before, after)).toEqual([
      { kind: 'chartex', before: 1, after: 0 },
      { kind: 'content_control', before: 2, after: 1 },
      { kind: 'macro', before: 1, after: 0 },
    ]);
  });

  it('ignores files that are not OOXML', async () => {
    expect(await detectLosses(new TextEncoder().encode('a,b'), new TextEncoder().encode('a'))).toEqual([]);
  });
});

describe('semantic wordDiff for tracked changes', () => {
  const { wordDiff } = docHelpers({ GetDocument: () => ({}) }) as {
    wordDiff: (oldText: string, newText: string) => { start: number; end: number; insert: string }[];
  };

  it('merges short unchanged bridges in a rewritten Chinese clause into one coherent revision', () => {
    const oldText = '按原始取得价格与人民币1元孰低回购；已分配的收益，公司有权依法追偿';
    const newText =
      '按原始取得价格与人民币1元孰低回购；激励对象已经取得的收益，应当自回购发生之日起十日内返还合伙企业，普通合伙人有权代合伙企业追收并从回购款中抵扣。';
    const hunks = wordDiff(oldText, newText);
    expect(hunks).toHaveLength(1);
    expect(oldText.slice(hunks[0].start, hunks[0].end)).toBe('已分配的收益，公司有权依法追偿');
    expect(hunks[0].insert).toBe(
      '激励对象已经取得的收益，应当自回购发生之日起十日内返还合伙企业，普通合伙人有权代合伙企业追收并从回购款中抵扣。',
    );
  });

  it('preserves an intact untouched sentence between two rewritten parts while merging fragmented clauses', () => {
    const oldText =
      '甲方确认应向乙方支付运营服务尾款人民币180,000元。甲方应在本协议签订当日一次性付清。乙方收到全部款项后，可根据财务安排开具发票。';
    const newText =
      '双方核对确认，甲方应向乙方支付运营服务尾款人民币180,000元。乙方完成本协议约定的全部交接义务并结清其应承担的费用后，应向甲方开具等额合法有效发票；甲方在收到发票后10个工作日内一次性支付上述尾款。';
    const hunks = wordDiff(oldText, newText);
    expect(hunks).toHaveLength(2);
    expect(oldText.slice(hunks[0].start, hunks[0].end)).toBe('甲方确认');
    expect(hunks[0].insert).toBe('双方核对确认，甲方');
    // Untouched middle sentence and final period stay outside any tracked deletion/insertion.
    expect(oldText.slice(hunks[0].end, hunks[1].start)).toBe('应向乙方支付运营服务尾款人民币180,000元。');
    expect(oldText.slice(hunks[1].start, hunks[1].end)).toBe(
      '甲方应在本协议签订当日一次性付清。乙方收到全部款项后，可根据财务安排开具发票',
    );
  });

  it('keeps distant surgical numeric edits separate without swallowing unchanged text', () => {
    const oldText = '乙方违约须支付合同总额50%的违约金，并在30日内承担赔偿责任。';
    const newText = '乙方违约须支付合同总额20%的违约金，并在15日内承担赔偿责任。';
    const hunks = wordDiff(oldText, newText);
    expect(hunks).toEqual([
      { start: 11, end: 13, insert: '20' },
      { start: 21, end: 23, insert: '15' },
    ]);
  });
});
