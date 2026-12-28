import { describe, expect, it } from 'vitest';
import { createZip } from 'ranuts/utils';
import { OFFICE_TOOLS, listTools, toolSchema, validateArgs } from '../../lib/lawseekdog/tools/index';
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
