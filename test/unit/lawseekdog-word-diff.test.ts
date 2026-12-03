import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { docHelpers } from '../../lib/lawseekdog/tools/doc';

// The helpers run inside the editor; here they run against a stub Api, which is enough for the pure parts.
const H = docHelpers({ GetDocument: () => ({}) });

const apply = (text: string, hunks: { start: number; end: number; insert: string }[]) =>
  hunks.reduceRight((out, h) => out.slice(0, h.start) + h.insert + out.slice(h.end), text);

describe('wordDiff', () => {
  const cases: [string, string, string, { start: number; end: number; insert: string }[]][] = [
    [
      'one Chinese word changed',
      '甲方应在十二个月内付款。',
      '甲方应在二十四个月内付款。',
      [{ start: 4, end: 7, insert: '二十四个' }],
    ],
    [
      'one English word changed',
      'The fee is due in June.',
      'The fee is due in July.',
      [{ start: 18, end: 22, insert: 'July' }],
    ],
    [
      'insertion in the middle',
      'Party A pays the fee.',
      'Party A pays the full fee.',
      [{ start: 17, end: 17, insert: 'full ' }],
    ],
    ['Chinese insertion in the middle', '甲方应付款。', '甲方应按期付款。', [{ start: 3, end: 3, insert: '按期' }]],
    ['deletion', 'Party A pays the full fee.', 'Party A pays the fee.', [{ start: 17, end: 22, insert: '' }]],
    ['Chinese deletion', '乙方应当按期付款。', '乙方按期付款。', [{ start: 2, end: 4, insert: '' }]],
    ['nothing changed', '甲方付款。', '甲方付款。', []],
  ];
  for (const [name, before, after, expected] of cases) {
    it(name, () => {
      const hunks = H.wordDiff(before, after);
      expect(hunks).toEqual(expected);
      expect(apply(before, hunks)).toBe(after);
    });
  }

  it('leaves unchanged words out of the change', () => {
    const hunks = H.wordDiff(
      'Party A shall deliver the goods by Friday.',
      'The client shall deliver the goods by Monday.',
    );
    // `shall deliver the goods by` is untouched: two changed stretches only.
    expect(hunks).toHaveLength(2);
    expect(apply('Party A shall deliver the goods by Friday.', hunks)).toBe(
      'The client shall deliver the goods by Monday.',
    );
    const [first, second] = hunks;
    expect('Party A shall deliver the goods by Friday.'.slice(first.start, first.end)).toBe('Party A');
    expect('Party A shall deliver the goods by Friday.'.slice(second.start, second.end)).toBe('Friday');
  });

  it('merges changes separated by one character', () => {
    const hunks = H.wordDiff('red green', 'blue yellow');
    expect(apply('red green', hunks)).toBe('blue yellow');
    expect(hunks).toHaveLength(1);
  });

  it('turns a whole replacement into one deletion and one insertion', () => {
    const hunks = H.wordDiff('违约金按日计算', 'Liquidated damages accrue daily');
    expect(hunks).toEqual([{ start: 0, end: 7, insert: 'Liquidated damages accrue daily' }]);
  });

  it('round-trips mixed Chinese and Latin text with line breaks', () => {
    const before = '第一条 Payment\r违约金为合同总价的百分之二十，逾期 30 日。';
    const after = '第一条 Payments\r违约金为合同总价的百分之十五，逾期 15 日。';
    expect(apply(before, H.wordDiff(before, after))).toBe(after);
    expect(apply('', H.wordDiff('', 'abc def'))).toBe('abc def');
    expect(apply('abc def', H.wordDiff('abc def', ''))).toBe('');
  });
});

describe('revision marks in read text', () => {
  type Item = { IsParaEnd: () => boolean; IsTab: () => boolean };
  const item = (over: Partial<Item> = {}): Item => ({ IsParaEnd: () => false, IsTab: () => false, ...over });
  class Run {
    /** One content element per character; a paragraph mark is one element whatever text it reads as. */
    Content: Item[];
    /**
     * @param mark - the paragraph mark
     * @param tab - the text is a tab (a run reads a tab as a space)
     * @param textless - content elements without text (a drawing, a field character)
     */
    constructor(
      private text: string,
      private type: number,
      mark = text === '\r\n',
      tab = false,
      textless = 0,
    ) {
      this.Content = mark
        ? [item({ IsParaEnd: () => true })]
        : [
            ...Array.from({ length: text.length }, () => item({ IsTab: () => tab })),
            ...Array.from({ length: textless }, () => item()),
          ];
    }
    GetText() {
      return this.text;
    }
    GetReviewType() {
      return this.type;
    }
  }
  const paragraph = (runs: unknown[], raw: string) => ({
    GetText: () => raw,
    GetClassType: () => 'paragraph',
    Paragraph: { Content: runs },
  });
  const g = globalThis as { AscWord?: unknown };
  beforeEach(() => {
    g.AscWord = { Run };
  });
  afterEach(() => {
    delete g.AscWord;
  });

  it('marks deleted and inserted runs and leaves the rest plain', () => {
    const p = paragraph(
      [
        new Run('甲方应在', 0),
        new Run('十二个月', 1),
        new Run('二十四个月', 2),
        new Run('内付款。', 0),
        new Run('\r\n', 0),
      ],
      '甲方应在十二个月二十四个月内付款。\r\n',
    );
    expect(H.markedText(p)).toBe('甲方应在<del>十二个月</del><ins>二十四个月</ins>内付款。');
    expect(H.markedBlock(p)).toBe(H.markedText(p));
  });

  it('leaves a paragraph without revisions as it is', () => {
    expect(H.markedText(paragraph([new Run('Plain text.', 0), new Run('\r\n', 0)], 'Plain text.\r\n'))).toBe(
      'Plain text.',
    );
  });

  it('keeps a tab from the paragraph text and closes a mark at the end', () => {
    const p = paragraph([new Run('a', 0), new Run(' ', 2, false, true), new Run('\r\n', 0)], 'a\t\r\n');
    expect(H.markedText(p)).toBe('a<ins>\t</ins>');
  });

  it('maps editor offsets, which count one extra position between runs', () => {
    const p = paragraph([new Run('ab', 0), new Run('cd', 1), new Run('ef', 2), new Run('\r\n', 0)], 'abcdef\r\n');
    const m = H.paragraphModel(p)!;
    // a, b | c, d | e, f: the editor counts 0 1 (2) 3 4 (5) 6 7.
    expect(m.pos.slice(0, 6)).toEqual([0, 1, 3, 4, 6, 7]);
    expect(m.rawAt(3)).toBe(2);
    expect(m.rawAt(2)).toBe(2);
    expect(m.rawAt(8)).toBe(6);
    expect(m.length).toBe(6);
  });

  it('does not count the paragraph mark of a table cell (read as a tab) as text', () => {
    const p = paragraph([new Run('x', 1), new Run('y', 2), new Run('\t', 0, true)], 'xy\t');
    expect(H.markedText(p)).toBe('<del>x</del><ins>y</ins>');
    expect(H.paragraphModel(p)!.length).toBe(2);
  });

  it('reads whatever the paragraph holds: drawings, fields, hyperlinks and bookmarks add no text, never an error', () => {
    const hyperlink = { Content: [new Run('link', 2)] };
    const p = paragraph(
      [
        new Run('', 0),
        { Content: [] },
        new Run('Pay ', 0),
        new Run('', 0, false, false, 1),
        hyperlink,
        new Run('ab', 0, false, false, 3),
        new Run('\r\n', 0),
      ],
      'Pay linkab\r\n',
    );
    expect(H.markedText(p)).toBe('Pay <ins>link</ins>ab');
  });

  it('keeps a drawing out of the characters but remembers where it sits', () => {
    const p = paragraph(
      [new Run('ab ', 0), new Run('', 0, false, false, 1), new Run('cd', 0), new Run('\r\n', 0)],
      'ab cd\r\n',
    );
    const m = H.paragraphModel(p)!;
    expect(m.opaque).toEqual([3]);
    // ab_ (0..2) | image (4) | cd (6, 7): one extra position per run boundary
    expect(m.pos.slice(0, 5)).toEqual([0, 1, 2, 6, 7]);
  });

  it('has no mapping when a runs text and content disagree', () => {
    expect(H.paragraphModel(paragraph([new Run('ab', 0, false, false, 1), new Run('\r\n', 0)], 'ab\r\n'))).toBeNull();
    expect(H.paragraphModel(paragraph([new Run('ab', 0), new Run('\r\n', 0)], 'abc\r\n'))).toBeNull();
  });

  it('marks revisions inside table cells', () => {
    const cell = {
      GetContent: () => ({
        GetElementsCount: () => 1,
        GetElement: () => paragraph([new Run('x', 1), new Run('y', 2), new Run('\r\n', 0)], 'xy\r\n'),
      }),
    };
    const table = {
      GetClassType: () => 'table',
      GetRowsCount: () => 1,
      GetRow: () => ({ GetCellsCount: () => 2, GetCell: () => cell }),
    };
    expect(H.markedBlock(table)).toBe('<del>x</del><ins>y</ins>\t<del>x</del><ins>y</ins>');
  });
});
