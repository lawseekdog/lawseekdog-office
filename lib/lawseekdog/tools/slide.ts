/**
 * Presentation tools (`slide_*`). Slides are numbered from 1 as the lawyer sees
 * them; shapes are addressed by their index on the slide (slide_read lists them).
 */
import type { BuilderApi } from '../builder';
import type { OfficeTool } from './types';

export const slideHelpers = (Api: BuilderApi) => {
  const pres = Api.GetPresentation();
  const fail = (code: string, message: string) => {
    throw { code, message };
  };
  const slide = (n?: number) => {
    if (n === undefined) return pres.GetCurrentSlide() || pres.GetSlideByIndex(0);
    const s = pres.GetSlideByIndex(n - 1);
    if (!s) fail('NO_SUCH_SLIDE', `slide ${n} does not exist (1..${pres.GetSlidesCount()})`);
    return s;
  };
  const textOf = (drawing: any) => {
    const content = drawing.GetDocContent ? drawing.GetDocContent() : null;
    if (!content) return '';
    const parts = [];
    for (let i = 0; i < content.GetElementsCount(); i++) {
      const el = content.GetElement(i);
      if (el.GetText) parts.push(String(el.GetText()).replace(/\r?\n$/, ''));
    }
    return parts.join('\n');
  };
  const placeholderType = (drawing: any) => {
    const ph = drawing.GetPlaceholder ? drawing.GetPlaceholder() : null;
    return ph ? ph.GetType() : null;
  };
  const setText = (drawing: any, text: string) => {
    const content = drawing.GetDocContent();
    if (!content) fail('NO_TEXT', 'this shape holds no text');
    content.RemoveAllElements();
    for (const line of String(text).split('\n')) {
      const p = Api.CreateParagraph();
      p.AddText(line);
      content.Push(p);
    }
  };
  const mm = (v: number) => Math.round(v * 36000);
  const color = (hex: string) => {
    const h = String(hex || '').replace('#', '');
    return Api.CreateRGBColor(parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16));
  };
  return { pres, fail, slide, textOf, placeholderType, setText, mm, color };
};

type H = ReturnType<typeof slideHelpers>;

const text = (description: string) => ({ type: 'string' as const, description });
const int = (description: string) => ({ type: 'integer' as const, description });
const num = (description: string) => ({ type: 'number' as const, description });
const slideParam = int('Slide number (1-based); omit for the current slide.');

export const slideTools: OfficeTool<any, any>[] = [
  {
    name: 'slide_get_info',
    category: 'slide',
    effect: 'read',
    summary: 'Slide count, size, current slide and every slide title.',
    description: 'Overview of the open presentation.',
    params: { type: 'object', properties: {}, additionalProperties: false },
    body: (_a: Record<string, never>, _Api, H: H) => {
      const count = H.pres.GetSlidesCount();
      const titles = [];
      for (let i = 0; i < count; i++) {
        const s = H.pres.GetSlideByIndex(i);
        const title = s.GetAllDrawings().find((d: any) => ['title', 'ctrTitle'].includes(H.placeholderType(d)));
        titles.push({ slide: i + 1, title: title ? H.textOf(title).slice(0, 120) : '' });
      }
      return {
        slides: count,
        current: (H.pres.GetCurSlideIndex ? H.pres.GetCurSlideIndex() : 0) + 1,
        widthMm: Math.round(H.pres.GetWidth() / 36000),
        heightMm: Math.round(H.pres.GetHeight() / 36000),
        titles,
      };
    },
  },
  {
    name: 'slide_read',
    category: 'slide',
    effect: 'read',
    summary: 'Shapes of a slide with type, placeholder, position and text.',
    description: 'Read one slide. Shape indexes are used by slide_set_text and slide_delete_shape.',
    params: { type: 'object', properties: { slide: slideParam }, additionalProperties: false },
    body: (a: { slide?: number }, _Api, H: H) => {
      const s = H.slide(a.slide);
      return {
        slide: s.GetSlideIndex() + 1,
        shapes: s.GetAllDrawings().map((d: any, i: number) => ({
          index: i,
          type: d.GetClassType(),
          placeholder: H.placeholderType(d),
          xMm: d.GetPosX ? Math.round(d.GetPosX() / 36000) : null,
          yMm: d.GetPosY ? Math.round(d.GetPosY() / 36000) : null,
          widthMm: d.GetWidth ? Math.round(d.GetWidth() / 36000) : null,
          heightMm: d.GetHeight ? Math.round(d.GetHeight() / 36000) : null,
          text: H.textOf(d).slice(0, 2000),
        })),
      };
    },
  },
  {
    name: 'slide_add',
    category: 'slide',
    effect: 'write',
    summary: 'Add a slide (title / title+content / blank layout) with title and body text.',
    description: 'Add a slide after `after` (default: at the end). Body lines become bullet paragraphs.',
    params: {
      type: 'object',
      properties: {
        after: int('Insert after this slide number; 0 inserts first.'),
        layout: {
          type: 'string',
          enum: ['title', 'content', 'blank', 'section'],
          description: 'Layout (default content).',
        },
        title: text('Title text.'),
        body: text('Body text; one line per bullet.'),
      },
      additionalProperties: false,
    },
    body: (a: { after?: number; layout?: string; title?: string; body?: string }, Api, H: H) => {
      const master = H.pres.GetMaster(0);
      const types: Record<string, string> = { title: 'title', content: 'obj', blank: 'blank', section: 'secHead' };
      const layout = master.GetLayoutByType(types[a.layout ?? 'content']) || master.GetLayout(0);
      const s = Api.CreateSlide();
      s.ApplyLayout(layout);
      H.pres.AddSlide(s);
      const count = H.pres.GetSlidesCount();
      const target = a.after === undefined ? count : a.after + 1;
      if (target !== count) s.MoveTo(target - 1);
      let titled = false;
      let bodied = false;
      for (const d of s.GetAllDrawings()) {
        const type = H.placeholderType(d);
        if (a.title && !titled && ['title', 'ctrTitle'].includes(type)) {
          H.setText(d, a.title);
          titled = true;
        } else if (a.body && !bodied && ['body', 'subTitle', 'obj'].includes(type)) {
          H.setText(d, a.body);
          bodied = true;
        }
      }
      // Layouts without the placeholder (a minimal master) still get the text.
      const width = H.pres.GetWidth();
      const height = H.pres.GetHeight();
      const box = (text: string, y: number, h: number) => {
        const shape = Api.CreateShape(
          'rect',
          width - H.mm(40),
          h,
          Api.CreateNoFill(),
          Api.CreateStroke(0, Api.CreateNoFill()),
        );
        shape.SetPosition(H.mm(20), y);
        H.setText(shape, text);
        s.AddObject(shape);
      };
      if (a.title && !titled) box(a.title, H.mm(10), H.mm(25));
      if (a.body && !bodied) box(a.body, H.mm(40), height - H.mm(55));
      return { slide: target, slides: H.pres.GetSlidesCount() };
    },
  },
  {
    name: 'slide_set_text',
    category: 'slide',
    effect: 'write',
    summary: 'Replace the text of a shape (or of the title / body placeholder).',
    description: 'Set text of shape `shape` (index from slide_read), or of the "title" / "body" placeholder.',
    params: {
      type: 'object',
      properties: {
        slide: slideParam,
        shape: int('Shape index.'),
        placeholder: { type: 'string', enum: ['title', 'body'], description: 'Placeholder instead of index.' },
        text: text('New text; newlines separate paragraphs.'),
      },
      required: ['text'],
      additionalProperties: false,
    },
    body: (a: { slide?: number; shape?: number; placeholder?: string; text: string }, _Api, H: H) => {
      const drawings = H.slide(a.slide).GetAllDrawings();
      let target = a.shape !== undefined ? drawings[a.shape] : null;
      if (!target && a.placeholder) {
        const wanted = a.placeholder === 'title' ? ['title', 'ctrTitle'] : ['body', 'subTitle', 'obj'];
        target = drawings.find((d: any) => wanted.includes(H.placeholderType(d)));
      }
      if (!target) H.fail('NO_SUCH_SHAPE', 'the shape was not found; call slide_read first');
      H.setText(target, a.text);
      return { updated: true };
    },
  },
  {
    name: 'slide_add_text_box',
    category: 'slide',
    effect: 'write',
    summary: 'Add a text box or shape with text at a position (mm).',
    description: 'Add a rectangle (or another preset shape) with text. Positions and sizes in millimetres.',
    params: {
      type: 'object',
      properties: {
        slide: slideParam,
        text: text('Text.'),
        x: num('Left (mm).'),
        y: num('Top (mm).'),
        width: num('Width (mm).'),
        height: num('Height (mm).'),
        shape: text('Preset geometry, e.g. rect, roundRect, ellipse (default rect).'),
        fillColor: text('Hex fill; omit for none.'),
      },
      required: ['text', 'x', 'y', 'width', 'height'],
      additionalProperties: false,
    },
    body: (
      a: {
        slide?: number;
        text: string;
        x: number;
        y: number;
        width: number;
        height: number;
        shape?: string;
        fillColor?: string;
      },
      Api,
      H: H,
    ) => {
      const fill = a.fillColor ? Api.CreateSolidFill(H.color(a.fillColor)) : Api.CreateNoFill();
      const shape = Api.CreateShape(
        a.shape ?? 'rect',
        H.mm(a.width),
        H.mm(a.height),
        fill,
        Api.CreateStroke(0, Api.CreateNoFill()),
      );
      shape.SetPosition(H.mm(a.x), H.mm(a.y));
      H.setText(shape, a.text);
      H.slide(a.slide).AddObject(shape);
      return { added: true };
    },
  },
  {
    name: 'slide_add_table',
    category: 'slide',
    effect: 'write',
    summary: 'Add a table of texts to a slide.',
    description: 'Add a table at a position (mm). Rows are arrays of cell texts.',
    params: {
      type: 'object',
      properties: {
        slide: slideParam,
        rows: { type: 'array', items: { type: 'array', items: { type: 'string' } }, description: 'Rows.' },
        x: num('Left (mm, default 20).'),
        y: num('Top (mm, default 40).'),
      },
      required: ['rows'],
      additionalProperties: false,
    },
    body: (a: { slide?: number; rows: string[][]; x?: number; y?: number }, Api, H: H) => {
      const cols = Math.max(1, ...a.rows.map((r) => r.length));
      const table = Api.CreateTable(cols, a.rows.length);
      table.SetPosition(H.mm(a.x ?? 20), H.mm(a.y ?? 40));
      a.rows.forEach((row, r) =>
        row.forEach((value, c) => {
          const content = table.GetRow(r).GetCell(c).GetContent();
          content.RemoveAllElements();
          const p = Api.CreateParagraph();
          p.AddText(String(value ?? ''));
          content.Push(p);
        }),
      );
      H.slide(a.slide).AddObject(table);
      return { rows: a.rows.length, columns: cols };
    },
  },
  {
    name: 'slide_add_chart',
    category: 'slide',
    effect: 'write',
    summary: 'Add a chart from series data.',
    description: 'Chart types: bar, barStacked, line, pie, doughnut, area, scatter. Sizes in mm.',
    params: {
      type: 'object',
      properties: {
        slide: slideParam,
        type: text('Chart type (default bar).'),
        series: { type: 'array', items: { type: 'string' }, description: 'Series names.' },
        categories: { type: 'array', items: { type: 'string' }, description: 'Category labels.' },
        data: {
          type: 'array',
          items: { type: 'array', items: { type: 'number' } },
          description: 'One array per series.',
        },
        title: text('Title.'),
        x: num('Left (mm, default 20).'),
        y: num('Top (mm, default 35).'),
        width: num('Width (mm, default 200).'),
        height: num('Height (mm, default 110).'),
      },
      required: ['series', 'categories', 'data'],
      additionalProperties: false,
    },
    body: (
      a: {
        slide?: number;
        type?: string;
        series: string[];
        categories: string[];
        data: number[][];
        title?: string;
        x?: number;
        y?: number;
        width?: number;
        height?: number;
      },
      Api,
      H: H,
    ) => {
      const chart = Api.CreateChart(
        a.type ?? 'bar',
        a.data,
        a.series,
        a.categories,
        H.mm(a.width ?? 200),
        H.mm(a.height ?? 110),
        24,
      );
      if (!chart) H.fail('CHART_FAILED', 'the chart could not be created');
      chart.SetPosition(H.mm(a.x ?? 20), H.mm(a.y ?? 35));
      if (a.title) chart.SetTitle(a.title, 16);
      H.slide(a.slide).AddObject(chart);
      return { added: true };
    },
  },
  {
    name: 'slide_add_image',
    category: 'slide',
    effect: 'write',
    summary: 'Add an image (URL or data URL).',
    description: 'Add an image at a position (mm).',
    params: {
      type: 'object',
      properties: {
        slide: slideParam,
        url: text('Image URL or data: URL.'),
        x: num('Left (mm).'),
        y: num('Top (mm).'),
        width: num('Width (mm).'),
        height: num('Height (mm).'),
      },
      required: ['url', 'x', 'y', 'width', 'height'],
      additionalProperties: false,
    },
    body: (a: { slide?: number; url: string; x: number; y: number; width: number; height: number }, Api, H: H) => {
      const image = Api.CreateImage(a.url, H.mm(a.width), H.mm(a.height));
      image.SetPosition(H.mm(a.x), H.mm(a.y));
      H.slide(a.slide).AddObject(image);
      return { added: true };
    },
  },
  {
    name: 'slide_delete_shape',
    category: 'slide',
    effect: 'write',
    summary: 'Delete a shape from a slide.',
    description: 'Delete shape `shape` (index from slide_read).',
    params: {
      type: 'object',
      properties: { slide: slideParam, shape: int('Shape index.') },
      required: ['shape'],
      additionalProperties: false,
    },
    body: (a: { slide?: number; shape: number }, _Api, H: H) => {
      const d = H.slide(a.slide).GetAllDrawings()[a.shape];
      if (!d) H.fail('NO_SUCH_SHAPE', `shape ${a.shape} does not exist`);
      d.Delete();
      return { deleted: true };
    },
  },
  {
    name: 'slide_manage',
    category: 'slide',
    effect: 'write',
    summary: 'Delete, duplicate or move a slide.',
    description: 'Slide operations: delete, duplicate (copy placed after it), move (to position `to`).',
    params: {
      type: 'object',
      properties: {
        slide: int('Slide number (1-based).'),
        action: { type: 'string', enum: ['delete', 'duplicate', 'move'], description: 'Operation.' },
        to: int('Target position for move (1-based).'),
      },
      required: ['slide', 'action'],
      additionalProperties: false,
    },
    body: (a: { slide: number; action: string; to?: number }, _Api, H: H) => {
      const s = H.slide(a.slide);
      if (a.action === 'delete') s.Delete();
      else if (a.action === 'duplicate') s.Duplicate(a.slide);
      else {
        if (!a.to) H.fail('BAD_ARGUMENT', 'move needs "to"');
        s.MoveTo(a.to! - 1);
      }
      return { slides: H.pres.GetSlidesCount() };
    },
  },
  {
    name: 'slide_set_background',
    category: 'slide',
    effect: 'write',
    summary: 'Solid background colour for one slide or all slides.',
    description: 'Set a solid background colour.',
    params: {
      type: 'object',
      properties: {
        slide: slideParam,
        color: text('Hex colour.'),
        all: { type: 'boolean', description: 'Apply to every slide.' },
      },
      required: ['color'],
      additionalProperties: false,
    },
    body: (a: { slide?: number; color: string; all?: boolean }, Api, H: H) => {
      const fill = Api.CreateSolidFill(H.color(a.color));
      const targets = a.all
        ? Array.from({ length: H.pres.GetSlidesCount() }, (_, i) => H.pres.GetSlideByIndex(i))
        : [H.slide(a.slide)];
      for (const s of targets) s.SetBackground(fill);
      return { slides: targets.length };
    },
  },
  {
    name: 'slide_check_layout',
    category: 'slide',
    effect: 'read',
    summary:
      'Find layout problems: shapes off the slide, text that overflows its box, text shapes covering each other.',
    description:
      'Check the laid-out slides, not a picture of them: a shape reaching past the slide edge, a text box whose laid-out ' +
      'text is taller than the box (boxes that grow or shrink their text to fit are skipped), and two shapes with text ' +
      'that overlap. Shape indexes are those of slide_read. Run it after editing slides and fix what it reports.',
    params: {
      type: 'object',
      properties: { slide: int('Slide number (1-based); omit to check every slide.') },
      additionalProperties: false,
    },
    body: (a: { slide?: number }, _Api, H: H) => {
      const EMU = 36000;
      const width = H.pres.GetWidth() / EMU;
      const height = H.pres.GetHeight() / EMU;
      const round = (v: number) => Math.round(v * 10) / 10;
      const numbers =
        a.slide === undefined ? Array.from({ length: H.pres.GetSlidesCount() }, (_, i) => i + 1) : [a.slide];
      const slides = numbers.map((n) => {
        const s = H.slide(n);
        const boxes = s.GetAllDrawings().map((d: any, index: number) => {
          const inner = d.Drawing || d.Shape || null;
          const text = H.textOf(d);
          return {
            index,
            x: d.GetPosX ? d.GetPosX() / EMU : 0,
            y: d.GetPosY ? d.GetPosY() / EMU : 0,
            w: d.GetWidth ? d.GetWidth() / EMU : 0,
            h: d.GetHeight ? d.GetHeight() / EMU : 0,
            text,
            inner,
          };
        });
        const issues: Array<Record<string, unknown>> = [];
        for (const b of boxes) {
          if (b.x < -0.5 || b.y < -0.5 || b.x + b.w > width + 0.5 || b.y + b.h > height + 0.5) {
            issues.push({
              kind: 'off_slide',
              shapes: [b.index],
              detail: `shape ${b.index} reaches past the slide edge (x ${round(b.x)}, y ${round(b.y)}, ${round(b.w)}×${round(b.h)} mm on a ${round(width)}×${round(height)} mm slide)`,
            });
          }
          const body = b.inner && b.inner.txBody;
          const content = body && body.content;
          if (b.text.trim() !== '' && content && content.GetSummaryHeight) {
            // A shape written a moment ago is laid out on the editor's next pass; lay it out now so its height is current.
            if (b.inner.recalculateContent) {
              try {
                b.inner.recalculateContent();
              } catch {
                // Measured as it stands.
              }
            }
            const bodyPr = body.bodyPr || (b.inner.getBodyPr ? b.inner.getBodyPr() : null);
            const fit = bodyPr && bodyPr.textFit ? bodyPr.textFit.type : 0;
            // 0: no autofit. A box that grows with its text (spAutoFit) or shrinks its text (normAutofit) does not overflow.
            if (!fit) {
              const insets = bodyPr ? (bodyPr.tIns ?? 1.27) + (bodyPr.bIns ?? 1.27) : 2.54;
              const textHeight = content.GetSummaryHeight();
              const room = b.h - insets;
              if (textHeight > room + 0.5) {
                issues.push({
                  kind: 'text_overflow',
                  shapes: [b.index],
                  detail: `the text of shape ${b.index} is ${round(textHeight)} mm tall in a ${round(room)} mm box: shorten it, enlarge the box or use a smaller font`,
                });
              }
            }
          }
        }
        const texts = boxes.filter(
          (b: { text: string; w: number; h: number }) => b.text.trim() !== '' && b.w > 0 && b.h > 0,
        );
        for (let i = 0; i < texts.length; i++) {
          for (let j = i + 1; j < texts.length; j++) {
            const p = texts[i];
            const q = texts[j];
            const overlapW = Math.min(p.x + p.w, q.x + q.w) - Math.max(p.x, q.x);
            const overlapH = Math.min(p.y + p.h, q.y + q.h) - Math.max(p.y, q.y);
            if (overlapW <= 0 || overlapH <= 0) continue;
            const smaller = Math.min(p.w * p.h, q.w * q.h);
            if ((overlapW * overlapH) / smaller < 0.1) continue;
            issues.push({
              kind: 'overlap',
              shapes: [p.index, q.index],
              detail: `the text shapes ${p.index} and ${q.index} cover each other (${Math.round(((overlapW * overlapH) / smaller) * 100)}% of the smaller one)`,
            });
          }
        }
        return { slide: n, issues };
      });
      return { slides, issues: slides.reduce((total, s) => total + s.issues.length, 0) };
    },
  },
  {
    name: 'slide_set_notes',
    category: 'slide',
    effect: 'write',
    summary: 'Write the speaker notes of a slide.',
    description: 'Replace the speaker notes.',
    params: {
      type: 'object',
      properties: { slide: slideParam, text: text('Notes text.') },
      required: ['text'],
      additionalProperties: false,
    },
    body: (a: { slide?: number; text: string }, _Api, H: H) => {
      const notes = H.slide(a.slide).GetNotesPage();
      if (!notes) H.fail('NO_NOTES', 'this slide has no notes page');
      const body = notes.GetBodyShape();
      H.setText(body, a.text);
      return { updated: true };
    },
  },
];
