// Конвертация документа TipTap/ProseMirror (JSON) в файл .docx с помощью библиотеки `docx`.
import {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  type IRunOptions,
  type ParagraphChild,
} from 'docx';
import type { JSONContent } from '@tiptap/react';

type Block = Paragraph | Table;

interface Ctx {
  images: Map<string, { data: Uint8Array; type: 'png' | 'jpg' | 'gif' | 'bmp'; width: number; height: number }>;
  olInstance: number;
}

const HEADINGS = [
  HeadingLevel.HEADING_1,
  HeadingLevel.HEADING_2,
  HeadingLevel.HEADING_3,
  HeadingLevel.HEADING_4,
  HeadingLevel.HEADING_5,
  HeadingLevel.HEADING_6,
];

// Ширина области текста на листе A4/Letter с полями 1" ≈ 6.5" = 624px при 96 dpi
const MAX_IMAGE_WIDTH = 624;

function toHex(color?: string | null): string | undefined {
  if (!color) return undefined;
  const c = color.trim();
  if (c.startsWith('#')) {
    const h = c.slice(1);
    return (h.length === 3 ? h.split('').map((x) => x + x).join('') : h.slice(0, 6)).toUpperCase();
  }
  const m = c.match(/rgba?\((\d+)\D+(\d+)\D+(\d+)/i);
  if (m) return [m[1], m[2], m[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('').toUpperCase();
  return undefined;
}

// Размер шрифта в half-points (единицы Word): "12pt" -> 24, "16px" -> 24
function toHalfPoints(size?: string | null): number | undefined {
  if (!size) return undefined;
  const n = parseFloat(size);
  if (Number.isNaN(n)) return undefined;
  const pt = size.endsWith('px') ? n * 0.75 : n;
  return Math.round(pt * 2);
}

function alignment(align?: string) {
  switch (align) {
    case 'center': return AlignmentType.CENTER;
    case 'right': return AlignmentType.RIGHT;
    case 'justify': return AlignmentType.JUSTIFIED;
    default: return undefined;
  }
}

function runsFromInline(nodes: JSONContent[] | undefined, ctx: Ctx, base: Partial<IRunOptions> = {}): ParagraphChild[] {
  const out: ParagraphChild[] = [];
  for (const node of nodes ?? []) {
    if (node.type === 'hardBreak') {
      out.push(new TextRun({ ...base, break: 1 }));
      continue;
    }
    if (node.type === 'image') {
      const img = ctx.images.get(node.attrs?.src);
      if (img) {
        const scale = Math.min(1, MAX_IMAGE_WIDTH / img.width);
        out.push(new ImageRun({
          type: img.type,
          data: img.data,
          transformation: { width: Math.round(img.width * scale), height: Math.round(img.height * scale) },
        }));
      }
      continue;
    }
    if (node.type !== 'text' || !node.text) continue;

    const opts: Record<string, unknown> = { ...base, text: node.text };
    let link: string | undefined;
    for (const mark of node.marks ?? []) {
      switch (mark.type) {
        case 'bold': opts.bold = true; break;
        case 'italic': opts.italics = true; break;
        case 'underline': opts.underline = {}; break;
        case 'strike': opts.strike = true; break;
        case 'code': opts.font = 'Consolas'; break;
        case 'subscript': opts.subScript = true; break;
        case 'superscript': opts.superScript = true; break;
        case 'link': link = mark.attrs?.href; opts.style = 'Hyperlink'; break;
        case 'highlight': {
          const fill = toHex(mark.attrs?.color) ?? 'FFFF00';
          opts.shading = { type: ShadingType.CLEAR, fill, color: 'auto' };
          break;
        }
        case 'textStyle': {
          const color = toHex(mark.attrs?.color);
          if (color) opts.color = color;
          const size = toHalfPoints(mark.attrs?.fontSize);
          if (size) opts.size = size;
          if (mark.attrs?.fontFamily) opts.font = String(mark.attrs.fontFamily).split(',')[0].replace(/["']/g, '').trim();
          break;
        }
      }
    }
    const run = new TextRun(opts as IRunOptions);
    out.push(link ? new ExternalHyperlink({ link, children: [run] }) : run);
  }
  return out;
}

function paragraphFrom(node: JSONContent, ctx: Ctx, extra: Record<string, unknown> = {}): Paragraph {
  return new Paragraph({
    alignment: alignment(node.attrs?.textAlign),
    children: runsFromInline(node.content, ctx),
    ...extra,
  });
}

function listItems(list: JSONContent, ctx: Ctx, level: number): Block[] {
  const ordered = list.type === 'orderedList';
  const instance = ordered ? ++ctx.olInstance : 0;
  const out: Block[] = [];
  for (const item of list.content ?? []) {
    let first = true;
    for (const child of item.content ?? []) {
      if (child.type === 'bulletList' || child.type === 'orderedList') {
        out.push(...listItems(child, ctx, level + 1));
      } else if (child.type === 'paragraph' && first) {
        out.push(paragraphFrom(child, ctx, ordered
          ? { numbering: { reference: 'ordered', level, instance } }
          : { bullet: { level } }));
        first = false;
      } else {
        out.push(...convertBlock(child, ctx, { indent: { left: 720 * (level + 1) } }));
      }
    }
  }
  return out;
}

function tableFrom(node: JSONContent, ctx: Ctx): Table {
  const border = { style: BorderStyle.SINGLE, size: 4, color: '9CA3AF' };
  const rows = (node.content ?? []).map((row) => new TableRow({
    children: (row.content ?? []).map((cell) => {
      const children = (cell.content ?? []).flatMap((c) => convertBlock(c, ctx));
      const colwidth = cell.attrs?.colwidth?.[0];
      const colspan: number = cell.attrs?.colspan ?? 1;
      const rowspan: number = cell.attrs?.rowspan ?? 1;
      return new TableCell({
        children: children.length ? children : [new Paragraph('')],
        columnSpan: colspan > 1 ? colspan : undefined,
        rowSpan: rowspan > 1 ? rowspan : undefined,
        width: colwidth ? { size: Math.round(colwidth * 15), type: WidthType.DXA } : undefined,
        shading: cell.type === 'tableHeader' ? { type: ShadingType.CLEAR, fill: 'F3F4F6', color: 'auto' } : undefined,
        borders: { top: border, bottom: border, left: border, right: border },
      });
    }),
  }));
  return new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } });
}

function convertBlock(node: JSONContent, ctx: Ctx, extra: Record<string, unknown> = {}): Block[] {
  switch (node.type) {
    case 'paragraph':
      return [paragraphFrom(node, ctx, extra)];
    case 'heading':
      return [paragraphFrom(node, ctx, { heading: HEADINGS[(node.attrs?.level ?? 1) - 1], ...extra })];
    case 'bulletList':
    case 'orderedList':
      return listItems(node, ctx, 0);
    case 'blockquote':
      return (node.content ?? []).flatMap((c) => convertBlock(c, ctx, {
        indent: { left: 720 },
        border: { left: { style: BorderStyle.SINGLE, size: 12, color: 'D1D5DB', space: 8 } },
      }));
    case 'codeBlock': {
      const text = (node.content ?? []).map((t) => t.text ?? '').join('');
      return text.split('\n').map((line) => new Paragraph({
        children: [new TextRun({ text: line, font: 'Consolas' })],
        shading: { type: ShadingType.CLEAR, fill: 'F3F4F6', color: 'auto' },
      }));
    }
    case 'horizontalRule':
      return [new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '9CA3AF', space: 1 } } })];
    case 'table':
      return [tableFrom(node, ctx), new Paragraph('')];
    case 'image':
      return [new Paragraph({ children: runsFromInline([node], ctx) })];
    default:
      return node.content ? node.content.flatMap((c) => convertBlock(c, ctx)) : [];
  }
}

function collectImageSrcs(node: JSONContent, acc: Set<string>) {
  if (node.type === 'image' && node.attrs?.src) acc.add(node.attrs.src);
  node.content?.forEach((c) => collectImageSrcs(c, acc));
}

async function loadImage(src: string) {
  const blob = await (await fetch(src)).blob();
  const bitmap = await createImageBitmap(blob);
  let type: 'png' | 'jpg' | 'gif' | 'bmp' = 'png';
  let data: Uint8Array;
  if (/jpe?g/.test(blob.type)) type = 'jpg';
  else if (blob.type.includes('gif')) type = 'gif';
  else if (blob.type.includes('bmp')) type = 'bmp';
  if (blob.type.includes('png') || type !== 'png') {
    data = new Uint8Array(await blob.arrayBuffer());
  } else {
    // Прочие форматы (webp, svg...) перекодируем в PNG
    const canvas = document.createElement('canvas');
    canvas.width = bitmap.width;
    canvas.height = bitmap.height;
    canvas.getContext('2d')!.drawImage(bitmap, 0, 0);
    const png = await new Promise<Blob>((r) => canvas.toBlob((b) => r(b!), 'image/png'));
    data = new Uint8Array(await png.arrayBuffer());
  }
  return { data, type, width: bitmap.width, height: bitmap.height };
}

export async function exportDocx(doc: JSONContent): Promise<Blob> {
  const srcs = new Set<string>();
  collectImageSrcs(doc, srcs);
  const ctx: Ctx = { images: new Map(), olInstance: 0 };
  for (const src of srcs) {
    try {
      ctx.images.set(src, await loadImage(src));
    } catch (e) {
      console.warn('Не удалось встроить изображение', src, e);
    }
  }

  const children = (doc.content ?? []).flatMap((n) => convertBlock(n, ctx));
  const formats = [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN];
  const document = new Document({
    styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
    numbering: {
      config: [{
        reference: 'ordered',
        levels: Array.from({ length: 9 }, (_, level) => ({
          level,
          format: formats[level % 3],
          text: `%${level + 1}.`,
          alignment: AlignmentType.START,
          style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
        })),
      }],
    },
    sections: [{ children: children.length ? children : [new Paragraph('')] }],
  });
  return Packer.toBlob(document);
}
