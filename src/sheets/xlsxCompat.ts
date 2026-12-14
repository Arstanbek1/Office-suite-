// Поправки совместимости с Excel поверх библиотек FortuneSheet и fortune-excel.
//
// Что исправляется:
// 1. При открытии .xlsx числа из ячеек без стиля приходили строками («2» вместо 2),
//    после сохранения Excel видел их как текст, и формулы вроде СУММ давали 0.
// 2. На экране не применялся числовой формат файла (1250.5 вместо 1 250,50).
// 3. Шрифт по умолчанию был Times New Roman 10, а в Excel — Calibri 11.
// 4. Цвета записывались в 6 знаков (FFFFFF), а стандарт OOXML требует 8 (ARGB: FFFFFFFF).
// 5. CSV: кавычки, разделитель «;», числа и кодировка для Excel (UTF-8 с BOM).
import JSZip from 'jszip';
import { locale, update } from '@fortune-sheet/core';
import type { Cell, CellWithRowAndCol, Sheet } from '@fortune-sheet/core';

export const DEFAULT_FONT = 'Calibri';
export const DEFAULT_FONT_SIZE = 11;

// Список шрифтов панели инструментов. Первый элемент — шрифт ячеек без явного шрифта.
const FONT_LIST = ['Calibri', 'Arial', 'Tahoma', 'Verdana', 'Times New Roman', 'Georgia', 'Cambria', 'Courier New'];

/** Делает Calibri шрифтом по умолчанию в FortuneSheet (как в Excel). Вызывать до показа таблицы. */
export function configureSheetDefaults(lang = 'ru') {
  const loc = locale({ lang } as never) as unknown as { fontarray: string[]; fontjson: Record<string, number> };
  loc.fontarray = FONT_LIST;
  loc.fontjson = Object.fromEntries(FONT_LIST.map((f, i) => [f.toLowerCase(), i]));
}

// ---------------------------------------------------------------------------
// Чтение служебной информации прямо из .xlsx (это zip-архив с XML-файлами)
// ---------------------------------------------------------------------------

interface XlsxInfo {
  /** Имя листа → множество «строка_столбец» (с нуля) ячеек, где хранится число */
  numeric: Map<string, Set<string>>;
  defaultFont?: { name?: string; size?: number };
}

const decodeXml = (s: string) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

// Атрибуты XML-тега: и с префиксом пространства имён (r:id), и без него (id)
function attrs(tag: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of tag.matchAll(/([\w.-]+:)?([\w.-]+)="([^"]*)"/g)) {
    out[m[2]] = m[3];
    if (m[1]) out[m[1] + m[2]] = m[3];
  }
  return out;
}

function colIndex(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export async function readXlsxInfo(data: ArrayBuffer): Promise<XlsxInfo> {
  const zip = await JSZip.loadAsync(data);
  const info: XlsxInfo = { numeric: new Map() };

  // Шрифт стиля «Обычный» — первый <font> в styles.xml
  const styles = await zip.file('xl/styles.xml')?.async('string');
  const fontXml = styles?.match(/<(?:\w+:)?fonts\b[^>]*>\s*<(?:\w+:)?font\b[^>]*>([\s\S]*?)<\/(?:\w+:)?font>/)?.[1];
  if (fontXml) {
    const name = fontXml.match(/<(?:\w+:)?name\b[^>]*val="([^"]*)"/)?.[1];
    const size = fontXml.match(/<(?:\w+:)?sz\b[^>]*val="([^"]*)"/)?.[1];
    info.defaultFont = { name: name && decodeXml(name), size: size ? Number(size) : undefined };
  }

  // Соответствие «имя листа → файл листа» через workbook.xml и его связи (rels)
  const workbook = await zip.file('xl/workbook.xml')?.async('string');
  const rels = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!workbook || !rels) return info;
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)) {
    const a = attrs(m[0]);
    if (a.Id && a.Target) targets.set(a.Id, a.Target.replace(/^\/?xl\//, '').replace(/^\//, ''));
  }
  for (const m of workbook.matchAll(/<(?:\w+:)?sheet\b[^>]*>/g)) {
    const a = attrs(m[0]);
    const target = targets.get(a['r:id'] ?? a.id);
    if (!a.name || !target) continue;
    const xml = await zip.file(`xl/${target}`)?.async('string');
    if (!xml) continue;
    const set = new Set<string>();
    // Ячейка без атрибута t или с t="n" хранит число
    for (const c of xml.matchAll(/<(?:\w+:)?c\b([^>]*?)\/?>/g)) {
      const ca = attrs(c[1]);
      if (ca.t && ca.t !== 'n') continue;
      const ref = ca.r?.match(/^([A-Z]+)(\d+)$/);
      if (ref) set.add(`${Number(ref[2]) - 1}_${colIndex(ref[1])}`);
    }
    info.numeric.set(decodeXml(a.name), set);
  }
  return info;
}

function formatValue(fa: string, v: number): string {
  try {
    const m = update(fa, v);
    return m == null ? String(v) : String(m);
  } catch {
    return String(v);
  }
}

/** Исправляет листы, полученные от импортёра fortune-excel. */
export function fixImportedSheets(sheets: Sheet[], info: XlsxInfo): Sheet[] {
  const fontName = info.defaultFont?.name;
  const fontSize = info.defaultFont?.size;
  for (const sheet of sheets) {
    const numeric = info.numeric.get(sheet.name);
    for (const item of sheet.celldata ?? []) {
      const cell = item.v as Cell | null;
      if (!cell || typeof cell !== 'object') continue;
      if (numeric?.has(`${item.r}_${item.c}`) && typeof cell.v === 'string' && cell.v.trim() !== '' && Number.isFinite(Number(cell.v))) {
        cell.v = Number(cell.v);
        if (!cell.ct) cell.ct = { fa: 'General', t: 'n' };
        else if (cell.ct.t !== 'n' && cell.ct.t !== 'd') cell.ct.t = 'n';
      }
      if (typeof cell.v === 'number') {
        if (!cell.ct) cell.ct = { fa: 'General', t: 'n' };
        cell.m = formatValue(cell.ct.fa ?? 'General', cell.v);
      }
      // Шрифт «Обычного» стиля книги, если он отличается от Calibri 11
      if (cell.ff == null && fontName && fontName !== DEFAULT_FONT) cell.ff = fontName;
      if (cell.fs == null && fontSize && fontSize !== DEFAULT_FONT_SIZE) cell.fs = fontSize;
    }
  }
  return sheets;
}

// ---------------------------------------------------------------------------
// Подготовка к сохранению в .xlsx
// ---------------------------------------------------------------------------

/** Любой цвет CSS (#rgb, #rrggbb, rgb()) → #AARRGGBB, как требует OOXML. */
export function toArgb(color: unknown): string | undefined {
  if (typeof color !== 'string' || !color) return undefined;
  const c = color.trim();
  const rgb = c.match(/rgba?\(\s*(\d+)\D+(\d+)\D+(\d+)/i);
  let hex: string | undefined;
  if (rgb) hex = [rgb[1], rgb[2], rgb[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('');
  else if (/^#?[0-9a-f]{8}$/i.test(c)) return `#${c.replace('#', '').toUpperCase()}`;
  else if (/^#?[0-9a-f]{6}$/i.test(c)) hex = c.replace('#', '');
  else if (/^#?[0-9a-f]{3}$/i.test(c)) hex = c.replace('#', '').split('').map((x) => x + x).join('');
  return hex ? `#FF${hex.toUpperCase()}` : undefined;
}

function fixColorsDeep(obj: unknown) {
  if (!obj || typeof obj !== 'object') return;
  for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
    if (k === 'color' && typeof v === 'string') (obj as Record<string, unknown>)[k] = toArgb(v) ?? v;
    else fixColorsDeep(v);
  }
}

/** Копия листов с поправками для экспортёра fortune-excel. Живые данные таблицы не меняются. */
export function prepareSheetsForExport(sheets: Sheet[]): Sheet[] {
  const copy: Sheet[] = structuredClone(sheets);
  for (const sheet of copy) {
    for (const row of sheet.data ?? []) {
      for (const cell of row ?? []) {
        if (!cell) continue;
        if (!cell.fs) cell.fs = DEFAULT_FONT_SIZE;
        // Номер шрифта из списка панели инструментов → имя шрифта
        if (cell.ff != null && /^\d+$/.test(String(cell.ff))) cell.ff = FONT_LIST[Number(cell.ff)] ?? DEFAULT_FONT;
        cell.fc = toArgb(cell.fc) ?? '#FF000000';
        if (cell.bg) cell.bg = toArgb(cell.bg) ?? cell.bg;
      }
    }
    fixColorsDeep(sheet.config?.borderInfo);
  }
  return copy;
}

// ---------------------------------------------------------------------------
// CSV
// ---------------------------------------------------------------------------

function detectDelimiter(text: string): string {
  const nl = text.search(/\r?\n/);
  const firstLine = nl === -1 ? text : text.slice(0, nl);
  let best = ',';
  let bestCount = 0;
  for (const d of [',', ';', '\t']) {
    let count = 0;
    let quoted = false;
    for (const ch of firstLine) {
      if (ch === '"') quoted = !quoted;
      else if (ch === d && !quoted) count++;
    }
    if (count > bestCount) { best = d; bestCount = count; }
  }
  return best;
}

export function parseCsv(text: string, delimiter = detectDelimiter(text)): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let quoted = false;
  let atFieldStart = true;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else quoted = false;
      } else field += ch;
    } else if (ch === '"' && atFieldStart) {
      // Кавычка открывает поле, только если стоит в самом начале поля (как в Excel)
      quoted = true;
      atFieldStart = false;
    } else if (ch === delimiter) {
      row.push(field); field = ''; atFieldStart = true;
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = ''; atFieldStart = true;
    } else {
      field += ch;
      atFieldStart = false;
    }
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows;
}

export function csvToSheet(text: string, name: string): Sheet {
  const clean = text.replace(/^﻿/, '');
  const delimiter = detectDelimiter(clean);
  const rows = parseCsv(clean, delimiter);
  // Десятичная запятая допустима, только если запятая не разделитель полей
  const numberRe = delimiter === ',' ? /^-?(0|[1-9]\d*)(\.\d+)?([eE][+-]?\d+)?$/ : /^-?(0|[1-9]\d*)([.,]\d+)?([eE][+-]?\d+)?$/;
  const celldata: CellWithRowAndCol[] = [];
  rows.forEach((cols, r) => cols.forEach((raw, c) => {
    if (raw === '') return;
    const trimmed = raw.trim();
    if (numberRe.test(trimmed)) {
      const v = Number(trimmed.replace(',', '.'));
      celldata.push({ r, c, v: { v, m: formatValue('General', v), ct: { fa: 'General', t: 'n' } } });
    } else {
      celldata.push({ r, c, v: { v: raw, m: raw, ct: { fa: 'General', t: 'g' } } });
    }
  }));
  return { name, order: 0, celldata };
}

/** Текущий лист → CSV (UTF-8 с BOM, чтобы Excel правильно показал кириллицу). */
export function sheetToCsv(sheet: Sheet): string {
  let matrix = sheet.data;
  if (!matrix) {
    matrix = [];
    for (const { r, c, v } of sheet.celldata ?? []) (matrix[r] ??= [])[c] = v as Cell;
  }
  let lastRow = -1;
  let lastCol = -1;
  matrix.forEach((row, r) => row?.forEach((cell, c) => {
    if (cell && (cell.v != null || cell.m != null)) { lastRow = Math.max(lastRow, r); lastCol = Math.max(lastCol, c); }
  }));
  const lines: string[] = [];
  for (let r = 0; r <= lastRow; r++) {
    const fields: string[] = [];
    for (let c = 0; c <= lastCol; c++) {
      const cell = matrix[r]?.[c];
      let text = '';
      if (cell) {
        if (typeof cell.v === 'number') text = String(cell.v);
        else if (cell.ct?.t === 'inlineStr') text = (cell.ct.s ?? []).map((s: { v?: string }) => s.v ?? '').join('');
        else text = String(cell.m ?? cell.v ?? '');
      }
      fields.push(/[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text);
    }
    lines.push(fields.join(','));
  }
  return '﻿' + lines.join('\r\n') + (lines.length ? '\r\n' : '');
}
