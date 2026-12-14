// Шрифт по умолчанию — Calibri, как в Word и Excel.
// Если Calibri не установлен (обычно так на macOS, iOS и Android),
// подставляется Carlito: свободный шрифт (OFL) с такими же размерами символов,
// поэтому текст и таблицы занимают столько же места, сколько в Office.
import latin400 from '@fontsource/carlito/files/carlito-latin-400-normal.woff2?url';
import latin400i from '@fontsource/carlito/files/carlito-latin-400-italic.woff2?url';
import latin700 from '@fontsource/carlito/files/carlito-latin-700-normal.woff2?url';
import latin700i from '@fontsource/carlito/files/carlito-latin-700-italic.woff2?url';
import cyr400 from '@fontsource/carlito/files/carlito-cyrillic-400-normal.woff2?url';
import cyr400i from '@fontsource/carlito/files/carlito-cyrillic-400-italic.woff2?url';
import cyr700 from '@fontsource/carlito/files/carlito-cyrillic-700-normal.woff2?url';
import cyr700i from '@fontsource/carlito/files/carlito-cyrillic-700-italic.woff2?url';
import cyrExt400 from '@fontsource/carlito/files/carlito-cyrillic-ext-400-normal.woff2?url';
import cyrExt400i from '@fontsource/carlito/files/carlito-cyrillic-ext-400-italic.woff2?url';
import cyrExt700 from '@fontsource/carlito/files/carlito-cyrillic-ext-700-normal.woff2?url';
import cyrExt700i from '@fontsource/carlito/files/carlito-cyrillic-ext-700-italic.woff2?url';

const RANGES = {
  latin: 'U+0000-00FF, U+0131, U+0152-0153, U+02BB-02BC, U+02C6, U+02DA, U+02DC, U+0304, U+0308, U+0329, U+2000-206F, U+20AC, U+2122, U+2191, U+2193, U+2212, U+2215, U+FEFF, U+FFFD',
  cyrillic: 'U+0301, U+0400-045F, U+0490-0491, U+04B0-04B1, U+2116',
  // Расширенная кириллица: казахские, кыргызские и другие буквы (ң, ө, ү, ә...)
  cyrillicExt: 'U+0460-052F, U+1C80-1C8A, U+20B4, U+2DE0-2DFF, U+A640-A69F, U+FE2E-FE2F',
};

const FACES: [string, string, '400' | '700', 'normal' | 'italic'][] = [
  [latin400, RANGES.latin, '400', 'normal'], [latin400i, RANGES.latin, '400', 'italic'],
  [latin700, RANGES.latin, '700', 'normal'], [latin700i, RANGES.latin, '700', 'italic'],
  [cyr400, RANGES.cyrillic, '400', 'normal'], [cyr400i, RANGES.cyrillic, '400', 'italic'],
  [cyr700, RANGES.cyrillic, '700', 'normal'], [cyr700i, RANGES.cyrillic, '700', 'italic'],
  [cyrExt400, RANGES.cyrillicExt, '400', 'normal'], [cyrExt400i, RANGES.cyrillicExt, '400', 'italic'],
  [cyrExt700, RANGES.cyrillicExt, '700', 'normal'], [cyrExt700i, RANGES.cyrillicExt, '700', 'italic'],
];

let ready: Promise<void> | null = null;

/** Регистрирует шрифт Calibri и ждёт загрузки основных начертаний. */
export function loadOfficeFonts(): Promise<void> {
  if (ready) return ready;
  for (const [url, unicodeRange, weight, style] of FACES) {
    const face = new FontFace('Calibri', `local("Calibri"), url(${url}) format("woff2")`, { weight, style, unicodeRange });
    document.fonts.add(face);
  }
  // Canvas таблицы рисует текст сразу, поэтому шрифт нужно загрузить заранее
  ready = Promise.all([
    document.fonts.load('11pt Calibri', 'Aa Аа Өө'),
    document.fonts.load('bold 11pt Calibri', 'Aa Аа Өө'),
    document.fonts.load('italic 11pt Calibri', 'Aa Аа Өө'),
  ]).then(() => undefined, () => undefined);
  return ready;
}
