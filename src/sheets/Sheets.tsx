import { useEffect, useRef, useState } from 'react';
import { Workbook, type WorkbookInstance } from '@fortune-sheet/react';
import type { Cell, CellWithRowAndCol, Sheet } from '@fortune-sheet/core';
import '@fortune-sheet/react/dist/index.css';
import { transformExcelToFortune, transformFortuneToExcel } from '@corbe30/fortune-excel';
import { baseName, downloadBlob, pickFile } from '../shared/files';
import { kvGet, kvSet } from '../shared/storage';
import { loadOfficeFonts } from '../shared/fonts';
import {
  DEFAULT_FONT_SIZE,
  configureSheetDefaults,
  csvToSheet,
  fixImportedSheets,
  prepareSheetsForExport,
  readXlsxInfo,
  sheetToCsv,
} from './xlsxCompat';

configureSheetDefaults('ru');

const DATA_KEY = 'office.sheets.data';
const TITLE_KEY = 'office.sheets.title';

const emptyWorkbook = (): Sheet[] => [{ name: 'Лист1', order: 0, celldata: [] }];

// Для хранения матрицу ячеек заменяем списком непустых ячеек: так данные занимают меньше места.
function compact(sheets: Sheet[]): Sheet[] {
  return sheets.map((sheet) => {
    const { data, ...rest } = sheet;
    if (!data) return sheet;
    const celldata: CellWithRowAndCol[] = [];
    data.forEach((row, r) => row?.forEach((cell, c) => {
      if (cell != null) celldata.push({ r, c, v: cell as Cell });
    }));
    return { ...rest, celldata };
  });
}

export default function Sheets({ onHome }: { onHome: () => void }) {
  const [sheets, setSheets] = useState<Sheet[] | null>(null);
  const [key, setKey] = useState(0);
  const [title, setTitle] = useState(() => localStorage.getItem(TITLE_KEY) ?? 'Новая таблица');
  const [status, setStatus] = useState('');
  const sheetRef = useRef<WorkbookInstance>(null);
  const saveTimer = useRef<number | undefined>(undefined);

  // Загрузка шрифтов и последней таблицы из хранилища браузера
  useEffect(() => {
    Promise.all([loadOfficeFonts(), kvGet<Sheet[]>(DATA_KEY).catch(() => undefined)])
      .then(([, saved]) => setSheets(saved?.length ? saved : emptyWorkbook()));
  }, []);

  useEffect(() => { localStorage.setItem(TITLE_KEY, title); }, [title]);

  const onChange = (data: Sheet[]) => {
    window.clearTimeout(saveTimer.current);
    saveTimer.current = window.setTimeout(() => {
      kvSet(DATA_KEY, compact(data))
        .then(() => setStatus('Сохранено локально'))
        .catch(() => setStatus('Не удалось сохранить локально'));
    }, 800);
  };

  const newWorkbook = () => {
    if (!window.confirm('Создать новую таблицу? Несохранённые изменения будут потеряны.')) return;
    setSheets(emptyWorkbook());
    setKey((k) => k + 1);
    setTitle('Новая таблица');
    kvSet(DATA_KEY, emptyWorkbook()).catch(() => undefined);
  };

  const openFile = async () => {
    const file = await pickFile('.xlsx,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,text/csv');
    if (!file) return;
    setStatus('Открытие…');
    try {
      if (/\.csv$/i.test(file.name) || file.type === 'text/csv') {
        setSheets([csvToSheet(await file.text(), baseName(file.name).slice(0, 31))]);
        setKey((k) => k + 1);
      } else {
        const info = await readXlsxInfo(await file.arrayBuffer()).catch((e) => {
          console.warn('Не удалось прочитать служебные данные .xlsx', e);
          return { numeric: new Map<string, Set<string>>() };
        });
        await transformExcelToFortune(file, (s: Sheet[]) => setSheets(fixImportedSheets(s, info)), setKey, sheetRef);
      }
      setTitle(baseName(file.name));
      setStatus('Открыто');
    } catch (e) {
      console.error(e);
      setStatus('Ошибка открытия файла');
    }
  };

  const saveAs = async (type: 'xlsx' | 'csv') => {
    const book = sheetRef.current;
    if (!book) return;
    setStatus('Экспорт…');
    try {
      let blob: Blob;
      if (type === 'csv') {
        blob = new Blob([sheetToCsv(book.getSheet() as Sheet)], { type: 'text/csv;charset=utf-8' });
      } else {
        // Экспортёру отдаём копию листов с поправками совместимости.
        // Третий аргумент false: скачиваем сами, чтобы задать имя файла.
        const prepared = prepareSheetsForExport(book.getAllSheets());
        const ref = { current: { getAllSheets: () => prepared, getSheet: () => book.getSheet() } };
        blob = await transformFortuneToExcel(ref, 'xlsx' as never, false);
      }
      downloadBlob(blob, `${title || 'таблица'}.${type}`);
      setStatus(`Сохранено в .${type}`);
    } catch (e) {
      console.error(e);
      setStatus('Ошибка экспорта');
    }
  };

  return (
    <>
      <div className="appbar">
        <div className="title">
          <button className="btn" onClick={onHome} title="На главную">⌂</button>
          <input value={title} onChange={(e) => setTitle(e.target.value)} aria-label="Название таблицы" />
          <span className="status">{status}</span>
        </div>
        <button className="btn" onClick={newWorkbook}>Новая</button>
        <button className="btn" onClick={openFile}>Открыть .xlsx / .csv</button>
        <button className="btn primary sheets" onClick={() => saveAs('xlsx')}>Сохранить .xlsx</button>
        <button className="btn" onClick={() => saveAs('csv')}>Сохранить .csv</button>
      </div>
      <div className="sheet-host">
        {sheets ? (
          <div className="sheet-frame">
            <Workbook key={key} ref={sheetRef} data={sheets} lang="ru" defaultFontSize={DEFAULT_FONT_SIZE} onChange={onChange} />
          </div>
        ) : (
          <div className="loading">Загрузка…</div>
        )}
      </div>
    </>
  );
}
