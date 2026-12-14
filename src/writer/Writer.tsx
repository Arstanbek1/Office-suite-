import { useEffect, useRef, useState } from 'react';
import { EditorContent, useEditor, type Editor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import TextAlign from '@tiptap/extension-text-align';
import { TableKit } from '@tiptap/extension-table';
import Image from '@tiptap/extension-image';
import { TextStyleKit } from '@tiptap/extension-text-style';
import Highlight from '@tiptap/extension-highlight';
import mammoth from 'mammoth';
import { exportDocx } from './docxExport';
import { baseName, downloadBlob, pickFile } from '../shared/files';

const STORAGE_KEY = 'office.writer.doc';
const TITLE_KEY = 'office.writer.title';

const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];

function readAsDataURL(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result as string);
    r.onerror = reject;
    r.readAsDataURL(file);
  });
}

function Toolbar({ editor }: { editor: Editor }) {
  const tb = (label: string, title: string, onClick: () => void, active = false, disabled = false) => (
    <button className={`tb${active ? ' active' : ''}`} title={title} onMouseDown={(e) => e.preventDefault()} onClick={onClick} disabled={disabled}>
      {label}
    </button>
  );
  const chain = () => editor.chain().focus();
  const ts = editor.getAttributes('textStyle');
  const inTable = editor.isActive('table');

  const blockStyle = editor.isActive('heading', { level: 1 }) ? 'h1'
    : editor.isActive('heading', { level: 2 }) ? 'h2'
    : editor.isActive('heading', { level: 3 }) ? 'h3' : 'p';

  return (
    <div className="toolbar">
      {tb('↶', 'Отменить (Ctrl+Z)', () => chain().undo().run(), false, !editor.can().undo())}
      {tb('↷', 'Повторить (Ctrl+Y)', () => chain().redo().run(), false, !editor.can().redo())}
      <span className="sep" />
      <select title="Стиль" value={blockStyle} onChange={(e) => {
        const v = e.target.value;
        if (v === 'p') chain().setParagraph().run();
        else chain().setHeading({ level: Number(v[1]) as 1 | 2 | 3 }).run();
      }}>
        <option value="p">Обычный</option>
        <option value="h1">Заголовок 1</option>
        <option value="h2">Заголовок 2</option>
        <option value="h3">Заголовок 3</option>
      </select>
      <select title="Шрифт" value={ts.fontFamily ?? ''} onChange={(e) =>
        e.target.value ? chain().setFontFamily(e.target.value).run() : chain().unsetFontFamily().run()}>
        <option value="">Шрифт</option>
        {FONTS.map((f) => <option key={f} value={f} style={{ fontFamily: f }}>{f}</option>)}
      </select>
      <select title="Размер" value={ts.fontSize ? parseFloat(ts.fontSize) : ''} onChange={(e) =>
        e.target.value ? chain().setFontSize(`${e.target.value}pt`).run() : chain().unsetFontSize().run()}>
        <option value="">11</option>
        {SIZES.map((s) => <option key={s} value={s}>{s}</option>)}
      </select>
      <span className="sep" />
      {tb('B', 'Жирный (Ctrl+B)', () => chain().toggleBold().run(), editor.isActive('bold'))}
      {tb('I', 'Курсив (Ctrl+I)', () => chain().toggleItalic().run(), editor.isActive('italic'))}
      {tb('U', 'Подчёркнутый (Ctrl+U)', () => chain().toggleUnderline().run(), editor.isActive('underline'))}
      {tb('S', 'Зачёркнутый', () => chain().toggleStrike().run(), editor.isActive('strike'))}
      <label title="Цвет текста"><input type="color" value={ts.color ?? '#000000'} onChange={(e) => chain().setColor(e.target.value).run()} /></label>
      <label title="Выделение цветом"><input type="color" defaultValue="#fff59d" onChange={(e) => chain().setHighlight({ color: e.target.value }).run()} /></label>
      {tb('⌫', 'Очистить форматирование', () => chain().unsetAllMarks().clearNodes().run())}
      <span className="sep" />
      {tb('⯇', 'По левому краю', () => chain().setTextAlign('left').run(), editor.isActive({ textAlign: 'left' }))}
      {tb('≡', 'По центру', () => chain().setTextAlign('center').run(), editor.isActive({ textAlign: 'center' }))}
      {tb('⯈', 'По правому краю', () => chain().setTextAlign('right').run(), editor.isActive({ textAlign: 'right' }))}
      {tb('☰', 'По ширине', () => chain().setTextAlign('justify').run(), editor.isActive({ textAlign: 'justify' }))}
      <span className="sep" />
      {tb('•', 'Маркированный список', () => chain().toggleBulletList().run(), editor.isActive('bulletList'))}
      {tb('1.', 'Нумерованный список', () => chain().toggleOrderedList().run(), editor.isActive('orderedList'))}
      {tb('❝', 'Цитата', () => chain().toggleBlockquote().run(), editor.isActive('blockquote'))}
      {tb('―', 'Горизонтальная линия', () => chain().setHorizontalRule().run())}
      <span className="sep" />
      {tb('🔗', 'Ссылка', () => {
        const prev = editor.getAttributes('link').href ?? '';
        const url = window.prompt('Адрес ссылки (пусто — удалить):', prev);
        if (url === null) return;
        if (url === '') chain().extendMarkRange('link').unsetLink().run();
        else chain().extendMarkRange('link').setLink({ href: url }).run();
      }, editor.isActive('link'))}
      {tb('🖼', 'Вставить изображение', async () => {
        const file = await pickFile('image/*');
        if (file) chain().setImage({ src: await readAsDataURL(file) }).run();
      })}
      {tb('▦', 'Вставить таблицу 3×3', () => chain().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run())}
      {inTable && (
        <>
          {tb('+строка', 'Добавить строку ниже', () => chain().addRowAfter().run())}
          {tb('+столбец', 'Добавить столбец справа', () => chain().addColumnAfter().run())}
          {tb('−строка', 'Удалить строку', () => chain().deleteRow().run())}
          {tb('−столбец', 'Удалить столбец', () => chain().deleteColumn().run())}
          {tb('⊞', 'Объединить/разделить ячейки', () => chain().mergeOrSplit().run())}
          {tb('✕табл', 'Удалить таблицу', () => chain().deleteTable().run())}
        </>
      )}
    </div>
  );
}

export default function Writer({ onHome }: { onHome: () => void }) {
  const [title, setTitle] = useState(() => localStorage.getItem(TITLE_KEY) ?? 'Новый документ');
  const [status, setStatus] = useState('');
  const saveTimer = useRef<number | undefined>(undefined);

  const editor = useEditor({
    extensions: [
      StarterKit.configure({ link: { openOnClick: false } }),
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
      TableKit.configure({ table: { resizable: true } }),
      Image.configure({ allowBase64: true }),
      TextStyleKit,
      Highlight.configure({ multicolor: true }),
    ],
    content: (() => {
      try { return JSON.parse(localStorage.getItem(STORAGE_KEY) ?? 'null') ?? '<p></p>'; } catch { return '<p></p>'; }
    })(),
    shouldRerenderOnTransaction: true,
    onUpdate: ({ editor }) => {
      // Автосохранение в локальное хранилище (с задержкой)
      window.clearTimeout(saveTimer.current);
      saveTimer.current = window.setTimeout(() => {
        try {
          localStorage.setItem(STORAGE_KEY, JSON.stringify(editor.getJSON()));
          setStatus('Сохранено локально');
        } catch {
          setStatus('Не удалось сохранить локально (документ слишком большой)');
        }
      }, 800);
    },
  });

  useEffect(() => { localStorage.setItem(TITLE_KEY, title); }, [title]);

  const newDoc = () => {
    if (!editor || !window.confirm('Создать новый документ? Несохранённые изменения будут потеряны.')) return;
    editor.commands.setContent('<p></p>');
    setTitle('Новый документ');
  };

  const openDocx = async () => {
    if (!editor) return;
    const file = await pickFile('.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    if (!file) return;
    setStatus('Открытие…');
    try {
      const result = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() });
      editor.commands.setContent(result.value || '<p></p>');
      setTitle(baseName(file.name));
      setStatus(result.messages.length ? `Открыто, предупреждений: ${result.messages.length}` : 'Открыто');
    } catch (e) {
      console.error(e);
      setStatus('Ошибка открытия файла');
    }
  };

  const saveDocx = async () => {
    if (!editor) return;
    setStatus('Экспорт…');
    try {
      downloadBlob(await exportDocx(editor.getJSON()), `${title || 'документ'}.docx`);
      setStatus('Сохранено в .docx');
    } catch (e) {
      console.error(e);
      setStatus('Ошибка экспорта');
    }
  };

  if (!editor) return null;

  return (
    <>
      <div className="appbar">
        <div className="title">
          <button className="btn" onClick={onHome} title="На главную">⌂</button>
          <input value={title} onChange={(e) => setTitle(e.target.value)} aria-label="Название документа" />
          <span className="status">{status}</span>
        </div>
        <button className="btn" onClick={newDoc}>Новый</button>
        <button className="btn" onClick={openDocx}>Открыть .docx</button>
        <button className="btn primary" onClick={saveDocx}>Сохранить .docx</button>
        <button className="btn" onClick={() => window.print()}>PDF / Печать</button>
      </div>
      <Toolbar editor={editor} />
      <div className="page-area">
        <div className="page"><EditorContent editor={editor} /></div>
      </div>
    </>
  );
}
