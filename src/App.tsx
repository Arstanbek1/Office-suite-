import { lazy, Suspense, useState } from 'react';

const Writer = lazy(() => import('./writer/Writer'));
const Sheets = lazy(() => import('./sheets/Sheets'));

type AppId = 'home' | 'writer' | 'sheets';

export default function App() {
  const [app, setApp] = useState<AppId>('home');

  if (app === 'home') {
    return (
      <div className="home">
        <h1>Офис</h1>
        <p className="muted">Выберите приложение</p>
        <div className="home-cards">
          <button className="card writer" onClick={() => setApp('writer')}>
            <span className="card-icon">W</span>
            <span className="card-title">Документ</span>
            <span className="muted">Текстовый редактор, .docx</span>
          </button>
          <button className="card sheets" onClick={() => setApp('sheets')}>
            <span className="card-icon">X</span>
            <span className="card-title">Таблица</span>
            <span className="muted">Электронные таблицы, .xlsx</span>
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="shell">
      <Suspense fallback={<div className="loading">Загрузка…</div>}>
        {app === 'writer' ? <Writer onHome={() => setApp('home')} /> : <Sheets onHome={() => setApp('home')} />}
      </Suspense>
    </div>
  );
}
