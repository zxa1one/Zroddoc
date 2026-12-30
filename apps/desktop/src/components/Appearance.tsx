import React, { useEffect, useRef, useState } from 'react';
import { Crosshair, Flame, Wind, Eclipse, Zap, Feather, Swords, Orbit, Check, ChevronLeft, ChevronRight, Monitor, Moon, Pause, Play, Sun, X } from 'lucide-react';
import { type Appearance, type Theme, readAppearance, resolveTheme, themeKey, themes } from '../themes';

function useMedia(query: string) {
  const [matches, setMatches] = useState(() => window.matchMedia(query).matches);
  useEffect(() => {
    const media = window.matchMedia(query);
    const update = () => setMatches(media.matches);
    media.addEventListener('change', update);
    return () => media.removeEventListener('change', update);
  }, [query]);
  return matches;
}

export function useAppearance() {
  const [prefs, setPrefs] = useState(() => readAppearance(localStorage.getItem(themeKey)));
  const [settingsOpen, showSettings] = useState(false);
  const dark = useMedia('(prefers-color-scheme: dark)');
  const reduced = useMedia('(prefers-reduced-motion: reduce)');
  const theme = resolveTheme(prefs.id, dark);
  function change(patch: Partial<Appearance>) {
    const next = { ...prefs, ...patch };
    localStorage.setItem(themeKey, JSON.stringify(next));
    setPrefs(next);
  }
  return { prefs, change, settingsOpen, showSettings, theme, reduced, animate: !reduced && prefs.motion };
}
type Controls = ReturnType<typeof useAppearance>;

function PaperSculpture() {
  return (
    <div className="paper-art" aria-hidden="true">
      <div className="cover-sheets">
        <i /><i /><i /><i /><i /><i /><i />
        <div className="paper-face"><span>Z</span><b /></div>
      </div>
    </div>
  );
}

// Motion is confined to the atmospheric layers. The original artwork stays still.
export function Cover({ theme, animate }: { theme: Theme; animate: boolean }) {
  const [failed, setFailed] = useState(false);
  const src = theme.cover && './themes/' + theme.cover + '.jpg';
  return (
    <div className={'theme-cover' + (animate ? ' moving' : '')} aria-hidden="true">
      {src && !failed ? (
        <>
          <img className="cover-bleed" src={src} alt="" draggable={false} />
          <img className="cover-original" src={src} alt="" draggable={false} onError={() => setFailed(true)} />
          {animate && (
            <div className="atmosphere">
              <div className="aura" />
              {Array.from({ length: 32 }, (_, i) => (
                <i key={i} style={{
                  left: ((i * 37 + 5) % 101) + '%',
                  top: ((i * 61 + 17) % 103) + '%',
                  animationDelay: -(i * 1.77) + 's',
                  animationDuration: (4.8 + (i * 13 % 9)) + 's',
                  scale: 0.45 + (i % 7) / 6,
                }} />
              ))}
            </div>
          )}
        </>
      ) : <PaperSculpture />}
    </div>
  );
}

const emblems = [Crosshair, Flame, Wind, Eclipse, Zap, Feather, Swords, Orbit];

export function CoverStage({ controls }: { controls: Controls }) {
  const { theme, animate, prefs, reduced, change, settingsOpen } = controls;
  const index = themes.indexOf(theme);
  const Emblem = theme.cover && emblems[theme.cover - 1];
  const step = (delta: number) => change({ id: themes[(index + delta + themes.length) % themes.length].id });
  return (
    <section className="cover-stage" aria-label="主题封面">
      <Cover key={theme.id} theme={theme} animate={animate && !settingsOpen} />
      <footer>
        <div className="cover-label">
          <small>{Emblem && <Emblem size={15} />}{theme.cover ? theme.caption : 'Zroddoc'}</small>
          <strong>{theme.name}</strong>
        </div>
        <div className="cover-controls">
          {!reduced && <button title={prefs.motion ? '暂停封面动效' : '开启封面动效'} onClick={() => change({ motion: !prefs.motion })}>
            {prefs.motion ? <Pause size={15} /> : <Play size={15} />}
          </button>}
          <button title="上一主题" onClick={() => step(-1)}><ChevronLeft size={19} /></button>
          <span>{String(index + 1).padStart(2, '0')} / {themes.length}</span>
          <button title="下一主题" onClick={() => step(1)}><ChevronRight size={19} /></button>
        </div>
      </footer>
    </section>
  );
}

const modes = [
  { id: 'system', name: '跟随系统', icon: Monitor },
  { id: 'paper', name: '素白', icon: Sun },
  { id: 'carbon', name: '墨黑', icon: Moon },
];

export function AppearanceDialog({ controls }: { controls: Controls }) {
  const { showSettings, prefs, change, theme, reduced, animate } = controls;
  const dialog = useRef<HTMLDialogElement>(null);
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    return () => node.close();
  }, []);
  return (
    <dialog ref={dialog} className="appearance" aria-label="设置 · 外观"
      onCancel={() => showSettings(false)}
      onClick={e => { if (e.target === dialog.current) showSettings(false); }}>
      <div className="settings-inner">
        <header>
          <h2>设置 <span>/</span> 外观</h2>
          <button aria-label="关闭设置" onClick={() => showSettings(false)}><X size={18} /></button>
        </header>
        <div className="settings-grid">
          <div>
            <h3>基础主题</h3>
            <div className="modes">
              {modes.map(mode => (
                <button key={mode.id} aria-pressed={prefs.id === mode.id} onClick={() => change({ id: mode.id })}>
                  <mode.icon size={15} />{mode.name}
                </button>
              ))}
            </div>
            {themes.length > 2 && <>
              <h3>封面主题</h3>
              <div className="swatches">
                {themes.filter(t => t.cover).map(t => (
                  <button key={t.id} aria-pressed={prefs.id === t.id} onClick={() => change({ id: t.id })}>
                    <img src={'./themes/' + t.cover + '.jpg'} alt="" />
                    <span>{t.name}</span>
                    {prefs.id === t.id && <b><Check size={13} strokeWidth={3} /></b>}
                  </button>
                ))}
              </div>
            </>}
          </div>
          <div className="settings-preview">
            <div className="mini-stage"><Cover key={theme.id} theme={theme} animate={animate} /></div>
            <h3>{theme.name}<small>{theme.caption}</small></h3>
            <label>
              <span>封面动效<small>{reduced ? '已遵循系统的减弱动态效果设置' : '仅在启动页和预览中播放'}</small></span>
              <input role="switch" type="checkbox" checked={animate} disabled={reduced}
                onChange={e => change({ motion: e.target.checked })} />
            </label>
            <button className="settings-done" onClick={() => showSettings(false)}>完成</button>
          </div>
        </div>
      </div>
    </dialog>
  );
}
