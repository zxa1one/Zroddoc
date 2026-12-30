import React, { useEffect, useRef, useState } from 'react';
import { Check, Monitor, Moon, Sun, X } from 'lucide-react';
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

// Keep the seals registered to the art, even when the window crops its edges.
function Artwork({ theme, onError }: { theme: Theme; onError?: () => void }) {
  const text = import.meta.env.STAMP_IDS.includes(theme.cover) && theme.inscription;
  return (
    <div className="artwork" data-art={theme.id} aria-hidden="true">
      <img className="cover-original" src={'./themes/' + theme.cover + '.jpg'} alt="" draggable={false} onError={onError} />
      {text && (
        <div className="inscription">
          {text.rank && <span className="seal-rank">{text.rank}</span>}
          <span className="seal-title">{text.seal}</span>
          {text.name && <span className="seal-name">{text.name}</span>}
        </div>
      )}
    </div>
  );
}

function ShadowLeaves() {
  return (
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
  );
}

export function Cover({ theme, animate }: { theme: Theme; animate: boolean }) {
  const [failed, setFailed] = useState(false);
  return (
    <div className={'theme-cover' + (animate ? ' moving' : '')} aria-hidden="true">
      {theme.cover && !failed ? (
        <>
          <Artwork theme={theme} onError={() => setFailed(true)} />
          {animate && theme.id === 'shadow' && <ShadowLeaves />}
        </>
      ) : <PaperSculpture />}
    </div>
  );
}

export function CoverStage({ controls }: { controls: Controls }) {
  const { theme, animate, settingsOpen } = controls;
  return (
    <div className="cover-stage">
      <Cover key={theme.id} theme={theme} animate={animate && !settingsOpen} />
    </div>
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
          <button aria-label="关闭设置" onClick={() => showSettings(false)}><X size={14} strokeWidth={2.5} /></button>
          <h2>外观</h2>
          <button className="settings-done" onClick={() => showSettings(false)}>完成</button>
        </header>
        <div className="settings-grid">
          <div className="mini-stage"><Cover key={theme.id} theme={theme} animate={animate} /></div>
          <div className="settings-preview">
            <h3>{theme.name}<small>{theme.caption}</small></h3>
            <div className="modes" role="group" aria-label="基础主题">
              {modes.map(mode => (
                <button key={mode.id} aria-pressed={prefs.id === mode.id} onClick={() => change({ id: mode.id })}>
                  <mode.icon size={16} />{mode.name}
                  {prefs.id === mode.id && <Check size={16} strokeWidth={2.5} />}
                </button>
              ))}
            </div>
            <label>
              <span>封面动效{reduced && <small>系统已开启减弱动态效果</small>}</span>
              <input role="switch" type="checkbox" checked={animate} disabled={reduced}
                onChange={e => change({ motion: e.target.checked })} />
            </label>
          </div>
        </div>
        {themes.length > 2 && (
          <div className="swatches" role="group" aria-label="封面主题">
            {themes.filter(t => t.cover).map(t => (
              <button key={t.id} aria-pressed={prefs.id === t.id} onClick={() => change({ id: t.id })}>
                <div className="swatch-art"><Artwork theme={t} /></div>
                <span>{t.name}</span>
              </button>
            ))}
          </div>
        )}
      </div>
    </dialog>
  );
}
