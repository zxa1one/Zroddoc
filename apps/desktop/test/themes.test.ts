import { describe, expect, it } from 'vitest';
import { carbon, gallery, paper, readAppearance, resolveTheme, themes } from '../src/themes.js';

describe('appearance preferences', () => {
  it('defaults to the system and follows light/dark changes unless fixed', () => {
    expect(readAppearance(null)).toEqual({ id: 'system', motion: true });
    expect(resolveTheme('system', false)).toBe(paper);
    expect(resolveTheme('system', true)).toBe(carbon);
    expect(resolveTheme('paper', true)).toBe(paper);
    expect(resolveTheme('carbon', false)).toBe(carbon);
  });

  it('keeps motion preferences and recovers from missing or corrupt themes', () => {
    expect(readAppearance('{bad')).toEqual({ id: 'system', motion: true });
    expect(readAppearance('{"id":"gone","motion":false}')).toEqual({ id: 'system', motion: false });
    for (const { id } of themes) {
      expect(readAppearance(JSON.stringify({ id, motion: false }))).toEqual({ id, motion: false });
    }
  });

  it('falls back to system appearance for the retired sky theme', () => {
    expect(gallery.some(t => t.id === 'sky')).toBe(false);
    expect(readAppearance('{"id":"sky","motion":false}')).toEqual({ id: 'system', motion: false });
  });

  it('maps every photograph to its own design', () => {
    expect(gallery.map(t => t.cover)).toEqual([1, 2, 4, 5, 6, 7, 8]);
    for (const key of ['id', 'name', 'base', 'accent'] as const) {
      expect(new Set(gallery.map(t => t[key])).size).toBe(gallery.length);
    }
  });
});
