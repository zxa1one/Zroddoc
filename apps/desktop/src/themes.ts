import type { CSSProperties } from 'react';

export interface Theme {
  id: string;
  name: string;
  caption: string;
  accent: string;
  base: string;
  ink: string;
  dark: boolean;
  cover?: number;
  inscription?: { seal: string; rank?: string; name?: string };
}

export const paper: Theme = { id: 'paper', name: '素白', caption: '纸张', accent: '#202123', base: '#fafafa', ink: '#191a1d', dark: false };
export const carbon: Theme = { id: 'carbon', name: '墨黑', caption: '墨色', accent: '#f1f2f4', base: '#17181b', ink: '#f6f6f6', dark: true };
export const gallery: Theme[] = [
  { id: 'gold', name: '永恒围攻', caption: '神话幽灵', accent: '#f3c464', base: '#161618', ink: '#fff7e5', dark: true, cover: 1 },
  { id: 'fire', name: '幽灵火线', caption: '核弹小镇', accent: '#ff9365', base: '#20252a', ink: '#f9f6f2', dark: true, cover: 2 },
  { id: 'moon', name: '白面具', caption: '月下幻境', accent: '#d5bcff', base: '#201d30', ink: '#f8f4ff', dark: true, cover: 4 },
  { id: 'storm', name: '侠隐江湖', caption: '宇智波佐助', accent: '#92b8ff', base: '#111a33', ink: '#edf4ff', dark: true, cover: 5, inscription: { seal: '侠隐江湖' } },
  { id: 'shadow', name: '烬影绝踪', caption: '侠隐佐助', accent: '#e599f7', base: '#1c1428', ink: '#feefff', dark: true, cover: 6, inscription: { rank: '侠隐', seal: '侠隐江湖', name: '宇智波佐助' } },
  { id: 'banner', name: '神驹佑将', caption: '宇智波斑', accent: '#922d21', base: '#fbf0db', ink: '#3b201a', dark: false, cover: 7, inscription: { seal: '神驹佑将' } },
  { id: 'arc', name: '骥玄凌霄', caption: '宇智波斑', accent: '#cf9dff', base: '#1a1034', ink: '#f6efff', dark: true, cover: 8, inscription: { rank: '佑将', seal: '神驹佑将', name: '宇智波斑' } },
];
export const themes = [paper, carbon, ...(import.meta.env.PERSONAL_COVERS ? gallery : [])];
export const themeKey = 'zroddoc.appearance.v1';
export interface Appearance { id: string; motion: boolean }

export function readAppearance(raw: string | null): Appearance {
  let saved: Partial<Appearance> | null = null;
  try { saved = JSON.parse(raw ?? 'null'); } catch { /* Ignore damaged preferences. */ }
  return { id: themes.find(t => t.id === saved?.id)?.id ?? 'system', motion: saved?.motion !== false };
}

export function resolveTheme(id: string, dark: boolean) {
  return themes.find(t => t.id === id) ?? (dark ? carbon : paper);
}

export function themeColors(theme: Theme) {
  return { '--tone': theme.accent, '--surface': theme.base, '--ink': theme.ink } as CSSProperties;
}
