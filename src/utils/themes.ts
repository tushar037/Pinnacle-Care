import type { ExcelTheme, ExcelThemeId } from '../types/sheet';

export const EXCEL_THEMES: Record<ExcelThemeId, ExcelTheme> = {
  emerald: {
    id: 'emerald',
    name: 'Emerald Ledger',
    description: 'Forest teal with slate gridlines',
    bannerBg: '#0F3D3E',
    bannerText: '#FFFFFF',
    subtitleText: '#CCFBF1',
    accent: '#0F766E',
    accentSoft: '#F0FDFA',
    accentBorder: '#99F6E4',
    headerBg: '#1E293B',
    headerText: '#F8FAFC',
    groupPalette: [
      { bg: '#E2E8F0', text: '#0F172A', border: '#CBD5E1' },
      { bg: '#CCFBF1', text: '#115E59', border: '#99F6E4' },
      { bg: '#FEF3C7', text: '#92400E', border: '#FDE68A' },
      { bg: '#DBEAFE', text: '#1E40AF', border: '#BFDBFE' },
      { bg: '#E0E7FF', text: '#3730A3', border: '#C7D2FE' },
      { bg: '#DCFCE7', text: '#166534', border: '#BBF7D0' },
    ],
    zebraBg: '#F8FAFC',
    totalBg: '#ECFDF5',
    totalBorder: '#0F766E',
    chartColors: ['#0F766E', '#0284C7', '#D97706', '#64748B', '#DC2626', '#4F46E5'],
  },
  slate: {
    id: 'slate',
    name: 'Slate Executive',
    description: 'Navy slate for board reports',
    bannerBg: '#0F172A',
    bannerText: '#FFFFFF',
    subtitleText: '#CBD5E1',
    accent: '#1D4ED8',
    accentSoft: '#EFF6FF',
    accentBorder: '#BFDBFE',
    headerBg: '#1E293B',
    headerText: '#F8FAFC',
    groupPalette: [
      { bg: '#E2E8F0', text: '#0F172A', border: '#CBD5E1' },
      { bg: '#DBEAFE', text: '#1E3A8A', border: '#BFDBFE' },
      { bg: '#E0F2FE', text: '#0C4A6E', border: '#BAE6FD' },
      { bg: '#F1F5F9', text: '#334155', border: '#CBD5E1' },
      { bg: '#FEF3C7', text: '#78350F', border: '#FDE68A' },
      { bg: '#DCFCE7', text: '#14532D', border: '#BBF7D0' },
    ],
    zebraBg: '#F8FAFC',
    totalBg: '#EFF6FF',
    totalBorder: '#1D4ED8',
    chartColors: ['#1D4ED8', '#0EA5E9', '#475569', '#D97706', '#16A34A', '#DC2626'],
  },
  indigo: {
    id: 'indigo',
    name: 'Indigo Analyst',
    description: 'Cobalt indigo financial palette',
    bannerBg: '#1E1B4B',
    bannerText: '#FFFFFF',
    subtitleText: '#E0E7FF',
    accent: '#4338CA',
    accentSoft: '#EEF2FF',
    accentBorder: '#C7D2FE',
    headerBg: '#312E81',
    headerText: '#FFFFFF',
    groupPalette: [
      { bg: '#E2E8F0', text: '#1E293B', border: '#CBD5E1' },
      { bg: '#E0E7FF', text: '#312E81', border: '#C7D2FE' },
      { bg: '#CCFBF1', text: '#134E4A', border: '#99F6E4' },
      { bg: '#FEF3C7', text: '#92400E', border: '#FDE68A' },
      { bg: '#FCE7F3', text: '#9D174D', border: '#FBCFE8' },
      { bg: '#DCFCE7', text: '#166534', border: '#BBF7D0' },
    ],
    zebraBg: '#F8FAFC',
    totalBg: '#EEF2FF',
    totalBorder: '#4338CA',
    chartColors: ['#4338CA', '#0D9488', '#D97706', '#E11D48', '#2563EB', '#64748B'],
  },
  charcoal: {
    id: 'charcoal',
    name: 'Warm Charcoal',
    description: 'Monochrome ink with amber accent',
    bannerBg: '#18181B',
    bannerText: '#FAFAFA',
    subtitleText: '#D4D4D8',
    accent: '#B45309',
    accentSoft: '#FFFBEB',
    accentBorder: '#FDE68A',
    headerBg: '#27272A',
    headerText: '#FAFAFA',
    groupPalette: [
      { bg: '#E4E4E7', text: '#18181B', border: '#D4D4D8' },
      { bg: '#FEF3C7', text: '#78350F', border: '#FDE68A' },
      { bg: '#F4F4F5', text: '#27272A', border: '#D4D4D8' },
      { bg: '#DCFCE7', text: '#14532D', border: '#BBF7D0' },
      { bg: '#DBEAFE', text: '#1E3A8A', border: '#BFDBFE' },
      { bg: '#FEE2E2', text: '#991B1B', border: '#FECACA' },
    ],
    zebraBg: '#FAFAFA',
    totalBg: '#FFFBEB',
    totalBorder: '#B45309',
    chartColors: ['#B45309', '#3F3F46', '#16A34A', '#2563EB', '#DC2626', '#71717A'],
  },
};

export const THEME_LIST: ExcelTheme[] = Object.values(EXCEL_THEMES);

export function hexToArgb(hex: string): string {
  const clean = hex.replace('#', '').trim().toUpperCase();
  if (clean.length === 6) return `FF${clean}`;
  if (clean.length === 8) return clean;
  return 'FFFFFFFF';
}

export function hexToRgbNoHash(hex: string): string {
  return hex.replace('#', '').trim().toUpperCase().slice(0, 6);
}
