import { BRAND } from '../../../shared/defaults';
import type { TemplateDesign } from '../../../shared/types';
import { db, getMeta, setMeta } from '../db';
import { getSettings, updateSettings } from './settings';

/**
 * One-time switch to the Nature's Touch palette for sites set up before it existed.
 * Only colours that are still the old built-in defaults are changed, so anything an
 * admin picked on purpose is left alone. Runs once per database.
 */
const FLAG = 'brand_palette_v1';

type Colors = Pick<TemplateDesign['colors'], 'primary' | 'accent' | 'stepBadge' | 'stepBadgeText'>;

// Old starter template colours → new ones.
const TEMPLATE_COLORS: { from: Colors; to: Colors }[] = [
  {
    from: { primary: '#1e3a8a', accent: '#f59e0b', stepBadge: '#1e3a8a', stepBadgeText: '#ffffff' },
    to: { primary: BRAND.darkGreen, accent: BRAND.brightGreen, stepBadge: BRAND.darkGreen, stepBadgeText: '#ffffff' },
  },
  {
    from: { primary: '#0f766e', accent: '#0ea5e9', stepBadge: '#0ea5e9', stepBadgeText: '#ffffff' },
    to: { primary: BRAND.darkGreen, accent: BRAND.aqua, stepBadge: BRAND.aqua, stepBadgeText: BRAND.darkGreen },
  },
  {
    from: { primary: '#111827', accent: '#facc15', stepBadge: '#facc15', stepBadgeText: '#111827' },
    to: { primary: BRAND.darkGreen, accent: BRAND.brightGreen, stepBadge: BRAND.brightGreen, stepBadgeText: BRAND.darkGreen },
  },
];

// Old starter category colours, by category code.
const CATEGORY_COLORS: Record<string, { from: string; to: string }> = {
  SYS: { from: '#0f766e', to: BRAND.aqua },
  TRL: { from: '#b45309', to: BRAND.harvest },
  RCV: { from: '#2563eb', to: BRAND.brightGreen },
  SHP: { from: '#7c3aed', to: BRAND.calm },
  INV: { from: '#0891b2', to: BRAND.darkGreen },
  EQP: { from: '#4b5563', to: BRAND.warm },
};

const same = (a: string | undefined, b: string) => (a ?? '').toLowerCase() === b.toLowerCase();

export function applyBrandPaletteOnce() {
  if (getMeta(FLAG)) return;

  if (same(getSettings().branding.appColor, '#1e3a8a')) {
    updateSettings({ branding: { appColor: BRAND.darkGreen } });
  }

  const templates = db.prepare('SELECT id, design FROM templates').all() as { id: string; design: string }[];
  const updateTemplate = db.prepare('UPDATE templates SET design = ? WHERE id = ?');
  const categories = db.prepare('SELECT id, code, color FROM categories').all() as { id: string; code: string; color: string }[];
  const updateCategory = db.prepare('UPDATE categories SET color = ? WHERE id = ?');

  db.transaction(() => {
    for (const t of templates) {
      const design = JSON.parse(t.design) as Partial<TemplateDesign>;
      const c = design.colors;
      if (!c) continue;
      const match = TEMPLATE_COLORS.find(({ from }) => (Object.keys(from) as (keyof Colors)[]).every((k) => same(c[k], from[k])));
      if (!match) continue;
      design.colors = { ...c, ...match.to };
      updateTemplate.run(JSON.stringify(design), t.id);
    }
    for (const cat of categories) {
      const m = CATEGORY_COLORS[cat.code.toUpperCase()];
      if (m && same(cat.color, m.from)) updateCategory.run(m.to, cat.id);
    }
    setMeta(FLAG, new Date().toISOString());
  })();
}
