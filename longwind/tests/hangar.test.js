import { describe, it, expect, beforeEach } from 'vitest';
import { defaultConfig, sanitize, loadHangar, saveHangar, toMechPaint, PAINT_PRESETS, SWATCHES, RIBBON_SWATCHES, HANGAR_KEY } from '../src/hangar/config.js';
import { DEFAULT_PAINT } from '../src/mech/mechMaterials.js';
import { FlightModel } from '../src/flight/FlightModel.js';

const HEX = /^#[0-9a-f]{6}$/;

function fakeStorage() {
  const m = new Map();
  return { getItem: (k) => (m.has(k) ? m.get(k) : null), setItem: (k, v) => m.set(k, String(v)), removeItem: (k) => m.delete(k) };
}

describe('Hangar config', () => {
  beforeEach(() => { globalThis.localStorage = fakeStorage(); });

  it('default paint matches the mech defaults (sRGB hex <-> linear)', () => {
    const p = toMechPaint(defaultConfig());
    for (const k of ['primary', 'secondary', 'accent']) {
      for (let i = 0; i < 3; i++) expect(Math.abs(p[k][i] - DEFAULT_PAINT[k][i])).toBeLessThan(0.01);
    }
    expect(p.armor).toBe(DEFAULT_PAINT.armor);
  });

  it('presets and swatches are valid colours with unique ids', () => {
    expect(new Set(PAINT_PRESETS.map((p) => p.id)).size).toBe(PAINT_PRESETS.length);
    for (const p of PAINT_PRESETS) for (const k of ['primary', 'secondary', 'accent', 'ribbon']) expect(p.colors[k]).toMatch(HEX);
    for (const c of [...SWATCHES, ...RIBBON_SWATCHES]) expect(c).toMatch(HEX);
  });

  it('sanitize repairs bad or missing values', () => {
    const d = defaultConfig();
    const s = sanitize({ form: 'tank', ribbon: 'yes', armor: 'gold', paint: { primary: 'red', secondary: '#ABCDEF', accent: null } });
    expect(s.form).toBe(d.form);
    expect(s.ribbon).toBe(d.ribbon);
    expect(s.armor).toBe(d.armor);
    expect(s.paint.primary).toBe(d.paint.primary);
    expect(s.paint.secondary).toBe('#abcdef');
    expect(s.paint.accent).toBe(d.paint.accent);
    expect(s.paint.ribbon).toBe(d.paint.ribbon);
    expect(sanitize(null)).toEqual(d);
    expect(sanitize('junk')).toEqual(d);
  });

  it('saves and loads, and survives corrupt storage', () => {
    const c = defaultConfig();
    c.form = 'mech';
    c.armor = 'ceramic';
    c.paint.accent = '#3fd3e6';
    c.vapour = false;
    saveHangar(c);
    expect(loadHangar()).toEqual(c);
    localStorage.setItem(HANGAR_KEY, '{not json');
    expect(loadHangar()).toEqual(defaultConfig());
  });

  it('a transform can go straight to a chosen form', () => {
    const f = new FlightModel({
      groundAt: () => 0, heightAt: () => 0, normalAt: (x, z, o) => o.set(0, 1, 0),
      resolveCollision: () => ({ hit: false }), obstacleHeight: () => 0,
    });
    f.spawn({ x: 0, z: 0, mode: 'fighter' });
    expect(f.requestTransform('mech')).toBe(true);
    expect(f.morph.to).toBe('mech');
    f.morph = null;
    expect(f.requestTransform('fighter')).toBe(false); // already that form
  });
});
