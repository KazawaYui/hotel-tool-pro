// Hangar configuration: sortie form, ribbon / vapour trails, paint and armor.
// Colours are stored as sRGB hex (what the colour pickers use) and turned
// into the linear values the mech materials expect.
import * as THREE from 'three';
import { MODES } from '../flight/modes.js';
import { DEFAULT_PAINT, ARMOR, RIBBON_COLOR } from '../mech/mechMaterials.js';

export const HANGAR_KEY = 'longwind.hangar.v1';
const HEX = /^#[0-9a-f]{6}$/i;

const hexOf = (lin) => `#${new THREE.Color().setRGB(lin[0], lin[1], lin[2]).getHexString()}`;
const linOf = (hex) => { const c = new THREE.Color(hex); return [c.r, c.g, c.b]; };

export function defaultConfig() {
  return {
    form: 'fighter',
    ribbon: true,
    vapour: true,
    armor: DEFAULT_PAINT.armor,
    paint: {
      primary: hexOf(DEFAULT_PAINT.primary),
      secondary: hexOf(DEFAULT_PAINT.secondary),
      accent: hexOf(DEFAULT_PAINT.accent),
      ribbon: hexOf(RIBBON_COLOR),
    },
  };
}

// Ready-made schemes, one per region plus the factory colours.
export const PAINT_PRESETS = [
  { id: 'default', colors: defaultConfig().paint },
  { id: 'snow', colors: { primary: '#eef3f8', secondary: '#8aa0b8', accent: '#5fd0ff', ribbon: '#c8102e' } },
  { id: 'cloud', colors: { primary: '#f7f1ea', secondary: '#6fa8dc', accent: '#f08aa6', ribbon: '#e0444f' } },
  { id: 'thunder', colors: { primary: '#2b2f3a', secondary: '#14161c', accent: '#ffd23f', ribbon: '#7b2cff' } },
  { id: 'green', colors: { primary: '#3f8f6b', secondary: '#1f3d33', accent: '#d8b04a', ribbon: '#b3122a' } },
  { id: 'dusk', colors: { primary: '#b3262e', secondary: '#1a2238', accent: '#ffb43a', ribbon: '#ffd9a0' } },
];

export const SWATCHES = [
  '#f4f6f8', '#b9c3cc', '#3a4049', '#16181d', '#1b2f4b', '#5aa7e0',
  '#3fd3e6', '#3f8f6b', '#d8b04a', '#f08a24', '#c0262e', '#6b4bd8',
];
export const RIBBON_SWATCHES = ['#c8102e', '#8e0f1e', '#e0b040', '#f4f6f8', '#3fd3e6', '#7b2cff', '#16181d', '#f08aa6'];

// Anything missing or malformed falls back to the default.
export function sanitize(raw) {
  const d = defaultConfig();
  if (!raw || typeof raw !== 'object') return d;
  const paint = raw.paint && typeof raw.paint === 'object' ? raw.paint : {};
  const out = {
    form: MODES.includes(raw.form) ? raw.form : d.form,
    ribbon: typeof raw.ribbon === 'boolean' ? raw.ribbon : d.ribbon,
    vapour: typeof raw.vapour === 'boolean' ? raw.vapour : d.vapour,
    armor: Object.hasOwn(ARMOR, raw.armor) ? raw.armor : d.armor,
    paint: {},
  };
  for (const k of Object.keys(d.paint)) {
    out.paint[k] = typeof paint[k] === 'string' && HEX.test(paint[k]) ? paint[k].toLowerCase() : d.paint[k];
  }
  return out;
}

export function loadHangar() {
  try {
    return sanitize(JSON.parse(localStorage.getItem(HANGAR_KEY) || 'null'));
  } catch {
    return defaultConfig();
  }
}

export function saveHangar(cfg) {
  try { localStorage.setItem(HANGAR_KEY, JSON.stringify(sanitize(cfg))); } catch { /* private mode */ }
}

export const cloneConfig = (c) => ({ ...c, paint: { ...c.paint } });

// Paint in the form mechMaterials.applyPaint takes (linear RGB arrays).
export function toMechPaint(cfg) {
  return { primary: linOf(cfg.paint.primary), secondary: linOf(cfg.paint.secondary), accent: linOf(cfg.paint.accent), armor: cfg.armor };
}

export const ribbonLinear = (cfg) => linOf(cfg.paint.ribbon);

// Paint, ribbon colour and the two effect switches on a Mech.
export function applyToMech(mech, cfg) {
  mech.setPaint(toMechPaint(cfg));
  mech.setRibbonColor(ribbonLinear(cfg));
  mech.showRibbon = cfg.ribbon;
  mech.showVapour = cfg.vapour;
}
