// Loads the three forms (fighter / hybrid / mech) from GLB data, converts them to
// this game's axes (Y up, nose toward -Z, metres), merges the parts by paint
// slot and stores per-part data for the transform effect. If a file is
// missing or broken, a simple procedural model built from boxes is used.
import * as THREE from 'three';
import { GLTFLoader } from 'three/addons/loaders/GLTFLoader.js';
import { mergeGeometries } from 'three/addons/utils/BufferGeometryUtils.js';
import { MODES } from '../flight/modes.js';
import { buildFallbackParts } from './fallbackModels.js';

export const MECH_SCALE = 2.2;
// GLB files packed as base64 JSON by scripts/pack-models.mjs (sources in models/).
const FILES = { fighter: 'models/mech_fighter.json', hybrid: 'models/mech_hybrid.json', mech: 'models/mech_robot.json' };

// Source models are Z-up with the nose toward -Y: (x, y, z) → (-x, z, y).
const AXIS = new THREE.Matrix4().set(-1, 0, 0, 0, 0, 0, 1, 0, 0, 1, 0, 0, 0, 0, 0, 1);

// Reference colours of the source materials (linear) → paint slot.
const SLOT_COLORS = {
  frame: [0.11, 0.133, 0.169],
  primary: [0.878, 0.91, 0.933],
  secondary: [0.094, 0.165, 0.263],
  energy: [0.141, 0.796, 0.91],
  accent: [0.922, 0.408, 0.086],
  metal: [0.435, 0.51, 0.569],
  trim: [0.745, 0.569, 0.255],
};

export function slotFor(name, color) {
  if (/GLOW/i.test(name)) return 'engine';
  let best = 'primary', bd = Infinity;
  for (const [slot, c] of Object.entries(SLOT_COLORS)) {
    const d = (c[0] - color.r) ** 2 + (c[1] - color.g) ** 2 + (c[2] - color.b) ** 2;
    if (d < bd) { bd = d; best = slot; }
  }
  return best;
}

// Where effects attach on each form (part name, point inside its box).
const ANCHORS = {
  fighter: { exhaust: /ENGINE_GLOW/, dir: [0, 0, 1], wing: /WING_ORANGE_TIP/, ribbon: [/TAIL_FIN_L$/, [0.5, 1, 1]], cockpit: [/COCKPIT_GLAZING/, [0.5, 1, 0.6], 0.35] },
  hybrid: { exhaust: /THRUSTER_GLOW|ENGINE_GLOW/, dir: [0, 0, 1], wing: /WING_EDGE|WING_ORANGE_TIP/, ribbon: [/TAIL_FIN_L$/, [0.5, 1, 1]], cockpit: [/COCKPIT_CANOPY|COCKPIT_GLAZING/, [0.5, 1, 0.55], 0.35] },
  mech: { exhaust: /THRUSTER_GLOW/, dir: [0, -1, 0.35], wing: /WING_EDGE/, ribbon: [/HEAD_HELMET/, [0.5, 0.75, 1]], cockpit: [/OPTIC_VISOR/, [0.5, 0.5, 1], 0] },
};

export async function loadMechModels(onPart) {
  const loader = new GLTFLoader();
  const out = {};
  for (const mode of MODES) {
    let parts, source = 'glb';
    try {
      const gltf = await loader.parseAsync(await fetchPackedGlb(FILES[mode]), '');
      parts = partsFromGltf(gltf);
      if (!parts.length) throw new Error('no meshes');
    } catch (err) {
      console.warn(`[mech] ${FILES[mode]} unavailable, using the procedural model`, err);
      parts = buildFallbackParts(mode);
      source = 'procedural';
    }
    out[mode] = processParts(parts, mode);
    out[mode].source = source;
    onPart?.(mode);
  }
  return out;
}

export function decodePackedGlb(packed) {
  if (packed?.format !== 'glb-base64') throw new Error('not a packed GLB');
  const bin = atob(packed.data);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  if (bytes.length !== packed.bytes) throw new Error('packed GLB has the wrong size');
  return bytes.buffer;
}

async function fetchPackedGlb(url) {
  const res = await fetch(url);
  if (!res.ok) throw new Error(`${url}: HTTP ${res.status}`);
  return decodePackedGlb(await res.json());
}

function partsFromGltf(gltf) {
  const parts = [];
  const base = new THREE.Matrix4().makeScale(MECH_SCALE, MECH_SCALE, MECH_SCALE).multiply(AXIS);
  gltf.scene.updateMatrixWorld(true);
  gltf.scene.traverse((o) => {
    if (!o.isMesh) return;
    const g = new THREE.BufferGeometry();
    g.setAttribute('position', o.geometry.attributes.position.clone());
    if (o.geometry.index) g.setIndex(o.geometry.index.clone());
    g.applyMatrix4(new THREE.Matrix4().multiplyMatrices(base, o.matrixWorld));
    parts.push({ name: o.name, geometry: g, slot: slotFor(o.name, o.material.color) });
  });
  return parts;
}

function hash(i) {
  const s = Math.sin(i * 127.1 + 311.7) * 43758.5453;
  return s - Math.floor(s);
}

export function processParts(parts, mode) {
  const box = new THREE.Box3();
  for (const p of parts) {
    p.geometry.computeBoundingBox();
    box.union(p.geometry.boundingBox);
  }
  const center = box.getCenter(new THREE.Vector3());
  let maxR = 1e-3;
  for (const p of parts) {
    p.geometry.translate(-center.x, -center.y, -center.z);
    p.geometry.computeBoundingBox();
    p.box = p.geometry.boundingBox.clone();
    p.center = p.box.getCenter(new THREE.Vector3());
    maxR = Math.max(maxR, p.center.length());
  }
  box.translate(center.clone().negate());

  const bySlot = {};
  parts.forEach((p, i) => {
    const g = p.geometry.index ? p.geometry.toNonIndexed() : p.geometry;
    g.computeVertexNormals(); // flat: every triangle has its own vertices
    const n = g.attributes.position.count;
    const c = new Float32Array(n * 3), d = new Float32Array(n);
    const delay = Math.min(1, (p.center.length() / maxR) * 0.85 + hash(i) * 0.15);
    for (let k = 0; k < n; k++) {
      c[k * 3] = p.center.x; c[k * 3 + 1] = p.center.y; c[k * 3 + 2] = p.center.z;
      d[k] = delay;
    }
    g.setAttribute('aCenter', new THREE.BufferAttribute(c, 3));
    g.setAttribute('aDelay', new THREE.BufferAttribute(d, 1));
    (bySlot[p.slot] ||= []).push(g);
  });
  const geometries = {};
  for (const [slot, list] of Object.entries(bySlot)) {
    geometries[slot] = mergeGeometries(list);
    geometries[slot].computeBoundingSphere();
  }
  const size = box.getSize(new THREE.Vector3());
  return {
    mode,
    geometries,
    size,
    groundOffset: -box.min.y,
    anchors: computeAnchors(mode, parts, box),
    partCount: parts.length,
    triangles: Object.values(geometries).reduce((s, g) => s + g.attributes.position.count / 3, 0),
  };
}

function pointIn(b, f) {
  return new THREE.Vector3(
    b.min.x + (b.max.x - b.min.x) * f[0],
    b.min.y + (b.max.y - b.min.y) * f[1],
    b.min.z + (b.max.z - b.min.z) * f[2],
  );
}

function computeAnchors(mode, parts, box) {
  const rule = ANCHORS[mode];
  const size = box.getSize(new THREE.Vector3());
  const dir = new THREE.Vector3(...rule.dir).normalize();
  const axis = ['x', 'y', 'z'].reduce((a, k) => (Math.abs(dir[k]) > Math.abs(dir[a]) ? k : a), 'x');

  const exhaust = parts.filter((p) => rule.exhaust.test(p.name)).map((p) => {
    const pos = p.center.clone();
    pos[axis] = dir[axis] > 0 ? p.box.max[axis] : p.box.min[axis];
    const s = p.box.getSize(new THREE.Vector3());
    const others = ['x', 'y', 'z'].filter((k) => k !== axis);
    return { pos, dir: dir.clone(), radius: (s[others[0]] + s[others[1]]) / 4 };
  });
  if (!exhaust.length) exhaust.push({ pos: new THREE.Vector3(0, 0, box.max.z), dir: dir.clone(), radius: size.x * 0.06 });

  let wingtips = parts.filter((p) => rule.wing.test(p.name))
    .map((p) => new THREE.Vector3(p.center.x > 0 ? p.box.max.x : p.box.min.x, p.center.y, p.box.max.z))
    .sort((a, b) => a.x - b.x);
  if (wingtips.length < 2) wingtips = [new THREE.Vector3(box.min.x, 0, 0), new THREE.Vector3(box.max.x, 0, 0)];
  wingtips = [wingtips[0], wingtips[wingtips.length - 1]];

  const rp = parts.find((p) => rule.ribbon[0].test(p.name));
  const ribbon = rp ? pointIn(rp.box, rule.ribbon[1]) : new THREE.Vector3(0, box.max.y, box.max.z);

  const cp = parts.find((p) => rule.cockpit[0].test(p.name));
  const cockpit = cp ? pointIn(cp.box, rule.cockpit[1]) : new THREE.Vector3(0, box.max.y * 0.5, box.min.z * 0.3);
  cockpit.y += rule.cockpit[2];

  return { exhaust, wingtips, ribbon, cockpit };
}
