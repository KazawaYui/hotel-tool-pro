// Paint slots of the mech. Each form gets its own set (so each can carry its
// own transform progress), but all sets follow the same paint scheme, which
// the hangar edits (see hangar/config.js).
import * as THREE from 'three';

export const SLOTS = ['frame', 'primary', 'secondary', 'accent', 'metal', 'trim', 'energy', 'engine'];

// Linear RGB, taken from the supplied models.
export const DEFAULT_PAINT = {
  primary: [0.878, 0.91, 0.933],
  secondary: [0.094, 0.165, 0.263],
  accent: [0.922, 0.408, 0.086],
  armor: 'metal',
};

export const ARMOR = {
  metal: { roughness: 0.3, metalness: 0.55 },
  matte: { roughness: 0.82, metalness: 0.05 },
  ceramic: { roughness: 0.2, metalness: 0.0 },
};

// Linear RGB of the silk ribbon (deep red).
export const RIBBON_COLOR = [0.5, 0.012, 0.018];

const ENERGY = new THREE.Color(0.14, 0.8, 0.91);
export const ENGINE_COLOR = new THREE.Color(0.25, 0.75, 1.0);

// Transform effect: each part shrinks toward (and grows out of) a point
// near the body centre, outer parts last, with a cyan glow while moving.
const BUILD_VERTEX = /* glsl */ `
  float bp = smoothstep(aDelay * 0.6, aDelay * 0.6 + 0.4, uBuild);
  vec3 transformed = mix(aCenter * 0.3, aCenter, bp) + (position - aCenter) * bp;
  vBuildGlow = bp * (1.0 - bp) * 4.0;
`;

export function patchBuild(material, uniforms) {
  material.onBeforeCompile = (shader) => {
    shader.uniforms.uBuild = uniforms.uBuild;
    shader.uniforms.uBuildColor = uniforms.uBuildColor;
    shader.vertexShader = shader.vertexShader
      .replace('#include <common>', '#include <common>\nattribute vec3 aCenter;\nattribute float aDelay;\nuniform float uBuild;\nvarying float vBuildGlow;')
      .replace('#include <begin_vertex>', BUILD_VERTEX);
    if (shader.fragmentShader.includes('#include <emissivemap_fragment>')) {
      shader.fragmentShader = shader.fragmentShader
        .replace('#include <common>', '#include <common>\nuniform vec3 uBuildColor;\nvarying float vBuildGlow;')
        .replace('#include <emissivemap_fragment>', '#include <emissivemap_fragment>\ntotalEmissiveRadiance += uBuildColor * vBuildGlow;');
    }
  };
  material.customProgramCacheKey = () => 'lw-mech-build-v1';
}

function lin(c) { return new THREE.Color().setRGB(c[0], c[1], c[2]); }

export function createMechMaterials(uniforms, paint = DEFAULT_PAINT) {
  const std = (color, roughness, metalness, extra = {}) =>
    new THREE.MeshStandardMaterial({ color, roughness, metalness, envMapIntensity: 1, ...extra });
  const mats = {
    frame: std(lin([0.11, 0.133, 0.169]), 0.42, 0.7),
    primary: std(lin(paint.primary), 0.3, 0.5),
    secondary: std(lin(paint.secondary), 0.3, 0.5),
    accent: std(lin(paint.accent), 0.35, 0.3),
    metal: std(lin([0.435, 0.51, 0.569]), 0.26, 0.85),
    trim: std(lin([0.745, 0.569, 0.255]), 0.26, 0.8),
    energy: std(ENERGY.clone(), 0.2, 0.3, { emissive: ENERGY.clone(), emissiveIntensity: 0.9 }),
    engine: std(new THREE.Color(0.05, 0.08, 0.1), 0.3, 0.2, { emissive: ENGINE_COLOR.clone(), emissiveIntensity: 2 }),
  };
  for (const m of Object.values(mats)) patchBuild(m, uniforms);
  applyPaint(mats, paint);
  return mats;
}

export function applyPaint(mats, paint) {
  mats.primary.color.copy(lin(paint.primary));
  mats.secondary.color.copy(lin(paint.secondary));
  mats.accent.color.copy(lin(paint.accent));
  const a = ARMOR[paint.armor] ?? ARMOR.metal;
  for (const k of ['primary', 'secondary', 'accent']) {
    mats[k].roughness = a.roughness;
    mats[k].metalness = a.metalness;
  }
}
