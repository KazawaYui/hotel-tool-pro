// Uniform objects shared (by reference) between every custom shader, so the
// sky/day-cycle updates them once per frame.
import * as THREE from 'three';

export const shared = {
  uTime: { value: 0 },
  uSunDir: { value: new THREE.Vector3(0, 1, 0) }, // direction of the key light (sun or moon)
  uSunColor: { value: new THREE.Color(1, 1, 1) }, // colour * intensity
  uZenith: { value: new THREE.Color(0.1, 0.3, 0.7) },
  uHorizon: { value: new THREE.Color(0.6, 0.7, 0.85) },
  uAmbient: { value: new THREE.Color(0.3, 0.35, 0.4) },
  uStorm: { value: 0 },
  uFlash: { value: 0 },
  uNight: { value: 0 },
  uHeightMap: { value: null },
  uNormalMap: { value: null },
  uRegionMap: { value: null },
  uNoise: { value: null },
  uHRes: { value: 2048 },
  uHStep: { value: 1 },
  uWorldHalf: { value: 10000 },
  uWorldSize: { value: 20000 },
};

// GLSL: bilinear height lookup from the R32F heightmap (texelFetch works on
// every WebGL 2 device, float linear filtering does not).
export const GLSL_HEIGHT = /* glsl */ `
uniform sampler2D uHeightMap;
uniform float uHRes;
uniform float uHStep;
uniform float uWorldHalf;
float lwHeight(vec2 xz) {
  vec2 g = clamp((xz + uWorldHalf) / uHStep, vec2(0.0), vec2(uHRes - 1.001));
  ivec2 i0 = ivec2(floor(g));
  vec2 f = g - vec2(i0);
  float h00 = texelFetch(uHeightMap, i0, 0).r;
  float h10 = texelFetch(uHeightMap, i0 + ivec2(1, 0), 0).r;
  float h01 = texelFetch(uHeightMap, i0 + ivec2(0, 1), 0).r;
  float h11 = texelFetch(uHeightMap, i0 + ivec2(1, 1), 0).r;
  return mix(mix(h00, h10, f.x), mix(h01, h11, f.x), f.y);
}
vec2 lwMapUv(vec2 xz) { return ((xz + uWorldHalf) / uHStep + 0.5) / uHRes; }
`;
