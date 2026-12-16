// Billboard cumulus clouds (instanced, sorted back-to-front), dark storm
// cells over Lôi Trì and puffs rising from the Vân Châu cloud sea.
import * as THREE from 'three';
import { mulberry32 } from '../core/rng.js';
import { LAKE, CLOUD_SEA } from './constants.js';
import { shared } from './shared.js';
import { createCloudAtlas } from './textures.js';

const VERT = /* glsl */ `
#include <common>
#include <fog_pars_vertex>
attribute vec4 aCenter;   // xyz, size
attribute vec4 aParams;   // atlas cell, darkness, aspect, rotation
varying vec2 vUv;
varying vec3 vWorld;
varying float vDark;
varying float vNearFade;
uniform float uTime;
void main() {
  vec3 right = vec3(viewMatrix[0][0], viewMatrix[1][0], viewMatrix[2][0]);
  vec3 up = vec3(viewMatrix[0][1], viewMatrix[1][1], viewMatrix[2][1]);
  float s = aCenter.w;
  vec2 corner = position.xy * vec2(s * aParams.z, s);
  vec3 center = aCenter.xyz + vec3(sin(uTime * 0.01 + aCenter.z * 0.001) * 40.0, 0.0, 0.0);
  vec3 wp = center + right * corner.x + vec3(0.0, 1.0, 0.0) * corner.y * 0.8 + up * corner.y * 0.2;
  vWorld = wp;
  float cell = aParams.x;
  vUv = (uv + vec2(mod(cell, 2.0), 1.0 - floor(cell / 2.0))) * 0.5;
  vDark = aParams.y;
  float dc = distance(cameraPosition, center);
  vNearFade = smoothstep(s * 0.25, s * 0.9, dc);
  vec4 mvPosition = viewMatrix * vec4(wp, 1.0);
  gl_Position = projectionMatrix * mvPosition;
  vFogDepth = -mvPosition.z;
  vFogWorldPos = wp;
}
`;

const FRAG = /* glsl */ `
#include <common>
#include <fog_pars_fragment>
uniform sampler2D uAtlas;
uniform vec3 uSunDir;
uniform vec3 uSunColor;
uniform vec3 uAmbient;
uniform vec3 uHorizon;
uniform float uFlash;
varying vec2 vUv;
varying vec3 vWorld;
varying float vDark;
varying float vNearFade;
void main() {
  vec4 t = texture2D(uAtlas, vUv);
  float a = t.a * vNearFade;
  if (a < 0.01) discard;
  vec3 V = normalize(vWorld - cameraPosition);
  float topLit = t.r;
  float sunUp = clamp(uSunDir.y * 2.0 + 0.3, 0.0, 1.0);
  float silver = pow(max(dot(V, uSunDir), 0.0), 8.0) * (1.0 - t.a) * 2.0;
  vec3 lit = uSunColor * (0.06 + 0.17 * topLit * sunUp + silver * 0.4);
  vec3 amb = uAmbient * (0.85 + 0.5 * topLit) + uHorizon * 0.15;
  vec3 col = (lit + amb) * mix(1.0, 0.28, vDark);
  col += vec3(0.6, 0.65, 0.9) * uFlash * (0.6 + vDark) ;
  gl_FragColor = vec4(col, a * mix(0.92, 0.97, vDark));
  #include <fog_fragment>
}
`;

export class Clouds {
  constructor(scene, heightData) {
    this.data = heightData;
    const rnd = mulberry32(99);
    const puffs = [];
    const cluster = (cx, cz, baseY, n, size, spread, dark) => {
      for (let i = 0; i < n; i++) {
        const a = rnd() * 6.283, d = Math.sqrt(rnd()) * spread;
        puffs.push({
          x: cx + Math.cos(a) * d, z: cz + Math.sin(a) * d * 0.7,
          y: baseY + rnd() * size * 0.35 + (1 - d / spread) * size * 0.25,
          s: size * (0.6 + rnd() * 0.6), cell: Math.floor(rnd() * 4), dark, aspect: 1.3 + rnd() * 0.5,
        });
      }
    };
    // fair-weather cumulus everywhere (fewer over the storm)
    for (let i = 0; i < 90; i++) {
      const x = -9500 + rnd() * 19000, z = -9500 + rnd() * 19000;
      const w = heightData.regionAt(x, z);
      if (w[2] > 0.5 && rnd() < 0.8) continue;
      const ground = Math.max(0, heightData.heightAt(x, z));
      const base = Math.max(ground + 500, 1150 + rnd() * 500);
      cluster(x, z, base, 5 + Math.floor(rnd() * 7), 220 + rnd() * 200, 420, w[0] * 0.08);
    }
    // storm cells over the lake
    for (let i = 0; i < 26; i++) {
      const a = rnd() * 6.283, d = Math.sqrt(rnd()) * (LAKE.radius + 1800);
      cluster(LAKE.x + Math.cos(a) * d, LAKE.z + Math.sin(a) * d, 700 + rnd() * 500, 7, 480 + rnd() * 380, 600, 0.85 + rnd() * 0.15);
    }
    // puffs bubbling out of the cloud sea
    for (let i = 0; i < 40; i++) {
      const x = CLOUD_SEA.center[0] + (rnd() - 0.5) * 11000, z = CLOUD_SEA.center[1] + (rnd() - 0.5) * 11000;
      const w = heightData.regionAt(x, z);
      if (w[1] < 0.7) continue;
      cluster(x, z, CLOUD_SEA.y + 10, 2, 140 + rnd() * 100, 200, 0.05);
    }
    this.puffs = puffs;
    this.maxCount = puffs.length;

    const quad = new THREE.PlaneGeometry(1, 1);
    const geo = new THREE.InstancedBufferGeometry();
    geo.index = quad.index;
    geo.attributes.position = quad.attributes.position;
    geo.attributes.uv = quad.attributes.uv;
    this.aCenter = new THREE.InstancedBufferAttribute(new Float32Array(puffs.length * 4), 4).setUsage(THREE.DynamicDrawUsage);
    this.aParams = new THREE.InstancedBufferAttribute(new Float32Array(puffs.length * 4), 4).setUsage(THREE.DynamicDrawUsage);
    geo.setAttribute('aCenter', this.aCenter);
    geo.setAttribute('aParams', this.aParams);
    geo.instanceCount = puffs.length;
    this.geo = geo;

    const mat = new THREE.ShaderMaterial({
      uniforms: THREE.UniformsUtils.merge([THREE.UniformsLib.fog]),
      vertexShader: VERT,
      fragmentShader: FRAG,
      transparent: true,
      depthWrite: false,
      fog: true,
    });
    Object.assign(mat.uniforms, {
      uAtlas: { value: createCloudAtlas() }, uTime: shared.uTime, uSunDir: shared.uSunDir,
      uSunColor: shared.uSunColor, uAmbient: shared.uAmbient, uHorizon: shared.uHorizon, uFlash: shared.uFlash,
    });
    this.mesh = new THREE.Mesh(geo, mat);
    this.mesh.frustumCulled = false;
    this.mesh.renderOrder = 10;
    scene.add(this.mesh);

    this.fraction = 1;
    this._order = puffs.map((_, i) => i);
    this._dist = new Float32Array(puffs.length);
    this._frame = 0;
  }

  setQuality(fraction) { this.fraction = fraction; this._frame = 0; }

  // 0..1: how deep the camera is inside a cloud puff.
  immersionAt(p) {
    let best = 0;
    for (const c of this.puffs) {
      const dx = p.x - c.x, dy = (p.y - c.y) * 1.6, dz = p.z - c.z;
      const r = c.s * 0.42;
      const d2 = dx * dx + dy * dy + dz * dz;
      if (d2 < r * r) best = Math.max(best, 1 - Math.sqrt(d2) / r);
    }
    return Math.min(1, best * 1.6);
  }

  update(camera) {
    if (this._frame++ % 8 !== 0) return;
    const p = camera.position;
    const n = Math.floor(this.puffs.length * this.fraction);
    // keep a deterministic subset when reduced quality
    const order = this._order;
    for (let i = 0; i < this.puffs.length; i++) {
      const c = this.puffs[i];
      this._dist[i] = (c.x - p.x) ** 2 + (c.y - p.y) ** 2 + (c.z - p.z) ** 2;
    }
    order.sort((a, b) => this._dist[b] - this._dist[a]);
    const C = this.aCenter.array, P = this.aParams.array;
    let k = 0;
    const stride = this.fraction >= 1 ? 1 : 1 / this.fraction;
    for (let i = 0; i < order.length; i++) {
      const idx = order[i];
      if (stride > 1 && (idx % Math.round(stride)) !== 0) continue;
      const c = this.puffs[idx];
      C[k * 4] = c.x; C[k * 4 + 1] = c.y; C[k * 4 + 2] = c.z; C[k * 4 + 3] = c.s;
      P[k * 4] = c.cell; P[k * 4 + 1] = c.dark; P[k * 4 + 2] = c.aspect; P[k * 4 + 3] = 0;
      k++;
      if (k >= n) break;
    }
    this.geo.instanceCount = k;
    this.aCenter.needsUpdate = true;
    this.aParams.needsUpdate = true;
  }
}
