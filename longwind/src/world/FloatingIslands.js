// Vân Châu: floating islands drifting above the cloud sea, some with
// waterfalls spilling into the clouds.
import * as THREE from 'three';
import { createNoise2D } from '../core/noise.js';
import { mulberry32 } from '../core/rng.js';
import { CLOUD_PEAKS, CLOUD_SEA } from './constants.js';
import { nearestAirportDistance } from './heightfield.js';
import { shared } from './shared.js';

function islandGeometry(seed) {
  const noise = createNoise2D(seed);
  const seg = 16;
  // profile: [radius, y] from top centre outwards then down to the tip
  const profile = [[0, 0.06], [0.45, 0.05], [0.8, 0.02], [1.0, -0.04], [0.95, -0.16],
    [0.78, -0.38], [0.55, -0.68], [0.32, -0.98], [0.12, -1.28], [0.0, -1.45]];
  const pos = [], col = [];
  const ring = (k, a) => {
    const [r, y] = profile[k];
    const n = noise(Math.cos(a) * 1.6 + k * 0.3, Math.sin(a) * 1.6 - k * 0.2);
    const rr = r * (1 + 0.22 * n);
    const yy = y + (k > 2 ? 0.12 * noise(a * 2 + 5, k) : 0.015 * n);
    return [Math.cos(a) * rr, yy, Math.sin(a) * rr];
  };
  const color = (k, y) => {
    if (k <= 2) return [0.12 + 0.05 * Math.random(), 0.30, 0.07];
    if (k === 3) return [0.26, 0.18, 0.10];
    const s = 0.75 + 0.25 * Math.sin(y * 30 + seed);
    return [0.30 * s, 0.24 * s, 0.18 * s];
  };
  for (let k = 0; k < profile.length - 1; k++) {
    for (let i = 0; i < seg; i++) {
      const a0 = (i / seg) * Math.PI * 2, a1 = ((i + 1) / seg) * Math.PI * 2;
      const p00 = ring(k, a0), p01 = ring(k, a1), p10 = ring(k + 1, a0), p11 = ring(k + 1, a1);
      const quad = [p00, p10, p01, p01, p10, p11];
      for (const p of quad) { pos.push(...p); col.push(...color(k, p[1])); }
    }
  }
  const g = new THREE.BufferGeometry();
  g.setAttribute('position', new THREE.Float32BufferAttribute(pos, 3));
  g.setAttribute('color', new THREE.Float32BufferAttribute(col, 3));
  g.computeVertexNormals();
  return g;
}

function waterfallMaterial() {
  return new THREE.ShaderMaterial({
    uniforms: { uTime: shared.uTime, uNoise: shared.uNoise, uAmbient: shared.uAmbient },
    vertexShader: /* glsl */ `
      varying vec2 vUv;
      void main() { vUv = uv; gl_Position = projectionMatrix * modelViewMatrix * vec4(position, 1.0); }`,
    fragmentShader: /* glsl */ `
      uniform float uTime; uniform sampler2D uNoise; uniform vec3 uAmbient;
      varying vec2 vUv;
      void main() {
        float n = texture2D(uNoise, vec2(vUv.x * 0.6, vUv.y * 1.5 + uTime * 0.35)).r;
        float edge = smoothstep(0.0, 0.25, vUv.x) * smoothstep(1.0, 0.75, vUv.x);
        float a = smoothstep(0.35, 0.8, n) * edge * smoothstep(0.0, 0.5, vUv.y) * 0.85;
        gl_FragColor = vec4(vec3(0.85, 0.92, 1.0) * (0.4 + 1.5 * uAmbient), a);
      }`,
    transparent: true,
    depthWrite: false,
    side: THREE.DoubleSide,
  });
}

export class FloatingIslands {
  constructor(scene, heightData, colliders, seed = 404) {
    const rnd = mulberry32(seed);
    this.list = [];
    let tries = 0;
    while (this.list.length < 26 && tries++ < 2000) {
      const x = 1500 + rnd() * 7600, z = -9000 + rnd() * 7600;
      const w = heightData.regionAt(x, z);
      if (w[1] < 0.6) continue;
      const R = 70 + rnd() * 190;
      const y = CLOUD_SEA.y + 150 + rnd() * 750;
      if (nearestAirportDistance(x, z) < 500) continue;
      if (CLOUD_PEAKS.some((p) => Math.hypot(x - p.x, z - p.z) < p.r * 0.7)) continue;
      if (this.list.some((o) => Math.hypot(x - o.x, z - o.z) < (R + o.R) * 1.6)) continue;
      if (heightData.heightAt(x, z) > y - R * 2) continue;
      this.list.push({ x, z, y, R, variant: Math.floor(rnd() * 4), yaw: rnd() * 6.283 });
    }
    const mat = new THREE.MeshLambertMaterial({ vertexColors: true, flatShading: true });
    const geos = [0, 1, 2, 3].map((v) => islandGeometry(500 + v * 13));
    const wfMat = waterfallMaterial();
    this.decorTrees = [];
    this.group = new THREE.Group();
    for (const isl of this.list) {
      const mesh = new THREE.Mesh(geos[isl.variant], mat);
      mesh.position.set(isl.x, isl.y, isl.z);
      mesh.rotation.y = isl.yaw;
      mesh.scale.set(isl.R, isl.R * 0.9, isl.R);
      mesh.castShadow = true;
      mesh.receiveShadow = true;
      this.group.add(mesh);
      const depth = isl.R * 0.9 * 1.45;
      colliders.addCylinder({ x: isl.x, z: isl.z, r: isl.R * 0.92, yMin: isl.y - depth * 0.35, yMax: isl.y + isl.R * 0.05, tag: 'island' });
      colliders.addCylinder({ x: isl.x, z: isl.z, r: isl.R * 0.5, yMin: isl.y - depth * 0.85, yMax: isl.y - depth * 0.35, tag: 'island' });
      const n = Math.floor(isl.R / 22);
      for (let k = 0; k < n; k++) {
        const a = rnd() * 6.283, d = Math.sqrt(rnd()) * isl.R * 0.6;
        this.decorTrees.push({ x: isl.x + Math.cos(a) * d, y: isl.y + isl.R * 0.04, z: isl.z + Math.sin(a) * d, s: 12 + rnd() * 12, species: 0, r: rnd() });
      }
      if (isl.R > 120 && rnd() < 0.7) {
        const a = rnd() * 6.283;
        const h = isl.y - CLOUD_SEA.y + 40;
        const wf = new THREE.Mesh(new THREE.PlaneGeometry(isl.R * 0.18, h), wfMat);
        wf.position.set(isl.x + Math.cos(a) * isl.R * 0.97, isl.y - h / 2, isl.z + Math.sin(a) * isl.R * 0.97);
        wf.rotation.y = -a + Math.PI / 2;
        wf.renderOrder = 2;
        this.group.add(wf);
      }
    }
    scene.add(this.group);
  }
}
