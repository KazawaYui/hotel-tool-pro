// Tuyết Lĩnh: forests of snow-capped stone pillars (instanced, low-poly).
import * as THREE from 'three';
import { createNoise2D } from '../core/noise.js';
import { mulberry32, hash2 } from '../core/rng.js';
import { nearestAirportDistance } from './heightfield.js';
import { REGION } from './constants.js';

const VARIANTS = 6;

function pillarGeometry(seed) {
  const noise = createNoise2D(seed);
  const radial = 10, hseg = 12;
  const g = new THREE.CylinderGeometry(0.82, 1.0, 1, radial, hseg, false).translate(0, 0.5, 0);
  const pos = g.attributes.position;
  const col = new Float32Array(pos.count * 3);
  const v = new THREE.Vector3();
  for (let i = 0; i < pos.count; i++) {
    v.fromBufferAttribute(pos, i);
    const ang = Math.atan2(v.z, v.x);
    const r = Math.hypot(v.x, v.z);
    const isCap = r < 1e-4 || Math.abs(v.y - 1) < 1e-4 && r < 0.9;
    let k = 1 + 0.2 * noise(Math.cos(ang) * 1.3 + 3, Math.sin(ang) * 1.3 + v.y * 5)
      + 0.07 * Math.sign(Math.sin(v.y * 23 + seed));
    if (v.y > 0.97) k *= 0.93;
    if (r > 1e-4) { v.x *= k; v.z *= k; }
    if (v.y >= 0.999) v.y = 1 + 0.05 * (1 - r) + 0.02 * noise(v.x * 4, v.z * 4);
    pos.setXYZ(i, v.x, v.y, v.z);
    // colour: granite with strata, snow on top and on ledges
    const strata = 0.85 + 0.15 * Math.sin(v.y * 41 + seed * 2.1);
    let c = [0.30 * strata, 0.31 * strata, 0.34 * strata];
    const ledge = Math.sin(v.y * 23 + seed) > 0.78;
    if (v.y > 0.95 || isCap || (ledge && v.y > 0.25)) c = [0.9, 0.93, 0.98];
    col.set(c, i * 3);
  }
  g.setAttribute('color', new THREE.BufferAttribute(col, 3));
  const ng = g.index ? g.toNonIndexed() : g;
  ng.computeVertexNormals();
  return ng;
}

export class Pillars {
  constructor(scene, heightData, colliders, seed = 77) {
    this.list = [];
    const rnd = mulberry32(seed);
    const noise = createNoise2D(seed + 9);
    const cell = 250;
    const w = [0, 0, 0, 0];
    for (let gx = -9200; gx < 0; gx += cell) {
      for (let gz = -9200; gz < 0; gz += cell) {
        const ix = Math.round(gx / cell), iz = Math.round(gz / cell);
        const x = gx + hash2(ix, iz, 21) * cell, z = gz + hash2(ix, iz, 22) * cell;
        heightData.regionAt(x, z, w);
        const ws = w[REGION.SNOW];
        if (ws < 0.35) continue;
        const cluster = noise(x / 1900, z / 1900);
        const p = ws * ws * (0.15 + 0.85 * Math.max(0, cluster + 0.25)) * 0.8;
        if (hash2(ix, iz, 23) > p) continue;
        if (nearestAirportDistance(x, z) < 260) continue;
        if (Math.abs(x) > 8800 || Math.abs(z) > 8800) continue;
        const r = 32 + 85 * rnd();
        const height = 160 + (300 + 380 * Math.max(0, cluster)) * (0.45 + 0.55 * rnd());
        let ground = Infinity;
        for (let a = 0; a < 6; a++) {
          const gxs = x + Math.cos(a) * r, gzs = z + Math.sin(a) * r;
          ground = Math.min(ground, heightData.heightAt(gxs, gzs));
        }
        ground = Math.min(ground, heightData.heightAt(x, z));
        if (ground < 5) continue;
        this.list.push({ x, z, r, base: ground - 25, height, variant: Math.floor(rnd() * VARIANTS), yaw: rnd() * 6.283 });
      }
    }

    const mat = new THREE.MeshLambertMaterial({ vertexColors: true, flatShading: true });
    const byVar = Array.from({ length: VARIANTS }, () => []);
    this.list.forEach((p) => byVar[p.variant].push(p));
    const m = new THREE.Matrix4(), q = new THREE.Quaternion(), s = new THREE.Vector3(), t = new THREE.Vector3();
    this.meshes = [];
    byVar.forEach((arr, vi) => {
      if (!arr.length) return;
      const mesh = new THREE.InstancedMesh(pillarGeometry(1000 + vi * 17), mat, arr.length);
      arr.forEach((p, k) => {
        q.setFromAxisAngle(THREE.Object3D.DEFAULT_UP, p.yaw);
        m.compose(t.set(p.x, p.base, p.z), q, s.set(p.r, p.height + 25, p.r));
        mesh.setMatrixAt(k, m);
      });
      mesh.computeBoundingSphere();
      mesh.castShadow = true;
      mesh.receiveShadow = true;
      scene.add(mesh);
      this.meshes.push(mesh);
    });

    // Colliders + trees on the larger summits.
    this.decorTrees = [];
    for (const p of this.list) {
      const top = p.base + p.height + 25 + p.r * 0.04;
      colliders.addCylinder({ x: p.x, z: p.z, r: p.r * 0.95, yMin: p.base, yMax: top, tag: 'pillar' });
      p.top = top;
      if (p.r > 55) {
        const n = 1 + Math.floor(rnd() * 4);
        for (let k = 0; k < n; k++) {
          const a = rnd() * 6.283, d = rnd() * p.r * 0.5;
          this.decorTrees.push({ x: p.x + Math.cos(a) * d, y: top - 1, z: p.z + Math.sin(a) * d, s: 14 + rnd() * 10, species: 1, r: rnd() });
        }
      }
    }
  }
}
