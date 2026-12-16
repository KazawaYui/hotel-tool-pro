// Pine forests: per-chunk InstancedMesh with two LODs, built lazily around
// the camera. Plus a static set for pillar tops, islands and the gate.
import * as THREE from 'three';
import { mergeGeometries } from 'three/examples/jsm/utils/BufferGeometryUtils.js';
import { WORLD, REGION } from './constants.js';
import { hash2 } from '../core/rng.js';
import { shared } from './shared.js';

const SPECIES = { PINE: 0, SNOW: 1, DARK: 2 };

function colorize(geo, fn) {
  const pos = geo.attributes.position;
  const col = new Float32Array(pos.count * 3);
  for (let i = 0; i < pos.count; i++) {
    const c = fn(pos.getY(i));
    col[i * 3] = c[0]; col[i * 3 + 1] = c[1]; col[i * 3 + 2] = c[2];
  }
  geo.setAttribute('color', new THREE.BufferAttribute(col, 3));
  return geo;
}

function pineGeometry(detail, snow) {
  const parts = [];
  const seg = detail ? 7 : 5;
  const leaf = (y, top, bottom) => {
    const t = (y - bottom) / (top - bottom);
    const base = snow ? [0.10, 0.22, 0.13] : [0.07, 0.24, 0.08];
    if (snow && t > 0.45) return [0.86, 0.9, 0.95];
    const k = 0.65 + 0.5 * t;
    return [base[0] * k, base[1] * k, base[2] * k];
  };
  if (detail) {
    parts.push(colorize(new THREE.CylinderGeometry(0.035, 0.06, 0.3, 5).translate(0, 0.15, 0), () => [0.25, 0.16, 0.09]));
    const tiers = [[0.42, 0.18, 0.58], [0.33, 0.4, 0.8], [0.22, 0.62, 1.0]];
    for (const [r, b, t] of tiers) {
      parts.push(colorize(new THREE.ConeGeometry(r, t - b, seg, 1).translate(0, (t + b) / 2, 0), (y) => leaf(y, t, b)));
    }
  } else {
    parts.push(colorize(new THREE.ConeGeometry(0.4, 0.9, seg, 1).translate(0, 0.55, 0), (y) => leaf(y, 1.0, 0.1)));
  }
  const g = mergeGeometries(parts.map((p) => (p.index ? p.toNonIndexed() : p)));
  g.computeVertexNormals();
  return g;
}

function createTreeMaterial() {
  const mat = new THREE.MeshLambertMaterial({ vertexColors: true, flatShading: true });
  mat.onBeforeCompile = (shader) => {
    shader.uniforms.uTime = shared.uTime;
    shader.vertexShader = shader.vertexShader
      .replace('#include <common>', '#include <common>\nuniform float uTime;')
      .replace('#include <begin_vertex>', /* glsl */ `
        vec3 transformed = vec3(position);
        #ifdef USE_INSTANCING
          vec2 ip = instanceMatrix[3].xz;
          float sway = sin(uTime * 1.3 + ip.x * 0.05 + ip.y * 0.07) * 0.025 * position.y * position.y;
          transformed.x += sway;
          transformed.z += sway * 0.6;
        #endif
      `);
  };
  mat.customProgramCacheKey = () => 'lw-tree';
  return mat;
}

export class Trees {
  constructor(scene, heightData) {
    this.scene = scene;
    this.data = heightData;
    this.group = new THREE.Group();
    this.group.name = 'trees';
    scene.add(this.group);
    this.material = createTreeMaterial();
    this.geoNear = [pineGeometry(true, false), pineGeometry(true, true), pineGeometry(true, false)];
    this.geoFar = [pineGeometry(false, false), pineGeometry(false, true), pineGeometry(false, false)];
    this.density = 0.55;
    this.distance = 2200;
    this.nearDistance = 750;
    this.chunks = new Map();
    this._w = [0, 0, 0, 0];
    this._m = new THREE.Matrix4();
    this._q = new THREE.Quaternion();
    this._s = new THREE.Vector3();
    this._p = new THREE.Vector3();
    this._c = new THREE.Color();
    this.instances = 0;
  }

  setQuality(density, distance) {
    if (density !== this.density) {
      for (const ch of this.chunks.values()) this._disposeChunk(ch);
      this.chunks.clear();
    }
    this.density = density;
    this.distance = distance;
  }

  _speciesAt(x, z) {
    const w = this.data.regionAt(x, z, this._w);
    if (w[REGION.SNOW] > 0.5) return SPECIES.SNOW;
    if (w[REGION.THUNDER] > 0.5) return SPECIES.DARK;
    return SPECIES.PINE;
  }

  _tint(species, r) {
    const c = this._c;
    if (species === SPECIES.DARK) c.setRGB(0.55 + r * 0.2, 0.6 + r * 0.15, 0.62 + r * 0.2);
    else if (species === SPECIES.SNOW) c.setRGB(0.95 + r * 0.05, 0.95 + r * 0.05, 1);
    else c.setHSL(0.27 + r * 0.08, 0.5, 0.55 + r * 0.25);
    return c;
  }

  _buildChunk(ix, iz) {
    const C = WORLD.chunkSize;
    const x0 = -WORLD.half + ix * C, z0 = -WORLD.half + iz * C;
    const spacing = 15 / Math.sqrt(Math.max(0.05, this.density));
    const n = Math.floor(C / spacing);
    const lists = [[], [], []];
    for (let j = 0; j < n; j++) {
      for (let i = 0; i < n; i++) {
        const gx = Math.floor((x0 + WORLD.half) / spacing) + i, gz = Math.floor((z0 + WORLD.half) / spacing) + j;
        const x = x0 + (i + hash2(gx, gz, 1)) * spacing;
        const z = z0 + (j + hash2(gx, gz, 2)) * spacing;
        const f = this.data.forestAt(x, z);
        if (f <= 0.02 || hash2(gx, gz, 3) > f * 0.92) continue;
        const y = this.data.heightAt(x, z);
        if (y < 2) continue;
        const sp = this._speciesAt(x, z);
        lists[sp].push(x, y, z, hash2(gx, gz, 4), hash2(gx, gz, 5));
      }
    }
    const meshes = [];
    lists.forEach((arr, sp) => {
      const count = arr.length / 5;
      if (!count) return;
      const mesh = new THREE.InstancedMesh(this.geoFar[sp], this.material, count);
      for (let k = 0; k < count; k++) {
        const x = arr[k * 5], y = arr[k * 5 + 1], z = arr[k * 5 + 2], r1 = arr[k * 5 + 3], r2 = arr[k * 5 + 4];
        const s = 18 + 16 * r1;
        this._q.setFromAxisAngle(THREE.Object3D.DEFAULT_UP, r2 * Math.PI * 2);
        this._s.set(s * (0.85 + 0.3 * r2), s, s * (0.85 + 0.3 * r2));
        this._m.compose(this._p.set(x, y - 0.5, z), this._q, this._s);
        mesh.setMatrixAt(k, this._m);
        mesh.setColorAt(k, this._tint(sp, r1));
      }
      mesh.instanceMatrix.needsUpdate = true;
      if (mesh.instanceColor) mesh.instanceColor.needsUpdate = true;
      mesh.computeBoundingSphere();
      mesh.userData.species = sp;
      mesh.receiveShadow = true;
      this.group.add(mesh);
      meshes.push(mesh);
      this.instances += count;
    });
    const center = new THREE.Vector3(x0 + C / 2, this.data.heightAt(x0 + C / 2, z0 + C / 2), z0 + C / 2);
    return { meshes, center, near: false };
  }

  _disposeChunk(ch) {
    for (const m of ch.meshes) {
      this.group.remove(m);
      this.instances -= m.count;
      m.dispose();
    }
  }

  update(camera) {
    const C = WORLD.chunkSize;
    const p = camera.position;
    const n = WORLD.size / C;
    const reach = this.distance + C * 0.75;
    const wanted = [];
    const i0 = Math.max(0, Math.floor((p.x - reach + WORLD.half) / C));
    const i1 = Math.min(n - 1, Math.floor((p.x + reach + WORLD.half) / C));
    const j0 = Math.max(0, Math.floor((p.z - reach + WORLD.half) / C));
    const j1 = Math.min(n - 1, Math.floor((p.z + reach + WORLD.half) / C));
    const keep = new Set();
    for (let j = j0; j <= j1; j++) {
      for (let i = i0; i <= i1; i++) {
        const cx = -WORLD.half + (i + 0.5) * C, cz = -WORLD.half + (j + 0.5) * C;
        const d = Math.hypot(cx - p.x, cz - p.z) - C * 0.7;
        if (d > this.distance) continue;
        const key = j * n + i;
        keep.add(key);
        if (!this.chunks.has(key)) wanted.push([d, i, j, key]);
      }
    }
    for (const [key, ch] of this.chunks) {
      if (!keep.has(key)) { this._disposeChunk(ch); this.chunks.delete(key); }
    }
    wanted.sort((a, b) => a[0] - b[0]);
    for (let k = 0; k < Math.min(2, wanted.length); k++) {
      const [, i, j, key] = wanted[k];
      this.chunks.set(key, this._buildChunk(i, j));
    }
    // LOD + shadow casting
    for (const ch of this.chunks.values()) {
      const d = ch.center.distanceTo(p) - C * 0.7;
      const near = d < this.nearDistance;
      if (near !== ch.near) {
        ch.near = near;
        for (const m of ch.meshes) {
          m.geometry = near ? this.geoNear[m.userData.species] : this.geoFar[m.userData.species];
          m.castShadow = near;
        }
      }
    }
  }

  // Static trees (pillar tops, islands): [{x,y,z,s,species}]
  addStatic(list) {
    const bySp = [[], [], []];
    for (const t of list) bySp[t.species ?? 0].push(t);
    bySp.forEach((arr, sp) => {
      if (!arr.length) return;
      const mesh = new THREE.InstancedMesh(this.geoNear[sp], this.material, arr.length);
      arr.forEach((t, k) => {
        this._q.setFromAxisAngle(THREE.Object3D.DEFAULT_UP, (t.r ?? 0) * 6.283);
        this._m.compose(this._p.set(t.x, t.y - 0.5, t.z), this._q, this._s.set(t.s, t.s, t.s));
        mesh.setMatrixAt(k, this._m);
        mesh.setColorAt(k, this._tint(sp, t.r ?? 0.5));
      });
      mesh.computeBoundingSphere();
      mesh.castShadow = true;
      mesh.receiveShadow = true;
      this.scene.add(mesh);
    });
  }
}
