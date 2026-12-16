// World heightmap: generated in workers, sampled on CPU (collisions,
// placement) and uploaded as textures for the GPU terrain.
import * as THREE from 'three';
import { WORLD } from './constants.js';
import { createHeightfield } from './heightfield.js';
import { smoothstep } from '../core/math.js';

const REGION_RES = 256;

export class HeightData {
  constructor(res, heights, forestBase, hf) {
    this.res = res;
    this.heights = heights;
    this.step = WORLD.size / (res - 1);
    this.hf = hf;
    this.forest = forestBase; // Uint8, finalised (slope filtered) in finalize()
    this.normals = null;
    this.region = null;
  }

  static async generate(res, seed, onProgress = () => {}) {
    const hf = createHeightfield(seed);
    const heights = new Float32Array(res * res);
    const forest = new Uint8Array(res * res);
    let done = 0;
    const bands = [];
    const bandRows = 64;
    for (let r = 0; r < res; r += bandRows) bands.push([r, Math.min(res, r + bandRows)]);

    const store = ({ row0, row1, heights: h, forest: f }) => {
      heights.set(h, row0 * res);
      forest.set(f, row0 * res);
      done += row1 - row0;
      onProgress(done / res);
    };

    let usedWorkers = false;
    try {
      const n = Math.max(1, Math.min(8, navigator.hardwareConcurrency || 4));
      const workers = [];
      for (let i = 0; i < n; i++) {
        workers.push(new Worker(new URL('./heightWorker.js', import.meta.url), { type: 'module' }));
      }
      await new Promise((resolve, reject) => {
        let next = 0, finished = 0;
        const feed = (w) => {
          if (next >= bands.length) return;
          const [row0, row1] = bands[next++];
          w.postMessage({ seed, res, row0, row1 });
        };
        for (const w of workers) {
          w.onmessage = (e) => {
            store(e.data);
            finished++;
            if (finished === bands.length) resolve();
            else feed(w);
          };
          w.onerror = (e) => reject(e);
          feed(w);
        }
      });
      workers.forEach((w) => w.terminate());
      usedWorkers = true;
    } catch (err) {
      console.warn('[Longwind] heightmap workers unavailable, generating on main thread', err);
    }

    if (!usedWorkers) {
      done = 0;
      const step = WORLD.size / (res - 1);
      for (const [row0, row1] of bands) {
        const rows = row1 - row0;
        const h = new Float32Array(rows * res), f = new Uint8Array(rows * res);
        for (let r = 0; r < rows; r++) {
          const z = -WORLD.half + (row0 + r) * step;
          for (let c = 0; c < res; c++) {
            const x = -WORLD.half + c * step;
            const v = hf.height(x, z);
            h[r * res + c] = v;
            f[r * res + c] = Math.round(hf.forestBase(x, z, v) * 255);
          }
        }
        store({ row0, row1, heights: h, forest: f });
        await new Promise((r) => setTimeout(r, 0));
      }
    }

    const data = new HeightData(res, heights, forest, hf);
    data.finalize();
    return data;
  }

  // Normals (RGB) + slope-filtered forest density (A); region weights.
  finalize() {
    const { res, heights: H, step } = this;
    const nrm = new Uint8Array(res * res * 4);
    const inv2 = 1 / (2 * step);
    for (let r = 0; r < res; r++) {
      const rm = (r > 0 ? r - 1 : r) * res, rp = (r < res - 1 ? r + 1 : r) * res, row = r * res;
      for (let c = 0; c < res; c++) {
        const cm = c > 0 ? c - 1 : c, cp = c < res - 1 ? c + 1 : c;
        const dx = (H[row + cp] - H[row + cm]) * inv2;
        const dz = (H[rp + c] - H[rm + c]) * inv2;
        const il = 1 / Math.sqrt(dx * dx + 1 + dz * dz);
        const nx = -dx * il, ny = il, nz = -dz * il;
        const i = row + c;
        nrm[i * 4] = Math.round((nx * 0.5 + 0.5) * 255);
        nrm[i * 4 + 1] = Math.round((ny * 0.5 + 0.5) * 255);
        nrm[i * 4 + 2] = Math.round((nz * 0.5 + 0.5) * 255);
        const slope = 1 - ny;
        const f = this.forest[i] * smoothstep(0.42, 0.2, slope);
        this.forest[i] = f;
        nrm[i * 4 + 3] = f;
      }
    }
    this.normals = nrm;

    const reg = new Uint8Array(REGION_RES * REGION_RES * 4);
    const w = [0, 0, 0, 0];
    for (let r = 0; r < REGION_RES; r++) {
      const z = -WORLD.half + ((r + 0.5) / REGION_RES) * WORLD.size;
      for (let c = 0; c < REGION_RES; c++) {
        const x = -WORLD.half + ((c + 0.5) / REGION_RES) * WORLD.size;
        this.hf.regionWeights(x, z, w);
        const i = (r * REGION_RES + c) * 4;
        for (let k = 0; k < 4; k++) reg[i + k] = Math.round(w[k] * 255);
      }
    }
    this.region = reg;
  }

  _bilinear(arr, x, z) {
    const { res, step } = this;
    let gx = (x + WORLD.half) / step, gz = (z + WORLD.half) / step;
    gx = Math.min(Math.max(gx, 0), res - 1.001);
    gz = Math.min(Math.max(gz, 0), res - 1.001);
    const ix = Math.floor(gx), iz = Math.floor(gz);
    const fx = gx - ix, fz = gz - iz;
    const i = iz * res + ix;
    const a = arr[i] + (arr[i + 1] - arr[i]) * fx;
    const b = arr[i + res] + (arr[i + res + 1] - arr[i + res]) * fx;
    return a + (b - a) * fz;
  }

  heightAt(x, z) { return this._bilinear(this.heights, x, z); }
  forestAt(x, z) { return this._bilinear(this.forest, x, z) / 255; }

  normalAt(x, z, out = new THREE.Vector3()) {
    const e = this.step;
    const dx = (this.heightAt(x + e, z) - this.heightAt(x - e, z)) / (2 * e);
    const dz = (this.heightAt(x, z + e) - this.heightAt(x, z - e)) / (2 * e);
    return out.set(-dx, 1, -dz).normalize();
  }

  // Region weights from the low-res table (fast, CPU side).
  regionAt(x, z, out = [0, 0, 0, 0]) {
    const u = ((x + WORLD.half) / WORLD.size) * REGION_RES - 0.5;
    const v = ((z + WORLD.half) / WORLD.size) * REGION_RES - 0.5;
    const ix = Math.min(Math.max(Math.round(u), 0), REGION_RES - 1);
    const iz = Math.min(Math.max(Math.round(v), 0), REGION_RES - 1);
    const i = (iz * REGION_RES + ix) * 4;
    let s = 0;
    for (let k = 0; k < 4; k++) { out[k] = this.region[i + k] / 255; s += out[k]; }
    if (s > 0) for (let k = 0; k < 4; k++) out[k] /= s;
    return out;
  }

  // Min / max height inside an axis-aligned square (for chunk bounds).
  rangeIn(x0, z0, size) {
    const { res, step } = this;
    const c0 = Math.max(0, Math.floor((x0 + WORLD.half) / step) - 1);
    const r0 = Math.max(0, Math.floor((z0 + WORLD.half) / step) - 1);
    const c1 = Math.min(res - 1, Math.ceil((x0 + size + WORLD.half) / step) + 1);
    const r1 = Math.min(res - 1, Math.ceil((z0 + size + WORLD.half) / step) + 1);
    let mn = Infinity, mx = -Infinity;
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
      const h = this.heights[r * res + c];
      if (h < mn) mn = h;
      if (h > mx) mx = h;
    }
    return [mn, mx];
  }

  createTextures() {
    const { res } = this;
    const heightTex = new THREE.DataTexture(this.heights, res, res, THREE.RedFormat, THREE.FloatType);
    heightTex.minFilter = heightTex.magFilter = THREE.NearestFilter;
    heightTex.generateMipmaps = false;
    heightTex.needsUpdate = true;

    const normalTex = new THREE.DataTexture(this.normals, res, res, THREE.RGBAFormat);
    normalTex.minFilter = THREE.LinearMipmapLinearFilter;
    normalTex.magFilter = THREE.LinearFilter;
    normalTex.generateMipmaps = true;
    normalTex.anisotropy = 4;
    normalTex.needsUpdate = true;

    const regionTex = new THREE.DataTexture(this.region, REGION_RES, REGION_RES, THREE.RGBAFormat);
    regionTex.minFilter = regionTex.magFilter = THREE.LinearFilter;
    regionTex.needsUpdate = true;
    return { heightTex, normalTex, regionTex };
  }
}
