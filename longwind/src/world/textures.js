// Procedural textures (no external image assets).
import * as THREE from 'three';
import { mulberry32 } from '../core/rng.js';

// Tileable value-noise fbm. Channels R,G,B,A use base periods 4, 8, 16, 32.
export function createNoiseTexture(size = 256, seed = 7) {
  const rnd = mulberry32(seed);
  const data = new Uint8Array(size * size * 4);
  const acc = new Float32Array(size * size);
  for (let ch = 0; ch < 4; ch++) {
    acc.fill(0);
    const basePeriod = 4 << ch;
    let amp = 1;
    for (let o = 0; o < 4; o++) {
      const P = basePeriod << o;
      if (P > size) break;
      const lat = new Float32Array(P * P);
      for (let i = 0; i < P * P; i++) lat[i] = rnd();
      for (let y = 0; y < size; y++) {
        const fy = (y / size) * P;
        const iy = Math.floor(fy);
        let ty = fy - iy;
        ty = ty * ty * (3 - 2 * ty);
        const y0 = (iy % P) * P, y1 = ((iy + 1) % P) * P;
        for (let x = 0; x < size; x++) {
          const fx = (x / size) * P;
          const ix = Math.floor(fx);
          let tx = fx - ix;
          tx = tx * tx * (3 - 2 * tx);
          const x0 = ix % P, x1 = (ix + 1) % P;
          const a = lat[y0 + x0] + (lat[y0 + x1] - lat[y0 + x0]) * tx;
          const b = lat[y1 + x0] + (lat[y1 + x1] - lat[y1 + x0]) * tx;
          acc[y * size + x] += (a + (b - a) * ty) * amp;
        }
      }
      amp *= 0.5;
    }
    let mn = Infinity, mx = -Infinity;
    for (let i = 0; i < acc.length; i++) { mn = Math.min(mn, acc[i]); mx = Math.max(mx, acc[i]); }
    for (let i = 0; i < acc.length; i++) data[i * 4 + ch] = Math.round(((acc[i] - mn) / (mx - mn)) * 255);
  }
  const tex = new THREE.DataTexture(data, size, size, THREE.RGBAFormat);
  tex.wrapS = tex.wrapT = THREE.RepeatWrapping;
  tex.magFilter = THREE.LinearFilter;
  tex.minFilter = THREE.LinearMipmapLinearFilter;
  tex.generateMipmaps = true;
  tex.anisotropy = 4;
  tex.needsUpdate = true;
  return tex;
}

function canvas(w, h) {
  const c = document.createElement('canvas');
  c.width = w; c.height = h;
  return [c, c.getContext('2d')];
}

// 2x2 atlas of cumulus puffs. Alpha = density, R = "top lit" factor.
export function createCloudAtlas(seed = 11) {
  const size = 512, cell = 256;
  const [c, g] = canvas(size, size);
  const rnd = mulberry32(seed);
  for (let k = 0; k < 4; k++) {
    const ox = (k % 2) * cell, oy = Math.floor(k / 2) * cell;
    g.save();
    g.beginPath();
    g.rect(ox, oy, cell, cell);
    g.clip();
    const blobs = 14 + Math.floor(rnd() * 10);
    for (let i = 0; i < blobs; i++) {
      const bx = ox + cell * (0.22 + rnd() * 0.56);
      const by = oy + cell * (0.38 + rnd() * 0.3) - (k === 3 ? 0 : rnd() * 30);
      const r = cell * (0.09 + rnd() * 0.16);
      const grd = g.createRadialGradient(bx, by - r * 0.3, r * 0.1, bx, by, r);
      grd.addColorStop(0, 'rgba(255,255,255,0.95)');
      grd.addColorStop(0.55, 'rgba(225,225,225,0.55)');
      grd.addColorStop(1, 'rgba(180,180,180,0)');
      g.fillStyle = grd;
      g.beginPath();
      g.arc(bx, by, r, 0, Math.PI * 2);
      g.fill();
    }
    g.restore();
  }
  // Flatten the bottoms a little and soften cell borders.
  const img = g.getImageData(0, 0, size, size);
  const d = img.data;
  for (let y = 0; y < size; y++) {
    const ly = (y % cell) / cell;
    for (let x = 0; x < size; x++) {
      const lx = (x % cell) / cell;
      const i = (y * size + x) * 4;
      const edge = Math.min(lx, 1 - lx, ly, 1 - ly);
      const fade = Math.min(1, edge * 10) * (ly > 0.72 ? Math.max(0, 1 - (ly - 0.72) * 6) : 1);
      d[i + 3] = d[i + 3] * fade;
      d[i] = Math.round(255 * (1 - ly)); // top-lit factor
    }
  }
  g.putImageData(img, 0, 0);
  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.NoColorSpace;
  tex.premultiplyAlpha = false;
  tex.generateMipmaps = true;
  tex.minFilter = THREE.LinearMipmapLinearFilter;
  return tex;
}

// Runway surface: asphalt, edge stripes, centre-line dashes, thresholds.
export function createRunwayTexture(lengthM = 1200, widthM = 50) {
  const W = 256, H = 2048;
  const [c, g] = canvas(W, H);
  const pxPerMx = W / widthM, pxPerMz = H / lengthM;
  g.fillStyle = '#2a2e33';
  g.fillRect(0, 0, W, H);
  const rnd = mulberry32(5);
  for (let i = 0; i < 9000; i++) {
    const v = 30 + Math.floor(rnd() * 30);
    g.fillStyle = `rgba(${v},${v + 3},${v + 6},0.5)`;
    g.fillRect(rnd() * W, rnd() * H, 2, 2);
  }
  g.fillStyle = '#e8edf2';
  const edge = 1.2 * pxPerMx;
  g.fillRect(2 * pxPerMx, 0, edge, H);
  g.fillRect(W - 2 * pxPerMx - edge, 0, edge, H);
  // centre line
  const dash = 30 * pxPerMz, gap = 20 * pxPerMz;
  for (let y = 70 * pxPerMz; y < H - 70 * pxPerMz; y += dash + gap) {
    g.fillRect(W / 2 - 0.5 * pxPerMx, y, 1 * pxPerMx, dash);
  }
  // threshold piano keys + aiming blocks at both ends
  for (const end of [0, 1]) {
    const y0 = end ? H - 40 * pxPerMz : 6 * pxPerMz;
    for (let k = 0; k < 6; k++) {
      const off = (5 + k * 3.2) * pxPerMx;
      g.fillRect(off, y0, 1.8 * pxPerMx, 30 * pxPerMz);
      g.fillRect(W - off - 1.8 * pxPerMx, y0, 1.8 * pxPerMx, 30 * pxPerMz);
    }
    const ay = end ? H - 330 * pxPerMz : 280 * pxPerMz;
    g.fillRect(W / 2 - 14 * pxPerMx, ay, 6 * pxPerMx, 50 * pxPerMz);
    g.fillRect(W / 2 + 8 * pxPerMx, ay, 6 * pxPerMx, 50 * pxPerMz);
  }
  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.SRGBColorSpace;
  tex.anisotropy = 8;
  return tex;
}

// Simple text plate (landmark plaques, runway numbers).
export function createTextTexture(lines, { w = 1024, h = 400, bg = '#5a1414', fg = '#f3c867', border = '#c9a24a' } = {}) {
  const [c, g] = canvas(w, h);
  g.fillStyle = bg;
  g.fillRect(0, 0, w, h);
  g.strokeStyle = border;
  g.lineWidth = h * 0.04;
  g.strokeRect(h * 0.05, h * 0.05, w - h * 0.1, h * 0.1 > 0 ? h - h * 0.1 : h);
  g.fillStyle = fg;
  g.textAlign = 'center';
  g.textBaseline = 'middle';
  const n = lines.length;
  lines.forEach((ln, i) => {
    const size = ln.size * h;
    g.font = `${ln.bold ? '700' : '500'} ${size}px "Noto Serif SC","Songti SC","SimSun","Noto Sans","Segoe UI",serif`;
    g.fillText(ln.text, w / 2, h * ((i + 0.5) / n) * 0.9 + h * 0.05);
  });
  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.SRGBColorSpace;
  tex.anisotropy = 4;
  return tex;
}
