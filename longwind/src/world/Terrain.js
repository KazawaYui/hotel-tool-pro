// Quadtree GPU terrain. Every node draws the same unit grid, scaled to its
// size and lifted by the heightmap in the vertex shader, so detail follows
// the camera with a handful of draw calls and the whole 20 km map is visible.
import * as THREE from 'three';
import { WORLD } from './constants.js';
import { createTerrainMaterial } from './terrainMaterial.js';

const MAX_DEPTH = 5; // 20 km → 625 m leaves

function makeGrid(seg) {
  const n = seg + 3; // +1 skirt ring on each side
  const pos = new Float32Array(n * n * 3);
  const skirt = new Float32Array(n * n);
  const nrm = new Float32Array(n * n * 3);
  for (let j = 0; j < n; j++) {
    for (let i = 0; i < n; i++) {
      const gi = Math.min(Math.max(i - 1, 0), seg);
      const gj = Math.min(Math.max(j - 1, 0), seg);
      const k = j * n + i;
      pos[k * 3] = gi / seg;
      pos[k * 3 + 2] = gj / seg;
      nrm[k * 3 + 1] = 1;
      skirt[k] = i === 0 || j === 0 || i === n - 1 || j === n - 1 ? 1 : 0;
    }
  }
  const idx = new Uint32Array((n - 1) * (n - 1) * 6);
  let t = 0;
  for (let j = 0; j < n - 1; j++) {
    for (let i = 0; i < n - 1; i++) {
      const a = j * n + i, b = a + n, c = a + 1, d = b + 1;
      idx[t++] = a; idx[t++] = b; idx[t++] = c;
      idx[t++] = b; idx[t++] = d; idx[t++] = c;
    }
  }
  const g = new THREE.BufferGeometry();
  g.setAttribute('position', new THREE.BufferAttribute(pos, 3));
  g.setAttribute('normal', new THREE.BufferAttribute(nrm, 3));
  g.setAttribute('skirt', new THREE.BufferAttribute(skirt, 1));
  g.setIndex(new THREE.BufferAttribute(idx, 1));
  return g;
}

export class Terrain {
  constructor(heightData) {
    this.data = heightData;
    this.group = new THREE.Group();
    this.group.name = 'terrain';
    this.material = createTerrainMaterial();
    this.lodScale = 1;
    this.viewDistance = 12000;
    this.segments = 48;
    this.geometry = makeGrid(this.segments);
    this.root = this._build(0, -WORLD.half, -WORLD.half, WORLD.size);
    this.pool = [];
    this._frustum = new THREE.Frustum();
    this._m = new THREE.Matrix4();
    this._list = [];
    this.stats = { visible: 0, tris: 0 };
  }

  setSegments(seg) {
    if (seg === this.segments) return;
    this.segments = seg;
    this.geometry.dispose();
    this.geometry = makeGrid(seg);
    for (const m of this.pool) m.geometry = this.geometry;
  }

  _build(depth, x0, z0, size) {
    const node = { depth, x0, z0, size, children: null, box: null };
    let mn, mx;
    if (depth === MAX_DEPTH) {
      [mn, mx] = this.data.rangeIn(x0, z0, size);
    } else {
      const h = size / 2;
      node.children = [
        this._build(depth + 1, x0, z0, h), this._build(depth + 1, x0 + h, z0, h),
        this._build(depth + 1, x0, z0 + h, h), this._build(depth + 1, x0 + h, z0 + h, h),
      ];
      mn = Math.min(...node.children.map((c) => c.box.min.y));
      mx = Math.max(...node.children.map((c) => c.box.max.y));
    }
    node.box = new THREE.Box3(new THREE.Vector3(x0, mn - 2, z0), new THREE.Vector3(x0 + size, mx + 2, z0 + size));
    return node;
  }

  _visit(node, p) {
    const d = node.box.distanceToPoint(p);
    if (d > this.viewDistance) return;
    if (!this._frustum.intersectsBox(node.box)) return;
    if (node.children && d < node.size * 1.55 * this.lodScale) {
      for (const c of node.children) this._visit(c, p);
    } else {
      this._list.push(node);
    }
  }

  _mesh(i) {
    let m = this.pool[i];
    if (!m) {
      m = new THREE.Mesh(this.geometry, this.material);
      m.frustumCulled = false;
      m.receiveShadow = true;
      m.matrixAutoUpdate = false;
      this.pool.push(m);
      this.group.add(m);
    }
    return m;
  }

  update(camera) {
    this._m.multiplyMatrices(camera.projectionMatrix, camera.matrixWorldInverse);
    this._frustum.setFromProjectionMatrix(this._m);
    this._list.length = 0;
    this._visit(this.root, camera.position);
    const list = this._list;
    for (let i = 0; i < list.length; i++) {
      const n = list[i];
      const m = this._mesh(i);
      m.position.set(n.x0, 0, n.z0);
      m.scale.set(n.size, 1, n.size);
      m.updateMatrix();
      m.visible = true;
    }
    for (let i = list.length; i < this.pool.length; i++) this.pool[i].visible = false;
    this.stats.visible = list.length;
    this.stats.tris = list.length * (this.segments + 2) ** 2 * 2;
  }
}
