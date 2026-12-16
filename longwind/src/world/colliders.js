// Static obstacles that are not part of the heightmap (pillars, floating
// islands, the stone gate, buildings). Vertical cylinders and yawed boxes,
// stored in a uniform grid for fast queries.

export class ColliderSet {
  constructor(cellSize = 500) {
    this.cellSize = cellSize;
    this.cells = new Map();
    this.list = [];
  }

  _key(ix, iz) { return ix * 73856093 ^ iz * 19349663; }

  _insert(c, minX, minZ, maxX, maxZ) {
    const s = this.cellSize;
    for (let ix = Math.floor(minX / s); ix <= Math.floor(maxX / s); ix++) {
      for (let iz = Math.floor(minZ / s); iz <= Math.floor(maxZ / s); iz++) {
        const k = this._key(ix, iz);
        let arr = this.cells.get(k);
        if (!arr) this.cells.set(k, (arr = []));
        arr.push(c);
      }
    }
    this.list.push(c);
    return c;
  }

  addCylinder({ x, z, r, yMin, yMax, tag = '' }) {
    return this._insert({ type: 'cyl', x, z, r, yMin, yMax, tag }, x - r, z - r, x + r, z + r);
  }

  // Box with half extents hx (local x), hz (local z), rotated by yaw about Y.
  addBox({ x, z, hx, hz, yaw = 0, yMin, yMax, tag = '' }) {
    const c = Math.cos(yaw), s = Math.sin(yaw);
    const ex = Math.abs(c) * hx + Math.abs(s) * hz;
    const ez = Math.abs(s) * hx + Math.abs(c) * hz;
    return this._insert({ type: 'box', x, z, hx, hz, cos: c, sin: s, yMin, yMax, tag }, x - ex, z - ez, x + ex, z + ez);
  }

  near(x, z) {
    const s = this.cellSize;
    return this.cells.get(this._key(Math.floor(x / s), Math.floor(z / s))) || [];
  }

  // Horizontal signed distance from (x,z) to the collider footprint, plus the
  // outward direction. Negative distance = inside the footprint.
  static footprint(c, x, z, out) {
    if (c.type === 'cyl') {
      const dx = x - c.x, dz = z - c.z;
      const d = Math.hypot(dx, dz);
      out.nx = d > 1e-6 ? dx / d : 1;
      out.nz = d > 1e-6 ? dz / d : 0;
      out.d = d - c.r;
      return out;
    }
    // to local space
    const dx = x - c.x, dz = z - c.z;
    const lx = dx * c.cos + dz * c.sin;
    const lz = -dx * c.sin + dz * c.cos;
    const qx = Math.abs(lx) - c.hx, qz = Math.abs(lz) - c.hz;
    let nlx, nlz, d;
    if (qx > 0 || qz > 0) {
      const ox = Math.max(qx, 0), oz = Math.max(qz, 0);
      d = Math.hypot(ox, oz);
      nlx = (ox / d) * Math.sign(lx);
      nlz = (oz / d) * Math.sign(lz);
    } else if (qx > qz) {
      d = qx; nlx = Math.sign(lx) || 1; nlz = 0;
    } else {
      d = qz; nlx = 0; nlz = Math.sign(lz) || 1;
    }
    out.nx = nlx * c.cos - nlz * c.sin;
    out.nz = nlx * c.sin + nlz * c.cos;
    out.d = d;
    return out;
  }

  // Highest collider top under (x, z) that is not above y + step.
  groundAt(x, z, y, step = 3) {
    let best = -Infinity;
    const fp = { nx: 0, nz: 0, d: 0 };
    for (const c of this.near(x, z)) {
      ColliderSet.footprint(c, x, z, fp);
      if (fp.d <= 0 && c.yMax <= y + step && c.yMax > best) best = c.yMax;
    }
    return best;
  }

  // Highest top of a collider standing on the ground (not floating) at (x, z).
  rootedTopAt(x, z) {
    let best = -Infinity;
    const fp = { nx: 0, nz: 0, d: 0 };
    for (const c of this.near(x, z)) {
      if (c.tag === 'island') continue;
      ColliderSet.footprint(c, x, z, fp);
      if (fp.d <= 0 && c.yMax > best) best = c.yMax;
    }
    return best;
  }

  // Push a sphere out of any collider. Returns { hit, nx, ny, nz } (normal of
  // the last contact) and moves `pos` in place.
  resolveSphere(pos, radius) {
    const res = { hit: false, nx: 0, ny: 0, nz: 0, tag: '' };
    const fp = { nx: 0, nz: 0, d: 0 };
    for (const c of this.near(pos.x, pos.z)) {
      if (pos.y + radius < c.yMin || pos.y - radius > c.yMax) continue;
      ColliderSet.footprint(c, pos.x, pos.z, fp);
      if (fp.d >= radius) continue;
      // candidate pushes: sideways, up over the top, down under the bottom
      const side = radius - fp.d;
      const up = c.yMax - (pos.y - radius);
      const down = pos.y + radius - c.yMin;
      res.hit = true;
      res.tag = c.tag;
      if (up <= side && up <= down) {
        pos.y += up; res.nx = 0; res.ny = 1; res.nz = 0;
      } else if (down < side) {
        pos.y -= down; res.nx = 0; res.ny = -1; res.nz = 0;
      } else {
        pos.x += fp.nx * side; pos.z += fp.nz * side;
        res.nx = fp.nx; res.ny = 0; res.nz = fp.nz;
      }
    }
    return res;
  }
}
