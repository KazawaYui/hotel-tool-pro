// Thanh Nhai Thiên Môn: a monumental natural stone arch on the gate ridge.
import * as THREE from 'three';
import { GATE } from './constants.js';
import { mulberry32 } from '../core/rng.js';
import { createTextTexture } from './textures.js';

function gateShape(rnd) {
  const W = GATE.width, H = GATE.height;
  const j = (a) => (rnd() - 0.5) * a;
  const s = new THREE.Shape();
  s.moveTo(-W / 2 - 30, -90);
  s.lineTo(W / 2 + 30, -90);
  const right = [[W / 2 + 8, 60], [W / 2 - 4, 170], [W / 2 - 22, 280], [W / 2 - 40, 360], [W / 2 - 70, 420]];
  for (const [x, y] of right) s.lineTo(x + j(20), y + j(20));
  const crest = 9;
  for (let i = 0; i <= crest; i++) {
    const t = i / crest;
    const x = W / 2 - 90 - t * (W - 180);
    const y = H - 30 + Math.sin(t * Math.PI) * 30 + j(40);
    s.lineTo(x, y);
  }
  const left = [[-W / 2 + 60, 410], [-W / 2 + 34, 340], [-W / 2 + 14, 250], [-W / 2 - 2, 150], [-W / 2 - 10, 40]];
  for (const [x, y] of left) s.lineTo(x + j(20), y + j(20));
  s.closePath();

  const { bottom, halfWidth: hw, spring } = GATE.hole;
  const hole = new THREE.Path();
  hole.moveTo(-hw + j(6), bottom);
  hole.lineTo(hw + j(6), bottom);
  hole.lineTo(hw + j(8), spring * 0.6);
  hole.lineTo(hw, spring);
  const arc = 14;
  for (let i = 1; i < arc; i++) {
    const a = (i / arc) * Math.PI;
    hole.lineTo(Math.cos(a) * hw + j(6), spring + Math.sin(a) * hw * 1.15 + j(6));
  }
  hole.lineTo(-hw, spring);
  hole.lineTo(-hw + j(8), spring * 0.6);
  hole.closePath();
  s.holes.push(hole);
  return s;
}

export class StoneGate {
  constructor(scene, heightData, colliders) {
    const rnd = mulberry32(9090);
    const shape = gateShape(rnd);
    const D = GATE.depth;
    const geo = new THREE.ExtrudeGeometry(shape, {
      depth: D, bevelEnabled: true, bevelThickness: 16, bevelSize: 12, bevelSegments: 2, curveSegments: 4, steps: 2,
    }).translate(0, 0, -D / 2);
    const pos = geo.attributes.position;
    // rough up the faces
    for (let i = 0; i < pos.count; i++) {
      const x = pos.getX(i), y = pos.getY(i), z = pos.getZ(i);
      const n = Math.sin(x * 0.07 + y * 0.05) * 4 + Math.sin(y * 0.13 + z * 0.09) * 3;
      pos.setXYZ(i, x + n * 0.4, y, z + n);
    }
    const g2 = geo.index ? geo.toNonIndexed() : geo;
    g2.computeVertexNormals();
    const p2 = g2.attributes.position, n2 = g2.attributes.normal;
    const col = new Float32Array(p2.count * 3);
    for (let i = 0; i < p2.count; i++) {
      const y = p2.getY(i), ny = n2.getY(i);
      const strata = 0.82 + 0.18 * Math.sin(y * 0.09 + Math.sin(y * 0.02) * 3);
      let c = [0.43 * strata, 0.41 * strata, 0.36 * strata];
      if (ny > 0.55) c = [0.20, 0.34, 0.14];
      else if (y < 120 && ny > 0.2) c = [0.28, 0.33, 0.22];
      col.set(c, i * 3);
    }
    g2.setAttribute('color', new THREE.BufferAttribute(col, 3));

    this.group = new THREE.Group();
    const rock = new THREE.Mesh(g2, new THREE.MeshLambertMaterial({ vertexColors: true, flatShading: true }));
    rock.castShadow = true;
    rock.receiveShadow = true;
    this.group.add(rock);

    const ground = heightData.heightAt(GATE.x, GATE.z);
    this.base = ground - 70;
    this.group.position.set(GATE.x, this.base, GATE.z);
    this.yaw = Math.atan2(GATE.axisX, GATE.axisZ);
    this.group.rotation.y = this.yaw;

    // plaques on both faces
    const tex = createTextTexture([
      { text: '青崖天门', size: 0.42, bold: true },
      { text: 'THANH NHAI THIÊN MÔN', size: 0.17 },
    ], { w: 1024, h: 420 });
    const plaqueMat = new THREE.MeshLambertMaterial({ map: tex, emissive: new THREE.Color(0.25, 0.18, 0.05), emissiveMap: tex });
    const plateY = GATE.hole.spring + GATE.hole.halfWidth * 1.15 + 48;
    for (const side of [1, -1]) {
      const plaque = new THREE.Mesh(new THREE.PlaneGeometry(96, 40), plaqueMat);
      plaque.position.set(0, plateY, side * (D / 2 + 22));
      if (side < 0) plaque.rotation.y = Math.PI;
      this.group.add(plaque);
    }
    scene.add(this.group);

    // colliders: two legs + lintel (world space, yawed boxes)
    const c = Math.cos(this.yaw), s = Math.sin(this.yaw);
    const toWorld = (lx, lz) => [GATE.x + lx * c + lz * s, GATE.z - lx * s + lz * c];
    const hw = GATE.hole.halfWidth, W = GATE.width;
    const legHalf = (W / 2 - hw) / 2;
    const yawBox = -this.yaw;
    for (const side of [-1, 1]) {
      const [x, z] = toWorld(side * (hw + legHalf), 0);
      colliders.addBox({ x, z, hx: legHalf, hz: D / 2 + 12, yaw: yawBox, yMin: this.base - 100, yMax: this.base + GATE.height - 40, tag: 'gate' });
    }
    const lintelBottom = this.base + GATE.hole.spring + hw * 0.9;
    const [lx, lz] = toWorld(0, 0);
    colliders.addBox({ x: lx, z: lz, hx: hw, hz: D / 2 + 12, yaw: yawBox, yMin: lintelBottom, yMax: this.base + GATE.height - 10, tag: 'gate' });
    // centre of the opening, for missions / camera
    this.openingCenter = new THREE.Vector3(GATE.x, this.base + (GATE.hole.bottom + GATE.hole.spring) / 2 + 30, GATE.z);

    this.decorTrees = [];
    for (let i = 0; i < 14; i++) {
      const lx2 = (rnd() - 0.5) * (W - 160);
      const [x, z] = toWorld(lx2, (rnd() - 0.5) * D * 0.6);
      this.decorTrees.push({ x, y: this.base + GATE.height - 25 - Math.abs(lx2) * 0.15, z, s: 16 + rnd() * 10, species: 0, r: rnd() });
    }
  }
}
