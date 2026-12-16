// One airfield per region: runway with neon-blue edge lights, a round
// landing pad with a glowing yellow rim, tower and hangar.
import * as THREE from 'three';
import { AIRPORTS, airportToWorld } from './constants.js';
import { createRunwayTexture, createTextTexture } from './textures.js';

const NEON_BLUE = new THREE.Color().setRGB(0.25, 1.1, 3.6);
const NEON_YELLOW = new THREE.Color().setRGB(3.4, 2.2, 0.25);

function runwayNumber(yaw) {
  let deg = Math.round(((yaw * 180) / Math.PI + 360) % 360 / 10);
  if (deg === 0) deg = 36;
  const back = deg > 18 ? deg - 18 : deg + 18;
  return [String(deg).padStart(2, '0'), String(back).padStart(2, '0')];
}

export class Airports {
  constructor(scene, colliders) {
    this.group = new THREE.Group();
    this.group.name = 'airports';
    const runwayTex = createRunwayTexture();
    const runwayMat = new THREE.MeshLambertMaterial({ map: runwayTex, polygonOffset: true, polygonOffsetFactor: -2, polygonOffsetUnits: -2 });
    const concrete = new THREE.MeshLambertMaterial({ color: 0x8b9096, polygonOffset: true, polygonOffsetFactor: -2, polygonOffsetUnits: -2 });
    const padMat = new THREE.MeshLambertMaterial({ color: 0x3b4148, polygonOffset: true, polygonOffsetFactor: -3, polygonOffsetUnits: -3 });
    const blueMat = new THREE.MeshBasicMaterial({ color: NEON_BLUE });
    const yellowMat = new THREE.MeshBasicMaterial({ color: NEON_YELLOW, side: THREE.DoubleSide });
    const whiteMarkMat = new THREE.MeshBasicMaterial({ color: new THREE.Color(0.9, 0.9, 0.9), polygonOffset: true, polygonOffsetFactor: -4, polygonOffsetUnits: -4 });
    const buildingMat = new THREE.MeshStandardMaterial({ color: 0x9aa3ad, roughness: 0.7, metalness: 0.2 });
    const navyMat = new THREE.MeshStandardMaterial({ color: 0x182d45, roughness: 0.5, metalness: 0.4 });
    const glassMat = new THREE.MeshStandardMaterial({ color: 0x0d1a26, roughness: 0.1, metalness: 0.8, emissive: new THREE.Color(0.05, 0.25, 0.4) });
    this.beacons = [];

    for (const ap of AIRPORTS) {
      const g = new THREE.Group();
      g.position.set(ap.x, ap.elev, ap.z);
      g.rotation.y = -ap.yaw;
      const L = ap.runwayLength, W = ap.runwayWidth;
      // local frame: +x = right (v), -z = forward (u)
      const runway = new THREE.Mesh(new THREE.PlaneGeometry(W, L).rotateX(-Math.PI / 2), runwayMat);
      runway.position.y = 0.35;
      runway.receiveShadow = true;
      g.add(runway);

      // shoulders
      const sh = new THREE.Mesh(new THREE.PlaneGeometry(W + 24, L + 60).rotateX(-Math.PI / 2), concrete);
      sh.position.y = 0.25;
      sh.receiveShadow = true;
      g.add(sh);

      // neon edge strips + lights
      for (const side of [-1, 1]) {
        const strip = new THREE.Mesh(new THREE.BoxGeometry(0.5, 0.25, L), blueMat);
        strip.position.set(side * (W / 2 + 1.5), 0.5, 0);
        g.add(strip);
      }
      const nLights = Math.floor(L / 30) + 1;
      const lights = new THREE.InstancedMesh(new THREE.BoxGeometry(1.2, 0.9, 1.2), blueMat, nLights * 2 + 14);
      const m = new THREE.Matrix4();
      let k = 0;
      for (let i = 0; i < nLights; i++) {
        const z = -L / 2 + (i * L) / (nLights - 1);
        for (const side of [-1, 1]) lights.setMatrixAt(k++, m.makeTranslation(side * (W / 2 + 4), 0.8, z));
      }
      for (let i = 0; i < 7; i++) {
        lights.setMatrixAt(k++, m.makeTranslation(0, 0.8, L / 2 + 40 + i * 30));
        lights.setMatrixAt(k++, m.makeTranslation(0, 0.8, -L / 2 - 40 - i * 30));
      }
      g.add(lights);

      // runway numbers
      const [n1, n2] = runwayNumber(ap.yaw);
      for (const [txt, z, rot] of [[n1, L / 2 - 75, 0], [n2, -L / 2 + 75, Math.PI]]) {
        const tex = createTextTexture([{ text: txt, size: 0.8, bold: true }], { w: 256, h: 256, bg: 'rgba(0,0,0,0)', fg: '#e8edf2', border: 'rgba(0,0,0,0)' });
        const num = new THREE.Mesh(new THREE.PlaneGeometry(22, 22).rotateX(-Math.PI / 2), new THREE.MeshBasicMaterial({ map: tex, transparent: true, polygonOffset: true, polygonOffsetFactor: -4, polygonOffsetUnits: -4 }));
        num.rotation.y = rot;
        num.position.set(0, 0.4, z);
        g.add(num);
      }

      // landing pad + taxiway
      const pad = ap.pad;
      const padPos = new THREE.Vector3(pad.v, 0, -pad.u);
      const taxi = new THREE.Mesh(new THREE.PlaneGeometry(22, pad.v - W / 2).rotateX(-Math.PI / 2).rotateY(Math.PI / 2), concrete);
      taxi.position.set((pad.v + W / 2) / 2, 0.3, -pad.u);
      taxi.receiveShadow = true;
      g.add(taxi);
      const disc = new THREE.Mesh(new THREE.CircleGeometry(pad.r + 6, 64).rotateX(-Math.PI / 2), padMat);
      disc.position.copy(padPos).setY(0.4);
      disc.receiveShadow = true;
      g.add(disc);
      const ring = new THREE.Mesh(new THREE.RingGeometry(pad.r - 2.2, pad.r, 96).rotateX(-Math.PI / 2), yellowMat);
      ring.position.copy(padPos).setY(0.55);
      g.add(ring);
      const inner = new THREE.Mesh(new THREE.RingGeometry(pad.r * 0.55, pad.r * 0.55 + 0.8, 64).rotateX(-Math.PI / 2), whiteMarkMat);
      inner.position.copy(padPos).setY(0.5);
      g.add(inner);
      for (const [w, h, x] of [[2.4, 22, -6], [2.4, 22, 6], [12, 2.4, 0]]) {
        const bar = new THREE.Mesh(new THREE.PlaneGeometry(w, h).rotateX(-Math.PI / 2), whiteMarkMat);
        bar.position.set(padPos.x + x, 0.5, padPos.z);
        g.add(bar);
      }

      // tower + hangar
      const tower = new THREE.Group();
      const shaft = new THREE.Mesh(new THREE.BoxGeometry(8, 28, 8), buildingMat);
      shaft.position.y = 14;
      const cab = new THREE.Mesh(new THREE.CylinderGeometry(8, 6.5, 6, 8), glassMat);
      cab.position.y = 31;
      const roof = new THREE.Mesh(new THREE.CylinderGeometry(9, 9, 1, 8), navyMat);
      roof.position.y = 34.5;
      const beacon = new THREE.Mesh(new THREE.SphereGeometry(0.9, 8, 6), new THREE.MeshBasicMaterial({ color: new THREE.Color(4, 0.3, 0.2) }));
      beacon.position.y = 37.5;
      tower.add(shaft, cab, roof, beacon);
      tower.position.set(170, 0, 180);
      tower.traverse((o) => { if (o.isMesh) { o.castShadow = true; o.receiveShadow = true; } });
      g.add(tower);
      this.beacons.push(beacon);
      const hangar = new THREE.Mesh(new THREE.CylinderGeometry(20, 20, 46, 14, 1, false, 0, Math.PI).rotateZ(Math.PI / 2).rotateY(Math.PI / 2), navyMat);
      hangar.position.set(250, 0, 0);
      hangar.castShadow = true;
      hangar.receiveShadow = true;
      g.add(hangar);

      this.group.add(g);
      // colliders (world space)
      const [tx, tz] = airportToWorld(ap, -180, 170);
      colliders.addBox({ x: tx, z: tz, hx: 5, hz: 5, yaw: ap.yaw, yMin: ap.elev - 5, yMax: ap.elev + 36, tag: 'tower' });
      const [hx, hz] = airportToWorld(ap, 0, 250);
      colliders.addBox({ x: hx, z: hz, hx: 21, hz: 24, yaw: ap.yaw, yMin: ap.elev - 5, yMax: ap.elev + 19, tag: 'hangar' });
      ap.padWorld = airportToWorld(ap, pad.u, pad.v);
    }
    scene.add(this.group);
  }

  update(time) {
    const on = Math.sin(time * 3.2) > 0.6;
    for (const b of this.beacons) b.visible = on;
  }
}
