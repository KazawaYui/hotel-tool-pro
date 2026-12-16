// Lôi Trì weather: lightning bolts with sky flashes and rain around the camera.
import * as THREE from 'three';
import { LAKE } from './constants.js';
import { shared } from './shared.js';
import { mulberry32 } from '../core/rng.js';

const RAIN_VERT = /* glsl */ `
uniform float uTime;
uniform vec3 uCam;
uniform float uBox;
attribute float aSeed;
varying float vA;
void main() {
  vec3 p = position;
  float fall = 55.0;
  p.y = mod(p.y - uTime * fall - aSeed * 17.0, uBox) - uBox * 0.5;
  // wrap around the camera
  p.xz = mod(p.xz - uCam.xz + uBox * 0.5, uBox) - uBox * 0.5;
  vec3 wp = uCam + p;
  // streak: second vertex of each segment sits higher
  wp.y += float(gl_VertexID % 2) * 2.2;
  wp.x += float(gl_VertexID % 2) * 0.35;
  vA = 1.0 - length(p) / (uBox * 0.6);
  gl_Position = projectionMatrix * viewMatrix * vec4(wp, 1.0);
}`;

const RAIN_FRAG = /* glsl */ `
uniform float uStrength;
uniform vec3 uAmbient;
varying float vA;
void main() { gl_FragColor = vec4(vec3(0.55, 0.6, 0.7) * (0.5 + uAmbient), clamp(vA, 0.0, 1.0) * 0.35 * uStrength); }`;

export class Storm {
  constructor(scene, heightData, sky, events) {
    this.scene = scene;
    this.data = heightData;
    this.sky = sky;
    this.events = events;
    this.rnd = mulberry32(31337);
    this.timer = 2;
    this.bolts = [];
    this.flash = 0;
    this.rainEnabled = true;

    const N = 3500, box = 140;
    const pos = new Float32Array(N * 2 * 3);
    const seed = new Float32Array(N * 2);
    for (let i = 0; i < N; i++) {
      const x = (this.rnd() - 0.5) * box, y = (this.rnd() - 0.5) * box, z = (this.rnd() - 0.5) * box;
      const s = this.rnd();
      for (let k = 0; k < 2; k++) { pos.set([x, y, z], (i * 2 + k) * 3); seed[i * 2 + k] = s; }
    }
    const g = new THREE.BufferGeometry();
    g.setAttribute('position', new THREE.BufferAttribute(pos, 3));
    g.setAttribute('aSeed', new THREE.BufferAttribute(seed, 1));
    this.rainUniforms = { uTime: shared.uTime, uCam: { value: new THREE.Vector3() }, uBox: { value: box }, uStrength: { value: 0 }, uAmbient: shared.uAmbient };
    this.rain = new THREE.LineSegments(g, new THREE.ShaderMaterial({
      uniforms: this.rainUniforms, vertexShader: RAIN_VERT, fragmentShader: RAIN_FRAG, transparent: true, depthWrite: false,
    }));
    this.rain.frustumCulled = false;
    this.rain.renderOrder = 20;
    scene.add(this.rain);

    this.boltMat = new THREE.MeshBasicMaterial({ color: new THREE.Color(3.5, 3.8, 6.0), transparent: true, depthWrite: false, fog: false, side: THREE.DoubleSide });
  }

  _spawnBolt(camera) {
    const r = this.rnd;
    const a = r() * 6.283, d = Math.sqrt(r()) * (LAKE.radius + 1500);
    const x = LAKE.x + Math.cos(a) * d, z = LAKE.z + Math.sin(a) * d;
    const ground = Math.max(0, this.data.heightAt(x, z));
    const top = 950 + r() * 300;
    const pts = [];
    const segs = 18;
    let px = x + (r() - 0.5) * 200, pz = z + (r() - 0.5) * 200;
    for (let i = 0; i <= segs; i++) {
      const t = i / segs;
      pts.push(new THREE.Vector3(px, top + (ground - top) * t, pz));
      px += (r() - 0.5) * 90 + (x - px) * 0.25;
      pz += (r() - 0.5) * 90 + (z - pz) * 0.25;
    }
    const toCam = new THREE.Vector3().subVectors(camera.position, pts[0]).normalize();
    const geoPos = [];
    const width = 7;
    const addStrip = (arr, w) => {
      for (let i = 0; i < arr.length - 1; i++) {
        const a0 = arr[i], a1 = arr[i + 1];
        const dir = new THREE.Vector3().subVectors(a1, a0).normalize();
        const side = new THREE.Vector3().crossVectors(dir, toCam).normalize().multiplyScalar(w);
        const p0 = a0.clone().add(side), p1 = a0.clone().sub(side), p2 = a1.clone().add(side), p3 = a1.clone().sub(side);
        geoPos.push(...p0.toArray(), ...p1.toArray(), ...p2.toArray(), ...p2.toArray(), ...p1.toArray(), ...p3.toArray());
      }
    };
    addStrip(pts, width);
    for (let b = 0; b < 3; b++) {
      const start = 3 + Math.floor(r() * 10);
      const br = [pts[start].clone()];
      for (let i = 0; i < 5; i++) {
        const last = br[br.length - 1];
        br.push(last.clone().add(new THREE.Vector3((r() - 0.5) * 140, -60 - r() * 50, (r() - 0.5) * 140)));
      }
      addStrip(br, width * 0.5);
    }
    const g = new THREE.BufferGeometry();
    g.setAttribute('position', new THREE.Float32BufferAttribute(geoPos, 3));
    const mesh = new THREE.Mesh(g, this.boltMat.clone());
    mesh.frustumCulled = false;
    mesh.renderOrder = 30;
    this.scene.add(mesh);
    this.bolts.push({ mesh, life: 0.35 });
    const dist = camera.position.distanceTo(new THREE.Vector3(x, ground, z));
    this.flash = Math.max(this.flash, 1.2 * Math.max(0.15, 1 - dist / 9000));
    this.events?.emit('thunder', { distance: dist });
  }

  update(dt, camera) {
    const storm = shared.uStorm.value;
    const distToLake = Math.hypot(camera.position.x - LAKE.x, camera.position.z - LAKE.z);
    this.timer -= dt;
    if (this.timer <= 0) {
      this.timer = 2.5 + this.rnd() * 6;
      if (distToLake < 9500) this._spawnBolt(camera);
    }
    for (let i = this.bolts.length - 1; i >= 0; i--) {
      const b = this.bolts[i];
      b.life -= dt;
      b.mesh.material.opacity = Math.max(0, b.life / 0.35) * (0.6 + 0.4 * Math.sin(b.life * 90));
      if (b.life <= 0) {
        this.scene.remove(b.mesh);
        b.mesh.geometry.dispose();
        b.mesh.material.dispose();
        this.bolts.splice(i, 1);
      }
    }
    this.flash = Math.max(0, this.flash - dt * 4.5);
    const flicker = this.flash > 0 ? this.flash * (0.6 + 0.4 * Math.sin(performance.now() * 0.09)) : 0;
    this.sky.flash = flicker * Math.max(storm, 0.25);
    this.rainUniforms.uCam.value.copy(camera.position);
    const rainAmt = this.rainEnabled ? Math.min(1, Math.max(0, (storm - 0.25) * 2)) : 0;
    this.rainUniforms.uStrength.value = camera.position.y < 1300 ? rainAmt : 0;
    this.rain.visible = rainAmt > 0.01;
  }
}
