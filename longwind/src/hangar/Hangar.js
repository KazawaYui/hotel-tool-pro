// The hangar: a studio scene with a turntable, its own copy of the mech
// (so paint can be tried without touching the one in the world), an orbit
// camera (drag to turn, wheel / pinch to zoom) and the assembly animation.
import * as THREE from 'three';
import { OrbitControls } from 'three/examples/jsm/controls/OrbitControls.js';
import { RoomEnvironment } from 'three/examples/jsm/environments/RoomEnvironment.js';
import { Mech } from '../mech/Mech.js';
import { MODES } from '../flight/modes.js';
import { smoothstep } from '../core/math.js';
import { shared } from '../world/shared.js';
import { applyToMech } from './config.js';

const TOP = 0.6; // turntable top
const BG = new THREE.Color('#0b1622');

function floorMaterial() {
  return new THREE.ShaderMaterial({
    uniforms: { uBase: { value: new THREE.Color('#122334') }, uLine: { value: new THREE.Color('#3d6c96') }, uBg: { value: BG.clone() }, uR: { value: 150 } },
    vertexShader: /* glsl */ `
      varying vec3 vPos;
      void main() {
        vec4 wp = modelMatrix * vec4(position, 1.0);
        vPos = wp.xyz;
        gl_Position = projectionMatrix * viewMatrix * wp;
      }`,
    fragmentShader: /* glsl */ `
      uniform vec3 uBase, uLine, uBg;
      uniform float uR;
      varying vec3 vPos;
      float grid(vec2 p, float s) {
        vec2 q = p / s;
        vec2 g = abs(fract(q - 0.5) - 0.5) / fwidth(q);
        return 1.0 - min(min(g.x, g.y), 1.0);
      }
      void main() {
        float r = length(vPos.xz);
        vec3 c = uBase;
        c = mix(c, uLine, grid(vPos.xz, 2.0) * 0.25 + grid(vPos.xz, 10.0) * 0.45);
        c += vec3(0.02, 0.06, 0.11) * exp(-r * r / 900.0); // light pool
        c = mix(c, uBg, smoothstep(uR * 0.25, uR * 0.8, r));
        gl_FragColor = vec4(c, 1.0);
        #include <tonemapping_fragment>
        #include <colorspace_fragment>
      }`,
  });
}

function backdropMaterial() {
  return new THREE.ShaderMaterial({
    side: THREE.BackSide,
    depthWrite: false,
    uniforms: { uBg: { value: BG.clone() }, uTop: { value: new THREE.Color('#24476e') } },
    vertexShader: /* glsl */ `
      varying vec3 vDir;
      void main() {
        vDir = normalize(position);
        gl_Position = projectionMatrix * modelViewMatrix * vec4(position, 1.0);
      }`,
    fragmentShader: /* glsl */ `
      uniform vec3 uBg, uTop;
      varying vec3 vDir;
      void main() {
        vec3 c = mix(uBg, uTop, smoothstep(0.0, 0.7, vDir.y));
        gl_FragColor = vec4(c, 1.0);
        #include <tonemapping_fragment>
        #include <colorspace_fragment>
      }`,
  });
}

export class Hangar {
  constructor(renderer, models) {
    this.renderer = renderer; // THREE.WebGLRenderer
    this.models = models;
    const scene = (this.scene = new THREE.Scene());
    this.camera = new THREE.PerspectiveCamera(38, window.innerWidth / window.innerHeight, 0.5, 600);

    const pmrem = new THREE.PMREMGenerator(renderer);
    this.env = pmrem.fromScene(new RoomEnvironment(), 0.04).texture;
    pmrem.dispose();
    scene.environment = this.env;
    scene.environmentIntensity = 0.35; // the room is a bright studio; keep reflections soft

    const backdrop = new THREE.Mesh(new THREE.SphereGeometry(300, 32, 16), backdropMaterial());
    backdrop.renderOrder = -1;
    scene.add(backdrop);
    const floor = new THREE.Mesh(new THREE.PlaneGeometry(400, 400).rotateX(-Math.PI / 2), floorMaterial());
    scene.add(floor);

    // turntable with a neon rim (bright enough to bloom)
    const table = new THREE.Mesh(
      new THREE.CylinderGeometry(13, 13.8, TOP, 72),
      new THREE.MeshStandardMaterial({ color: '#16263a', metalness: 0.35, roughness: 0.55 }),
    );
    table.position.y = TOP / 2;
    table.receiveShadow = true;
    scene.add(table);
    const ring = (r0, r1, color) => {
      const m = new THREE.Mesh(new THREE.RingGeometry(r0, r1, 120).rotateX(-Math.PI / 2), new THREE.MeshBasicMaterial({ color }));
      m.position.y = TOP + 0.01;
      scene.add(m);
    };
    ring(12.35, 12.7, new THREE.Color(0.4, 1.6, 3.0));
    ring(6.4, 6.5, new THREE.Color(0.1, 0.35, 0.65));
    // glowing columns around the hall for depth
    const colGeo = new THREE.BoxGeometry(0.6, 26, 0.6);
    const colMat = new THREE.MeshBasicMaterial({ color: new THREE.Color(0.25, 0.9, 1.7) });
    for (let i = 0; i < 10; i++) {
      const a = (i / 10) * Math.PI * 2 + 0.3;
      const c = new THREE.Mesh(colGeo, colMat);
      c.position.set(Math.cos(a) * 70, 13, Math.sin(a) * 70);
      scene.add(c);
    }

    scene.add(new THREE.HemisphereLight(0xa8c8ff, 0x0b1622, 0.45));
    const key = (this.key = new THREE.DirectionalLight(0xffffff, 1.9));
    key.position.set(14, 24, 10);
    key.castShadow = true;
    key.shadow.mapSize.set(1024, 1024);
    Object.assign(key.shadow.camera, { left: -17, right: 17, top: 17, bottom: -17, near: 1, far: 70 });
    key.shadow.bias = -0.0005;
    key.shadow.normalBias = 0.03;
    scene.add(key);
    const rim = new THREE.DirectionalLight(0x6fd3ff, 1.3);
    rim.position.set(-10, 9, -16);
    scene.add(rim);
    const fill = new THREE.DirectionalLight(0xffd9b0, 0.5);
    fill.position.set(-14, 6, 12);
    scene.add(fill);

    this.mech = new Mech(scene, models);
    this.mech.setEnvMap(this.env);
    for (const f of Object.values(this.mech.forms)) for (const m of Object.values(f.mats)) m.envMapIntensity = 0.45;
    this.mech.ribbon.material.envMapIntensity = 0.2;
    // a flight-like state for Mech.update: parked, engines idling
    this.state = {
      mode: 'fighter', morph: null, throttle: 0.12, ab: false, pos: new THREE.Vector3(0, this._baseY('fighter'), 0),
      pitch: 0, heading: 0, bank: 0, roll: 0, speed: 0, turnRate: 0, pitchVel: 0, onGround: true,
    };
    this.queue = [];
    this._done = null;
    this._fit = 0;
    this._idle = 0;
    // half-size of the free part of the screen, in tan(angle) units
    const tv = Math.tan(THREE.MathUtils.degToRad(this.camera.fov / 2));
    this._tanFree = { v: tv, h: tv * this.camera.aspect };

    const controls = (this.controls = new OrbitControls(this.camera, renderer.domElement));
    controls.enabled = false;
    controls.enableDamping = true;
    controls.dampingFactor = 0.08;
    controls.enablePan = false;
    controls.minPolarAngle = 0.12;
    controls.maxPolarAngle = 1.45;
    controls.autoRotateSpeed = 0.7;
    controls.addEventListener('start', () => { controls.autoRotate = false; this._idle = 0; this._fit = 0; });
    controls.addEventListener('end', () => { this._idle = 0; });
  }

  _baseY(mode) { return TOP + this.models[mode].groundOffset; }

  _radius(mode) {
    const s = this.models[mode].size;
    return 0.5 * Math.hypot(s.x, s.y, s.z);
  }

  // Shaders for all three forms, before the hangar is first shown.
  async prepare() {
    for (const m of MODES) this.mech.forms[m].root.visible = true;
    this._frame(this.state.mode, true);
    await this.renderer.compileAsync(this.scene, this.camera);
    this.mech.setCompileVisibility(false);
  }

  _frame(mode, snap = false) {
    const r = this._radius(mode);
    this._ty = this._baseY(mode);
    if (snap) this.controls.target.set(0, this._ty, 0);
    // fit the bounding sphere in the part of the screen the panel leaves free
    const half = Math.atan(Math.min(this._tanFree.v, this._tanFree.h));
    this._dist = (r / Math.sin(half)) * 1.08;
    this.controls.minDistance = r * 1.4;
    this.controls.maxDistance = Math.max(r * 4.5, this._dist * 1.4);
  }

  get form() { return this.queue.length ? this.queue[this.queue.length - 1].to : this.state.morph?.to ?? this.state.mode; }

  // Opened: apply the configuration and build the mech up on the turntable.
  show(cfg) {
    applyToMech(this.mech, cfg);
    this.mech.resetEffects();
    this.state.mode = cfg.form;
    this.state.morph = null;
    this.queue = [{ from: 'none', to: cfg.form, dur: 1.6 }];
    this._frame(cfg.form, true);
    const az = 0.65, el = 0.32;
    const t = this.controls.target;
    this.camera.position.set(t.x + Math.sin(az) * Math.cos(el) * this._dist, t.y + Math.sin(el) * this._dist, t.z - Math.cos(az) * Math.cos(el) * this._dist);
    this.camera.lookAt(t);
    this.controls.autoRotate = false;
    this.controls.enabled = true;
    this.controls.update();
    this._idle = 0;
  }

  hide() { this.controls.enabled = false; }

  // Draft changed in the panel: repaint, and transform if the form changed.
  preview(cfg) {
    applyToMech(this.mech, cfg);
    const last = this.form;
    if (cfg.form !== last) {
      this.queue.push({ from: last, to: cfg.form, dur: 1.1 });
      this._fit = 1.5;
    }
  }

  // Take the mech apart and put it back together; resolves when done.
  assemble() {
    const form = this.form;
    this.queue.push({ from: form, to: 'none', dur: 0.6 }, { from: 'none', to: form, dur: 1.5 });
    return new Promise((resolve) => { this._done = resolve; });
  }

  get busy() { return !!this.state.morph || this.queue.length > 0; }

  // full: viewport size; offX/offY shift the picture away from the panel.
  resize(w, h, offX = 0, offY = 0) {
    this.camera.aspect = w / h;
    this.camera.setViewOffset(w, h, offX, offY, w, h);
    this.camera.updateProjectionMatrix();
    // the vertical fov spans the full height h; the free area is a part of it
    const tv = Math.tan(THREE.MathUtils.degToRad(this.camera.fov / 2));
    this._tanFree = { v: (tv * Math.max(h - 2 * offY, 1)) / h, h: (tv * Math.max(w - 2 * offX, 1)) / h };
    const mode = this.form;
    if (MODES.includes(mode)) { this._frame(mode); this._fit = Math.max(this._fit, 0.8); }
  }

  update(dt) {
    const s = this.state;
    shared.uTime.value += dt; // the world is paused; keep the flames alive
    if (!s.morph && this.queue.length) {
      const next = this.queue.shift();
      s.morph = { from: next.from, to: next.to, t: 0, dur: next.dur };
      if (MODES.includes(next.to)) this._frame(next.to);
    }
    const m = s.morph;
    if (m) {
      m.t = Math.min(1, m.t + dt / m.dur);
      const a = MODES.includes(m.from) ? this._baseY(m.from) : this._baseY(m.to === 'none' ? s.mode : m.to);
      const b = MODES.includes(m.to) ? this._baseY(m.to) : a;
      s.pos.y = a + (b - a) * smoothstep(0, 1, m.t);
      if (m.t >= 1) {
        if (MODES.includes(m.to)) s.mode = m.to;
        s.morph = null;
        if (!this.queue.length && this._done) { const d = this._done; this._done = null; d(); }
      }
    } else s.pos.y = this._baseY(s.mode);
    this.mech.update(dt, s, this.camera);

    // follow the new form's height, keeping the view direction
    const t = this.controls.target;
    const dy = (this._ty - t.y) * (1 - Math.exp(-4 * dt));
    t.y += dy;
    this.camera.position.y += dy;
    // ease the camera to frame a new form unless the player is turning it
    this._idle += dt;
    if (this._idle > 4) this.controls.autoRotate = true;
    this.controls.update(dt);
    if (this._fit > 0) {
      this._fit -= dt;
      const off = this.camera.position.clone().sub(this.controls.target);
      const len = off.length();
      off.setLength(len + (this._dist - len) * (1 - Math.exp(-4 * dt)));
      this.camera.position.copy(this.controls.target).add(off);
    }
  }
}
