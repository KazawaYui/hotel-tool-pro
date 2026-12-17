// The player's mech: three forms with the transform effect, glowing engines
// and flames, wingtip vapour trails and the red silk ribbon.
import * as THREE from 'three';
import { MODES } from '../flight/modes.js';
import { createMechMaterials, patchBuild, applyPaint, DEFAULT_PAINT } from './mechMaterials.js';
import { Flames, Trail, Ribbon } from './effects.js';
import { clamp, smoothstep } from '../core/math.js';
import { shared } from '../world/shared.js';

const _e = new THREE.Euler(0, 0, 0, 'YXZ');
const _qa = new THREE.Quaternion();
const _qb = new THREE.Quaternion();
const _v = new THREE.Vector3();
const _w = new THREE.Vector3();
const _up = new THREE.Vector3();
const _back = new THREE.Vector3();

export class Mech {
  constructor(scene, models, paint = DEFAULT_PAINT) {
    this.models = models;
    this.group = new THREE.Group();
    this.group.name = 'mech';
    scene.add(this.group);
    this.forms = {};
    for (const mode of MODES) {
      const data = models[mode];
      const uniforms = { uBuild: { value: 0 }, uBuildColor: { value: new THREE.Color(0.4, 1.6, 2.8) } };
      const mats = createMechMaterials(uniforms, paint);
      const depth = new THREE.MeshDepthMaterial({ depthPacking: THREE.RGBADepthPacking });
      patchBuild(depth, uniforms);
      const root = new THREE.Group();
      root.name = mode;
      root.visible = false;
      for (const [slot, geo] of Object.entries(data.geometries)) {
        const mesh = new THREE.Mesh(geo, mats[slot]);
        mesh.castShadow = true;
        mesh.receiveShadow = true;
        mesh.customDepthMaterial = depth;
        root.add(mesh);
      }
      const flames = new Flames(data.anchors.exhaust);
      root.add(flames.object);
      this.group.add(root);
      this.forms[mode] = { mode, data, root, mats, uniforms, flames, build: 0 };
    }
    this.trails = [new Trail(), new Trail()];
    for (const t of this.trails) scene.add(t.mesh);
    this.ribbon = new Ribbon();
    scene.add(this.ribbon.mesh);
    this.time = 0;
    this.hidden = false;
    this.showRibbon = true; // hangar options
    this.showVapour = true;
  }

  get groundOffsets() {
    return Object.fromEntries(MODES.map((m) => [m, this.models[m].groundOffset]));
  }

  cockpitAnchor(mode) { return this.models[mode].anchors.cockpit; }

  setPaint(paint) {
    for (const f of Object.values(this.forms)) applyPaint(f.mats, paint);
  }

  setRibbonColor(lin) {
    this.ribbon.material.color.setRGB(lin[0], lin[1], lin[2]);
  }

  setEnvMap(tex) {
    for (const f of Object.values(this.forms)) {
      for (const m of Object.values(f.mats)) {
        if (!m.envMap !== !tex) m.needsUpdate = true;
        m.envMap = tex;
      }
    }
    this.ribbon.material.envMap = tex;
  }

  // Every form visible (for shader pre-compilation) or back to normal.
  setCompileVisibility(all) {
    for (const f of Object.values(this.forms)) f.root.visible = all || (f.build > 0.001 && !this.hidden);
  }

  resetEffects() {
    for (const t of this.trails) t.reset();
    this.ribbon.ready = false;
  }

  // Body attitude of a form: the humanoid stays upright and leans with speed.
  orientation(mode, f, out) {
    let pitch = f.pitch, bank = f.bank;
    if (mode === 'hybrid') { pitch *= 0.85; bank *= 0.9; }
    else if (mode === 'mech') { pitch = f.pitch * 0.35 - clamp(f.speed / 95, 0, 1.3) * 0.3; bank *= 0.6; }
    _e.set(pitch, f.heading, bank + f.roll, 'YXZ');
    return out.setFromEuler(_e);
  }

  // f: the flight state (FlightModel, or the hangar's display state).
  // A morph whose `from` is not a form (e.g. 'none') builds the mech up
  // from nothing: the hangar's assembly animation.
  update(dt, f, camera) {
    this.time += dt;
    const m = f.morph;
    const from = m && this.forms[m.from] ? m.from : m?.to;
    const to = m && this.forms[m.to] ? m.to : from;
    const assembling = !!m && (from !== m.from || to !== m.to);
    const power = f.throttle * 0.75 + (f.ab ? 0.6 : 0);
    for (const mode of MODES) {
      const form = this.forms[mode];
      let b;
      if (m) b = mode === m.from ? 1 - smoothstep(0, 0.6, m.t) : mode === m.to ? smoothstep(0.3, 1, m.t) : 0;
      else b = mode === f.mode ? 1 : 0;
      form.build = b;
      form.uniforms.uBuild.value = b;
      form.root.visible = b > 0.001 && !this.hidden;
      form.mats.engine.emissiveIntensity = 1.2 + power * 3.5;
      form.flames.update(f.throttle, f.ab, b);
    }

    this.group.position.copy(f.pos);
    if (m) {
      this.orientation(from, f, _qa);
      this.orientation(to, f, _qb);
      this.group.quaternion.slerpQuaternions(_qa, _qb, smoothstep(0, 1, m.t));
    } else this.orientation(f.mode, f, this.group.quaternion);
    this.group.updateMatrixWorld(true);

    // Vapour: strong in hard turns and pulls, light at very high speed.
    const dom = this.forms[m ? (m.t < 0.5 ? from : to) : f.mode];
    const gLoad = (Math.abs(f.turnRate) + Math.abs(f.pitchVel)) * f.speed / 9.81;
    let vapour = clamp((gLoad - 1.2) / 3.5, 0, 1) * 0.85 + smoothstep(230, 440, f.speed) * 0.4 + (f.ab ? 0.15 : 0);
    vapour = f.onGround || !this.showVapour ? 0 : clamp(vapour, 0, 1) * dom.build;
    for (let i = 0; i < 2; i++) {
      _v.copy(dom.data.anchors.wingtips[i]).applyMatrix4(this.group.matrixWorld);
      this.trails[i].update(this.time, _v, vapour, camera.position);
      this.trails[i].mesh.visible = !this.hidden;
    }

    // Ribbon anchor slides between forms while transforming.
    if (m) _v.copy(this.models[from].anchors.ribbon).lerp(this.models[to].anchors.ribbon, smoothstep(0.25, 0.75, m.t));
    else _v.copy(dom.data.anchors.ribbon);
    _v.applyMatrix4(this.group.matrixWorld);
    _up.set(0, 1, 0).applyQuaternion(this.group.quaternion);
    _back.set(0, 0, 1).applyQuaternion(this.group.quaternion);
    // no ribbon floating in the air while the hangar takes the mech apart
    this.ribbon.mesh.visible = !this.hidden && this.showRibbon && (!assembling || dom.build > 0.35);
    this.ribbon.update(dt, this.time, _v, f.speed, _up, _back);
  }

  worldPoint(local, out = _w) {
    return out.copy(local).applyMatrix4(this.group.matrixWorld);
  }
}

// Image-based lighting for the metal paint: a small PMREM of the current sky,
// refreshed when the sky colours change.
export class MechEnvironment {
  constructor(renderer) {
    this.pmrem = new THREE.PMREMGenerator(renderer);
    this.scene = new THREE.Scene();
    const mat = new THREE.ShaderMaterial({
      side: THREE.BackSide,
      depthWrite: false,
      uniforms: {
        uZenith: shared.uZenith, uHorizon: shared.uHorizon, uSunDir: shared.uSunDir,
        uSunColor: shared.uSunColor, uAmbient: shared.uAmbient,
      },
      vertexShader: /* glsl */ `
        varying vec3 vDir;
        void main() { vDir = normalize(position); gl_Position = projectionMatrix * modelViewMatrix * vec4(position, 1.0); }`,
      fragmentShader: /* glsl */ `
        uniform vec3 uZenith, uHorizon, uSunDir, uSunColor, uAmbient;
        varying vec3 vDir;
        void main() {
          vec3 d = normalize(vDir);
          vec3 ground = uAmbient * vec3(0.35, 0.38, 0.30);
          vec3 col = d.y > 0.0 ? mix(uHorizon, uZenith, pow(d.y, 0.45))
                               : mix(uHorizon * 0.6, ground, smoothstep(0.0, 0.25, -d.y));
          float s = max(dot(d, normalize(uSunDir)), 0.0);
          col += uSunColor * (pow(s, 80.0) * 3.0 + pow(s, 6.0) * 0.12);
          gl_FragColor = vec4(col, 1.0);
        }`,
    });
    this.scene.add(new THREE.Mesh(new THREE.SphereGeometry(50, 32, 16), mat));
    this.rt = null;
    this._key = '';
    this._timer = 0;
  }

  // Returns a new texture when it was regenerated, otherwise null.
  update(dt) {
    this._timer -= dt;
    if (this._timer > 0) return null;
    this._timer = 1.5;
    const q = (c) => `${Math.round(c.r * 40)},${Math.round(c.g * 40)},${Math.round(c.b * 40)}`;
    const s = shared.uSunDir.value;
    const key = [q(shared.uZenith.value), q(shared.uHorizon.value), q(shared.uSunColor.value),
      Math.round(s.x * 20), Math.round(s.y * 20), Math.round(s.z * 20)].join('|');
    if (key === this._key) return null;
    this._key = key;
    const rt = this.pmrem.fromScene(this.scene, 0, 0.1, 100, { size: 64 });
    this.rt?.dispose();
    this.rt = rt;
    return rt.texture;
  }
}
