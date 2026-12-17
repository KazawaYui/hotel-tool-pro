// Mech effects: engine flames, wingtip vapour trails and the red silk ribbon.
import * as THREE from 'three';
import { shared } from '../world/shared.js';
import { RIBBON_COLOR } from './mechMaterials.js';

const UP = new THREE.Vector3(0, 1, 0);

// ---------------------------------------------------------------- flames

const flameGeometry = new THREE.ConeGeometry(1, 1, 14, 6, true).translate(0, 0.5, 0); // base at 0, tip at +Y

function createFlameMaterial() {
  return new THREE.ShaderMaterial({
    uniforms: {
      uTime: shared.uTime,
      uPower: { value: 0 },
      uColor: { value: new THREE.Color(0.25, 0.75, 2.2) },
      uCore: { value: new THREE.Color(1.6, 2.6, 3.2) },
    },
    vertexShader: /* glsl */ `
      varying float vT;
      varying float vFacing;
      void main() {
        vT = position.y;
        vec4 mv = modelViewMatrix * vec4(position, 1.0);
        vec3 n = normalize(normalMatrix * normal);
        vFacing = abs(dot(n, normalize(-mv.xyz)));
        gl_Position = projectionMatrix * mv;
      }`,
    fragmentShader: /* glsl */ `
      uniform float uTime;
      uniform float uPower;
      uniform vec3 uColor;
      uniform vec3 uCore;
      varying float vT;
      varying float vFacing;
      void main() {
        float flick = 0.82 + 0.18 * sin(uTime * 53.0 + vT * 11.0);
        float a = pow(1.0 - vT, 1.7) * pow(vFacing, 1.3) * flick * uPower;
        vec3 col = mix(uCore, uColor, smoothstep(0.0, 0.45, vT));
        gl_FragColor = vec4(col, clamp(a, 0.0, 1.0));
      }`,
    transparent: true,
    depthWrite: false,
    blending: THREE.AdditiveBlending,
    side: THREE.DoubleSide,
  });
}

export class Flames {
  constructor(exhaust) {
    this.object = new THREE.Group();
    this.material = createFlameMaterial();
    this.items = exhaust.map((e) => {
      const m = new THREE.Mesh(flameGeometry, this.material);
      m.position.copy(e.pos);
      m.quaternion.setFromUnitVectors(UP, e.dir);
      m.frustumCulled = false;
      m.renderOrder = 5;
      this.object.add(m);
      return { mesh: m, radius: e.radius };
    });
  }

  update(throttle, ab, build) {
    const power = build * (0.25 + throttle * 0.75 + (ab ? 0.8 : 0));
    this.material.uniforms.uPower.value = Math.min(power, 1.6);
    this.object.visible = power > 0.02;
    for (const it of this.items) {
      const len = it.radius * (2.5 + throttle * 8 + (ab ? 14 : 0)) * build;
      const r = it.radius * (ab ? 1.0 : 0.85) * build;
      it.mesh.scale.set(Math.max(r, 1e-3), Math.max(len, 1e-3), Math.max(r, 1e-3));
    }
  }
}

// ---------------------------------------------------------------- vapour trails

const TRAIL_LIFE = 1.3;

const trailMaterial = new THREE.ShaderMaterial({
  uniforms: { uSunColor: shared.uSunColor, uAmbient: shared.uAmbient },
  vertexShader: /* glsl */ `
    attribute float aAlpha;
    attribute float aSide;
    varying float vA;
    varying float vSide;
    void main() {
      vA = aAlpha;
      vSide = aSide;
      gl_Position = projectionMatrix * modelViewMatrix * vec4(position, 1.0);
    }`,
  fragmentShader: /* glsl */ `
    uniform vec3 uSunColor;
    uniform vec3 uAmbient;
    varying float vA;
    varying float vSide;
    void main() {
      vec3 col = uAmbient * 1.3 + uSunColor * 0.3;
      float a = vA * (1.0 - vSide * vSide);
      gl_FragColor = vec4(col, a * 0.55);
    }`,
  transparent: true,
  depthWrite: false,
  side: THREE.DoubleSide,
});

export class Trail {
  constructor(max = 90) {
    this.max = max;
    this.pts = [];
    const geo = new THREE.BufferGeometry();
    this.position = new THREE.BufferAttribute(new Float32Array((max + 1) * 6), 3).setUsage(THREE.DynamicDrawUsage);
    this.alpha = new THREE.BufferAttribute(new Float32Array((max + 1) * 2), 1).setUsage(THREE.DynamicDrawUsage);
    const side = new Float32Array((max + 1) * 2);
    for (let i = 0; i <= max; i++) { side[i * 2] = -1; side[i * 2 + 1] = 1; }
    const index = [];
    for (let i = 0; i < max; i++) {
      const a = i * 2;
      index.push(a, a + 1, a + 2, a + 1, a + 3, a + 2);
    }
    geo.setAttribute('position', this.position);
    geo.setAttribute('aAlpha', this.alpha);
    geo.setAttribute('aSide', new THREE.BufferAttribute(side, 1));
    geo.setIndex(index);
    geo.setDrawRange(0, 0);
    this.geometry = geo;
    this.mesh = new THREE.Mesh(geo, trailMaterial);
    this.mesh.frustumCulled = false;
    this.mesh.renderOrder = 4;
    this._a = new THREE.Vector3();
    this._b = new THREE.Vector3();
  }

  reset() { this.pts.length = 0; this.geometry.setDrawRange(0, 0); }

  update(time, p, intensity, camPos) {
    const pts = this.pts;
    while (pts.length && time - pts[0].t > TRAIL_LIFE) pts.shift();
    const last = pts[pts.length - 1];
    const moved = last ? Math.hypot(p.x - last.x, p.y - last.y, p.z - last.z) : Infinity;
    if (moved > 3 || (last && time - last.t > 0.08)) {
      if (moved > 400) pts.length = 0; // teleported
      pts.push({ x: p.x, y: p.y, z: p.z, t: time, a: intensity });
      if (pts.length > this.max) pts.shift();
    }
    const n = pts.length + 1;
    if (n < 2 || (intensity <= 0.001 && pts.every((q) => q.a <= 0.001))) {
      this.geometry.setDrawRange(0, 0);
      return;
    }
    const P = this.position.array, A = this.alpha.array;
    const get = (i) => (i < pts.length ? pts[i] : { x: p.x, y: p.y, z: p.z, t: time, a: intensity });
    for (let i = 0; i < n; i++) {
      const q = get(i), q0 = get(Math.max(i - 1, 0)), q1 = get(Math.min(i + 1, n - 1));
      const tan = this._a.set(q1.x - q0.x, q1.y - q0.y, q1.z - q0.z);
      const toCam = this._b.set(camPos.x - q.x, camPos.y - q.y, camPos.z - q.z);
      tan.cross(toCam);
      const l = tan.length() || 1;
      const age = time - q.t;
      const w = (0.3 + age * 2.4) / l;
      P[i * 6] = q.x - tan.x * w; P[i * 6 + 1] = q.y - tan.y * w; P[i * 6 + 2] = q.z - tan.z * w;
      P[i * 6 + 3] = q.x + tan.x * w; P[i * 6 + 4] = q.y + tan.y * w; P[i * 6 + 5] = q.z + tan.z * w;
      const fade = (1 - age / TRAIL_LIFE) ** 2 * Math.min(1, age / 0.06 + 0.25);
      A[i * 2] = A[i * 2 + 1] = Math.max(0, q.a * fade);
    }
    this.position.needsUpdate = true;
    this.alpha.needsUpdate = true;
    this.geometry.setDrawRange(0, (n - 1) * 6);
  }
}

// ---------------------------------------------------------------- silk ribbon

const RIBBON_NODES = 20;
const RIBBON_SEG = 0.85;
const RIBBON_WIDTH = 0.62;
const AIR_DRAG = 4.0;
const WIND = new THREE.Vector3(2.5, 0, 1.2);

// A chain of point masses (Verlet integration with air drag) kept at fixed
// segment lengths by follow-the-leader constraints, rendered as a strip.
export class Ribbon {
  constructor() {
    const N = RIBBON_NODES;
    this.p = Array.from({ length: N }, () => new THREE.Vector3());
    this.prev = Array.from({ length: N }, () => new THREE.Vector3());
    this.anchor = new THREE.Vector3();
    this.ready = false;
    const geo = new THREE.BufferGeometry();
    this.position = new THREE.BufferAttribute(new Float32Array(N * 6), 3).setUsage(THREE.DynamicDrawUsage);
    this.normal = new THREE.BufferAttribute(new Float32Array(N * 6), 3).setUsage(THREE.DynamicDrawUsage);
    const index = [];
    for (let i = 0; i < N - 1; i++) {
      const a = i * 2;
      index.push(a, a + 1, a + 2, a + 1, a + 3, a + 2);
    }
    geo.setAttribute('position', this.position);
    geo.setAttribute('normal', this.normal);
    geo.setIndex(index);
    this.geometry = geo;
    this.material = new THREE.MeshStandardMaterial({
      color: new THREE.Color(...RIBBON_COLOR),
      emissive: new THREE.Color(0.32, 0.0, 0.01),
      emissiveIntensity: 0.25,
      envMapIntensity: 0.35,
      roughness: 0.5,
      metalness: 0,
      side: THREE.DoubleSide,
    });
    this.mesh = new THREE.Mesh(geo, this.material);
    this.mesh.frustumCulled = false;
    this.mesh.castShadow = true;
    this._t = [new THREE.Vector3(), new THREE.Vector3(), new THREE.Vector3(), new THREE.Vector3()];
  }

  reset(anchor, back) {
    for (let i = 0; i < RIBBON_NODES; i++) {
      this.p[i].copy(anchor).addScaledVector(back, i * RIBBON_SEG);
      this.prev[i].copy(this.p[i]);
    }
    this.anchor.copy(anchor);
    this.ready = true;
  }

  update(dt, time, anchor, speed, up, back) {
    if (!this.ready || this.anchor.distanceTo(anchor) > 200) this.reset(anchor, back);
    const N = RIBBON_NODES;
    const steps = dt > 1 / 45 ? 3 : 2;
    const h = dt / steps;
    const [d, side, tmp] = this._t;
    const flutter = Math.min(speed, 160);
    const freq = 7 + Math.min(speed, 300) * 0.05;
    const decay = Math.exp(-AIR_DRAG * h);
    for (let s = 1; s <= steps; s++) {
      this.p[0].lerpVectors(this.anchor, anchor, s / steps);
      for (let i = 1; i < N; i++) {
        const p = this.p[i], q = this.prev[i];
        // displacement this step = drift with the wind + damped previous motion
        d.subVectors(p, q).addScaledVector(WIND, -h).multiplyScalar(decay).addScaledVector(WIND, h);
        q.copy(p);
        // flutter across the flow, stronger toward the free end
        tmp.subVectors(p, this.p[i - 1]).normalize();
        side.crossVectors(tmp, up);
        const k = (i / N) * flutter * 0.6;
        d.addScaledVector(side, Math.sin(time * freq - i * 0.7) * k * h * h);
        d.addScaledVector(up, (Math.cos(time * freq * 0.8 - i * 0.5) * k * 0.5 - 2.5) * h * h);
        p.add(d);
      }
      for (let i = 1; i < N; i++) {
        const p = this.p[i];
        d.subVectors(p, this.p[i - 1]);
        const len = d.length() || 1e-6;
        tmp.copy(p);
        p.copy(this.p[i - 1]).addScaledVector(d, RIBBON_SEG / len);
        // most of the correction is not turned into velocity (stable)
        this.prev[i].add(tmp.subVectors(p, tmp).multiplyScalar(0.9));
      }
    }
    this.anchor.copy(anchor);
    this._build(time, up, speed);
  }

  // Strip geometry, plus a travelling wave that is purely visual (so the
  // silk ripples the same at any frame rate).
  _build(time, up, speed) {
    const N = RIBBON_NODES, P = this.position.array, Nn = this.normal.array;
    const [dir, side, nrm] = this._t;
    for (let i = 0; i < N; i++) {
      dir.subVectors(this.p[Math.min(i + 1, N - 1)], this.p[Math.max(i - 1, 0)]).normalize();
      side.crossVectors(dir, up);
      if (side.lengthSq() < 1e-8) side.set(1, 0, 0);
      side.normalize();
      // twist along the length
      const tw = Math.sin(time * 4.0 - i * 0.55) * 0.6 * (i / N);
      nrm.crossVectors(dir, side);
      side.multiplyScalar(Math.cos(tw)).addScaledVector(nrm, Math.sin(tw));
      nrm.crossVectors(dir, side).normalize();
      const w = RIBBON_WIDTH * (1 - 0.35 * (i / N)) * 0.5;
      const amp = (i / N) ** 1.3 * (0.25 + Math.min(speed, 250) / 250 * 0.45);
      const wave = Math.sin(time * (6 + Math.min(speed, 300) * 0.02) - i * 0.62) * amp;
      const p = this._t[3].copy(this.p[i]).addScaledVector(nrm, wave);
      P[i * 6] = p.x - side.x * w; P[i * 6 + 1] = p.y - side.y * w; P[i * 6 + 2] = p.z - side.z * w;
      P[i * 6 + 3] = p.x + side.x * w; P[i * 6 + 4] = p.y + side.y * w; P[i * 6 + 5] = p.z + side.z * w;
      for (let k = 0; k < 2; k++) { Nn[i * 6 + k * 3] = nrm.x; Nn[i * 6 + k * 3 + 1] = nrm.y; Nn[i * 6 + k * 3 + 2] = nrm.z; }
    }
    this.position.needsUpdate = true;
    this.normal.needsUpdate = true;
  }
}
