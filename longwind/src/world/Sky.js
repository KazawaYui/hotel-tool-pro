// Sky dome, day/night cycle, sun & moon lights, regional atmosphere.
import * as THREE from 'three';
import { shared } from './shared.js';
import { clamp, lerp, smoothstep, damp } from '../core/math.js';

// Palette keyed by sun height (sunDir.y). Linear-space colours.
const KEYS = [
  { s: -1.0, zen: [0.002, 0.004, 0.012], hor: [0.010, 0.016, 0.034], sun: [0.0, 0.0, 0.0], amb: 0.10 },
  { s: -0.18, zen: [0.006, 0.010, 0.030], hor: [0.020, 0.030, 0.065], sun: [0.0, 0.0, 0.0], amb: 0.12 },
  { s: -0.04, zen: [0.035, 0.050, 0.130], hor: [0.32, 0.17, 0.15], sun: [0.6, 0.25, 0.12], amb: 0.25 },
  { s: 0.06, zen: [0.10, 0.17, 0.38], hor: [0.95, 0.52, 0.27], sun: [1.0, 0.55, 0.28], amb: 0.45 },
  { s: 0.25, zen: [0.09, 0.25, 0.62], hor: [0.58, 0.66, 0.78], sun: [1.0, 0.86, 0.70], amb: 0.85 },
  { s: 1.0, zen: [0.06, 0.22, 0.62], hor: [0.52, 0.66, 0.86], sun: [1.0, 0.96, 0.90], amb: 1.0 },
];

function samplePalette(s) {
  let i = 0;
  while (i < KEYS.length - 2 && s > KEYS[i + 1].s) i++;
  const a = KEYS[i], b = KEYS[i + 1];
  const t = clamp((s - a.s) / (b.s - a.s), 0, 1);
  const mix3 = (u, v) => [lerp(u[0], v[0], t), lerp(u[1], v[1], t), lerp(u[2], v[2], t)];
  return { zen: mix3(a.zen, b.zen), hor: mix3(a.hor, b.hor), sun: mix3(a.sun, b.sun), amb: lerp(a.amb, b.amb, t) };
}

// Per-region atmosphere: [snow, cloud, thunder, green]
const REGION_ATMO = [
  { haze: [0.70, 0.78, 0.90], hazeMix: 0.16, density: 1.1, sun: 1.0, dark: 0 },
  { haze: [0.80, 0.85, 0.92], hazeMix: 0.12, density: 1.0, sun: 1.0, dark: 0 },
  { haze: [0.10, 0.12, 0.16], hazeMix: 0.78, density: 3.2, sun: 0.22, dark: 0.78 },
  { haze: [0.60, 0.74, 0.72], hazeMix: 0.1, density: 0.9, sun: 1.0, dark: 0 },
];

const SKY_VERT = /* glsl */ `
varying vec3 vDir;
void main() {
  vDir = position;
  vec4 p = projectionMatrix * modelViewMatrix * vec4(position, 1.0);
  gl_Position = p.xyww; // at far plane
}
`;

const SKY_FRAG = /* glsl */ `
uniform vec3 uZenith;
uniform vec3 uHorizon;
uniform vec3 uSunColor;
uniform vec3 uSunDirTrue;
uniform vec3 uMoonDir;
uniform float uNight;
uniform float uFlash;
uniform float uStorm;
varying vec3 vDir;
float hash(vec3 p) { p = fract(p * 0.3183099 + 0.1); p *= 17.0; return fract(p.x * p.y * p.z * (p.x + p.y + p.z)); }
void main() {
  vec3 d = normalize(vDir);
  float y = d.y;
  float up = clamp(y, 0.0, 1.0);
  vec3 col = mix(uHorizon, uZenith, pow(up, 0.38));
  if (y < 0.0) col = uHorizon * (1.0 - 0.25 * clamp(-y * 3.0, 0.0, 1.0));
  // sun glow and disc (kept off the horizon line so distant fog matches)
  float above = smoothstep(-0.02, 0.12, y);
  float sd = max(dot(d, uSunDirTrue), 0.0);
  float sunVis = (1.0 - uStorm * 0.9);
  col += uSunColor * (pow(sd, 6.0) * 0.18 + pow(sd, 90.0) * 0.6) * above * sunVis;
  col += uSunColor * smoothstep(0.99965, 0.99985, sd) * 18.0 * above * sunVis;
  // moon + stars
  float md = max(dot(d, uMoonDir), 0.0);
  col += vec3(0.75, 0.82, 1.0) * (smoothstep(0.99935, 0.9996, md) * 3.0 + pow(md, 40.0) * 0.05) * uNight * above;
  if (uNight > 0.01 && y > 0.0) {
    vec3 g = floor(d * 380.0);
    float s = hash(g);
    float star = step(0.9965, s) * (0.4 + 2.2 * fract(s * 91.7));
    col += vec3(star) * uNight * up * (1.0 - uStorm);
  }
  col += vec3(0.55, 0.62, 0.9) * uFlash * (0.4 + 0.6 * up);
  gl_FragColor = vec4(col, 1.0);
}
`;

export class Sky {
  constructor(scene, fog) {
    this.scene = scene;
    this.fog = fog;
    this.timeOfDay = 9.5; // hours
    this.dayLengthMin = 24; // real minutes for 24 h
    this.paused = false;
    this.viewEnd = 12000;
    this.flash = 0;
    this.immersion = 0; // 0..1 inside clouds
    this.atmo = { density: 1, sun: 1, dark: 0, hazeMix: 0, haze: [0, 0, 0] };
    this._regionW = [0, 0, 0, 0];

    this.uniforms = {
      uZenith: shared.uZenith,
      uHorizon: shared.uHorizon,
      uSunColor: { value: new THREE.Color() },
      uSunDirTrue: { value: new THREE.Vector3() },
      uMoonDir: { value: new THREE.Vector3() },
      uNight: shared.uNight,
      uFlash: shared.uFlash,
      uStorm: shared.uStorm,
    };
    const mat = new THREE.ShaderMaterial({
      uniforms: this.uniforms,
      vertexShader: SKY_VERT,
      fragmentShader: SKY_FRAG,
      side: THREE.BackSide,
      depthWrite: false,
      fog: false,
    });
    this.dome = new THREE.Mesh(new THREE.SphereGeometry(1, 48, 24), mat);
    this.dome.frustumCulled = false;
    this.dome.renderOrder = -1000;
    scene.add(this.dome);

    this.sun = new THREE.DirectionalLight(0xffffff, 3);
    this.sun.castShadow = true;
    this.sun.shadow.bias = -0.0004;
    this.sun.shadow.normalBias = 0.6;
    this.shadowRange = 160;
    this.setShadowMapSize(2048);
    scene.add(this.sun);
    scene.add(this.sun.target);

    this.hemi = new THREE.HemisphereLight(0xbcd4ff, 0x3a4a2a, 1.0);
    scene.add(this.hemi);
  }

  setShadowMapSize(size) {
    const s = this.sun.shadow;
    this.sun.castShadow = size > 0;
    if (size <= 0) return;
    s.mapSize.set(size, size);
    if (s.map) { s.map.dispose(); s.map = null; }
    const cam = s.camera;
    cam.left = -this.shadowRange; cam.right = this.shadowRange;
    cam.top = this.shadowRange; cam.bottom = -this.shadowRange;
    cam.near = 10; cam.far = 3000;
    cam.updateProjectionMatrix();
  }

  sunDirection(t, out) {
    const phi = ((t - 6) / 12) * Math.PI; // 0 at sunrise (east), PI at sunset (west)
    const tilt = 62 * (Math.PI / 180);
    return out.set(Math.cos(phi), Math.sin(phi) * Math.sin(tilt), Math.sin(phi) * Math.cos(tilt)).normalize();
  }

  update(dt, camera, focus, heightData) {
    if (!this.paused) this.timeOfDay = (this.timeOfDay + (dt * 24) / (this.dayLengthMin * 60)) % 24;

    // Regional atmosphere at the camera, smoothed.
    heightData.regionAt(camera.position.x, camera.position.z, this._regionW);
    const target = { density: 0, sun: 0, dark: 0, hazeMix: 0, haze: [0, 0, 0] };
    for (let i = 0; i < 4; i++) {
      const w = this._regionW[i], a = REGION_ATMO[i];
      target.density += a.density * w; target.sun += a.sun * w; target.dark += a.dark * w;
      target.hazeMix += a.hazeMix * w;
      for (let k = 0; k < 3; k++) target.haze[k] += a.haze[k] * w;
    }
    const k = damp(0.8, dt);
    const at = this.atmo;
    at.density = lerp(at.density, target.density, k);
    at.sun = lerp(at.sun, target.sun, k);
    at.dark = lerp(at.dark, target.dark, k);
    at.hazeMix = lerp(at.hazeMix, target.hazeMix, k);
    for (let i = 0; i < 3; i++) at.haze[i] = lerp(at.haze[i] || target.haze[i], target.haze[i], k);
    shared.uStorm.value = at.dark;

    const sunDir = this.sunDirection(this.timeOfDay, this.uniforms.uSunDirTrue.value);
    const moonDir = this.uniforms.uMoonDir.value.copy(sunDir).negate();
    moonDir.y = Math.abs(moonDir.y) * 0.8 + 0.15;
    moonDir.normalize();
    const pal = samplePalette(sunDir.y);
    const night = smoothstep(0.02, -0.15, sunDir.y);
    shared.uNight.value = night;

    // Horizon / zenith with regional haze + darkness.
    const daylight = smoothstep(-0.2, 0.25, sunDir.y);
    const hz = pal.hor.map((v, i) => lerp(v, at.haze[i] * (0.15 + 0.85 * daylight), at.hazeMix));
    const zn = pal.zen.map((v, i) => lerp(v, at.haze[i] * 0.6 * (0.1 + 0.9 * daylight), at.dark * 0.85));
    const fl = this.flash;
    shared.uFlash.value = fl;
    shared.uHorizon.value.setRGB(hz[0] + fl * 0.5, hz[1] + fl * 0.55, hz[2] + fl * 0.7);
    shared.uZenith.value.setRGB(zn[0], zn[1], zn[2]);

    // Key light: sun by day, moon by night.
    const sunI = 3.2 * at.sun * smoothstep(-0.03, 0.08, sunDir.y);
    const moonI = 0.35 * night * (1 - at.dark * 0.7);
    const useSun = sunDir.y > -0.03;
    const keyDir = useSun ? sunDir : moonDir;
    this.uniforms.uSunColor.value.setRGB(pal.sun[0], pal.sun[1], pal.sun[2]);
    if (useSun) {
      this.sun.color.setRGB(pal.sun[0], pal.sun[1], pal.sun[2]);
      this.sun.intensity = sunI;
    } else {
      this.sun.color.setRGB(0.55, 0.65, 1.0);
      this.sun.intensity = moonI;
    }
    shared.uSunDir.value.copy(keyDir);
    shared.uSunColor.value.copy(this.sun.color).multiplyScalar(this.sun.intensity);

    const amb = pal.amb * (1 - at.dark * 0.55) + fl * 2.5;
    this.hemi.color.setRGB(zn[0] * 1.2 + 0.30 * amb, zn[1] * 1.2 + 0.33 * amb, zn[2] * 1.0 + 0.38 * amb);
    this.hemi.groundColor.setRGB(0.09 * amb + 0.01, 0.10 * amb + 0.012, 0.08 * amb + 0.015);
    this.hemi.intensity = 0.45 + 0.85 * amb;
    shared.uAmbient.value.copy(this.hemi.color).multiplyScalar(this.hemi.intensity * 0.5);

    // Fog: horizon colour, density by region, immersion inside clouds.
    const fog = this.fog;
    fog.color.copy(shared.uHorizon.value);
    const base = 0.95e-4;
    fog.density = base * at.density * (1 + 40 * this.immersion);
    fog.falloff = (1 / 950) * (1 - 0.85 * this.immersion);
    if (this.immersion > 0) {
      const w = this.immersion * (0.4 + 0.6 * daylight);
      fog.color.lerp(new THREE.Color(0.8 * w + hz[0] * (1 - w), 0.82 * w + hz[1] * (1 - w), 0.86 * w + hz[2] * (1 - w)), this.immersion);
    }
    fog.viewEnd = this.viewEnd;
    fog.sync();

    // Dome follows the camera.
    this.dome.position.copy(camera.position);
    this.dome.scale.setScalar(camera.far * 0.9);

    // Shadow camera follows the focus point, snapped to texels.
    const r = this.shadowRange;
    const L = this.sun.shadow.camera;
    this.sun.target.position.copy(focus);
    this.sun.position.copy(focus).addScaledVector(keyDir, 1500);
    if (this.sun.shadow.mapSize.x > 0) {
      const texel = (2 * r) / this.sun.shadow.mapSize.x;
      // snap the target in light space to reduce shimmering
      const m = new THREE.Matrix4().lookAt(this.sun.position, this.sun.target.position, L.up);
      const inv = m.clone().invert();
      const t = this.sun.target.position.clone().applyMatrix4(inv);
      t.x = Math.round(t.x / texel) * texel;
      t.y = Math.round(t.y / texel) * texel;
      t.applyMatrix4(m);
      const delta = t.sub(this.sun.target.position);
      this.sun.target.position.add(delta);
      this.sun.position.add(delta);
    }
  }
}
