// Vân Châu: a thick sea of clouds made of stacked noise layers.
import * as THREE from 'three';
import { CLOUD_SEA } from './constants.js';
import { shared, GLSL_HEIGHT } from './shared.js';

const VERT = /* glsl */ `
#include <common>
#include <fog_pars_vertex>
varying vec3 vWorld;
void main() {
  vec3 transformed = position;
  vec4 wp = modelMatrix * vec4(transformed, 1.0);
  vWorld = wp.xyz;
  vec4 mvPosition = viewMatrix * wp;
  gl_Position = projectionMatrix * mvPosition;
  #include <fog_vertex>
}
`;

const FRAG = /* glsl */ `
#include <common>
#include <fog_pars_fragment>
${GLSL_HEIGHT}
uniform sampler2D uNoise;
uniform sampler2D uRegionMap;
uniform float uWorldSize;
uniform float uTime;
uniform float uLayer;      // 0..1 bottom→top
uniform vec3 uSunDir;
uniform vec3 uSunColor;
uniform vec3 uAmbient;
uniform vec3 uHorizon;
varying vec3 vWorld;
void main() {
  vec2 xz = vWorld.xz;
  float n1 = texture2D(uNoise, xz / 2600.0 + uTime * vec2(0.0016, 0.0009)).g;
  float n2 = texture2D(uNoise, xz / 780.0 - uTime * vec2(0.0021, 0.0012)).r;
  float n3 = texture2D(uNoise, xz / 210.0 + uTime * vec2(0.004, -0.002)).b;
  float dens = n1 * 0.55 + n2 * 0.33 + n3 * 0.12;
  vec2 toSun = normalize(uSunDir.xz + vec2(1e-4)) * 160.0;
  vec2 xs = xz + toSun;
  float densS = texture2D(uNoise, xs / 2600.0 + uTime * vec2(0.0016, 0.0009)).g * 0.55
              + texture2D(uNoise, xs / 780.0 - uTime * vec2(0.0021, 0.0012)).r * 0.33
              + texture2D(uNoise, xs / 210.0 + uTime * vec2(0.004, -0.002)).b * 0.12;
  float mask = texture2D(uRegionMap, (xz + uWorldHalf) / uWorldSize).y;
  mask = smoothstep(0.25, 0.75, mask + (n2 - 0.5) * 0.5);
  float thr = mix(0.18, 0.62, uLayer);
  float soft = 0.14 + clamp(distance(cameraPosition, vWorld) / 9000.0, 0.0, 1.0) * 0.35;
  float a = smoothstep(thr - soft * 0.3, thr + soft, dens * mask + mask * 0.12);
  // thin out where peaks pierce the layer
  float th = lwHeight(xz);
  a *= 1.0 - smoothstep(-90.0, 15.0, th - vWorld.y);
  if (a < 0.01) discard;
  float below = step(cameraPosition.y, vWorld.y);
  float sunUp = clamp(uSunDir.y * 2.5 + 0.2, 0.0, 1.0);
  float facing = clamp(0.5 + (dens - densS) * 5.0, 0.0, 1.0);
  float height = clamp((dens - thr) * 3.0, 0.0, 1.0);
  float light = facing * mix(0.45, 1.0, uLayer) * (0.6 + 0.4 * height);
  vec3 col = uAmbient * (0.75 + 0.55 * uLayer + 0.3 * height) + uHorizon * 0.12
           + uSunColor * 0.27 * sunUp * light;
  col *= mix(1.0, 0.6, below);
  gl_FragColor = vec4(col, a * 0.92);
  #include <fog_fragment>
}
`;

export class CloudSea {
  constructor(scene) {
    this.layers = [];
    this.group = new THREE.Group();
    const geo = new THREE.PlaneGeometry(CLOUD_SEA.size, CLOUD_SEA.size, 1, 1).rotateX(-Math.PI / 2);
    const N = 5;
    for (let i = 0; i < N; i++) {
      const t = i / (N - 1);
      const mat = new THREE.ShaderMaterial({
        uniforms: THREE.UniformsUtils.merge([THREE.UniformsLib.fog]),
        vertexShader: VERT,
        fragmentShader: FRAG,
        transparent: true,
        depthWrite: false,
        side: THREE.DoubleSide,
        fog: true,
      });
      Object.assign(mat.uniforms, {
        uHeightMap: shared.uHeightMap, uHRes: shared.uHRes, uHStep: shared.uHStep,
        uWorldHalf: shared.uWorldHalf, uWorldSize: shared.uWorldSize, uNoise: shared.uNoise,
        uRegionMap: shared.uRegionMap, uTime: shared.uTime, uSunDir: shared.uSunDir,
        uSunColor: shared.uSunColor, uAmbient: shared.uAmbient, uHorizon: shared.uHorizon,
        uLayer: { value: t },
      });
      const mesh = new THREE.Mesh(geo, mat);
      mesh.position.set(CLOUD_SEA.center[0], CLOUD_SEA.y - CLOUD_SEA.thickness / 2 + t * CLOUD_SEA.thickness, CLOUD_SEA.center[1]);
      mesh.frustumCulled = false;
      this.layers.push(mesh);
      this.group.add(mesh);
    }
    scene.add(this.group);
  }

  // Back-to-front draw order for the stacked layers.
  update(camera, heightData) {
    const above = camera.position.y > CLOUD_SEA.y;
    this.layers.forEach((m, i) => { m.renderOrder = 5 + (above ? i : this.layers.length - i); });
  }

  // 0..1 when the camera is inside the cloud sea.
  immersionAt(p, heightData) {
    const w = heightData.regionAt(p.x, p.z)[1];
    if (w < 0.3) return 0;
    const half = CLOUD_SEA.thickness / 2 + 25;
    const d = Math.abs(p.y - CLOUD_SEA.y);
    return d > half ? 0 : (1 - d / half) * Math.min(1, (w - 0.3) * 2.5);
  }
}
