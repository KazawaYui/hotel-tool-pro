// Sea / lake surface at y = 0 with sky reflection, sun glint and shore foam.
import * as THREE from 'three';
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
uniform vec3 uSunDir;
uniform vec3 uSunColor;
uniform vec3 uZenith;
uniform vec3 uHorizon;
uniform vec3 uAmbient;
uniform float uStorm;
varying vec3 vWorld;
void main() {
  vec2 xz = vWorld.xz;
  vec4 a = texture2D(uNoise, xz / 140.0 + uTime * vec2(0.006, 0.004));
  vec4 b = texture2D(uNoise, xz / 47.0 - uTime * vec2(0.009, 0.013));
  vec4 rw = texture2D(uRegionMap, (xz + uWorldHalf) / uWorldSize);
  float rough = 0.12 + 0.25 * rw.z;
  vec3 N = normalize(vec3((a.r - 0.5 + b.g - 0.5) * rough, 1.0, (a.g - 0.5 + b.r - 0.5) * rough));
  vec3 V = normalize(cameraPosition - vWorld);
  float fres = 0.02 + 0.98 * pow(1.0 - max(dot(N, V), 0.0), 5.0);
  vec3 R = reflect(-V, N);
  vec3 sky = mix(uHorizon, uZenith, clamp(R.y * 1.6, 0.0, 1.0));
  float th = lwHeight(xz);
  float depth = max(0.0, -th);
  vec3 deep = mix(vec3(0.010, 0.040, 0.065), vec3(0.012, 0.018, 0.022), rw.z);
  vec3 shallow = mix(vec3(0.05, 0.22, 0.22), vec3(0.04, 0.06, 0.05), rw.z);
  vec3 body = mix(shallow, deep, smoothstep(0.0, 28.0, depth)) * (0.35 + 1.4 * uAmbient);
  vec3 col = mix(body, sky, fres);
  float spec = pow(max(dot(R, uSunDir), 0.0), 220.0);
  col += uSunColor * spec * 2.5 * (1.0 - uStorm);
  float foam = smoothstep(2.2, 0.0, depth) * smoothstep(0.35, 0.75, a.b + b.a * 0.5);
  col = mix(col, vec3(0.8, 0.85, 0.88) * (0.3 + uAmbient), foam * 0.7);
  float alpha = smoothstep(0.0, 0.9, depth + 0.3);
  gl_FragColor = vec4(col, alpha);
  #include <fog_fragment>
}
`;

export class Water {
  constructor(scene) {
    const mat = new THREE.ShaderMaterial({
      uniforms: THREE.UniformsUtils.merge([THREE.UniformsLib.fog]),
      vertexShader: VERT,
      fragmentShader: FRAG,
      transparent: true,
      fog: true,
    });
    Object.assign(mat.uniforms, {
      uHeightMap: shared.uHeightMap, uHRes: shared.uHRes, uHStep: shared.uHStep,
      uWorldHalf: shared.uWorldHalf, uWorldSize: shared.uWorldSize,
      uNoise: shared.uNoise, uRegionMap: shared.uRegionMap, uTime: shared.uTime,
      uSunDir: shared.uSunDir, uSunColor: shared.uSunColor, uZenith: shared.uZenith,
      uHorizon: shared.uHorizon, uAmbient: shared.uAmbient, uStorm: shared.uStorm,
    });
    const geo = new THREE.PlaneGeometry(90000, 90000, 1, 1).rotateX(-Math.PI / 2);
    this.mesh = new THREE.Mesh(geo, mat);
    this.mesh.renderOrder = 1;
    this.mesh.frustumCulled = false;
    scene.add(this.mesh);
  }
}
