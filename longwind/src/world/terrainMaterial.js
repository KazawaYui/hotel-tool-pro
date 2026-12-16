// Terrain material: MeshLambertMaterial patched to displace a flat grid by the
// heightmap (vertex) and splat-colour by region / slope / altitude (fragment).
// Keeps built-in lighting, shadows and the global height fog.
import * as THREE from 'three';
import { shared, GLSL_HEIGHT } from './shared.js';

const VERT_PARS = /* glsl */ `
${GLSL_HEIGHT}
attribute float skirt;
uniform float uSkirt;
varying vec3 vTWorld;
`;

const FRAG_PARS = /* glsl */ `
uniform sampler2D uNormalMap;
uniform sampler2D uRegionMap;
uniform sampler2D uNoise;
uniform float uHRes;
uniform float uHStep;
uniform float uWorldHalf;
uniform float uWorldSize;
uniform float uStorm;
varying vec3 vTWorld;
`;

const COLOR = /* glsl */ `
  vec2 nUv = ((vTWorld.xz + uWorldHalf) / uHStep + 0.5) / uHRes;
  vec4 nm = texture2D(uNormalMap, nUv);
  vec3 terrN = normalize(nm.xyz * 2.0 - 1.0);
  float forest = nm.a;
  vec4 rw = texture2D(uRegionMap, (vTWorld.xz + uWorldHalf) / uWorldSize);
  rw /= max(1e-3, rw.x + rw.y + rw.z + rw.w);
  vec4 nz1 = texture2D(uNoise, vTWorld.xz / 70.0);
  vec4 nz2 = texture2D(uNoise, vTWorld.xz / 900.0);
  vec4 nz3 = texture2D(uNoise, vTWorld.xz / 9.0);
  // micro-normal detail
  terrN = normalize(terrN + vec3(nz3.r - 0.5, 0.0, nz3.g - 0.5) * 0.35 + vec3(nz1.b - 0.5, 0.0, nz1.a - 0.5) * 0.3);
  float h = vTWorld.y;
  float slope = 1.0 - terrN.y;
  float n1 = nz1.r, n2 = nz2.g;

  vec3 grass = rw.x * vec3(0.24, 0.27, 0.22) + rw.y * vec3(0.16, 0.32, 0.08)
             + rw.z * vec3(0.075, 0.10, 0.065) + rw.w * vec3(0.10, 0.26, 0.045);
  grass *= (0.78 + 0.44 * n2) * (0.88 + 0.24 * nz3.b);
  vec3 forestC = rw.x * vec3(0.09, 0.13, 0.10) + rw.y * vec3(0.06, 0.17, 0.06)
               + rw.z * vec3(0.04, 0.07, 0.045) + rw.w * vec3(0.045, 0.14, 0.04);
  forestC *= 0.85 + 0.3 * n1;
  vec3 rock = rw.x * vec3(0.34, 0.35, 0.38) + rw.y * vec3(0.50, 0.46, 0.39)
            + rw.z * vec3(0.10, 0.10, 0.115) + rw.w * vec3(0.40, 0.38, 0.32);
  rock *= 0.8 + 0.2 * sin(h * 0.12 + n2 * 7.0) + 0.15 * (nz3.r - 0.5);

  vec3 c = grass;
  c = mix(c, forestC, forest * 0.9);
  float rockA = smoothstep(0.3, 0.5, slope + (n1 - 0.5) * 0.18);
  c = mix(c, rock, rockA);
  float snowLine = mix(1180.0, 90.0, smoothstep(0.35, 0.8, rw.x));
  float snowA = smoothstep(snowLine - 50.0, snowLine + 80.0, h + (n2 - 0.5) * 220.0)
              * smoothstep(0.55, 0.32, slope + (n1 - 0.5) * 0.2);
  snowA = max(snowA, rw.x * smoothstep(0.62, 0.4, slope) * smoothstep(60.0, 160.0, h) * (1.0 - forest * 0.55));
  c = mix(c, vec3(0.70, 0.74, 0.80) * (0.9 + 0.1 * nz3.g) * (0.92 + 0.16 * n2), snowA);
  float sandA = smoothstep(7.0, 1.5, h + (n1 - 0.5) * 5.0) * (1.0 - rw.x);
  c = mix(c, mix(vec3(0.62, 0.57, 0.43), vec3(0.13, 0.12, 0.10), rw.z), sandA);
  c *= mix(1.0, 0.55, smoothstep(0.0, -12.0, h));
  diffuseColor.rgb = c;
`;

const NORMAL = /* glsl */ `
  float faceDirection = gl_FrontFacing ? 1.0 : -1.0;
  vec3 normal = normalize((viewMatrix * vec4(terrN, 0.0)).xyz);
  vec3 nonPerturbedNormal = normal;
`;

export function createTerrainMaterial() {
  const mat = new THREE.MeshLambertMaterial({ color: 0xffffff });
  const uSkirt = { value: 20 };
  mat.onBeforeCompile = (shader) => {
    Object.assign(shader.uniforms, {
      uHeightMap: shared.uHeightMap,
      uHRes: shared.uHRes,
      uHStep: shared.uHStep,
      uWorldHalf: shared.uWorldHalf,
      uWorldSize: shared.uWorldSize,
      uNormalMap: shared.uNormalMap,
      uRegionMap: shared.uRegionMap,
      uNoise: shared.uNoise,
      uStorm: shared.uStorm,
      uSkirt,
    });
    shader.vertexShader = shader.vertexShader
      .replace('#include <common>', `#include <common>\n${VERT_PARS}`)
      .replace('#include <beginnormal_vertex>', /* glsl */ `
        vec4 tWorld0 = modelMatrix * vec4(position, 1.0);
        float tH = lwHeight(tWorld0.xz);
        vec3 objectNormal = vec3(0.0, 1.0, 0.0);
        #ifdef USE_TANGENT
          vec3 objectTangent = vec3(1.0, 0.0, 0.0);
        #endif
      `)
      .replace('#include <begin_vertex>', /* glsl */ `
        vec3 transformed = vec3(position.x, tH - skirt * (uSkirt + modelMatrix[0][0] * 0.02), position.z);
        vTWorld = vec3(tWorld0.x, transformed.y, tWorld0.z);
      `);
    shader.fragmentShader = shader.fragmentShader
      .replace('#include <common>', `#include <common>\n${FRAG_PARS}`)
      .replace('#include <color_fragment>', COLOR)
      .replace('#include <normal_fragment_begin>', NORMAL);
  };
  mat.customProgramCacheKey = () => 'lw-terrain-v2';
  return mat;
}
