// Exponential height fog for every material (built-in and custom).
// THREE.Fog only feeds near/far/color to shaders, so the extra parameters are
// packed: near = density at sea level (1/m), far = floor(viewEnd/100) + falloff*100.
import * as THREE from 'three';

THREE.ShaderChunk.fog_pars_vertex = /* glsl */ `
#ifdef USE_FOG
  varying float vFogDepth;
  varying vec3 vFogWorldPos;
#endif
`;

THREE.ShaderChunk.fog_vertex = /* glsl */ `
#ifdef USE_FOG
  vFogDepth = - mvPosition.z;
  vec4 lwFogWP = vec4( transformed, 1.0 );
  #ifdef USE_BATCHING
    lwFogWP = batchingMatrix * lwFogWP;
  #endif
  #ifdef USE_INSTANCING
    lwFogWP = instanceMatrix * lwFogWP;
  #endif
  vFogWorldPos = ( modelMatrix * lwFogWP ).xyz;
#endif
`;

THREE.ShaderChunk.fog_pars_fragment = /* glsl */ `
#ifdef USE_FOG
  uniform vec3 fogColor;
  uniform float fogNear;
  uniform float fogFar;
  varying float vFogDepth;
  varying vec3 vFogWorldPos;
  float lwFogFactor( vec3 worldPos ) {
    vec3 ray = worldPos - cameraPosition;
    float dist = length( ray );
    float falloff = fract( fogFar ) * 0.01;
    float viewEnd = floor( fogFar ) * 100.0;
    float t = falloff * ray.y;
    float integ = abs( t ) > 1e-4 ? ( 1.0 - exp( - t ) ) / t : 1.0 - 0.5 * t;
    float amount = fogNear * exp( - falloff * max( cameraPosition.y, - 100.0 ) ) * dist * integ;
    float f = 1.0 - exp( - max( amount, 0.0 ) );
    return max( f, smoothstep( viewEnd * 0.6, viewEnd, dist ) );
  }
#endif
`;

THREE.ShaderChunk.fog_fragment = /* glsl */ `
#ifdef USE_FOG
  gl_FragColor.rgb = mix( gl_FragColor.rgb, fogColor, lwFogFactor( vFogWorldPos ) );
#endif
`;

export class HeightFog extends THREE.Fog {
  constructor() {
    super(0xffffff, 0, 1);
    this.density = 2e-4;
    this.falloff = 1 / 900;
    this.viewEnd = 7000;
    this.sync();
  }
  sync() {
    this.near = this.density;
    this.far = Math.max(1, Math.round(this.viewEnd / 100)) + Math.min(0.999, Math.max(0, this.falloff * 100));
  }
}
