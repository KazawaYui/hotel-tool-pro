// WebGL 2 renderer + HDR post chain (bloom → tone mapping / sRGB output).
import * as THREE from 'three';
import { EffectComposer } from 'three/examples/jsm/postprocessing/EffectComposer.js';
import { RenderPass } from 'three/examples/jsm/postprocessing/RenderPass.js';
import { UnrealBloomPass } from 'three/examples/jsm/postprocessing/UnrealBloomPass.js';
import { OutputPass } from 'three/examples/jsm/postprocessing/OutputPass.js';

export function hasWebGL2() {
  try {
    const c = document.createElement('canvas');
    return !!c.getContext('webgl2');
  } catch {
    return false;
  }
}

export class Renderer {
  constructor(canvas) {
    this.renderer = new THREE.WebGLRenderer({ canvas, antialias: false, powerPreference: 'high-performance', stencil: false });
    if (!this.renderer.capabilities.isWebGL2) throw new Error('WebGL2 required');
    const r = this.renderer;
    r.outputColorSpace = THREE.SRGBColorSpace;
    r.toneMapping = THREE.ACESFilmicToneMapping;
    r.toneMappingExposure = 0.92;
    r.shadowMap.enabled = true;
    r.shadowMap.type = THREE.PCFShadowMap;
    this.composer = null;
    this.bloom = null;
    this.view = null; // another scene to show instead (hangar)
    this.size = new THREE.Vector2();
  }

  configure(quality, scene, camera) {
    const r = this.renderer;
    this._scene = scene;
    this._camera = camera;
    r.setPixelRatio(quality.pixelRatio);
    r.setSize(window.innerWidth, window.innerHeight, false);
    this.composer?.dispose();
    const rt = new THREE.WebGLRenderTarget(1, 1, { type: THREE.HalfFloatType, samples: quality.msaa });
    this.composer = new EffectComposer(r, rt);
    this.composer.setPixelRatio(quality.pixelRatio);
    this.composer.setSize(window.innerWidth, window.innerHeight);
    this.renderPass = new RenderPass(this.view?.scene ?? scene, this.view?.camera ?? camera);
    this.composer.addPass(this.renderPass);
    this.bloom = new UnrealBloomPass(new THREE.Vector2(window.innerWidth / 2, window.innerHeight / 2), 0.6, 0.45, 1.15);
    this.bloom.enabled = quality.bloom;
    this.composer.addPass(this.bloom);
    this.composer.addPass(new OutputPass());
  }

  // Render another scene through the same post chain (the hangar); null = back.
  setView(scene = null, camera = null) {
    this.view = scene ? { scene, camera } : null;
    if (this.renderPass) {
      this.renderPass.scene = scene ?? this._scene;
      this.renderPass.camera = camera ?? this._camera;
    }
  }

  resize(camera) {
    const w = window.innerWidth, h = window.innerHeight;
    camera.aspect = w / h;
    camera.updateProjectionMatrix();
    this.renderer.setSize(w, h, false);
    this.composer?.setSize(w, h);
  }

  render() { this.composer.render(); }
}
