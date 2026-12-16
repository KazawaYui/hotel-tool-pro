// Top-level game object: owns renderer, scene, world and the main loop.
import * as THREE from 'three';
import { Renderer } from './renderer.js';
import { Events } from './events.js';
import { resolveQuality } from './quality.js';
import { loadSettings, saveSettings } from './settings.js';
import { World } from '../world/World.js';
import { SpectatorCamera } from '../camera/SpectatorCamera.js';
import { InfoOverlay } from '../ui/InfoOverlay.js';
import { setLang } from '../ui/i18n.js';

export class Game {
  constructor(canvas) {
    this.canvas = canvas;
    this.settings = loadSettings();
    const params = new URLSearchParams(location.search);
    if (params.get('q')) this.settings.quality = params.get('q');
    if (params.get('lang')) this.settings.lang = params.get('lang');
    this.params = params;
    setLang(this.settings.lang);
    this.events = new Events();
    this.quality = resolveQuality(this.settings.quality);
    this.renderer = new Renderer(canvas);
    this.scene = new THREE.Scene();
    this.camera = new THREE.PerspectiveCamera(62, window.innerWidth / window.innerHeight, 1, 20000);
    this._last = 0;
    this.focus = new THREE.Vector3();
    this._lastPos = new THREE.Vector3();
    this.speed = 0;
  }

  async init(onProgress) {
    this.world = new World(this.scene, this.events);
    await this.world.init(this.quality.heightRes, onProgress);
    this.spectator = new SpectatorCamera(this.camera, this.canvas, this.world);
    this.spectator.gotoAirport(3);
    if (this.params.get('t')) this.world.sky.timeOfDay = Number(this.params.get('t'));
    const spawn = this.params.get('spawn');
    if (spawn === 'gate') this.spectator.gotoGate();
    else if (spawn === 'overview') this.spectator.gotoOverview();
    else if (spawn && /^[1-4]$/.test(spawn)) this.spectator.gotoAirport(Number(spawn) - 1);
    const cam = this.params.get('cam');
    if (cam) {
      const [x, y, z, yaw = 0, pitch = 0] = cam.split(',').map(Number);
      if ([x, y, z, yaw, pitch].some((v) => !Number.isFinite(v))) throw new Error(`Bad ?cam=${cam}`);
      this.camera.position.set(x, y, z);
      this.spectator.yaw = (yaw * Math.PI) / 180;
      this.spectator.pitch = (pitch * Math.PI) / 180;
    }
    this.overlay = new InfoOverlay(document.getElementById('overlay'));
    if (this.params.get('ui') === '0') this.overlay.root.hidden = true;
    this.applyQuality();
    onProgress?.(1, 'shaders');
    this.spectator.update(0);
    this.camera.updateMatrixWorld();
    this.world.update(0.016, this.camera, this.camera.position);
    await this.renderer.renderer.compileAsync(this.scene, this.camera);
    window.addEventListener('resize', () => this.renderer.resize(this.camera));
  }

  applyQuality() {
    const q = this.quality;
    this.camera.far = q.viewDistance * 1.25 + 2000;
    this.camera.updateProjectionMatrix();
    this.renderer.configure(q, this.scene, this.camera);
    this.world.applyQuality(q);
  }

  setQuality(name) {
    this.settings.quality = name;
    saveSettings(this.settings);
    this.quality = resolveQuality(name);
    this.applyQuality();
  }

  setLanguage(lang) {
    this.settings.lang = lang;
    saveSettings(this.settings);
    setLang(lang);
  }

  start() {
    this._last = performance.now();
    this.renderer.renderer.info.autoReset = false;
    this.renderer.renderer.setAnimationLoop(() => this.frame());
  }

  frame() {
    const now = performance.now();
    const dt = Math.min((now - this._last) / 1000, 0.1);
    this._last = now;
    this.renderer.renderer.info.reset();
    this.spectator.update(dt);
    this.camera.updateMatrixWorld();
    const p = this.camera.position;
    this.speed = dt > 0 ? this._lastPos.distanceTo(p) / dt : 0;
    this._lastPos.copy(p);
    const dir = new THREE.Vector3();
    this.camera.getWorldDirection(dir);
    this.focus.copy(p).addScaledVector(dir, 60);
    this.world.update(dt, this.camera, this.focus);
    this.renderer.render();
    this.overlay.update(dt, {
      region: this.world.regionAt(p.x, p.z),
      position: p,
      speed: this.speed,
      timeOfDay: this.world.sky.timeOfDay,
      renderInfo: this.renderer.renderer.info.render,
      terrain: this.world.terrain.stats,
      trees: this.world.trees.instances,
    });
  }
}
