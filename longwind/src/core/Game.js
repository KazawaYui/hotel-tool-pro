// Top-level game object: owns renderer, scene, world, the mech and the loop.
import * as THREE from 'three';
import { Renderer } from './renderer.js';
import { Events } from './events.js';
import { resolveQuality } from './quality.js';
import { loadSettings, saveSettings } from './settings.js';
import { headingOf } from './math.js';
import { World } from '../world/World.js';
import { AIRPORTS, GATE, airportToWorld } from '../world/constants.js';
import { SpectatorCamera } from '../camera/SpectatorCamera.js';
import { ChaseCamera } from '../camera/ChaseCamera.js';
import { loadMechModels } from '../mech/MechModels.js';
import { Mech, MechEnvironment } from '../mech/Mech.js';
import { MODES } from '../flight/modes.js';
import { FlightModel } from '../flight/FlightModel.js';
import { Autopilot } from '../flight/Autopilot.js';
import { Controls } from '../flight/Controls.js';
import { Hud } from '../ui/Hud.js';
import { SettingsPanel } from '../ui/SettingsPanel.js';
import { TouchControls, wantsTouch } from '../ui/TouchControls.js';
import { pickNextLandmark, bearingDeg } from '../world/landmarks.js';
import { loadHangar, saveHangar, applyToMech, sanitize } from '../hangar/config.js';
import { setLang, t } from '../ui/i18n.js';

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
    this.freeCam = false;
    this.paused = false;
    this.landmark = null;
    this._lmTimer = 0;
    this._camDir = new THREE.Vector3();
    this.hangar = null; // created the first time the hangar opens
    this.hangarOpen = false;
    // dev: run the simulation N times per frame (?timescale=4)
    this.timeScale = Math.min(Math.max(Math.round(Number(params.get('timescale')) || 1), 1), 8);
  }

  async init(onProgress) {
    const p = this.params;
    this.world = new World(this.scene, this.events);
    await this.world.init(this.quality.heightRes, (v, stage) => onProgress?.(v * 0.94, stage));
    onProgress?.(0.95, 'mech');
    const models = (this.models = await loadMechModels());
    this.mech = new Mech(this.scene, models);
    this.hangarConfig = loadHangar();
    applyToMech(this.mech, this.hangarConfig);
    this.env = new MechEnvironment(this.renderer.renderer);
    this.flight = new FlightModel(this.world, this.events);
    this.flight.setGroundOffsets(this.mech.groundOffsets);
    this.autopilot = new Autopilot(this.world, this.events);
    this.controls = new Controls(this.canvas, this.settings);
    this.chase = new ChaseCamera(this.camera, this.world);
    this.spectator = new SpectatorCamera(this.camera, this.canvas, this.world);
    this.spectator.enabled = false;
    this.controls.invertY = !!this.settings.invertY;
    this.hud = new Hud(document.getElementById('overlay'), {
      onSettings: () => this.settingsPanel.toggle(),
      onHangar: () => this.openHangar(),
    });
    this.hud.setStats(this.settings.showStats !== false);
    if (p.get('ui') === '0') this.hud.root.hidden = true;
    this.settingsPanel = new SettingsPanel(this);
    window.addEventListener('keydown', (e) => {
      // Esc while the pointer is locked only releases it (browser rule)
      if (e.code !== 'Escape' || e.repeat) return;
      if (this.hangarOpen) this.hangarPanel.cancel();
      else if (!this._hangarLoading) this.settingsPanel.toggle();
    });
    this._setupTouch();
    this._wireEvents();

    if (p.get('t')) this.world.sky.timeOfDay = Number(p.get('t'));
    // start in the form chosen in the hangar unless ?mode= says otherwise
    const mode = MODES.includes(p.get('mode')) ? p.get('mode') : this.hangarConfig.form;
    const spawn = p.get('spawn');
    if (spawn === 'gate') this.spawnGate(mode);
    else if (spawn === 'overview') this.spawnOverview(mode);
    else this.spawnAtAirport(spawn && /^[1-4]$/.test(spawn) ? Number(spawn) - 1 : 3, mode);
    if (p.get('cam') === 'cockpit' || p.get('cam') === 'far' || p.get('cam') === 'orbit') {
      while (this.chase.mode !== p.get('cam')) this.chase.cycle();
    }

    // ?free=1 or ?cam=x,y,z,yaw,pitch: free spectator camera (debug / photos)
    const cam = p.get('cam');
    if (p.get('free') === '1' || (cam && cam.includes(','))) {
      this.setFreeCam(true);
      this.spectator.gotoAirport(3);
      if (spawn === 'gate') this.spectator.gotoGate();
      else if (spawn === 'overview') this.spectator.gotoOverview();
      else if (spawn && /^[1-4]$/.test(spawn)) this.spectator.gotoAirport(Number(spawn) - 1);
      if (cam && cam.includes(',')) {
        const [x, y, z, yaw = 0, pitch = 0] = cam.split(',').map(Number);
        if ([x, y, z, yaw, pitch].some((v) => !Number.isFinite(v))) throw new Error(`Bad ?cam=${cam}`);
        this.camera.position.set(x, y, z);
        this.spectator.yaw = (yaw * Math.PI) / 180;
        this.spectator.pitch = (pitch * Math.PI) / 180;
      }
    }

    this.applyQuality();
    onProgress?.(1, 'shaders');
    this._step(0.016);
    const tex = this.env.update(10);
    if (tex) this.mech.setEnvMap(tex);
    this.mech.setCompileVisibility(true);
    await this.renderer.renderer.compileAsync(this.scene, this.camera);
    this.mech.setCompileVisibility(false);
    window.addEventListener('resize', () => {
      this.renderer.resize(this.camera);
      if (this.hangarOpen) this._layoutHangar();
    });
    if (p.get('hangar') === '1') await this.openHangar();
  }

  // ---- hangar (stage 4) ----
  async openHangar() {
    if (this.hangarOpen || this._hangarLoading) return;
    this.settingsPanel.hide();
    this.setPaused(true);
    if (!this.hangar) {
      this._hangarLoading = true;
      this.hud.toast(t('hangar.loading'), 4000);
      try {
        const [{ Hangar }, { HangarPanel }] = await Promise.all([import('../hangar/Hangar.js'), import('../hangar/HangarPanel.js')]);
        this.hangar = new Hangar(this.renderer.renderer, this.models);
        this.hangarPanel = new HangarPanel({
          onPreview: (cfg) => this.hangar.preview(cfg),
          onCancel: () => this.closeHangar(),
          onAssemble: (cfg) => this._assemble(cfg),
        });
        await this.hangar.prepare();
      } catch (err) {
        console.error(err);
        this.hangar = null;
        this._hangarLoading = false;
        this.setPaused(false);
        this.hud.toast(t('hangar.failed'), 3000);
        return;
      }
      this._hangarLoading = false;
      this.hud.hideToast();
    }
    this.hangarOpen = true;
    document.body.classList.add('in-hangar');
    this.hangar.key.castShadow = this.quality.shadowMap > 0;
    this.hangarPanel.show(this.hangarConfig);
    this._layoutHangar();
    this.hangar.show(this.hangarConfig);
    this.renderer.setView(this.hangar.scene, this.hangar.camera);
  }

  closeHangar() {
    if (!this.hangarOpen) return;
    this.hangarOpen = false;
    this.hangar.hide();
    this.hangarPanel.hide();
    this.renderer.setView();
    document.body.classList.remove('in-hangar');
    this.mech.resetEffects();
    this.chase.snap = true;
    this.setPaused(false);
  }

  // shift the picture into the part of the screen the panel leaves free
  _layoutHangar() {
    const w = window.innerWidth, h = window.innerHeight;
    const r = this.hangarPanel.panel?.getBoundingClientRect();
    let offX = 0, offY = 0;
    if (r && r.width > 0) {
      if (r.top > h * 0.25) offY = Math.max(0, (h - r.top) / 2); // panel along the bottom
      else offX = Math.max(0, (w - r.left) / 2); // panel on the right
    }
    this.hangar.resize(w, h, offX, offY);
  }

  async _assemble(cfg) {
    await this.hangar.assemble();
    this.hangarConfig = sanitize(cfg);
    saveHangar(this.hangarConfig);
    applyToMech(this.mech, this.hangarConfig);
    this.closeHangar();
    const f = this.flight;
    if (this.hangarConfig.form !== (f.morph ? f.morph.to : f.mode)) f.requestTransform(this.hangarConfig.form);
    this.hud.toast(t('msg.assembled'), 2200);
  }

  _wireEvents() {
    const ev = this.events, toast = (k, v, ms) => this.hud.toast(t(k, v), ms);
    ev.on('transform', ({ to }) => toast('msg.transform', { mode: t(`mode.${to}`) }, 1600));
    ev.on('impact', ({ strength }) => this.chase.impact(strength * 0.8));
    ev.on('autopilot', ({ mode, reason, airport }) => {
      if (mode === 'cruise') toast('msg.cruiseOn');
      else if (mode === 'autoland' && reason === 'goaround') toast('msg.goaround');
      else if (mode === 'autoland') toast('msg.autoland', { airport: t(`region.${airport}`) });
      else if (reason === 'landed') toast('msg.landed');
      else if (reason === 'manual') toast('msg.manual');
      else if (reason === 'ground') toast('msg.needAir');
      else if (reason === 'alreadyLanded') toast('msg.alreadyLanded');
      else if (reason === 'off') toast('msg.apOff');
    });
  }

  // On-screen pad: on at start for touch screens, or at the first touch.
  _setupTouch() {
    const p = this.params;
    this.touch = new TouchControls(document.body, {
      onAction: (a) => (a === 'settings' ? this.settingsPanel.toggle() : this.controls.pressed.add(a)),
    });
    const enable = () => {
      if (this.touch.enabled) return;
      this.touch.enable();
      this.controls.touch = this.touch.state;
      this.hud.setTouch(true);
      if (p.get('ui') === '0' || this.freeCam) this.touch.setVisible(false);
    };
    if (wantsTouch(p)) enable();
    else if (p.get('touch') !== '0') {
      const first = (e) => {
        if (e.pointerType !== 'touch') return;
        window.removeEventListener('pointerdown', first, true);
        enable();
      };
      window.addEventListener('pointerdown', first, true);
    }
  }

  _afterSpawn() {
    this.mech.resetEffects();
    this.chase.snap = true;
  }

  spawnAtAirport(i, mode = this.flight.mode) {
    const ap = AIRPORTS[i];
    this.autopilot.disengage(this.flight, 'reset');
    const [x, z] = airportToWorld(ap, -ap.runwayLength / 2 + 70, 0);
    this.flight.spawn({ x, z, heading: -ap.yaw, mode, landed: true });
    this._afterSpawn();
  }

  spawnGate(mode = this.flight.mode) {
    this.autopilot.disengage(this.flight, 'reset');
    const g = this.world.gate.openingCenter;
    const x = g.x + GATE.axisX * 1600, z = g.z + GATE.axisZ * 1600;
    this.flight.spawn({ x, z, y: g.y, heading: headingOf(-GATE.axisX, -GATE.axisZ), mode, landed: false, speed: 150, throttle: 0.45 });
    this._afterSpawn();
  }

  spawnOverview(mode = this.flight.mode) {
    this.autopilot.disengage(this.flight, 'reset');
    this.flight.spawn({ x: 0, z: 7000, y: 2600, heading: 0, mode, landed: false, speed: 220, throttle: 0.6 });
    this._afterSpawn();
  }

  setFreeCam(on) {
    this.freeCam = on;
    this.spectator.enabled = on && !this.paused;
    this.controls.enabled = !on && !this.paused;
    if (on) this.spectator.syncFromCamera();
    else this.chase.snap = true;
    if (this.touch?.enabled) this.touch.setVisible(!on && this.params.get('ui') !== '0');
    this.hud.setHelp(on ? 'spectatorHelp' : this.touch?.enabled ? 'touchHelp' : 'flightHelp');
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

  setInvertY(on) {
    this.settings.invertY = on;
    this.controls.invertY = on;
    saveSettings(this.settings);
  }

  setShowStats(on) {
    this.settings.showStats = on;
    this.hud.setStats(on);
    saveSettings(this.settings);
  }

  // Settings panel open: the simulation stops, the picture stays.
  setPaused(on) {
    this.paused = on;
    this.controls.enabled = !on && !this.freeCam;
    this.spectator.enabled = !on && this.freeCam;
    this.controls.pressed.clear();
    this.controls.keys.clear();
    this.touch?.reset();
    if (on && document.pointerLockElement) document.exitPointerLock?.();
  }

  start() {
    this._last = performance.now();
    this.renderer.renderer.info.autoReset = false;
    this.renderer.renderer.setAnimationLoop(() => this.frame());
  }

  _handleActions() {
    const c = this.controls, f = this.flight;
    if (c.take('autoland')) this.autopilot.toggleLand(f);
    if (c.take('cruise')) this.autopilot.toggleCruise(f);
    if (c.take('camera')) this.hud.toast(t(`cam.${this.chase.cycle()}`), 1400);
    if (c.take('map')) this.hud.toast(t('msg.later5'), 1600);
    if (c.take('sound')) this.hud.toast(t('msg.later6'), 1600);
    for (let i = 1; i <= 4; i++) if (c.take(`tp${i}`)) this.spawnAtAirport(i - 1);
    if (c.take('tp5')) this.spawnGate();
    if (c.take('tp0')) this.spawnOverview();
  }

  // One simulation + camera step (no rendering).
  _step(dt) {
    if (this.freeCam) {
      this.spectator.update(dt);
      this.camera.updateMatrixWorld();
      this.camera.getWorldDirection(this._camDir);
      this.focus.copy(this.camera.position).addScaledVector(this._camDir, 60);
      this.mech.update(dt, this.flight, this.camera);
    } else {
      const input = this.controls.update(dt);
      this._handleActions();
      this.autopilot.update(dt, this.flight, input);
      this.flight.update(dt, input);
      this.mech.update(dt, this.flight, this.camera);
      this.chase.update(dt, this.flight, this.mech);
      this.camera.updateMatrixWorld();
      this.focus.copy(this.flight.pos);
    }
    this.world.update(dt, this.camera, this.focus);
  }

  // HUD warning, most urgent first.
  _warning(f) {
    if (f.onGround) return f.boundary > 0.05 ? 'boundary' : null;
    const p = f.params, vy = f.vel.y;
    const agl = f.pos.y - f.groundOffset - this.world.groundAt(f.pos.x, f.pos.z, f.pos.y - f.groundOffset);
    // sinking faster than a hard landing and under ~3 s from the ground
    if (vy < -(p.landSink + 8) && agl < Math.max(60, -vy * 3) && this.autopilot.mode !== 'autoland') return 'pullUp';
    if (p.stall > 0 && f.speed < p.stall * 1.15 && f.status !== 'hover') return 'stall';
    if (f.boundary > 0.05) return 'boundary';
    return null;
  }

  frame() {
    const now = performance.now();
    const dt = Math.min((now - this._last) / 1000, 0.1);
    this._last = now;
    this.renderer.renderer.info.reset();
    if (this.hangarOpen) {
      this.hangar.update(dt);
      this.renderer.render();
      return;
    }
    if (!this.paused) {
      for (let i = 0; i < this.timeScale; i++) this._step(dt);
      const tex = this.env.update(dt);
      if (tex) this.mech.setEnvMap(tex);
    }
    this.renderer.render();

    const f = this.flight, ap = this.autopilot;
    if (!this.freeCam) this.touch.sync({ throttle: f.throttle, energy: f.energy, abLock: f.abLock, apMode: ap.mode });
    const p = this.freeCam ? this.camera.position : f.pos;
    this.speed = dt > 0 ? this._lastPos.distanceTo(p) / dt : 0;
    this._lastPos.copy(p);

    // compass heading (degrees clockwise from north = -Z)
    let heading;
    if (this.freeCam) {
      this.camera.getWorldDirection(this._camDir);
      heading = bearingDeg(this._camDir.x, this._camDir.z);
    } else heading = ((((-f.heading * 180) / Math.PI) % 360) + 360) % 360;
    this._lmTimer -= dt;
    if (this._lmTimer <= 0 || !this.landmark) {
      this._lmTimer = 0.5;
      this.landmark = pickNextLandmark(p.x, p.z, heading, this.landmark?.lm.id);
    } else {
      const lm = this.landmark.lm;
      this.landmark.d = Math.hypot(lm.x - p.x, lm.z - p.z);
      this.landmark.bearing = bearingDeg(lm.x - p.x, lm.z - p.z);
    }

    this.hud.update(dt, {
      region: this.world.regionAt(p.x, p.z),
      timeOfDay: this.world.sky.timeOfDay,
      renderInfo: this.renderer.renderer.info.render,
      heading,
      landmark: this.landmark,
      autopilot: ap.mode ? { mode: ap.mode, phase: ap.phase, speed: ap.speed, altitude: ap.altitude, airport: ap.airport?.id } : null,
      flight: this.freeCam ? null : {
        mode: f.morph ? f.morph.to : f.mode,
        status: f.status,
        speed: f.vel.length(),
        throttle: f.throttle,
        energy: f.energy,
        abLock: f.abLock,
        ab: f.ab,
        altitude: f.pos.y - f.groundOffset,
        agl: f.pos.y - f.groundOffset - this.world.groundAt(f.pos.x, f.pos.z, f.pos.y - f.groundOffset),
        vs: f.vel.y,
        distance: f.distance,
        warning: this._warning(f),
      },
    });
  }
}
