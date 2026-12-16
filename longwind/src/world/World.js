// Assembles the world and exposes queries used by gameplay systems.
import * as THREE from 'three';
import { WORLD, REGION_KEYS, AIRPORTS, GATE } from './constants.js';
import { HeightData } from './HeightData.js';
import { HeightFog } from './fog.js';
import { shared } from './shared.js';
import { createNoiseTexture } from './textures.js';
import { Terrain } from './Terrain.js';
import { Sky } from './Sky.js';
import { Water } from './Water.js';
import { Trees } from './Trees.js';
import { Pillars } from './Pillars.js';
import { FloatingIslands } from './FloatingIslands.js';
import { Clouds } from './Clouds.js';
import { CloudSea } from './CloudSea.js';
import { Storm } from './Storm.js';
import { Airports } from './Airports.js';
import { StoneGate } from './StoneGate.js';
import { ColliderSet } from './colliders.js';

export class World {
  constructor(scene, events) {
    this.scene = scene;
    this.events = events;
    this.fog = new HeightFog();
    scene.fog = this.fog;
    this.colliders = new ColliderSet(500);
    this.time = 0;
    this._w = [0, 0, 0, 0];
  }

  async init(heightRes, onProgress) {
    this.data = await HeightData.generate(heightRes, WORLD.seed, (p) => onProgress?.(p * 0.8, 'terrain'));
    const { heightTex, normalTex, regionTex } = this.data.createTextures();
    shared.uHeightMap.value = heightTex;
    shared.uNormalMap.value = normalTex;
    shared.uRegionMap.value = regionTex;
    shared.uNoise.value = createNoiseTexture();
    shared.uHRes.value = this.data.res;
    shared.uHStep.value = this.data.step;
    shared.uWorldHalf.value = WORLD.half;
    shared.uWorldSize.value = WORLD.size;
    onProgress?.(0.84, 'sky');

    this.sky = new Sky(this.scene, this.fog);
    this.terrain = new Terrain(this.data);
    this.scene.add(this.terrain.group);
    this.water = new Water(this.scene);
    onProgress?.(0.88, 'landmarks');
    this.airports = new Airports(this.scene, this.colliders);
    this.pillars = new Pillars(this.scene, this.data, this.colliders);
    this.islands = new FloatingIslands(this.scene, this.data, this.colliders);
    this.gate = new StoneGate(this.scene, this.data, this.colliders);
    onProgress?.(0.93, 'forest');
    this.trees = new Trees(this.scene, this.data);
    this.trees.addStatic([...this.pillars.decorTrees, ...this.islands.decorTrees, ...this.gate.decorTrees]);
    onProgress?.(0.96, 'clouds');
    this.clouds = new Clouds(this.scene, this.data);
    this.cloudSea = new CloudSea(this.scene);
    this.storm = new Storm(this.scene, this.data, this.sky, this.events);
    onProgress?.(1, 'ready');
  }

  applyQuality(q) {
    this.terrain.lodScale = q.lodScale;
    this.terrain.setSegments(q.terrainSeg);
    this.terrain.viewDistance = q.viewDistance;
    this.sky.viewEnd = q.viewDistance;
    this.sky.setShadowMapSize(q.shadowMap);
    this.trees.setQuality(q.treeDensity, q.treeDistance);
    this.clouds.setQuality(q.cloudFraction);
    this.storm.rainEnabled = q.rain;
  }

  heightAt(x, z) { return this.data.heightAt(x, z); }

  // Solid ground under a point: terrain, water surface or a collider top.
  groundAt(x, z, y = Infinity) {
    const t = Math.max(this.data.heightAt(x, z), WORLD.seaLevel);
    return Math.max(t, this.colliders.groundAt(x, z, y));
  }

  normalAt(x, z, out) { return this.data.normalAt(x, z, out); }

  // Push a sphere out of static obstacles (pillars, islands, gate, buildings).
  resolveCollision(pos, radius) { return this.colliders.resolveSphere(pos, radius); }

  // Highest ground-rooted obstacle at (x, z): terrain, sea or the top of a
  // pillar / building (floating islands are ignored). Used for look-ahead.
  obstacleHeight(x, z) {
    const t = Math.max(this.data.heightAt(x, z), WORLD.seaLevel);
    return Math.max(t, this.colliders.rootedTopAt(x, z));
  }

  regionWeights(x, z) { return this.data.regionAt(x, z, this._w); }

  regionAt(x, z) {
    const w = this.regionWeights(x, z);
    let best = 0;
    for (let i = 1; i < 4; i++) if (w[i] > w[best]) best = i;
    return REGION_KEYS[best];
  }

  update(dt, camera, focus) {
    this.time += dt;
    shared.uTime.value = this.time;
    const p = camera.position;
    this.sky.immersion = Math.max(this.cloudSea.immersionAt(p, this.data), this.clouds.immersionAt(p));
    this.sky.update(dt, camera, focus, this.data);
    this.terrain.update(camera);
    this.trees.update(camera);
    this.clouds.update(camera);
    this.cloudSea.update(camera, this.data);
    this.storm.update(dt, camera);
    this.airports.update(this.time);
  }
}

export { AIRPORTS, GATE };
