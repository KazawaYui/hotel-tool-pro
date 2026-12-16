import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import * as THREE from 'three';
import { GLTFLoader } from 'three/addons/loaders/GLTFLoader.js';
import { processParts, slotFor, decodePackedGlb, MECH_SCALE } from '../src/mech/MechModels.js';
import { buildFallbackParts } from '../src/mech/fallbackModels.js';

const FILES = { fighter: 'mech_fighter.glb', hybrid: 'mech_hybrid.glb', mech: 'mech_robot.glb' };
const AXIS = new THREE.Matrix4().set(-1, 0, 0, 0, 0, 0, 1, 0, 0, 1, 0, 0, 0, 0, 0, 1);

async function loadParts(file) {
  const buf = readFileSync(new URL(`../models/${file}`, import.meta.url));
  const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
  const gltf = await new GLTFLoader().parseAsync(ab, '');
  const base = new THREE.Matrix4().makeScale(MECH_SCALE, MECH_SCALE, MECH_SCALE).multiply(AXIS);
  const parts = [];
  gltf.scene.updateMatrixWorld(true);
  gltf.scene.traverse((o) => {
    if (!o.isMesh) return;
    const g = new THREE.BufferGeometry();
    g.setAttribute('position', o.geometry.attributes.position.clone());
    if (o.geometry.index) g.setIndex(o.geometry.index.clone());
    g.applyMatrix4(new THREE.Matrix4().multiplyMatrices(base, o.matrixWorld));
    parts.push({ name: o.name, geometry: g, slot: slotFor(o.name, o.material.color) });
  });
  return parts;
}

describe('mech models', () => {
  it('maps source colours and glow parts to paint slots', () => {
    expect(slotFor('X', new THREE.Color(0.88, 0.91, 0.93))).toBe('primary');
    expect(slotFor('X', new THREE.Color(0.09, 0.16, 0.26))).toBe('secondary');
    expect(slotFor('X', new THREE.Color(0.92, 0.41, 0.09))).toBe('accent');
    expect(slotFor('ENGINE_GLOW_L', new THREE.Color(0.14, 0.8, 0.91))).toBe('engine');
  });

  for (const [mode, file] of Object.entries(FILES)) {
    it(`${mode}: Y-up, nose toward -Z, anchors found`, async () => {
      const parts = await loadParts(file);
      const nose = parts.find((p) => /NOSE_CONE|NOSE_ARMOR|OPTIC_VISOR/.test(p.name));
      const data = processParts(parts, mode);
      expect(data.partCount).toBe(parts.length);
      expect(data.anchors.exhaust.length).toBe(2);
      expect(data.anchors.wingtips[0].x).toBeLessThan(0);
      expect(data.anchors.wingtips[1].x).toBeGreaterThan(0);
      expect(Object.keys(data.geometries)).toContain('engine');
      // nose / face is at the front (-Z), engines behind or below it
      nose.geometry.computeBoundingBox();
      expect(nose.geometry.boundingBox.getCenter(new THREE.Vector3()).z).toBeLessThan(0);
      if (mode === 'mech') {
        expect(data.size.y).toBeGreaterThan(data.size.z); // standing up
        expect(data.anchors.exhaust[0].dir.y).toBeLessThan(0); // back thrusters push downward
      } else {
        expect(data.size.z).toBeGreaterThan(data.size.y); // lying flat
        expect(data.anchors.exhaust[0].pos.z).toBeGreaterThan(0); // engines at the rear
      }
      expect(data.groundOffset).toBeGreaterThan(0.5);
      for (const g of Object.values(data.geometries)) {
        expect(g.attributes.aCenter.count).toBe(g.attributes.position.count);
        expect(g.attributes.normal).toBeTruthy();
      }
    });
  }

  it('packed JSON decodes to the original GLB bytes', () => {
    for (const file of Object.values(FILES)) {
      const glb = readFileSync(new URL(`../models/${file}`, import.meta.url));
      const packed = JSON.parse(readFileSync(new URL(`../public/models/${file.replace('.glb', '.json')}`, import.meta.url), 'utf8'));
      const ab = decodePackedGlb(packed);
      expect(Buffer.from(ab).equals(glb)).toBe(true);
    }
  });

  it('procedural fallback models produce the same structure', () => {
    for (const mode of ['fighter', 'hybrid', 'mech']) {
      const data = processParts(buildFallbackParts(mode), mode);
      expect(data.anchors.exhaust.length).toBe(2);
      expect(data.anchors.wingtips.length).toBe(2);
      expect(data.groundOffset).toBeGreaterThan(0.3);
      expect(data.triangles).toBeGreaterThan(50);
    }
  });
});
