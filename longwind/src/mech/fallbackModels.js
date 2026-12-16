// Procedural stand-in models (boxes and cylinders), used only when a GLB
// cannot be loaded. Y up, nose toward -Z, metres. Part names follow the
// same conventions as the GLB files so effect anchors still resolve.
import * as THREE from 'three';

function box(name, slot, w, h, d, x, y, z) {
  return { name, slot, geometry: new THREE.BoxGeometry(w, h, d).translate(x, y, z) };
}
function cyl(name, slot, r, len, x, y, z, axis = 'z') {
  const g = new THREE.CylinderGeometry(r, r, len, 10);
  if (axis === 'z') g.rotateX(Math.PI / 2);
  return { name, slot, geometry: g.translate(x, y, z) };
}
function nose(name, slot, r, len, x, y, z) {
  return { name, slot, geometry: new THREE.ConeGeometry(r, len, 8).rotateX(-Math.PI / 2).translate(x, y, z) };
}

function airframe(withLegs) {
  const parts = [
    box('FUSELAGE_CORE', 'primary', 1.6, 1.2, 9, 0, 0, 0.5),
    nose('NOSE_CONE', 'primary', 0.75, 3.2, 0, 0, -5.6),
    box('COCKPIT_GLAZING', 'energy', 0.9, 0.5, 2.4, 0, 0.8, -2.6),
    box('UPPER_FUSELAGE_ARMOR', 'secondary', 1.3, 0.4, 4, 0, 0.75, 1.2),
  ];
  for (const s of [-1, 1]) {
    const L = s < 0 ? 'L' : 'R';
    parts.push(
      box(`MAIN_WING_${L}`, 'primary', 4.8, 0.22, 3.2, s * 3.1, 0, 1.4),
      box(`WING_ORANGE_TIP_${L}`, 'accent', 0.5, 0.24, 1.2, s * 5.7, 0, 2.3),
      box(`TAIL_FIN_${L}`, 'secondary', 0.22, 2.0, 1.8, s * 1.15, 1.3, 4.3),
      cyl(`ENGINE_POD_${L}`, 'frame', 0.65, 4, s * 1.2, -0.15, 3.3),
      cyl(`ENGINE_GLOW_${L}`, 'engine', 0.45, 0.2, s * 1.2, -0.15, 5.4),
    );
    if (withLegs) {
      parts.push(
        box(`THIGH_${L}`, 'primary', 0.9, 2.2, 1.0, s * 1.2, -1.4, 2.6),
        box(`SHIN_${L}`, 'secondary', 0.8, 2.4, 0.9, s * 1.2, -3.6, 2.4),
        box(`FOOT_${L}`, 'frame', 0.9, 0.5, 1.8, s * 1.2, -5.0, 2.0),
        box(`KNEE_${L}`, 'energy', 0.5, 0.5, 0.5, s * 1.2, -2.5, 2.0),
      );
    }
  }
  return parts;
}

function robot() {
  const parts = [
    box('TORSO_CENTRAL_CHEST', 'primary', 2.6, 2.4, 1.6, 0, 6.2, 0),
    box('COCKPIT_GLASS', 'energy', 1.0, 0.6, 0.1, 0, 6.6, -0.85),
    box('PELVIS_HOUSING', 'frame', 1.8, 1.0, 1.2, 0, 4.5, 0),
    box('HEAD_HELMET', 'primary', 1.1, 1.1, 1.1, 0, 8.2, 0),
    box('OPTIC_VISOR', 'energy', 0.7, 0.16, 0.1, 0, 8.3, -0.58),
    box('BACKPACK_MOUNT', 'frame', 1.6, 1.6, 0.8, 0, 6.4, 1.1),
  ];
  for (const s of [-1, 1]) {
    const L = s < 0 ? 'L' : 'R';
    parts.push(
      box(`SHOULDER_ARMOR_${L}`, 'secondary', 1.1, 0.9, 1.3, s * 1.9, 7.0, 0),
      box(`UPPER_ARM_FRAME_${L}`, 'frame', 0.6, 1.8, 0.6, s * 1.9, 5.6, 0),
      box(`FOREARM_GAUNTLET_${L}`, 'primary', 0.75, 1.6, 0.8, s * 1.9, 4.0, -0.1),
      box(`THIGH_FRONT_PLATE_${L}`, 'primary', 0.9, 2.0, 1.0, s * 0.7, 3.0, 0),
      box(`SHIN_MAIN_FRAME_${L}`, 'secondary', 0.9, 2.2, 1.0, s * 0.75, 1.1, 0),
      box(`FOOT_FRAME_${L}`, 'frame', 1.0, 0.5, 1.8, s * 0.8, -0.2, -0.3),
      box(`BACK_WING_FIN_${L}`, 'primary', 0.35, 0.25, 2.6, s * 2.0, 7.6, 1.4),
      box(`WING_EDGE_${L}`, 'accent', 0.25, 0.2, 2.6, s * 3.0, 7.6, 1.6),
      cyl(`THRUSTER_NOZZLE_${L}`, 'frame', 0.45, 0.4, s * 1.05, 6.0, 1.3, 'y'),
      cyl(`THRUSTER_GLOW_CORE_${L}`, 'engine', 0.32, 0.15, s * 1.05, 5.72, 1.3, 'y'),
    );
  }
  return parts;
}

export function buildFallbackParts(mode) {
  if (mode === 'mech') return robot();
  return airframe(mode === 'hybrid');
}
