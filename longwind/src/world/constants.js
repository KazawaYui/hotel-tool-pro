// World layout: 20 x 20 km, centred on the origin. +X = east, -Z = north.
// Every landmark lives here so terrain, collisions and missions agree.

export const WORLD = {
  seed: 20261216,
  size: 20000,
  half: 10000,
  seaLevel: 0,
  heightRes: 2048, // heightmap samples per side (~9.8 m)
  chunkSize: 1000,
};

// Region ids (index into weight arrays everywhere).
export const REGION = { SNOW: 0, CLOUD: 1, THUNDER: 2, GREEN: 3 };
export const REGION_KEYS = ['snow', 'cloud', 'thunder', 'green'];

export const CLOUD_SEA = { y: 520, thickness: 70, center: [5200, -5200], size: 15000 };

export const LAKE = {
  x: 5700, z: 5600, radius: 2500, floor: -38,
  spires: [
    { x: 5200, z: 5100, r: 130, h: 120 },
    { x: 6500, z: 6200, r: 95, h: 85 },
    { x: 4700, z: 6300, r: 80, h: 140 },
    { x: 6300, z: 4500, r: 110, h: 95 },
  ],
};

// Tall peaks that pierce the cloud sea in the Cloud Isles.
export const CLOUD_PEAKS = [
  { x: 5000, z: -5200, h: 640, r: 1100 }, // airport mesa
  { x: 2700, z: -3200, h: 780, r: 650 },
  { x: 7600, z: -2900, h: 900, r: 600 },
  { x: 3600, z: -7700, h: 960, r: 750 },
  { x: 7900, z: -7400, h: 760, r: 550 },
];

function airport(id, region, x, z, yawDeg, elev) {
  const yaw = (yawDeg * Math.PI) / 180;
  // yaw: heading of the runway measured clockwise from north (-Z).
  const dirX = Math.sin(yaw), dirZ = -Math.cos(yaw);
  const rightX = Math.cos(yaw), rightZ = Math.sin(yaw);
  return {
    id, region, x, z, yaw, elev, dirX, dirZ, rightX, rightZ,
    runwayLength: 1200, runwayWidth: 50,
    pad: { u: -250, v: 190, r: 40 },
    // flatten footprint (local u along runway, v to the right)
    halfU: 760, vMin: -130, vMax: 330, blend: 360,
  };
}

export const AIRPORTS = [
  airport('snow', REGION.SNOW, -5200, -4800, 35, 270),
  airport('cloud', REGION.CLOUD, 5000, -5200, -50, 760),
  airport('thunder', REGION.THUNDER, 2700, 3900, 27, 18),
  airport('green', REGION.GREEN, -5600, 5000, 100, 210),
];

// Local (u, v) on an airport → world (x, z)
export function airportToWorld(ap, u, v) {
  return [ap.x + ap.dirX * u + ap.rightX * v, ap.z + ap.dirZ * u + ap.rightZ * v];
}

// Thanh Nhai Thiên Môn – a natural stone arch on a ridge. The hole's axis
// points toward the Green Cliffs airport so it is visible on take-off.
export const GATE = (() => {
  const x = -3300, z = 3300;
  const ax = AIRPORTS[3].x - x, az = AIRPORTS[3].z - z;
  const len = Math.hypot(ax, az);
  const axisX = ax / len, axisZ = az / len; // through the hole
  return {
    x, z, axisX, axisZ,
    ridgeX: -axisZ, ridgeZ: axisX, // along the ridge
    ridgeHeight: 300, ridgeWidth: 420, ridgeLength: 2000,
    width: 380, height: 470, depth: 110,
    hole: { bottom: 60, halfWidth: 78, spring: 225 }, // arch top = spring + halfWidth
  };
})();
