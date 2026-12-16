// Heightmap worker: computes a band of rows of the world heightmap.
import { createHeightfield } from './heightfield.js';
import { WORLD } from './constants.js';

self.onmessage = (e) => {
  const { seed, res, row0, row1 } = e.data;
  const hf = createHeightfield(seed);
  const step = WORLD.size / (res - 1);
  const rows = row1 - row0;
  const heights = new Float32Array(rows * res);
  const forest = new Uint8Array(rows * res);
  for (let r = 0; r < rows; r++) {
    const z = -WORLD.half + (row0 + r) * step;
    for (let c = 0; c < res; c++) {
      const x = -WORLD.half + c * step;
      const i = r * res + c;
      const h = hf.height(x, z);
      heights[i] = h;
      forest[i] = Math.round(hf.forestBase(x, z, h) * 255);
    }
  }
  self.postMessage({ row0, row1, heights, forest }, [heights.buffer, forest.buffer]);
};
