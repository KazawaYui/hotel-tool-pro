// Quality presets. "auto" starts from balanced (smooth on touch screens);
// adaptive tuning is added in stage 6.
export const QUALITY_ORDER = ['auto', 'smooth', 'balanced', 'fine', 'cinematic', 'ultimate'];

const dpr = () => (typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1);

export const QUALITY = {
  smooth: { pixelRatio: () => Math.min(dpr(), 1) * 0.75, viewDistance: 9000, terrainSeg: 32, lodScale: 0.8, treeDensity: 0.3, treeDistance: 1400, shadowMap: 0, bloom: false, msaa: 0, cloudFraction: 0.45, rain: false, heightRes: 1024 },
  balanced: { pixelRatio: () => Math.min(dpr(), 1), viewDistance: 12000, terrainSeg: 48, lodScale: 1, treeDensity: 0.55, treeDistance: 2100, shadowMap: 1024, bloom: true, msaa: 0, cloudFraction: 0.7, rain: true, heightRes: 2048 },
  fine: { pixelRatio: () => Math.min(dpr(), 1.5), viewDistance: 15000, terrainSeg: 56, lodScale: 1.15, treeDensity: 0.8, treeDistance: 2800, shadowMap: 2048, bloom: true, msaa: 2, cloudFraction: 0.85, rain: true, heightRes: 2048 },
  cinematic: { pixelRatio: () => Math.min(dpr(), 2), viewDistance: 20000, terrainSeg: 64, lodScale: 1.3, treeDensity: 1.0, treeDistance: 3800, shadowMap: 2048, bloom: true, msaa: 4, cloudFraction: 1, rain: true, heightRes: 2048 },
  ultimate: { pixelRatio: () => dpr(), viewDistance: 26000, terrainSeg: 64, lodScale: 1.6, treeDensity: 1.25, treeDistance: 5200, shadowMap: 4096, bloom: true, msaa: 4, cloudFraction: 1, rain: true, heightRes: 2048 },
};

const coarse = () => typeof matchMedia === 'function' && matchMedia('(pointer: coarse)').matches;

export function resolveQuality(name) {
  const key = name === 'auto' || !QUALITY[name] ? (coarse() ? 'smooth' : 'balanced') : name;
  return { name, key, ...QUALITY[key], pixelRatio: QUALITY[key].pixelRatio() };
}
