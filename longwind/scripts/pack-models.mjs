// Packs each GLB in models/ into public/models/<name>.json (base64), because
// some static hosts only serve common file types. The game decodes it and
// parses the GLB as usual. Run automatically before `dev` and `build`.
import { readdirSync, readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { join, basename } from 'node:path';

const root = fileURLToPath(new URL('..', import.meta.url));
const src = join(root, 'models');
const out = join(root, 'public', 'models');
mkdirSync(out, { recursive: true });
for (const file of readdirSync(src).filter((f) => f.endsWith('.glb'))) {
  const bytes = readFileSync(join(src, file));
  const name = basename(file, '.glb');
  writeFileSync(join(out, `${name}.json`), JSON.stringify({ format: 'glb-base64', name, bytes: bytes.length, data: bytes.toString('base64') }));
  console.log(`packed ${file} → public/models/${name}.json (${bytes.length} bytes)`);
}
