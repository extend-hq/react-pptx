// Copies the parser runtime from the installed @extend-ai/slides package.
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const wasmPackage = fileURLToPath(new URL('../packages/wasm/', import.meta.url));
const output = join(wasmPackage, 'pkg');
const manifest = createRequire(join(wasmPackage, 'package.json')).resolve(
  '@extend-ai/slides/package.json',
);
const slides = join(dirname(manifest), 'generated');

mkdirSync(output, { recursive: true });
for (const extension of ['js', 'd.ts']) {
  // The bindings name the binary beside them; bundlers resolve that name, so it must match the shipped file.
  const source = readFileSync(join(slides, `extend_ai_slides.${extension}`), 'utf8');
  writeFileSync(
    join(output, `pptx_wasm.${extension}`),
    source
      .replaceAll('extend_ai_slides_bg.wasm', 'pptx_wasm_bg.wasm')
      .replace('extend_ai_slides.d.ts', 'pptx_wasm.d.ts'),
  );
}
copyFileSync(join(slides, 'extend_ai_slides_bg.wasm'), join(output, 'pptx_wasm_bg.wasm'));
