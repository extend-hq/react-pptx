import { defineConfig, type Options } from 'tsup';
import { copyFile } from 'node:fs/promises';
import { createRequire } from 'node:module';

// Charts arrive as SVG from the Rust parser, so the published package has no
// runtime dependencies: the workspace packages, the Office font fallbacks, and
// TanStack Virtual are all bundled. Only React stays external, and only in the
// React entry.
const bundledPackages = [
  '@extend-ai/office-fonts',
  /^@extend-ai\/react-pptx-(?:model|wasm)(?:\/.*)?$/,
  /^@tanstack\/(?:react-virtual|virtual-core)(?:\/.*)?$/,
];

// Modules re-exported by src/internal.ts. The vanilla bundle imports them from
// the React build's internal.js instead of carrying a second copy, so both
// entries share one WASM configuration and one set of font chunks.
const sharedRuntimeModules =
  /^\.\/(?:errors|fonts|normalized-viewer|parse|performance|thumbnail-renderer|wasm|zoom)$/;

function sharedRuntimePlugin(): NonNullable<Options['esbuildPlugins']>[number] {
  return {
    name: 'shared-pptx-runtime',
    setup(build) {
      build.onResolve({ filter: sharedRuntimeModules }, () => ({
        path: './internal.js',
        external: true,
      }));
    },
  };
}

const shared = {
  format: ['esm'],
  dts: {
    resolve: ['@extend-ai/react-pptx-model', '@extend-ai/agent-core'],
  },
  sourcemap: true,
  // The build script empties dist once; the two builds run side by side.
  clean: false,
  splitting: true,
  treeshake: true,
} satisfies Options;

export default defineConfig([
  {
    ...shared,
    entry: {
      index: 'src/index.ts',
      internal: 'src/internal.ts',
      'native-parser-worker': 'src/native-parser-worker.ts',
    },
    noExternal: bundledPackages,
    external: ['react', 'react-dom', 'react/jsx-runtime'],
    onSuccess: async () => {
      const require = createRequire(import.meta.url);
      await copyFile('../wasm/dist/pptx_wasm_bg.wasm', 'dist/pptx_wasm_bg.wasm');
      await copyFile(
        require.resolve('@extend-ai/office-fonts/FONT-LICENSES.txt'),
        'dist/Office-Font-Licenses.txt',
      );
      await copyFile('node_modules/preact/LICENSE', 'dist/preact-license.txt');
    },
  },
  {
    ...shared,
    entry: { agent: 'src/agent/index.ts' },
    platform: 'browser',
    noExternal: ['@extend-ai/agent-core', 'fflate/browser', '@xmldom/xmldom'],
    esbuildPlugins: [
      {
        name: 'agent-shared-parser',
        setup(build) {
          build.onResolve({ filter: /^\.\.\/(?:wasm|parse)$/ }, () => ({
            path: './internal.js',
            external: true,
          }));
        },
      },
    ],
  },
  {
    ...shared,
    // The vanilla entry runs the same viewer component on a bundled Preact, so
    // it needs neither React nor JSX from the host application.
    entry: { vanilla: 'src/vanilla.tsx' },
    platform: 'browser',
    noExternal: [...bundledPackages, 'preact', 'react', 'react-dom'],
    esbuildPlugins: [sharedRuntimePlugin()],
    esbuildOptions(options) {
      options.alias = {
        ...options.alias,
        react: 'preact/compat',
        'react-dom': 'preact/compat',
      };
    },
  },
]);
