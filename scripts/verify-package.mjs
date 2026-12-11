#!/usr/bin/env node

import { execFileSync } from 'node:child_process';
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';

const workspaceRoot = resolve(import.meta.dirname, '..');
const packageDirectory = join(workspaceRoot, 'packages/react-viewer');
const temporaryDirectory = mkdtempSync(join(tmpdir(), 'react-pptx-pack-'));

try {
  const output = execFileSync('npm', ['pack', '--json', '--pack-destination', temporaryDirectory], {
    cwd: packageDirectory,
    encoding: 'utf8',
  });
  const [packResult] = JSON.parse(output);
  if (!packResult?.filename) {
    throw new Error('npm pack did not report a tarball filename');
  }

  const tarball = join(temporaryDirectory, packResult.filename);
  execFileSync('tar', ['-xzf', tarball, '-C', temporaryDirectory]);

  const packedDirectory = join(temporaryDirectory, 'package');
  const manifest = JSON.parse(readFileSync(join(packedDirectory, 'package.json'), 'utf8'));
  const expectedGitHead = process.env.REACT_PPTX_GIT_HEAD;
  if (expectedGitHead && manifest.gitHead !== expectedGitHead) {
    throw new Error(
      `Packed manifest gitHead ${manifest.gitHead ?? '(missing)'} does not match ${expectedGitHead}`,
    );
  }
  const dependencyGroups = [
    'dependencies',
    'optionalDependencies',
    'peerDependencies',
    'devDependencies',
  ];

  for (const group of dependencyGroups) {
    for (const [name, version] of Object.entries(manifest[group] ?? {})) {
      if (String(version).startsWith('workspace:')) {
        throw new Error(`Packed manifest leaks workspace dependency ${group}.${name}`);
      }
      if (name.startsWith('@extend-ai/react-pptx-')) {
        throw new Error(`Packed manifest exposes internal package ${group}.${name}`);
      }
    }
  }

  // Charts arrive as SVG from the bundled Rust parser and TanStack Virtual is
  // bundled, so the published package must not require any runtime packages
  // beyond its React peers.
  const runtimeDependencies = [
    ...Object.keys(manifest.dependencies ?? {}),
    ...Object.keys(manifest.optionalDependencies ?? {}),
  ];
  if (runtimeDependencies.length > 0) {
    throw new Error(
      `Packed package unexpectedly requires runtime packages: ${runtimeDependencies.join(', ')}`,
    );
  }

  const expectedPeers = new Set(['react', 'react-dom']);
  const actualPeers = Object.keys(manifest.peerDependencies ?? {});
  if (
    actualPeers.length !== expectedPeers.size ||
    actualPeers.some((dependency) => !expectedPeers.has(dependency))
  ) {
    throw new Error(`Packed package has unexpected peer dependencies: ${actualPeers.join(', ')}`);
  }

  const requiredFiles = [
    'dist/index.js',
    'dist/index.d.ts',
    'dist/index.css',
    'dist/vanilla.js',
    'dist/vanilla.d.ts',
    'dist/agent.js',
    'dist/agent.d.ts',
    'dist/internal.js',
    'dist/native-parser-worker.js',
    'dist/preact-license.txt',
    'dist/pptx_wasm_bg.wasm',
    'README.md',
    'CHANGELOG.md',
    'LICENSE',
    'THIRD_PARTY_NOTICES.md',
  ];

  for (const file of requiredFiles) {
    if (!existsSync(join(packedDirectory, file))) {
      throw new Error(`Packed package is missing ${file}`);
    }
  }

  // The legacy TypeScript chart renderer bundled TopoJSON atlases; make sure
  // no map geometry or chart library creeps back into the published output.
  const distFiles = readdirSync(join(packedDirectory, 'dist')).filter((file) =>
    file.endsWith('.js'),
  );
  for (const marker of ['"Topology"', 'd3-geo', 'd3-shape', 'topojson-client', 'regl']) {
    const offenders = distFiles.filter((file) =>
      readFileSync(join(packedDirectory, 'dist', file), 'utf8').includes(marker),
    );
    if (offenders.length > 0) {
      throw new Error(`Packed output still contains ${marker} in ${offenders.join(', ')}`);
    }
  }

  const distributableSource = readdirSync(join(packedDirectory, 'dist'))
    .filter((file) => file.endsWith('.js') || file.endsWith('.d.ts'))
    .map((file) => readFileSync(join(packedDirectory, 'dist', file), 'utf8'))
    .join('\n');
  const unresolvedBundledImports = [
    '@extend-ai/react-pptx-model',
    '@extend-ai/react-pptx-wasm',
  ].filter((packageName) => distributableSource.includes(packageName));

  if (unresolvedBundledImports.length > 0) {
    throw new Error(
      `Packed output still imports private workspace packages: ${unresolvedBundledImports.join(', ')}`,
    );
  }

  const declaredPackages = new Set([
    ...Object.keys(manifest.dependencies ?? {}),
    ...Object.keys(manifest.optionalDependencies ?? {}),
    ...Object.keys(manifest.peerDependencies ?? {}),
  ]);
  const importedSpecifiers = [
    ...distributableSource.matchAll(
      /\b(?:from\s*|import\s*(?:\(\s*)?|require\s*\(\s*)["']([^"']+)["']/g,
    ),
  ].map((match) => match[1]);
  const packageName = (specifier) =>
    specifier.startsWith('@')
      ? specifier.split('/').slice(0, 2).join('/')
      : specifier.split('/')[0];
  // Module specifiers never contain whitespace, quotes, or parentheses; this
  // keeps bundled runtime strings that happen to follow an `import(` or
  // `from ` token from tripping the scanner.
  const specifierPattern = /^[@a-zA-Z0-9][\w.+-]*(?:\/[\w.+-]+)*$/;
  const undeclaredImports = [
    ...new Set(
      importedSpecifiers
        .filter(
          (specifier) =>
            specifier &&
            specifierPattern.test(specifier) &&
            !specifier.startsWith('.') &&
            !specifier.startsWith('/') &&
            !specifier.startsWith('node:') &&
            !URL.canParse(specifier),
        )
        .map(packageName)
        .filter((name) => !declaredPackages.has(name)),
    ),
  ];
  if (undeclaredImports.length > 0) {
    throw new Error(`Packed output has undeclared bare imports: ${undeclaredImports.join(', ')}`);
  }

  for (const reactVersion of ['18.3.1', '19.1.0']) {
    const consumerDirectory = join(temporaryDirectory, `consumer-react-${reactVersion}`);
    mkdirSync(consumerDirectory);
    writeFileSync(
      join(consumerDirectory, 'package.json'),
      JSON.stringify(
        {
          private: true,
          type: 'module',
          dependencies: {
            [manifest.name]: `file:${tarball}`,
            react: reactVersion,
            'react-dom': reactVersion,
          },
          devDependencies: {
            '@types/react': reactVersion.startsWith('18.') ? '18.3.24' : '19.1.6',
            '@types/react-dom': reactVersion.startsWith('18.') ? '18.3.7' : '19.1.5',
            typescript: '5.8.3',
          },
        },
        null,
        2,
      ),
    );
    writeFileSync(
      join(consumerDirectory, 'consumer.tsx'),
      `import React from 'react';\nimport { ReactPptxViewer, parsePresentation } from '${manifest.name}';\nimport '${manifest.name}/styles.css';\n\nvoid parsePresentation;\nexport const Viewer = () => <ReactPptxViewer source={new Uint8Array()} />;\n`,
    );
    writeFileSync(
      join(consumerDirectory, 'tsconfig.json'),
      JSON.stringify(
        {
          compilerOptions: {
            jsx: 'react-jsx',
            lib: ['DOM', 'ES2022'],
            module: 'NodeNext',
            moduleResolution: 'NodeNext',
            noEmit: true,
            strict: true,
            target: 'ES2022',
          },
          include: ['consumer.tsx'],
        },
        null,
        2,
      ),
    );
    execFileSync(
      'npm',
      ['install', '--ignore-scripts', '--no-audit', '--no-fund', '--package-lock=false'],
      { cwd: consumerDirectory, stdio: 'inherit' },
    );
    execFileSync('node', ['--input-type=module', '--eval', `await import('${manifest.name}')`], {
      cwd: consumerDirectory,
      stdio: 'inherit',
    });
    execFileSync('npx', ['tsc', '--project', 'tsconfig.json'], {
      cwd: consumerDirectory,
      stdio: 'inherit',
    });
  }

  // The vanilla entry must work, and typecheck, without React installed.
  for (const file of ['vanilla.js', 'vanilla.d.ts', 'agent.js', 'agent.d.ts']) {
    const source = readFileSync(join(packedDirectory, 'dist', file), 'utf8');
    if (/\b(?:from\s*|import\s*\(\s*)["']react(?:-dom)?(?:\/[^"']*)?["']/.test(source)) {
      throw new Error(`dist/${file} must not import React`);
    }
  }
  if (
    !manifest.peerDependenciesMeta?.react?.optional ||
    !manifest.peerDependenciesMeta?.['react-dom']?.optional
  ) {
    throw new Error('react and react-dom must be optional peer dependencies');
  }
  const vanillaConsumerDirectory = join(temporaryDirectory, 'consumer-vanilla');
  mkdirSync(vanillaConsumerDirectory);
  writeFileSync(
    join(vanillaConsumerDirectory, 'package.json'),
    JSON.stringify(
      {
        private: true,
        type: 'module',
        dependencies: { [manifest.name]: `file:${tarball}` },
        devDependencies: { typescript: '5.8.3' },
      },
      null,
      2,
    ),
  );
  writeFileSync(
    join(vanillaConsumerDirectory, 'consumer.ts'),
    `import { openPptxSession, createPptxAgent, listAgentTools, callAgentTool } from '${manifest.name}/agent';\nexport async function drive(bytes: Uint8Array) { const session = await openPptxSession(bytes); const kit = createPptxAgent(session, { streaming: true }); const { tools, stream } = kit; stream?.getPreview(); listAgentTools(tools); try { return await callAgentTool(tools, 'pptx_read', {slide: 1}); } finally { stream?.settle(); } }\nimport { createPptxViewer, parsePresentation, type PptxVanillaViewerController } from '${manifest.name}/vanilla';\nimport '${manifest.name}/styles.css';\n\nvoid parsePresentation;\nconst viewer = createPptxViewer(document.body, { source: new Uint8Array(), showToolbar: true });\nviewer.subscribe((controller: PptxVanillaViewerController) => void controller.isLoading);\nviewer.setOptions({ source: undefined });\nviewer.destroy();\n`,
  );
  writeFileSync(
    join(vanillaConsumerDirectory, 'tsconfig.json'),
    JSON.stringify(
      {
        compilerOptions: {
          lib: ['DOM', 'ES2022'],
          module: 'NodeNext',
          moduleResolution: 'NodeNext',
          noEmit: true,
          strict: true,
          exactOptionalPropertyTypes: true,
          target: 'ES2022',
        },
        include: ['consumer.ts'],
      },
      null,
      2,
    ),
  );
  execFileSync(
    'npm',
    ['install', '--ignore-scripts', '--no-audit', '--no-fund', '--package-lock=false'],
    { cwd: vanillaConsumerDirectory, stdio: 'inherit' },
  );
  if (existsSync(join(vanillaConsumerDirectory, 'node_modules/react'))) {
    throw new Error('The vanilla consumer unexpectedly installed React');
  }
  execFileSync(
    'node',
    ['--input-type=module', '--eval', `await import('${manifest.name}/vanilla'); await import('${manifest.name}/agent')`],
    { cwd: vanillaConsumerDirectory, stdio: 'inherit' },
  );
  execFileSync('npx', ['tsc', '--project', 'tsconfig.json'], {
    cwd: vanillaConsumerDirectory,
    stdio: 'inherit',
  });

  const requestedOutput = process.env.REACT_PPTX_PACK_OUTPUT;
  if (requestedOutput) {
    const outputPath = resolve(workspaceRoot, requestedOutput);
    mkdirSync(dirname(outputPath), { recursive: true });
    copyFileSync(tarball, outputPath);
    console.log(`Saved verified tarball to ${outputPath}`);
  }

  console.log(`Verified ${manifest.name}@${manifest.version} (${packResult.size} bytes)`);
} finally {
  rmSync(temporaryDirectory, { recursive: true, force: true });
}
