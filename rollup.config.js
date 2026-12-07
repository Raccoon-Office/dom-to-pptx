// rollup.config.js
import resolve from '@rollup/plugin-node-resolve';
import commonjs from '@rollup/plugin-commonjs';
import polyfillNode from 'rollup-plugin-polyfill-node';
import json from '@rollup/plugin-json';
import typescript from 'rollup-plugin-typescript2';
import path from 'node:path';
import fs from 'node:fs';
import { createHash } from 'node:crypto';
import { format } from 'prettier';

const input = 'src/index.js';

const formatBrowserBundle = () => ({
  name: 'format-browser-bundle',
  async renderChunk(code) {
    let formatted = await format(code, { parser: 'babel', singleQuote: true, endOfLine: 'lf' });
    // Prettier retains vendor comment whitespace. Normalize comments by their
    // parsed ranges so string literals and executable code remain untouched.
    const comments = [];
    this.parse(formatted, { onComment: comments });
    for (const comment of comments.reverse()) {
      const text = formatted.slice(comment.start, comment.end)
        .replace(/^[ \t]+/gm, indent => indent.replace(/\t/g, '  '))
        .replace(/[ \t]+$/gm, '');
      formatted = formatted.slice(0, comment.start) + text + formatted.slice(comment.end);
    }
    return { code: formatted, map: null };
  },
});

const buildManifest = () => ({
  name: 'source-build-manifest',
  generateBundle(_options, output) {
    const files = ['package.json', 'pnpm-lock.yaml', 'rollup.config.js'];
    const collect = directory => {
      for (const entry of fs.readdirSync(directory, { withFileTypes: true })) {
        const file = path.join(directory, entry.name);
        if (entry.isDirectory()) {
          if (entry.name !== '__tests__') collect(file);
        } else files.push(file);
      }
    };
    collect('src');
    collect('vendor/pptxgenjs');
    const source = createHash('sha256');
    for (const file of files.sort()) source.update(file + '\0').update(fs.readFileSync(file));
    this.emitFile({
      type: 'asset',
      fileName: 'dom-to-pptx.bundle.json',
      source: JSON.stringify({
        format: 1,
        source_repository: 'https://github.com/Raccoon-Office/dom-to-pptx',
        source_sha256: source.digest('hex'),
        pptxgenjs_source_commit: '5a30b0f5c75a1b7495202155064e5b8595ecf8f8',
        fixes: ['paragraph-properties', 'table-row-heights', 'unicode-fonts', 'slide-notes', 'native-chart-axes', 'css-nowrap', 'list-spacing', 'soft-line-breaks'],
        bundle_sha256: createHash('sha256').update(output['dom-to-pptx.bundle.js'].code).digest('hex'),
      }, null, 2) + '\n',
    });
  },
});

// Build the paragraph writer from the pinned TypeScript source, rather than
// applying edits to the installed dependency or the final browser bundle.
const pptxSource = () => ({
  name: 'pinned-pptxgenjs-source',
  resolveId(id) {
    if (id === 'pptxgenjs') return path.resolve('vendor/pptxgenjs/src/pptxgen.ts');
  },
});
const compilePptxSource = () => typescript({
  tsconfig: 'vendor/pptxgenjs/tsconfig.json',
  tsconfigOverride: {
    compilerOptions: {
      declaration: false,
      declarationDir: null,
      types: ['node'],
      typeRoots: [path.resolve('node_modules/@types')],
    },
    include: ['src/**/*.ts'],
  },
});

// Helper to suppress circular dependency warnings from specific libraries
const onwarn = (warning, warn) => {
  if (warning.code === 'CIRCULAR_DEPENDENCY') {
    // Ignore circular dependencies in these known packages
    if (
      warning.message.includes('node_modules/readable-stream') ||
      warning.message.includes('node_modules/jszip') ||
      warning.message.includes('node_modules/semver')
    ) {
      return;
    }
  }
  warn(warning);
};

// --- CONFIG A: Library (NPM) ---
// Includes the patched PptxGenJS source; consumers bundle its dependencies.
const configLibrary = {
  input,
  output: [
    {
      file: 'dist/dom-to-pptx.mjs',
      format: 'es',
      sourcemap: true,
    },
    {
      file: 'dist/dom-to-pptx.cjs',
      format: 'cjs',
      sourcemap: true,
      exports: 'named',
    },
  ],
  plugins: [
    pptxSource(),
    compilePptxSource(),
    resolve({ preferBuiltins: true }), // Allow node resolution
    commonjs(),
    json(),
  ],
  // Keep the converter and PptxGenJS dependencies external in library builds.
  external: ['html2canvas', 'jszip', 'fonteditor-core', 'opentype.js', 'pako', 'https', 'fs', 'os', 'path', 'image-size'],
  onwarn,
};

// --- CONFIG B: Browser Bundle (CDN) ---
// Includes EVERYTHING (Polyfills + Dependencies). Standalone file.
const configBundle = {
  input,
  output: {
    file: 'dist/dom-to-pptx.bundle.js',
    format: 'umd',
    name: 'domToPptx',
    esModule: false,
    sourcemap: false,
    // Inject global variables for browser compatibility
    intro: `
      var global = typeof self !== "undefined" ? self : this; 
      var process = { env: { NODE_ENV: "production" } };
    `,
    globals: {
      // If you want users to load PptxGenJS separately via script tag, keep this.
      // If you want to bundle PptxGenJS inside, remove it from external/globals.
      // Usually for "bundle.js", we bundle everything except maybe very large libs.
      // Based on your previous config, we are bundling everything.
    },
  },
  plugins: [
    pptxSource(),
    compilePptxSource(),
    // 1. JSON plugin (needed for some deps)
    json(),

    // 2. Resolve browser versions of modules
    resolve({
      browser: true,
      preferBuiltins: false, // Force use of browser polyfills
    }),

    // 3. Convert CJS to ESM
    commonjs({
      transformMixedEsModules: true,
    }),

    // 4. Inject Node.js Polyfills (Buffer, Stream, etc.)
    polyfillNode({ baseDir: process.cwd() }),
    formatBrowserBundle(),
    buildManifest(),
  ],
  // Empty external list means "Bundle everything"
  external: [],
  onwarn,
};

export default [configLibrary, configBundle];
