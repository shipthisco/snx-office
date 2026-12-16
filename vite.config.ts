import { defineConfig, type Plugin } from 'vite';
import { resolve } from 'node:path';
import { readFileSync, readdirSync } from 'node:fs';

/** Ships the licence texts of the third-party files copied into dist/assets (pdf.js, its fonts and wasm). */
function thirdPartyLicences(): Plugin {
  const pdfjs = resolve(import.meta.dirname, 'node_modules/pdfjs-dist');
  const files: [string, string][] = [['pdfjs-dist-LICENSE', resolve(pdfjs, 'LICENSE')]];
  for (const dir of ['standard_fonts', 'wasm'])
    for (const f of readdirSync(resolve(pdfjs, dir))) if (f.startsWith('LICENSE')) files.push([`pdfjs-dist-${dir}-${f}`, resolve(pdfjs, dir, f)]);
  files.push(['fflate-LICENSE', resolve(import.meta.dirname, 'node_modules/fflate/LICENSE')]);
  files.push(['pdf-lib-LICENSE', resolve(import.meta.dirname, 'node_modules/pdf-lib/LICENSE.md')]);
  return {
    name: 'snx-third-party-licences',
    apply: 'build',
    generateBundle() {
      for (const [name, path] of files) this.emitFile({ type: 'asset', fileName: `licenses/${name}.txt`, source: readFileSync(path, 'utf8') });
    },
  };
}

/**
 * Host bundlers (webpack, Rollup, esbuild) treat `new URL(x, import.meta.url)` as an asset or module context to
 * bundle and may parse it as code. The library resolves its own runtime assets (see src/core/assets.ts), so both
 * arguments are hidden behind names that bundlers leave alone.
 */
function opaqueAssetUrls(): Plugin {
  const re = /new URL\((["'`])(\.{1,2}\/(?:assets|chunks)\/[^"'`]+)\1,\s*import\.meta\.url\)/g;
  return {
    name: 'snx-opaque-asset-urls',
    apply: 'build',
    renderChunk(code) {
      if (!re.test(code)) return null;
      re.lastIndex = 0;
      // webpack also rewrites `new URL(<expr>, import.meta.url)` into a module context, so the base goes through a
      // variable too. setAssetBaseUrl() maps every asset onto the host's base by file name (src/core/assets.ts).
      const out = code.replace(re, (_m, q, path) => `new URL(__snxAssetPath(${q}${path}${q}), __snxModuleUrl)`);
      return { code: `const __snxAssetPath = (p) => p;\nconst __snxModuleUrl = import.meta.url;\n${out}`, map: null };
    },
  };
}

function dropWorkerSourceMaps(): Plugin {
  return {
    name: 'snx-drop-worker-source-maps',
    generateBundle(_options, bundle) {
      for (const [name, file] of Object.entries(bundle)) {
        if (name.endsWith('.map')) delete bundle[name];
        else if (file.type === 'chunk') {
          file.code = file.code.replace(/\n?\/\/# sourceMappingURL=\S+\s*$/, '\n');
          file.map = null;
        }
      }
    },
  };
}

export default defineConfig(({ command }) => ({
  root: '.',
  // The library resolves its runtime assets (pdf.js workers, cmaps, fonts, wasm, save worker) relative
  // to its own module URL, so a host can serve dist/ from any path.
  base: command === 'build' ? './' : '/',
  plugins: [thirdPartyLicences(), opaqueAssetUrls()],
  server: { port: 5310 },
  build: {
    lib: {
      // Separate entries so hosts can import the headless APIs without the UI (and in Web Workers).
      entry: {
        'snx-office': resolve(import.meta.dirname, 'src/index.ts'),
        sheets: resolve(import.meta.dirname, 'src/headless/sheets.ts'),
        pdf: resolve(import.meta.dirname, 'src/headless/pdf.ts'),
      },
      formats: ['es'],
      fileName: (_format, name) => `${name}.js`,
    },
    rollupOptions: {
      external: [],
      output: {
        chunkFileNames: 'chunks/[name]-[hash].js',
        assetFileNames: 'assets/[name]-[hash][extname]',
      },
    },
    target: 'es2022',
    sourcemap: true,
  },
  worker: {
    format: 'es',
    // No source map for the save worker: hosts copy assets/ wholesale into their deploys and users never need it.
    plugins: () => [opaqueAssetUrls(), dropWorkerSourceMaps()],
    // Fixed name so hosts that relocate assets (setAssetBaseUrl) can find it.
    rollupOptions: { output: { entryFileNames: 'assets/pdf-save-worker.js', chunkFileNames: 'assets/pdf-save-worker-[name]-[hash].js' } },
  },
  test: { environment: 'jsdom', include: ['src/**/*.test.ts'], testTimeout: 20000 },
}));
