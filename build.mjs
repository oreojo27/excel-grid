// Bundles the server, UI and dependencies into one file, so the plugin runs without npm install.
import { build } from 'esbuild';
await build({
  entryPoints: ['src/server.mjs'], outfile: 'dist/server.mjs',
  bundle: true, minify: true, platform: 'node', format: 'esm', target: 'node20',
  loader: { '.html': 'text' }, legalComments: 'external',
  banner: { js: "#!/usr/bin/env node\nimport { createRequire as __cr } from 'module'; const require = __cr(import.meta.url);" },
});
