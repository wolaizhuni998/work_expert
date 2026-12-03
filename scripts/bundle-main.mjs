import {build} from 'esbuild';
await build({entryPoints:['electron/main.ts'],outfile:'dist-main/app.js',bundle:true,platform:'node',format:'esm',target:'node24',external:['electron'],banner:{js:"import {createRequire as __createRequire} from 'node:module';const require=__createRequire(import.meta.url);"}});
