import { copyFileSync } from 'node:fs';
copyFileSync('electron/preload.cjs','dist-main/preload.cjs');
