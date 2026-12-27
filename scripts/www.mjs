// Menyalin file web ke www/ untuk dibungkus Capacitor.
import { cpSync, mkdirSync, rmSync } from 'node:fs';
rmSync('www', { recursive: true, force: true });
mkdirSync('www');
for (const f of ['index.html', 'config.js', 'manifest.webmanifest', 'sw.js', 'icons']) {
  cpSync(f, 'www/' + f, { recursive: true });
}
