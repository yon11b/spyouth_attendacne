import { mkdir, readFile, writeFile, copyFile } from 'node:fs/promises';
import { readLocalConfig, scriptJSON } from './local-config.mjs';

const [html, css, js, backend, config] = await Promise.all([
  readFile('index.html', 'utf8'),
  readFile('styles.css', 'utf8'),
  readFile('app.js', 'utf8'),
  readFile('Code.gs', 'utf8'),
  readLocalConfig(),
]);
const clientConfig = `globalThis.ATTENDANCE_CONFIG = ${scriptJSON(config)};\n`;
const serverConfig = `const ATTENDANCE_SERVER_CONFIG = ${scriptJSON({spreadsheetId: config.spreadsheetId, developerLogKey: config.developerVerifier?.split(':')[1] || ''})};\n`;
const bundled = html
  .replace('<script src="config.local.js"></script>', () => `<script>\n${clientConfig}</script>`)
  .replace('<link rel="stylesheet" href="styles.css" />', () => `<style>\n${css}\n</style>`)
  .replace('<script src="app.js"></script>', () => `<script>\n${js}\n</script>`);
await mkdir('www', { recursive: true });
await mkdir('private', { recursive: true });
await Promise.all([
  writeFile('config.local.js', clientConfig, 'utf8'),
  writeFile('private/Config.gs', serverConfig, 'utf8'),
  writeFile('private/Code.gs', serverConfig + '\n' + backend, 'utf8'),
  writeFile('www/index.html', bundled, 'utf8'),
  copyFile('manifest.webmanifest', 'www/manifest.webmanifest'),
]);
console.log('로컬 설정으로 www/와 배포용 private/Code.gs를 만들었습니다.');
