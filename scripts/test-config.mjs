import assert from 'node:assert/strict';
import vm from 'node:vm';
import { parseLocalConfig, scriptJSON } from './local-config.mjs';

const config = parseLocalConfig('SPREADSHEET_ID=test-sheet\nSYNC_WEB_APP_URL=https://script.google.com/macros/s/test-deployment/exec\nSYNC_ACCESS_KEY="example # code"\nORGANIZATION_NAME=테스트 모임\n');
assert.equal(config.spreadsheetId, 'test-sheet');
assert.equal(config.syncKey, 'example # code');
assert.equal(config.organizationName, '테스트 모임');
assert.equal(parseLocalConfig('SPREADSHEET_ID=test-sheet').syncKey, '');
assert.throws(() => parseLocalConfig(''), /SPREADSHEET_ID/);
assert.throws(() => parseLocalConfig('SPREADSHEET_ID=test\nSYNC_WEB_APP_URL=https://example.com'), /SYNC_WEB_APP_URL/);
const tricky = { ...config, organizationName: '</script><script>example</script>', syncKey: 'quote"\\\n' };
const encoded = scriptJSON(tricky);
assert.equal(encoded.includes('</script>'), false);
assert.deepEqual(JSON.parse(encoded), tricky);
const context = vm.createContext({});
vm.runInContext(`globalThis.ATTENDANCE_CONFIG = ${encoded};`, context);
assert.equal(context.ATTENDANCE_CONFIG.syncKey, tricky.syncKey);
console.log('PASS: private config parsing, optional shared code, validation, safe bundle encoding');
