import { readFile } from 'node:fs/promises';
import { parseEnv } from 'node:util';

export function parseLocalConfig(text) {
  const env = parseEnv(text);
  const spreadsheetId = (env.SPREADSHEET_ID || '').trim();
  const syncUrl = (env.SYNC_WEB_APP_URL || '').trim();
  if (!/^[A-Za-z0-9_-]+$/.test(spreadsheetId)) throw new Error('.env.local의 SPREADSHEET_ID를 입력해 주세요.');
  if (syncUrl && !/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(syncUrl)) {
    throw new Error('.env.local의 SYNC_WEB_APP_URL을 확인해 주세요.');
  }
  return { developerVerifier: env.DEVELOPER_VERIFIER || '', spreadsheetId, syncUrl, syncKey: env.SYNC_ACCESS_KEY || '', organizationName: env.ORGANIZATION_NAME || '청년부' };
}

export async function readLocalConfig() {
  try {
    return parseLocalConfig(await readFile('.env.local', 'utf8'));
  } catch (error) {
    if (error.code === 'ENOENT') throw new Error('.env.example을 .env.local로 복사하고 연결 정보를 입력한 뒤 다시 실행해 주세요.');
    throw error;
  }
}

export function scriptJSON(value) {
  return JSON.stringify(value).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
}
