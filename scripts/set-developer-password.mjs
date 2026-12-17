import { readFile, writeFile } from 'node:fs/promises';
import { randomBytes, pbkdf2Sync } from 'node:crypto';
if (!process.stdin.isTTY) throw new Error('터미널에서 실행해 주세요.');
process.stdout.write('개발자 비밀번호 (12자 이상, 입력 숨김): ');
process.stdin.setRawMode(true);
process.stdin.resume();
let password = '';
process.stdin.on('data', async chunk => {
  const text = chunk.toString();
  if (text === '\u0003') process.exit(1);
  if (text === '\r' || text === '\n') {
    process.stdin.setRawMode(false); process.stdin.pause();
    if (password.length < 12) { console.error('\n12자 이상 입력해 주세요.'); process.exitCode=1; return; }
    const salt = randomBytes(16).toString('hex');
    const hash = pbkdf2Sync(password, Buffer.from(salt,'hex'),600000,32,'sha256').toString('hex');
    password='';
    const env = await readFile('.env.local','utf8');
    await writeFile('.env.local',env.replace(/^DEVELOPER_VERIFIER=.*(?:\r?\n|$)/gm,'').trimEnd()+'\nDEVELOPER_VERIFIER='+salt+':'+hash+'\n');
    console.log('\n설정 완료. npm run android:sync 후 앱을 빌드하세요.');
  } else if (text === '\u007f' || text === '\b') password=password.slice(0,-1);
  else password += text.replace(/[\r\n]/g,'');
});
