const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const sourceId = 'test-spreadsheet-id';
const memberLabel = '\uD68C\uC6D0';
const backend = vm.createContext({ATTENDANCE_SERVER_CONFIG:{spreadsheetId:sourceId}});
vm.runInContext(fs.readFileSync('Code.gs', 'utf8'), backend);
const rows = [
 ['02','Member',memberLabel,'','','1'], ['03','Nonmember','\uBE44\uD68C','','','Management'],
 ['04','Hidden',memberLabel,'','',''], ['05','Filtered',memberLabel,'','',''],
 ['2','Member',memberLabel,'','','1'], ['06','Nonmember','\uBE44\uD68C\uC6D0','','',''],
];
let reads = 0;
const writes = [];
const sheet = {
 getLastRow:()=>rows.length+3, getLastColumn:()=>15,
 getRange:(r,c,h,w)=>({getDisplayValues:()=>{
  if(r===1)return [[...Array(13).fill(''),'1\uC6D4','']];
  if(r===2)return [[...Array(13).fill(''),'3','10']];
  assert.equal(c,2);assert.equal(w,6);return rows;
 },getValues:()=>{reads++;return rows.map((_,i)=>[i===0]);}}),
 isRowHiddenByUser:r=>r===6, isRowHiddenByFilter:r=>r===7,
 getRangeList:cells=>({setValue:value=>writes.push({cells:Array.from(cells),value})}),
};
const ss={getSheetByName:name=>name.startsWith('2027')?sheet:null};
backend.SpreadsheetApp={openById:id=>{assert.equal(id,sourceId);return ss;}};
backend.PropertiesService={getScriptProperties:()=>({getProperties:()=>({}),setProperties:()=>{}})};
backend.LockService={getScriptLock:()=>({waitLock(){},releaseLock(){}})};
const result=backend.pull_('2027-01-03');
assert.equal(result.members.length,5);
assert.equal(result.attendanceMemberIds.length,2);
assert.equal(result.members.filter(m=>!m.isMember).length,2);
assert.equal(result.members.find(m=>m.name==='Member').peerGroup,'02');
assert.equal(result.members.find(m=>m.name==='Filtered').hidden,false);
assert.equal(result.members.find(m=>m.name==='Hidden').hidden,true);
assert.ok(result.attendanceMemberIds.includes(result.members.find(m=>m.name==='Filtered').id));
assert.equal(result.attendance[0].status,'present');
assert.equal(reads,1);
assert.equal(result.sourceSpreadsheetId,sourceId);
assert.equal(backend.matrixDateColumn_(sheet,'2026-01-03'),0);
assert.equal(backend.matrixDateColumn_(sheet,'2027-01-10'),15);
const movedDateSheet = {getLastColumn:()=>15,getRange:r=>({getDisplayValues:()=>[r===1?[...Array(12).fill(''),'1월','','2월']:[...Array(12).fill(''),'3','10','7']]})};
assert.equal(backend.matrixDateColumn_(movedDateSheet,'2027-01-03'),13);
assert.equal(backend.matrixDateColumn_(movedDateSheet,'2027-01-10'),14);
assert.equal(backend.matrixDateColumn_(movedDateSheet,'2027-02-07'),15);
assert.equal(backend.pull_('2027-01-04').attendanceDateAvailable,false);
backend.syncAttendance_('2027-01-03',result.members.filter(m=>m.isMember).map(m=>({memberId:m.id,status:'present'})));
assert.deepEqual(writes,[{cells:['N4','N7'],value:true}]);
const guest = result.members.find(m=>!m.isMember);
writes.length=0;
backend.syncAttendance_('2027-01-03',[{memberId:guest.id,status:'present'}]);
assert.deepEqual(writes,[{cells:['N5'],value:true}]);
writes.length=0;
backend.syncAttendance_('2027-01-03',[{memberId:guest.id,status:''}]);
assert.deepEqual(writes,[{cells:['N5'],value:false}]);
const originalGetRange=sheet.getRange;
sheet.getRange=(r,c,h,w)=>r===4&&c===14?{getValues:()=>rows.map((_,i)=>[i===0||i===1])}:originalGetRange(r,c,h,w);
const guestResult=backend.pull_('2027-01-03');
assert.equal(guestResult.attendanceMemberIds.includes(guest.id),false);
assert.equal(guestResult.attendance.find(a=>a.memberId===guest.id).status,'present');
assert.equal(guestResult.members.find(m=>m.id===guest.id).isMember,false);
assert.equal(guestResult.supportsNonmemberAttendance,true);
sheet.getRange=originalGetRange;
// The app only reads its new 2027 cache; old member IDs never enter a push.
const keys=[];
const app=vm.createContext({ATTENDANCE_CONFIG:{spreadsheetId:sourceId},localStorage:{getItem:key=>{keys.push(key);return null;}},console});
const source=fs.readFileSync('app.js','utf8');
vm.runInContext(source.slice(0,source.lastIndexOf('  ensureSyncUI();'))+'\nglobalThis.test={mergeRemoteData,attendanceMembers,attendanceSyncMembers,nameStatus,profileName,normalizeMember,get:()=>state,set:v=>{state=v;}};})();',app);
assert.deepEqual(keys,['attendance-app-2027-v1']);
const t=app.test;
t.set({members:[],groups:[],attendance:{}});
t.mergeRemoteData(guestResult,'2027-01-03');
assert.equal(t.attendanceMembers().some(m=>m.id===guest.id),true);
assert.equal(t.get().members.find(m=>m.id===guest.id).isMember,false);
assert.equal(t.attendanceSyncMembers('2027-01-10').some(m=>m.id===guest.id),false);
t.get().attendance['2027-01-03'][guest.id]={status:''};
assert.equal(t.attendanceMembers().some(m=>m.id===guest.id),false);
assert.equal(t.attendanceSyncMembers('2027-01-03').some(m=>m.id===guest.id),true);
t.mergeRemoteData(result,'2027-01-03');
assert.equal(t.attendanceMembers().some(m=>m.id===guest.id),false);
console.log('PASS: guest attendance writes/cancellation, unchanged membership, date isolation, pull and upload handling');
t.set({members:[{id:'old',name:'Member'},{id:'duplicate',name:'Member'},{id:'2026-only',name:'Old'}],groups:[],attendance:{}});
t.mergeRemoteData(result,'2027-01-03');
assert.equal(t.get().members.length,5);
assert.equal(t.attendanceMembers().length,2);
t.mergeRemoteData(result,'2027-01-03');assert.equal(t.get().members.length,5);
assert.throws(()=>t.mergeRemoteData({...result,sourceSpreadsheetId:'old-sheet'},'2027-01-03'));
const changed={...result,attendanceMemberIds:[],attendance:[],members:result.members.map(m=>({...m,isMember:false}))};
t.mergeRemoteData(changed,'2027-01-03');assert.equal(t.attendanceMembers().length,0);assert.equal(t.get().members.length,5);
const m=result.members[0];t.set({members:[{...m,groupId:'pending'}],pendingMemberIds:[m.id],groups:[],attendance:{},syncDirty:true});
t.mergeRemoteData(result,'2027-01-03');assert.equal(t.get().members[0].groupId,'pending');
t.get().pendingMemberIds=[];t.get().syncDirty=false;t.mergeRemoteData(result,'2027-01-03');assert.equal(t.get().members[0].groupId,m.groupId);
console.log('PASS: 2027 source isolation, exact membership, duplicate removal, explicit hidden rows excluded, filtered rows retained, dates, attendance writes, cache isolation, pending edits');

// Reject stale 2026 app uploads before touching any sheet.
backend.authorized_ = () => true;
backend.console = {error(){}};
backend.ContentService = {createTextOutput: text => text};
let staleWrites = 0;
backend.syncGroups_ = () => { staleWrites++; };
assert.equal(backend.doPost({parameter:{action:'push'},postData:{contents:JSON.stringify({sourceSpreadsheetId:'2026'})}}),'error');
assert.equal(staleWrites, 0);
const sourceText=fs.readFileSync('app.js','utf8');
assert.equal(sourceText.includes('maybeLoadInitialRoster'),false);
assert.equal(fs.readFileSync('scripts/copy-web.mjs','utf8').includes('initial-roster.json'),false);

const nonmember = result.members.find(member => !member.isMember);
t.set({members:[{...nonmember,isMember:true}],pendingMemberIds:[nonmember.id],groups:[],attendance:{},syncDirty:true});
t.mergeRemoteData(result,'2027-01-03');
assert.ok(t.attendanceMembers().some(member=>member.id===nonmember.id));
assert.equal(t.get().members.find(member=>member.id===nonmember.id).isMember,true);
t.set({members:[{...m,isMember:false}],pendingMemberIds:[m.id],groups:[],attendance:{},syncDirty:true});
t.mergeRemoteData(result,'2027-01-03');
assert.equal(t.attendanceMembers().some(member=>member.id===m.id),true); // Keep today's attendance even when membership is removed.
t.get().attendance['2027-01-03'][m.id]={status:''};
assert.equal(t.attendanceMembers().some(member=>member.id===m.id),false);
writes.length=0;
backend.syncMembers_([{...nonmember,isMember:true},{...m,isMember:false}]);
assert.ok(writes.some(write=>write.value===memberLabel && write.cells.includes('D5')));
assert.ok(writes.some(write=>write.value==='\uBE44\uD68C' && write.cells.includes('D4')));
assert.equal(writes.some(write=>write.cells.some(cell=>cell.startsWith('C'))),false);
console.log('PASS: pending membership survives pull, both attendance directions, writes exact sheet membership labels');
const placeholder = backend.matrixRoster_({}, [], [{name:'Placeholder',peerGroup:'02',isMember:false,hidden:false,groupName:'???',row:4}])[0];
assert.equal(placeholder.groupId, '');
assert.equal(placeholder.groupName, '');

// Profile edits survive the initial pull and are stored without changing person IDs.
t.set({members:[{...m,name:'Renamed',tag:'군복무'}],pendingMemberIds:[m.id],groups:[],attendance:{},syncDirty:true});
t.mergeRemoteData(result,'2027-01-03');
assert.equal(t.get().members[0].name,'Renamed');
assert.equal(t.get().members[0].tag,'군복무');
const properties = {};
backend.PropertiesService = {getScriptProperties:()=>({getProperties:()=>properties,setProperties:v=>Object.assign(properties,v)})};
const profileRows = [['02','Original',memberLabel,'','','1구역']];
const leaderRows = [['구역','구역장 이름'],['1구역','Original']];
const profileSheet = {
 getLastRow:()=>4,isRowHiddenByUser:()=>false,isRowHiddenByFilter:()=>false,
 getRange:()=>({getDisplayValues:()=>profileRows}),
 getRangeList:cells=>({setValue:value=>cells.forEach(cell=>{profileRows[0][{C:1,D:2,G:5}[cell[0]]]=value;})})
};
const leaderSheet = {getDataRange:()=>({getDisplayValues:()=>leaderRows}),getRange:(r,c)=>({setValue:v=>{leaderRows[r-1][c-1]=v;}})};
backend.SpreadsheetApp = {openById:()=>({getSheetByName:name=>name==='2027청년부 모임'?profileSheet:name==='2027구역편성'?leaderSheet:null})};
const original = backend.matrixRoster_(profileSheet,[])[0];
backend.syncMembers_([{...original,name:'Renamed',tag:'군복무',profileChanged:true}]);
assert.equal(profileRows[0][1],'Renamed(군복무)');
assert.equal(leaderRows[1][1],'Renamed');
let updated = backend.matrixRoster_(profileSheet,[])[0];
assert.equal(updated.id,original.id);
assert.equal(updated.tag,'군복무');
backend.syncMembers_([{...updated,tag:'유학',profileChanged:true}]);
assert.equal(profileRows[0][1],'Renamed(유학)');
updated = backend.matrixRoster_(profileSheet,[])[0];
assert.equal(updated.id,original.id);
backend.syncMembers_([{...updated,tag:'일반',profileChanged:true}]);
assert.equal(profileRows[0][1],'Renamed');
assert.equal(backend.matrixRoster_(profileSheet,[])[0].id,original.id);
assert.equal(backend.matrixRoster_(profileSheet,[])[0].tag,'일반');
// Old app payloads must not overwrite profile information.
backend.syncMembers_([{...original,name:'Stale',tag:'군복무'}]);
assert.equal(profileRows[0][1],'Renamed');
console.log('PASS: profile pull preservation, name/status writes, stable IDs, leader rename, status removal, old-client safety');
assert.equal(t.nameStatus('테스트청년(군복무)'), '군복무');
assert.equal(t.nameStatus('테스트청년\n(군복무)'), '군복무');
assert.equal(t.normalizeMember({name:'테스트청년(군복무)',tag:'일반'}).tag,'군복무');
assert.equal(t.profileName('테스트청년\n(군복무)','일반'),'테스트청년');
assert.equal(t.profileName('테스트청년(군복무)','군복무'),'테스트청년(군복무)');
assert.equal(t.profileName('테스트청년(군복무)','유학'),'테스트청년(유학)');
assert.equal(t.normalizeMember({name:'테스트청년\n(군복무)',tag:'군복무'}).name,'테스트청년(군복무)');
console.log('PASS: automatic name classification and annotation removal/replacement');

// Date navigation saves the previous day before loading the next one.
const navigation = vm.createContext({localStorage:{getItem:()=>null},console,clearTimeout,document:{querySelector:()=>({value:''})}});
vm.runInContext(source.slice(0,source.lastIndexOf('  ensureSyncUI();')) + `
globalThis.navigation = {
  dates: meetingDates, cells: calendarCells, change: changeAttendanceDate, date:()=>selectedDate,
  setup:(saveWorks)=>{
    selectedDate='2027-01-03'; state=emptyState(); state.syncDirty=true;
    globalThis.calls=[]; renderAttendance=()=>{}; showToast=()=>{};
    syncNow=async()=>{ globalThis.calls.push(selectedDate); if(saveWorks) state.syncDirty=false; return saveWorks; };
  }
};})();`,navigation);
(async()=>{
  const n=navigation.navigation;
  assert.equal(n.dates().length,52);
  assert.equal(n.dates()[51],'2027-12-26');
  const january = n.cells(0);
  assert.equal(january.length,42);
  assert.equal(january[5].date,'2027-01-01');
  assert.deepEqual(Array.from(january.filter(cell=>cell?.selectable).map(cell=>cell.date)),Array.from(n.dates().filter(date=>date.startsWith('2027-01'))));
  const february = n.cells(1);
  assert.equal(february.filter(Boolean).length,28);
  assert.equal(february.filter(cell=>cell?.selectable).length,4);
  n.setup(false); await n.change('2027-01-10');
  assert.equal(n.date(),'2027-01-03');
  n.setup(true); await n.change('2027-01-10');
  assert.deepEqual(Array.from(navigation.calls),['2027-01-03','2027-01-10']);
  assert.equal(n.date(),'2027-01-10');
  await n.change('2026-12-27'); assert.equal(n.date(),'2027-01-10');
  console.log('PASS: weekly date list, save-before-navigation, failed-save protection, year boundaries');
})().catch(error=>{console.error(error);process.exitCode=1;});
