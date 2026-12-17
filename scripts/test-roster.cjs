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
const archiveData=[];
const matrixValues=new Map([['4:14',true]]);
const formulaValues=new Map();
const archiveSheetStub={
 getLastRow:()=>archiveData.length+1,
 setFrozenRows:()=>{},
 getRange:(r,c,h,w)=>({
  getDisplayValues:()=>r===1?[['date','memberId','name','status','updatedAt']]:archiveData.slice(r-2,r-2+h).map(row=>row.slice(c-1,c-1+w).map(String)),
  getValues:()=>r===1?[['date','memberId','name','status','updatedAt']]:archiveData.slice(r-2,r-2+h).map(row=>row.slice(c-1,c-1+w)),
  setValues:values=>values.forEach((value,index)=>{archiveData[r-2+index]=value;}),
 })
};
const typeData=[];
const typeWrites=[];
const typeValuesByCell=new Map();
const columnIndex=cell=>{const match=cell.match(/^([A-Z]+)(\d+)$/);let column=0;for(const ch of match[1])column=column*26+ch.charCodeAt(0)-64;return {row:Number(match[2]),column};};
const typesSheetStub={
 getMaxRows:()=>1000,getMaxColumns:()=>26,isSheetHidden:()=>true,hideSheet:()=>{},
 insertRowsAfter:()=>{},insertColumnsAfter:()=>{},
 getRange:(r,c,h,w)=>({getValue:()=>typeValuesByCell.get(`${r}:${c}`)||'',getValues:()=>Array.from({length:h},(_,ri)=>Array.from({length:w},(_,ci)=>typeValuesByCell.get(`${r+ri}:${c+ci}`)||'')),setValue:value=>{typeValuesByCell.set(`${r}:${c}`,value);},clearContent:()=>{typeValuesByCell.delete(`${r}:${c}`);}}),
 getRangeList:cells=>({setValue:value=>{const list=Array.from(cells);typeWrites.push({cells:list,value});list.forEach(cell=>{const pos=columnIndex(cell);typeValuesByCell.set(`${pos.row}:${pos.column}`,value);});},clearContent:()=>{const list=Array.from(cells);typeWrites.push({cells:list,value:''});list.forEach(cell=>{const pos=columnIndex(cell);typeValuesByCell.delete(`${pos.row}:${pos.column}`);});}})
};
const sheet = {
 getLastRow:()=>rows.length+3, getLastColumn:()=>15,getMaxRows:()=>rows.length+3,getMaxColumns:()=>15,
 getConditionalFormatRules:()=>[],setConditionalFormatRules:()=>{},
 getParent:()=>ss,
 insertRowBefore:r=>rows.splice(r-4,0,['','','','','','']),
 getRange:(r,c,h,w)=>({getDisplayValues:()=>{
  if(r===1)return [[...Array(13).fill(''),'1\uC6D4','']];
  if(r===2)return [[...Array(13).fill(''),'3','10']];
  if(c===12&&w===2)return [];
  if(c===2&&w===6)return rows;
  if(c===4&&w===1)return rows.map(row=>[row[2]]);
  throw new Error(`unexpected display range ${r}:${c}:${h}:${w}`);
 },getValues:()=>{
  if(c>=13){reads++;return Array.from({length:h},(_,ri)=>Array.from({length:w},(_,ci)=>matrixValues.get(`${r+ri}:${c+ci}`)||false));}
  return Array.from({length:h},(_,ri)=>Array.from({length:w},(_,ci)=>typeValuesByCell.get(`${r+ri}:${c+ci}`)||''));
 },
  getFormulas:()=>Array.from({length:h},(_,ri)=>Array.from({length:w},(_,ci)=>formulaValues.get(`${r+ri}:${c+ci}`)||'')),
  setFormulas:values=>values.forEach((line,ri)=>line.forEach((value,ci)=>formulaValues.set(`${r+ri}:${c+ci}`,value))),
  setValues:values=>{if(c>=13)values.forEach((line,ri)=>line.forEach((value,ci)=>matrixValues.set(`${r+ri}:${c+ci}`,value)));else rows[r-4]=values[0];},setNumberFormat:()=>{},setValue:value=>{if(c>=13)matrixValues.set(`${r}:${c}`,value);else rows[r-4][c-2]=value;},removeCheckboxes:()=>{},
  copyTo:()=>{}
 }),
 isRowHiddenByUser:r=>r===6, isRowHiddenByFilter:r=>r===7,
 getRangeList:cells=>({setValue:value=>{const list=Array.from(cells);writes.push({cells:list,value});list.forEach(cell=>{const pos=columnIndex(cell);matrixValues.set(`${pos.row}:${pos.column}`,value);});}}),
};
const ss={getSheetByName:name=>name==='GuestAttendance'?archiveSheetStub:name==='AttendanceTypes'?typesSheetStub:name.startsWith('2027')?sheet:null,insertSheet:name=>name==='AttendanceTypes'?typesSheetStub:archiveSheetStub};
backend.SpreadsheetApp={openById:id=>{assert.equal(id,sourceId);return ss;},BooleanCriteria:{CUSTOM_FORMULA:'CUSTOM_FORMULA'},newConditionalFormatRule:()=>({whenFormulaSatisfied(){return this;},setBackground(){return this;},setRanges(){return this;},build(){return {getBooleanCondition:()=>null};}})};
const scriptProperties={getProperties:()=>({}),setProperties:()=>{},getProperty:()=>null,setProperty:()=>{}};
backend.PropertiesService={getScriptProperties:()=>scriptProperties};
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
assert.equal(matrixValues.get('4:14'),'O');
assert.ok(formulaValues.get('4:9').includes('"O"') && formulaValues.get('4:9').includes('\u25B3'));
matrixValues.set('5:14',true);
typeValuesByCell.set('5:14','guest');
backend.ensureSymbolAttendance_(ss,sheet);
assert.equal(matrixValues.get('5:14'),'\u25B3');
matrixValues.delete('5:14');
typeValuesByCell.delete('5:14');
assert.equal(reads,3);
assert.equal(result.sourceSpreadsheetId,sourceId);
assert.equal(backend.matrixDateColumn_(sheet,'2026-01-03'),0);
assert.equal(backend.matrixDateColumn_(sheet,'2027-01-10'),15);
const movedDateSheet = {getLastColumn:()=>15,getRange:r=>({getDisplayValues:()=>[r===1?[...Array(12).fill(''),'1월','','2월']:[...Array(12).fill(''),'3','10','7']]})};
assert.equal(backend.matrixDateColumn_(movedDateSheet,'2027-01-03'),13);
assert.equal(backend.matrixDateColumn_(movedDateSheet,'2027-01-10'),14);
assert.equal(backend.matrixDateColumn_(movedDateSheet,'2027-02-07'),15);
assert.equal(backend.pull_('2027-01-04').attendanceDateAvailable,false);
const countFormulas=new Map();
const countSheet={getParent:()=>ss,insertRowAfter:()=>{},getLastRow:()=>6,getRange:(r,c,h,w)=>({
  getFormulas:()=>Array.from({length:h},(_,ri)=>Array.from({length:w},(_,ci)=>countFormulas.get(`${r+ri}:${c+ci}`)||'')),
  setFormulas:values=>values.forEach((line,ri)=>line.forEach((value,ci)=>countFormulas.set(`${r+ri}:${c+ci}`,value))),
  setValues:()=>{},getDisplayValues:()=>r===1&&c===11?Array.from({length:h},(_,ri)=>[ri===5?'전체 출석':'']):Array.from({length:h},()=>[''])
})};
backend.ensureAttendanceCountFormulas_(countSheet,[{row:4},{row:5}],64);
assert.equal(countFormulas.get('4:9'),'=COUNTIF(M4:BL4,"O")+COUNTIF(M4:BL4,"\u25B3")');
assert.equal(countFormulas.get('6:13'),'=COUNTIF(M4:M5,"O")');
assert.equal(countFormulas.get('7:13'),'=COUNTIF(M4:M5,"△")');
backend.syncAttendance_('2027-01-03',result.members.filter(m=>m.isMember).map(m=>({memberId:m.id,status:'present'})));
assert.deepEqual(writes,[{cells:['N4','N7'],value:'O'}]);
const guest = result.members.find(m=>!m.isMember);
writes.length=0;
backend.syncAttendance_('2027-01-03',[{memberId:guest.id,status:'present'}]);
assert.deepEqual(writes,[{cells:['N5'],value:'\u25B3'}]);
writes.length=0;
backend.syncAttendance_('2027-01-03',[{memberId:guest.id,status:''}]);
assert.deepEqual(writes,[{cells:['N5'],value:''}]);
typeWrites.length=0;
const sheetMember=result.members.find(m=>m.isMember);
const oldMembershipLabel=rows[0][2];
matrixValues.delete('4:14');
backend.syncAttendance_('2027-01-03',[{memberId:sheetMember.id,status:'present',guest:{name:sheetMember.name,isMember:false}}]);
assert.ok(writes.some(write=>write.value==='\u25B3'&&write.cells.includes('N4')));
assert.equal(rows[0][2],'\uBE44\uD68C');
rows[0][2]=oldMembershipLabel;
typeWrites.length=0;
 writes.length=0;
backend.syncAttendance_('2027-01-03',[{memberId:sheetMember.id,status:'present'}]);
assert.ok(writes.some(write=>write.value==='\u25B3'&&write.cells.includes('N4')));
assert.equal(matrixValues.get('4:14'),'\u25B3');
archiveData.length=0;
archiveData.push(['2027-01-03',sheetMember.id,sheetMember.name,'present','2027-01-03T02:00:00.000Z']);
matrixValues.set('4:14','O');
typeWrites.length=0;
 writes.length=0;
backend.syncAttendance_('2027-01-03',[{memberId:sheetMember.id,status:'present'}]);
assert.ok(writes.some(write=>write.value==='O'&&write.cells.includes('N4')));
assert.equal(matrixValues.get('4:14'),'O');
assert.equal(archiveData[0][3],'');
console.log('PASS: stored O/triangle symbols remain stable across membership changes');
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
vm.runInContext(source.slice(0,source.lastIndexOf('  ensureSyncUI();'))+'\nglobalThis.test={mergeRemoteData,attendanceMembers,attendanceSyncMembers,nameStatus,profileName,normalizeMember,stableMemberId,get:()=>state,set:v=>{state=v;}};})();',app);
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
const newGuest={id:t.stableMemberId({name:'NewGuest',peerGroup:''}),name:'NewGuest',tag:'기타',isMember:false,active:true,peerGroup:'',guest:true};
t.set({members:[newGuest],pendingGuestIds:[newGuest.id],groups:[],attendance:{'2027-01-03':{[newGuest.id]:{status:'present'}}},syncDirty:true});
t.mergeRemoteData(result,'2027-01-03',false);
assert.equal(t.get().members.some(member=>member.id===newGuest.id),true);
assert.equal(t.attendanceMembers().some(member=>member.id===newGuest.id),true);
assert.equal(t.stableMemberId({...newGuest,isMember:true}),newGuest.id);
console.log('PASS: newly added guests survive the pre-upload pull and retain identity when becoming members');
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

// Unregistered guests are stored by date and identity outside the attendance matrix.
const archiveRows=[];
const archiveSheet={
 getLastRow:()=>archiveRows.length+1,
 getRange:(r,c,h,w)=>({
  getDisplayValues:()=>r===1?[['date','memberId','name','status','updatedAt']]:archiveRows.slice(r-2,r-2+h).map(row=>row.slice(c-1,c-1+w).map(String)),
  getValues:()=>r===1?[['date','memberId','name','status','updatedAt']]:archiveRows.slice(r-2,r-2+h).map(row=>row.slice(c-1,c-1+w)),
  setValues:values=>{values.forEach((value,index)=>{archiveRows[r-2+index]=value;});}
 })
};
backend.SpreadsheetApp={CopyPasteType:{PASTE_FORMAT:1,PASTE_DATA_VALIDATION:2},openById:()=>({getSheetByName:name=>name==='GuestAttendance'?archiveSheet:name==='AttendanceTypes'?typesSheetStub:name.startsWith('2027')?sheet:null,insertSheet:()=>typesSheetStub})};
backend.PropertiesService={getScriptProperties:()=>({getProperty:()=> '1',setProperty:()=>{},getProperties:()=>({}),setProperties:()=>{}})};
const unregisteredId='2027-ArchiveGuest%7C';
backend.syncAttendance_('2027-01-03',[{memberId:unregisteredId,status:'present',updatedAt:'2027-01-03T02:00:00.000Z',guest:{name:'ArchiveGuest',isMember:false}}]);
assert.equal(archiveRows.length,1);
assert.deepEqual(Array.from(archiveRows[0].slice(0,4)),['2027-01-03',unregisteredId,'ArchiveGuest','present']);
backend.syncAttendance_('2027-01-03',[{memberId:unregisteredId,status:'',updatedAt:'2027-01-03T03:00:00.000Z',guest:{name:'ArchiveGuest',isMember:false}}]);
assert.equal(archiveRows.length,1);
assert.equal(archiveRows[0][3],'');
backend.syncAttendance_('2027-01-03',[{memberId:unregisteredId,status:'present',updatedAt:'2027-01-03T04:00:00.000Z',guest:{name:'ArchiveGuest',isMember:false}}]);
const convertedRow=rows.find(row=>row[1]==='ArchiveGuest');
assert.ok(convertedRow);
assert.equal(convertedRow[2],'\uBE44\uD68C');
const addedGuestPull=backend.pull_('2027-01-03');
const addedGuest=addedGuestPull.members.find(member=>member.id===unregisteredId);
assert.equal(addedGuest?.isMember,false);
assert.equal(addedGuestPull.attendanceMemberIds.includes(unregisteredId),false);
assert.equal(addedGuestPull.attendance.find(item=>item.memberId===unregisteredId)?.status,'present');
convertedRow[2]=memberLabel;
const convertedPull=backend.pull_('2027-01-03');
const converted=convertedPull.members.find(member=>member.name==='ArchiveGuest');
assert.ok(converted?.isMember);
assert.equal(convertedPull.attendance.find(item=>item.memberId===converted.id)?.status,'present');
console.log('PASS: guest records are date-keyed and historical presence follows the person into membership');

// A stale guest archive must not recolor a cell already classified as member attendance.
archiveData.length=0;
archiveData.push(['2027-01-03','member-id','Member','present','2027-01-03T02:00:00.000Z']);
archiveData.push(['2027-01-03','guest-id','Nonmember','present','2027-01-03T02:00:00.000Z']);
typeValuesByCell.set('4:14','member');
typeValuesByCell.delete('5:14');
backend.migrateGuestAttendance_(ss,[{id:'member-id',name:'Member',isMember:false}]);
assert.equal(matrixValues.get('4:14'),'O');
console.log('PASS: membership changes preserve explicit historical attendance marks');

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
backend.SpreadsheetApp = {openById:()=>({getSheetByName:name=>name==='2027청년회 모임'?profileSheet:name==='2027구역편성'?leaderSheet:null})};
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

// Date navigation is immediate and loads the new date right away even while a sync is in progress.
const navigation = vm.createContext({localStorage:{getItem:()=>null},console,clearTimeout,document:{querySelector:()=>({value:''})}});
vm.runInContext(source.slice(0,source.lastIndexOf('  ensureSyncUI();')) + `
globalThis.navigation = {
  dates: meetingDates, cells: calendarCells, change: changeAttendanceDate, date:()=>selectedDate, sync: syncNow,
  staleSetup:()=>{
    selectedDate='2027-01-03'; state=emptyState(); state.syncDirty=false; syncBusy=false;
    globalThis.merged=[]; renderAttendance=()=>{}; renderAll=()=>{}; showToast=()=>{}; showSyncStatus=()=>{}; saveState=()=>{};
    getSyncConfig=()=>({url:'https://script.google.com/macros/s/test/exec',key:'x'});
    mergeRemoteData=(remote,date)=>{ globalThis.merged.push(date); };
    jsonpPull=async(config,date)=>{ selectedDate='2027-01-10'; return {ok:true,date,attendanceDateAvailable:true}; };
  },
  setup:(busy)=>{
    selectedDate='2027-01-03'; state=emptyState(); state.syncDirty=true;
    globalThis.calls=[]; renderAttendance=()=>{}; renderAll=()=>{}; showToast=()=>{};
    getSyncConfig=()=>({url:'https://script.google.com/macros/s/test/exec',key:'x'});
    jsonpPull=async(config,date)=>{ globalThis.calls.push(date); return {ok:true,date,sourceSpreadsheetId:SOURCE_SPREADSHEET_ID,rosterSource:'2027-main-sheet',attendanceMemberIds:[],members:[],groups:[],attendance:[],attendanceDateAvailable:true}; };
    mergeRemoteData=()=>{}; saveState=()=>{}; syncBusy=busy; dateChangeBusy=false;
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
  n.setup(true); await n.change('2027-01-10');
  assert.equal(n.date(),'2027-01-10');
  assert.deepEqual(Array.from(navigation.calls),['2027-01-10']);
  n.setup(false); await n.change('2027-01-17');
  assert.deepEqual(Array.from(navigation.calls),['2027-01-17']);
  assert.equal(n.date(),'2027-01-17');
  await n.change('2026-12-27'); assert.equal(n.date(),'2027-01-17');
  n.staleSetup(); assert.equal(await n.sync({quiet:true}),false);
  assert.deepEqual(Array.from(navigation.merged),[]); // stale pull for the previous date is discarded
  console.log('PASS: weekly date list, immediate navigation during sync, year boundaries');
})().catch(error=>{console.error(error);process.exitCode=1;});
