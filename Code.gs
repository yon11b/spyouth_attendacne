/**
 * Version: v39 (2026-12-17, separate attendance totals, preserve removed-member history, developer log API, member info edit logs, registration details and JSON log column, member added time for recent sort, real push request JSON in log, two-line JSON cells, No. column = birth year, removed-member attendance sheet, totals from main sheet only, GuestAttendance removed)
 * Attendance cells store O for member attendance and △ for nonmember attendance.
 * Unchanged roster and group payloads skip full-sheet synchronization work.
 * Guest history migration and conditional formatting are skipped when already current.
 * Newly registered guests are added to the 2027 attendance sheet as nonmembers (비회).
 * Each historical attendance mark keeps the member or nonmember status from that date.
 * Google Apps Script backend for the Attendance PWA.
 * Bind this project to the target spreadsheet before deploying it as a web app.
 */
const SHEETS = {
  members: { name: 'Members', headers: ['id', 'name', 'tag', 'groupId', 'active', 'updatedAt', 'isMember', 'peerGroup'] },
  groups: { name: 'Groups', headers: ['id', 'name', 'active', 'updatedAt'] },
  attendance: { name: 'Attendance', headers: ['date', 'memberId', 'name', 'status', '출석체크', 'updatedAt'] }
};
// npm run copy:web generates private/Code.gs with this configuration prepended.
const SOURCE_SPREADSHEET_ID = ATTENDANCE_SERVER_CONFIG.spreadsheetId;
const MAIN_ATTENDANCE_SHEET = '2027\uCCAD\uB144\uD68C \uBAA8\uC784';
const GROUP_ROSTER_SHEET = '2027구역편성';
const MEMBER_TAG = '\uC77C\uBC18';
const LEGACY_MEMBER_TAG = '\uD68C\uC6D0';
const VALID_TAGS = ['\uC77C\uBC18', '\uAD70\uBCF5\uBB34', '\uC720\uD559'];
const VALID_STATUSES = ['', 'present', 'late', 'absent'];

function setupAttendanceSheets() {
  const ss = sourceSpreadsheet_();
  const definition = SHEETS.groups;
  const sheet = ss.getSheetByName(definition.name) || ss.insertSheet(definition.name);
  sheet.getRange(1, 1, 1, definition.headers.length).setValues([definition.headers]);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, definition.headers.length).setFontWeight('bold').setBackground('#6256d9').setFontColor('#ffffff');
  sheet.autoResizeColumns(1, definition.headers.length);

  const properties = PropertiesService.getScriptProperties();
  if (!properties.getProperty('ACCESS_KEY')) throw new Error('Apps Script 프로젝트 설정에서 ACCESS_KEY 스크립트 속성을 먼저 추가하세요.');
  return '완료: Groups 시트를 준비했습니다. Members와 Attendance 시트는 생성하지 않습니다.';
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action !== 'pull' && params.action !== 'attendance' && params.action !== 'logs') return output_({ ok: true, message: 'Attendance sync endpoint is ready.' });
  if (!authorized_(params.key)) return output_({ ok: false, error: '공유 코드가 올바르지 않습니다.' }, params.callback);
  try {
    if (params.action === 'logs') return output_(readDeveloperLogs_(params), params.callback);
    const date = /^\d{4}-\d{2}-\d{2}$/.test(params.date || '') ? params.date : today_();
    const eventIds = String(params.eventIds || '').split(',').filter(Boolean);
    return output_(params.action === 'attendance' ? pullAttendance_(date) : pull_(date, eventIds), params.callback);
  } catch (error) {
    return output_({ ok: false, error: String(error.message || error) }, params.callback);
  }
}

function doPost(e) {
  const params = (e && e.parameter) || {};
  if (params.action !== 'push' || !authorized_(params.key)) return ContentService.createTextOutput('denied');
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const payload = JSON.parse((e.postData && e.postData.contents) || '{}');
    if (payload.sourceSpreadsheetId !== SOURCE_SPREADSHEET_ID) throw new Error('Source spreadsheet mismatch. Update the app.');
    const date = /^\d{4}-\d{2}-\d{2}$/.test(payload.date || '') ? payload.date : today_();
    syncIfChanged_('GROUPS_SYNC_HASH_V1', payload.groups || [], () => syncGroups_(payload.groups || []));
    const attendanceSheet = sourceSpreadsheet_().getSheetByName(MAIN_ATTENDANCE_SHEET);
    if (attendanceSheet) ensureSymbolAttendance_(sourceSpreadsheet_(), attendanceSheet);
    syncIfChanged_('MEMBERS_SYNC_HASH_V2', payload.members || [], () => {
      syncMembers_(payload.members || []);
      try { fillNoColumn_(sourceSpreadsheet_().getSheetByName(MAIN_ATTENDANCE_SHEET)); } catch (error) { console.error(error); }
    });
    syncAttendance_(date, payload.attendance || []);
    appendMemberChangeLogs_(sourceSpreadsheet_(), payload.memberEvents || [], payload);
    return ContentService.createTextOutput('ok');
  } catch (error) {
    console.error(error);
    return ContentService.createTextOutput('error');
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function syncIfChanged_(propertyKey, value, sync) {
  const serialized = JSON.stringify({ spreadsheetId: SOURCE_SPREADSHEET_ID, value });
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, serialized, Utilities.Charset.UTF_8);
  const hash = digest.map(byte => ('0' + ((byte + 256) % 256).toString(16)).slice(-2)).join('');
  const properties = PropertiesService.getScriptProperties();
  if (properties.getProperty(propertyKey) === hash) return false;
  sync();
  properties.setProperty(propertyKey, hash);
  return true;
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const startRow = Math.max(2, e.range.getRow());
  const endRow = e.range.getLastRow();
  const width = sheet.getLastColumn();
  const now = new Date().toISOString();

  if (sheetName === MAIN_ATTENDANCE_SHEET && e.range.getColumn() >= 13 && e.range.getRow() >= 4) {
    const row = e.range.getRow();
    const column = e.range.getColumn();
    const values = e.range.getValues();
    const membership = sheet.getRange(row, 4, e.range.getNumRows(), 1).getDisplayValues();
    values.forEach((line, r) => line.forEach((value, c) => {
      const targetRow = row + r;
      const targetColumn = column + c;
      if (targetRow < 4 || targetColumn < 13) return;
      const mark = normalizeAttendanceMark_(value, String(membership[r][0]).trim() === LEGACY_MEMBER_TAG);
      sheet.getRange(targetRow, targetColumn).setValue(mark);
      PropertiesService.getScriptProperties().setProperty(matrixTimestampKey_(targetRow, targetColumn), now);
    }));
    return;
  }

  if (sheetName === SHEETS.members.name) {
    for (let row = startRow; row <= endRow; row++) {
      const values = sheet.getRange(row, 1, 1, SHEETS.members.headers.length).getValues()[0];
      if (!values[1]) continue;
      if (!values[0]) sheet.getRange(row, 1).setValue(Utilities.getUuid());
      if (!values[2]) sheet.getRange(row, 3).setValue(MEMBER_TAG);
      if (values[4] === '') sheet.getRange(row, 5).setValue(true);
      if (values[6] === '') sheet.getRange(row, 7).setValue(values[2] === LEGACY_MEMBER_TAG);
      sheet.getRange(row, 6).setValue(now);
    }
  } else if (sheetName === SHEETS.groups.name) {
    for (let row = startRow; row <= endRow; row++) {
      const values = sheet.getRange(row, 1, 1, SHEETS.groups.headers.length).getValues()[0];
      if (!values[1]) continue;
      if (!values[0]) sheet.getRange(row, 1).setValue(Utilities.getUuid());
      if (values[2] === '') sheet.getRange(row, 3).setValue(true);
      sheet.getRange(row, 4).setValue(now);
    }
  } else if (sheetName === SHEETS.attendance.name) {
    for (let row = startRow; row <= endRow; row++) {
      const values = sheet.getRange(row, 1, 1, SHEETS.attendance.headers.length).getValues()[0];
      if (!values[0] || !values[1]) continue;
      const editedFirst = e.range.getColumn();
      const editedLast = e.range.getLastColumn();
      if (editedFirst <= 5 && editedLast >= 5) {
        values[3] = values[4] === true ? 'present' : 'absent';
        sheet.getRange(row, 4).setValue(values[3]);
      } else if (editedFirst <= 4 && editedLast >= 4) {
        const status = VALID_STATUSES.includes(String(values[3] || '')) ? String(values[3] || '') : '';
        values[3] = status;
        sheet.getRange(row, 5).setValue(status === 'present');
      }
      sheet.getRange(row, 6).setValue(now);
    }
  }
}

function sourceSpreadsheet_() { return SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID); }

function pull_(date, requestedEventIds = []) {
  const ss = sourceSpreadsheet_();
  const mainSheet = ss.getSheetByName(MAIN_ATTENDANCE_SHEET);
  if (!mainSheet) throw new Error('2027 attendance sheet not found.');
  const groups = readRows_(ss, SHEETS.groups).map(row => ({
    id: String(row.id || ''), name: String(row.name || ''), active: bool_(row.active), updatedAt: iso_(row.updatedAt)
  })).filter(item => item.id && item.name && !/^\?+$/.test(item.name.trim()));
  const rows = matrixNameRows_(mainSheet);
  const members = matrixRoster_(mainSheet, groups, rows);
  members.forEach(member => {
    if (member.groupId && !groups.some(group => group.id === member.groupId)) {
      groups.push({id: member.groupId, name: member.groupName, active: true, updatedAt: new Date(0).toISOString()});
    }
  });
  const addedTimes = readMemberAddedTimes_(ss);
  members.forEach(member => { member.addedAt = addedTimes[member.id] || ''; });
  const roster = members.filter(member => member.isMember && !member.hidden);
  const visibleMembers = [...members];
  const attendance = readAttendance_(ss, members.filter(member => !member.hidden), date, rows);
  const knownIds = new Set(visibleMembers.map(member => member.id));
  attendance.filter(item => item.guest && item.status === 'present').forEach(item => {
    if (knownIds.has(item.memberId)) return;
    visibleMembers.push({ id: item.memberId, name: item.name, peerGroup: '', matrixRow: 0,
      tag: MEMBER_TAG, groupId: '', groupName: '', active: true, isMember: false, hidden: false,
      guest: true, updatedAt: new Date(0).toISOString(), addedAt: addedTimes[item.memberId] || '' });
    knownIds.add(item.memberId);
  });
  return { ok: true, date, matrix: true, rosterSource: '2027-main-sheet', sourceSpreadsheetId: SOURCE_SPREADSHEET_ID,
    attendanceDateAvailable: Boolean(matrixDateColumn_(mainSheet, date)),
    supportsNonmemberAttendance: true, supportsDateOnlyAttendance: true,
    attendanceMemberIds: roster.map(member => member.id), members: visibleMembers, groups, attendance,
    groupLeaders: readGroupLeaders_(ss),
    memberChangeEventIds: readMemberChangeEventIds_(ss, requestedEventIds), serverTime: new Date().toISOString() };
}

function readGroupLeaders_(ss) {
  const sheet = ss.getSheetByName(GROUP_ROSTER_SHEET);
  if (!sheet || sheet.getLastRow() < 3) return {};
  const rows = sheet.getRange(3, 12, Math.min(9, sheet.getLastRow() - 2), 2).getDisplayValues();
  const leaders = {};
  rows.forEach(([groupName, leaderName]) => {
    const group = String(groupName || '').trim();
    const leader = cleanName_(leaderName);
    if (group && leader) leaders[group] = leader;
  });
  return leaders;
}

function appendMemberChangeLogs_(ss, events, payload) {
  if (!Array.isArray(events) || !events.length) return;
  const sheetName = 'MemberChangeLog';
  const headers = ['eventId', '기록 시각', '변경 유형', '이름', '회원 ID', '변경 전', '변경 후', '제적 사유', '비고', 'JSON'];
  const sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#6256d9').setFontColor('#ffffff');
  } else {
    const current = sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
    headers.forEach((header, index) => {
      if (index < 8 || current[index] === header) return;
      sheet.getRange(1, index + 1).setValue(header).setFontWeight('bold').setBackground('#6256d9').setFontColor('#ffffff');
    });
  }
  const lastRow = sheet.getLastRow();
  const existing = new Set(lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat() : []);
  const rows = [];
  events.forEach(event => {
    if (!event || !/^[A-Za-z0-9-]{8,80}$/.test(String(event.eventId || '')) || existing.has(event.eventId)) return;
    const type = event.type === 'created' ? '신규 등록'
      : event.type === 'deleted' ? '제적'
      : event.type === 'membership_changed' ? '회원 상태 변경'
      : event.type === 'updated' ? '정보 수정' : '';
    if (!type) return;
    const logText_ = value => { const text = String(value || '').slice(0, 500); return /^[=+\-@]/.test(text) ? "'" + text : text; };
    rows.push([String(event.eventId), event.createdAt || new Date().toISOString(), type,
      cleanName_(event.name), String(event.memberId || ''),
      event.type === 'updated' ? logText_(event.fromText) : event.fromMember == null ? '' : (event.fromMember ? '회원' : '비회원'),
      event.type === 'updated' || (event.type === 'created' && event.toText) ? logText_(event.toText) : event.toMember == null ? '' : (event.toMember ? '회원' : '비회원'),
      event.type === 'deleted' ? String(event.reason || '') : '',
      event.type === 'deleted' ? String(event.note || '') : '',
      requestJsonForEvent_(payload || {}, event)]);
    existing.add(event.eventId);
  });
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
  // JSON 열은 내용은 그대로 두고 시트에서는 두 줄만 보이게 한다. 셀을 클릭하면 수식 입력줄에서 전체가 보인다.
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, headers.length, sheet.getLastRow() - 1, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    sheet.setRowHeightsForced(2, sheet.getLastRow() - 1, 40);
  }
}

// 앱이 실제로 보낸 push 요청 본문을 그대로 쓰되, 셀 크기 제한 때문에 목록은 이 사람 것만 남긴다.
function requestJsonForEvent_(payload, event) {
  const id = String(event.memberId || '');
  const request = {};
  Object.keys(payload).forEach(key => {
    const value = payload[key];
    if (key === 'members') request[key] = (value || []).filter(item => item && item.id === id);
    else if (key === 'attendance') request[key] = (value || []).filter(item => item && item.memberId === id);
    else if (key === 'memberEvents') request[key] = (value || []).filter(item => item && item.eventId === event.eventId);
    else if (key === 'groups') request[key] = (value || []).filter(group => (payload.members || []).some(member => member && member.id === id && member.groupId === group.id));
    else request[key] = value;
  });
  const text = JSON.stringify({ action: 'push', method: 'POST', body: request }, null, 2);
  return text.length > 45000 ? text.slice(0, 45000) + '\n... (잘림)' : text;
}

function readMemberAddedTimes_(ss) {
  const sheet = ss.getSheetByName('MemberChangeLog');
  const times = {};
  if (!sheet || sheet.getLastRow() < 2) return times;
  sheet.getRange(2, 2, sheet.getLastRow() - 1, 4).getValues().forEach(([time, type, , memberId]) => {
    if (type !== '신규 등록' || !memberId) return;
    const iso = time instanceof Date ? time.toISOString() : String(time || '');
    if (!times[memberId] || iso > times[memberId]) times[memberId] = iso;
  });
  return times;
}

function readMemberChangeEventIds_(ss, requestedIds) {
  if (!Array.isArray(requestedIds) || !requestedIds.length) return [];
  const sheet = ss.getSheetByName('MemberChangeLog');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const requested = new Set(requestedIds.filter(id => /^[A-Za-z0-9-]{8,80}$/.test(String(id || ''))));
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues().flat().filter(id => requested.has(id));
}

function pullAttendance_(date) {
  const ss = sourceSpreadsheet_();
  const mainSheet = ss.getSheetByName(MAIN_ATTENDANCE_SHEET);
  if (!mainSheet) throw new Error('2027 attendance sheet not found.');
  const rows = matrixNameRows_(mainSheet);
  const members = matrixRoster_(mainSheet, [], rows).filter(member => !member.hidden);
  return {
    ok: true, date, matrix: true, rosterSource: '2027-main-sheet', sourceSpreadsheetId: SOURCE_SPREADSHEET_ID,
    attendanceDateAvailable: Boolean(matrixDateColumn_(mainSheet, date)),
    supportsDateOnlyAttendance: true,
    attendance: readAttendance_(ss, members, date, rows), serverTime: new Date().toISOString()
  };
}

function matrixRoster_(sheet, groups, rows = matrixNameRows_(sheet)) {
  const byIdentity = new Map();
  const savedIds = PropertiesService.getScriptProperties().getProperties();
  rows.forEach(item => {
    const peerGroup = /^\d{1,2}$/.test(item.peerGroup) ? item.peerGroup.padStart(2, '0') : item.peerGroup;
    const identity = nameKey_(item.name) + '|' + peerGroup;
    const groupName = /^\?+$/.test(item.groupName.trim()) ? '' : item.groupName;
    const group = groups.find(group => group.active !== false && group.name === groupName);
    const member = {
      id: savedIds['MEMBER_ID_' + encodeURIComponent(identity)] || '2027-' + encodeURIComponent(identity), name: item.name, peerGroup, matrixRow: item.row,
      tag: statusHint_(item.name) || savedIds['MEMBER_TAG_' + encodeURIComponent(identity)] || (item.isMember ? MEMBER_TAG : MEMBER_TAG),
      groupId: groupName ? (group?.id || '2027-group-' + encodeURIComponent(groupName)) : '',
      groupName, active: true, isMember: item.isMember, hidden: item.hidden,
      updatedAt: new Date(0).toISOString()
    };
    const old = byIdentity.get(identity);
    // Prefer a visible member record if the source contains the same person twice.
    if (!old || (old.hidden && !member.hidden) || (old.hidden === member.hidden && !old.isMember && member.isMember)) byIdentity.set(identity, member);
  });
  return [...byIdentity.values()];
}

function syncMembers_(incoming) {
  const ss = sourceSpreadsheet_();
  const sheet = ss.getSheetByName(MAIN_ATTENDANCE_SHEET);
  const groups = readRows_(ss, SHEETS.groups).map(group => ({...group, active: bool_(group.active)}));
  let members = new Map(matrixRoster_(sheet, groups).map(member => [member.id, member]));
  const removalItems = (incoming || []).filter(item => item && item.active === false);

  const removals = removalItems
    .map(item => members.get(item.id)).filter(Boolean).sort((a, b) => b.matrixRow - a.matrixRow);
  removals.forEach(member => {
    archiveMemberAttendance_(ss, sheet, member);
    const typeSheet = ss.getSheetByName('AttendanceTypes');
    if (typeSheet && member.matrixRow <= typeSheet.getLastRow()) typeSheet.deleteRow(member.matrixRow);
    sheet.deleteRow(member.matrixRow);
  });
  if (removals.length) members = new Map(matrixRoster_(sheet, groups).map(member => [member.id, member]));
  const updates = new Map();
  const membershipUpdates = new Map();
  const profiles = [];
  (incoming || []).forEach(item => {
    if (!item || item.active === false) return;
    let member = members.get(item.id);
    if (!member && item.profileChanged === true) {
      member = appendMatrixMember_(sheet, item);
      if (member) members.set(member.id, member);
    }
    if (!member) return;
    if (item.profileChanged === true) {
      const clean = cleanName_(item.name);
      if (!clean || clean.startsWith('=')) throw new Error('올바른 이름을 입력해 주세요.');
      const tag = normalizeTag_(item.tag);
      const fullName = clean + (tag === MEMBER_TAG ? '' : '(' + tag + ')');
      const peerGroup = /^\d{1,2}$/.test(String(item.peerGroup || '')) ? String(item.peerGroup).padStart(2, '0') : String(item.peerGroup || '').trim();
      const identity = nameKey_(fullName) + '|' + peerGroup;
      if ([...members.values()].some(other => other.id !== member.id && cleanName_(other.name) === clean && other.peerGroup === peerGroup)
          || profiles.some(other => other.identity === identity && other.member.id !== member.id)) {
        throw new Error('같은 또래에 동일한 이름이 이미 있어요.');
      }
      profiles.push({member, fullName, identity, tag, peerGroup});
    }
    if (typeof item.isMember === 'boolean' && item.isMember !== member.isMember) {
      const label = item.isMember ? LEGACY_MEMBER_TAG : '비회';
      if (!membershipUpdates.has(label)) membershipUpdates.set(label, []);
      membershipUpdates.get(label).push('D' + member.matrixRow);
    }
    const group = groups.find(group => group.active !== false && group.id === item.groupId);
    if (item.groupId && !group) return;
    const name = group?.name || '';
    if (name !== member.groupName) {
      if (!updates.has(name)) updates.set(name, []);
      updates.get(name).push('G' + member.matrixRow);
    }
  });
  updates.forEach((cells, name) => sheet.getRangeList(cells).setValue(name));
  membershipUpdates.forEach((cells, label) => sheet.getRangeList(cells).setValue(label));
  profiles.forEach(({member, fullName, identity, tag, peerGroup}) => {
    // Keep attendance and pending edits attached to the same person after a rename.
    const oldIdentity = nameKey_(member.name) + '|' + member.peerGroup;
    const oldPropertyKey = 'MEMBER_ID_' + encodeURIComponent(oldIdentity);
    if (oldIdentity !== identity) PropertiesService.getScriptProperties().deleteProperty(oldPropertyKey);
    PropertiesService.getScriptProperties().setProperties({
      ['MEMBER_ID_' + encodeURIComponent(identity)]: member.id,
      ['MEMBER_TAG_' + encodeURIComponent(identity)]: tag
    });
    if (peerGroup !== member.peerGroup) {
      sheet.getRange('B' + member.matrixRow).setValue(peerGroup).setNumberFormat('@');
      member.peerGroup = peerGroup;
    }
    if (fullName !== member.name) {
      sheet.getRangeList(['C' + member.matrixRow]).setValue(fullName);
      renameGroupLeader_(ss, member, fullName);
    }
    member.name = fullName;
    member.tag = tag;
  });

}

// Archive before deleting the matrix row. Repeated calls update the same date/id.
function archiveMemberAttendance_(ss, sheet, member) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 13) return;
  const months = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  const days = sheet.getRange(2, 1, 1, lastColumn).getDisplayValues()[0];
  const values = sheet.getRange(member.matrixRow, 1, 1, lastColumn).getValues()[0];
  const removedAt = new Date().toISOString();
  const rows = [];
  let month = '';
  months.forEach((heading, index) => {
    const match = String(heading).match(/^(\d{1,2})월$/);
    if (match) month = match[1];
    if (index < 12 || !month || !/^\d{1,2}$/.test(String(days[index]))) return;
    const mark = normalizeAttendanceMark_(values[index], member.isMember);
    if (!mark) return;
    const date = '2027-' + month.padStart(2, '0') + '-' + String(days[index]).padStart(2, '0');
    rows.push([date, member.id, nameKey_(member.name), member.peerGroup || '', mark, removedAt]);
  });
  appendRemovedAttendance_(ss, rows);
}

const REMOVED_ATTENDANCE_SHEET = '제적자 출석';

// 제적된 사람의 예전 출석만 따로 보관한다. 합계 수식에는 들어가지 않는다.
function removedAttendanceSheet_(ss) {
  let sheet = ss.getSheetByName(REMOVED_ATTENDANCE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(REMOVED_ATTENDANCE_SHEET);
    sheet.getRange(1, 1, 1, 6).setValues([['날짜', '회원 ID', '이름', '또래', '출석 표시', '제적 시각']])
      .setFontWeight('bold').setBackground('#6256d9').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function appendRemovedAttendance_(ss, rows) {
  if (!rows.length) return;
  const sheet = removedAttendanceSheet_(ss);
  const lastRow = sheet.getLastRow();
  const existing = new Set(lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues().map(row => row[0] + '|' + row[1]) : []);
  const fresh = rows.filter(row => !existing.has(row[0] + '|' + row[1]));
  if (!fresh.length) return;
  sheet.getRange(lastRow + 1, 1, fresh.length, 1).setNumberFormat('@');
  sheet.getRange(lastRow + 1, 4, fresh.length, 1).setNumberFormat('@');
  sheet.getRange(lastRow + 1, 1, fresh.length, 6).setValues(fresh);
}

function renameGroupLeader_(ss, member, fullName) {
  if (!member.groupName || cleanName_(member.name) === cleanName_(fullName)) return;
  const sheet = ss.getSheetByName(GROUP_ROSTER_SHEET);
  if (!sheet) return;
  const values = sheet.getDataRange().getDisplayValues();
  values.forEach((row, r) => row.forEach((cell, c) => {
    if (cell !== '구역장 이름' || c === 0) return;
    for (let index = r + 1; index < values.length; index++) {
      if (values[index][c - 1] === member.groupName && cleanName_(values[index][c]) === cleanName_(member.name)) {
        sheet.getRange(index + 1, c + 1).setValue(cleanName_(fullName));
      }
    }
  }));
}

function appendMatrixMember_(sheet, item) {
  const name = cleanName_(item.name);
  if (!name || name.startsWith('=')) return null;
  const peerGroup = /^\d{1,2}$/.test(String(item.peerGroup || '')) ? String(item.peerGroup).padStart(2, '0') : String(item.peerGroup || '');
  const existing = matrixNameRows_(sheet).filter(row => cleanName_(row.name) === name && row.peerGroup === peerGroup);
  if (existing.length) return matrixRoster_(sheet, [], existing)[0];
  const rows = matrixNameRows_(sheet);
  const dataRows = rows.filter(row => !/^(전체출석|합계|총계)$/.test(cleanName_(row.name).replace(/\s/g, '')));
  if (!dataRows.length) return null;
  const lastMemberRow = Math.max(...dataRows.map(row => row.row));
  const destination = lastMemberRow + 1;
  sheet.insertRowBefore(destination);
  sheet.getRange(lastMemberRow, 1, 1, sheet.getLastColumn())
    .copyTo(sheet.getRange(destination, 1, 1, sheet.getLastColumn()), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sheet.getRange(lastMemberRow, 1, 1, sheet.getLastColumn())
    .copyTo(sheet.getRange(destination, 1, 1, sheet.getLastColumn()), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  const tag = normalizeTag_(item.tag);
  const fullName = normalizeTag_(item.tag) === MEMBER_TAG || item.isMember === false ? name : name + '(' + tag + ')';
  const memberLabel = item.isMember === false ? '\uBE44\uD68C' : LEGACY_MEMBER_TAG;
  sheet.getRange(destination, 2, 1, 6).setValues([[peerGroup, fullName, memberLabel, '', '', String(item.groupName || '')]]);
  sheet.getRange(destination, 2).setNumberFormat('@');
  const identity = nameKey_(fullName) + '|' + peerGroup;
  PropertiesService.getScriptProperties().setProperties({
    ['MEMBER_ID_' + encodeURIComponent(identity)]: String(item.id),
    ['MEMBER_TAG_' + encodeURIComponent(identity)]: normalizeTag_(item.tag)
  });
  const group = (readRows_(sourceSpreadsheet_(), SHEETS.groups) || []).find(value => value.id === item.groupId);
  if (group) sheet.getRange(destination, 7).setValue(group.name);
  return matrixRoster_(sheet, [group].filter(Boolean), matrixNameRows_(sheet).filter(row => row.row === destination))[0];
}

function syncGroups_(incoming) {
  const sheet = sheet_(SHEETS.groups);
  const current = readRows_(sourceSpreadsheet_(), SHEETS.groups);
  const byId = new Map(current.filter(row => row.id).map(row => [String(row.id), row]));
  (incoming || []).forEach(item => {
    if (!item || !item.id || !item.name || /^\?+$/.test(String(item.name).trim())) return;
    const old = byId.get(String(item.id));
    if (!old || millis_(item.updatedAt) >= millis_(old.updatedAt)) {
      byId.set(String(item.id), { id: String(item.id), name: String(item.name), active: item.active !== false, updatedAt: iso_(item.updatedAt) });
    }
  });
  const nextRows = [...byId.values()];
  const unchanged = nextRows.length === current.length && nextRows.every((row, index) => {
    const old = current[index];
    return row.id === old.id && row.name === old.name && row.active === old.active
      && iso_(row.updatedAt) === iso_(old.updatedAt);
  });
  if (!unchanged) writeRows_(sheet, SHEETS.groups.headers, nextRows.map(row => [row.id, row.name, row.active, row.updatedAt]));
}

function syncAttendance_(date, incoming) {
  const ss = sourceSpreadsheet_();
  const sheet = ss.getSheetByName(MAIN_ATTENDANCE_SHEET);
  if (!sheet) throw new Error('Main attendance matrix sheet not found: ' + MAIN_ATTENDANCE_SHEET);
  const dateColumn = matrixDateColumn_(sheet, date);
  if (!dateColumn) throw new Error('No attendance column for date: ' + date);
  ensureSymbolAttendance_(ss, sheet);
  if (!incoming?.length) return;
  const nameRows = matrixNameRows_(sheet);
  const memberById = new Map(matrixRoster_(sheet, [], nameRows).filter(member => !member.hidden).map(row => [row.id, row]));
  const existingMarks = sheet.getRange(4, dateColumn, Math.max(1, sheet.getLastRow() - 3), 1).getValues();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const updates = new Map();
    const timestamps = {};
    let columnLabel = '';
    for (let column = dateColumn; column > 0; column = Math.floor((column - 1) / 26)) {
      columnLabel = String.fromCharCode(65 + (column - 1) % 26) + columnLabel;
    }
    (incoming || []).forEach(item => {
      if (!item || !item.memberId) return;
      const member = memberById.get(String(item.memberId));
      if (!member) {
        const guest = item.guest;
        if (!guest || guest.isMember !== false) return;
        const name = String(guest.name || '').trim();
        if (!name || name.length > 80) return;
        const created = appendMatrixMember_(sheet, { id: String(item.memberId), name, tag: MEMBER_TAG,
          isMember: false, peerGroup: '', groupId: '' });
        if (created) {
          memberById.set(String(item.memberId), created);
          if (sheet.getLastColumn() >= 13) sheet.getRange(created.matrixRow, 13, 1, sheet.getLastColumn() - 12).removeCheckboxes();
          const present = normalizeStatus_(item.status) === 'present';
          const mark = present ? '\u25B3' : '';
          updates.set(columnLabel + created.matrixRow, mark);
          timestamps[matrixTimestampKey_(created.matrixRow, dateColumn)] = iso_(item.updatedAt);
        }
        return;
      }
      const name = String(member.name || '');
      const candidates = nameRows.filter(candidate => cleanName_(candidate.name) === cleanName_(name));
      const status = normalizeTag_(member.tag);
      const row = member.matrixRow || candidates.find(candidate => nameKey_(candidate.name) === nameKey_(name))?.row
        || candidates.find(candidate => statusHint_(candidate.name) === status)?.row
        || (candidates.length === 1 ? candidates[0].row : 0);
      if (!row) return;
      const present = normalizeStatus_(item.status) === 'present';
      const appMarksGuest = item.guest?.isMember === false;
      if (appMarksGuest && member.isMember) {
        sheet.getRange(row, 4).setValue('\uBE44\uD68C');
        member.isMember = false;
      }
      const currentGuestAttendance = appMarksGuest || !member.isMember;
      const existingMark = normalizeAttendanceMark_(existingMarks[row - 4]?.[0], member.isMember);
      const mark = present ? (existingMark || (currentGuestAttendance ? '\u25B3' : 'O')) : '';
      updates.set(columnLabel + row, mark);
      timestamps[matrixTimestampKey_(row, dateColumn)] = iso_(item.updatedAt);
    });
    const marks = [...new Set(updates.values())];
    marks.forEach(mark => {
      const cells = [...updates].filter(([, value]) => value === mark).map(([cell]) => cell);
      if (cells.length) sheet.getRangeList(cells).setValue(mark);
    });
    if (updates.size) PropertiesService.getScriptProperties().setProperties(timestamps);
  } finally {
    lock.releaseLock();
  }
}

function readAttendance_(ss, members, date, visibleRows) {
  return readMatrixAttendance_(ss, members, date, visibleRows);
}

function legacyAttendanceTypesSheet_(ss, mainSheet) {
  const name = 'AttendanceTypes';
  let sheet = ss.getSheetByName(name);
  const created = !sheet;
  if (!sheet) sheet = ss.insertSheet(name);
  const rows = Math.max(mainSheet.getMaxRows(), sheet.getMaxRows());
  const columns = Math.max(mainSheet.getMaxColumns(), sheet.getMaxColumns());
  if (sheet.getMaxRows() < rows) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
  if (sheet.getMaxColumns() < columns) sheet.insertColumnsAfter(sheet.getMaxColumns(), columns - sheet.getMaxColumns());
  if (!sheet.isSheetHidden()) sheet.hideSheet();
  const range = mainSheet.getRange(4, 13, mainSheet.getMaxRows() - 3, mainSheet.getMaxColumns() - 12);
  const properties = PropertiesService.getScriptProperties();
  const rulesReadyKey = 'ATTENDANCE_COLOR_RULES_V12_COLORFIX';
  if (created || properties.getProperty(rulesReadyKey) !== '1') {
    const existing = mainSheet.getConditionalFormatRules();
    const formulas = [
      '=AND(M4=TRUE,OR(INDIRECT("\'AttendanceTypes\'!"&ADDRESS(ROW(),COLUMN()))="guest",$D4="비회"))',
      '=AND(M4=TRUE,INDIRECT("\'AttendanceTypes\'!"&ADDRESS(ROW(),COLUMN()))<>"guest",$D4<>"비회")'
    ];
    const ruleColors = ['#f4cccc', '#d9ead3'];
    const isAttendanceColorRule = rule => {
      const condition = rule.getBooleanCondition();
      const formula = condition && condition.getCriteriaType() === SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA
        ? String(condition.getCriteriaValues()[0] || '') : '';
      return formula.includes("'AttendanceTypes'!" + '"&ADDRESS(ROW(),COLUMN())') && formula.includes('M4=TRUE');
    };
    const oldRuleIndex = existing.findIndex(isAttendanceColorRule);
    const preserved = existing.filter(rule => !isAttendanceColorRule(rule));
    const colorRules = formulas.map((formula, index) => SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(formula).setBackground(ruleColors[index]).setRanges([range]).build());
    const insertAt = oldRuleIndex < 0 ? preserved.length : Math.min(oldRuleIndex, preserved.length);
    preserved.splice(insertAt, 0, ...colorRules);
    if (oldRuleIndex >= 0 || created || properties.getProperty(rulesReadyKey) !== '1') {
      mainSheet.setConditionalFormatRules(preserved);
    }
    properties.setProperty(rulesReadyKey, '1');
  }
  return sheet;
}

function normalizeAttendanceMark_(value, isMember) {
  if (value === true) return isMember ? 'O' : '\u25B3';
  const mark = String(value || '').trim();
  if (mark === 'O' || mark === '\u25CB') return 'O';
  if (mark === '\u25B3' || mark === '\u25B2') return '\u25B3';
  return '';
}

function ensureSymbolAttendance_(ss, mainSheet) {
  const nameRows = matrixNameRows_(mainSheet);
  const lastRow = Math.max(3, ...nameRows.map(item => item.row));
  const lastColumn = mainSheet.getLastColumn();
  if (lastColumn < 13 || lastRow < 4) return;
  const range = mainSheet.getRange(4, 13, lastRow - 3, lastColumn - 12);
  const properties = PropertiesService.getScriptProperties();
  const migrationKey = 'ATTENDANCE_SYMBOL_MIGRATION_V13';
  if (properties.getProperty(migrationKey) !== '1') {
    const values = range.getValues();
    const helper = ss.getSheetByName('AttendanceTypes');
    const helperValues = helper ? helper.getRange(4, 13, lastRow - 3, lastColumn - 12).getValues() : [];
    const membership = mainSheet.getRange(4, 4, lastRow - 3, 1).getDisplayValues();
    let changed = false;
    values.forEach((row, r) => row.forEach((value, c) => {
      if (value !== true && value !== false) return;
      const type = helperValues[r]?.[c];
      row[c] = value === true
        ? (type === 'guest' || (!type && String(membership[r]?.[0] || '').trim() !== LEGACY_MEMBER_TAG) ? '\u25B3' : 'O')
        : '';
      changed = true;
    }));
    if (changed) range.setValues(values);
    properties.setProperty(migrationKey, '1');
  }
  mainSheet.getRange(4, 13, mainSheet.getMaxRows() - 3, lastColumn - 12).removeCheckboxes();
  ensureAttendanceCountFormulas_(mainSheet, nameRows, lastColumn);
  const rulesKey = 'ATTENDANCE_SYMBOL_RULES_V13';
  if (properties.getProperty(rulesKey) === '1') return;
  const existing = mainSheet.getConditionalFormatRules();
  const isAttendanceRule = rule => {
    const condition = rule.getBooleanCondition();
    const formula = condition && condition.getCriteriaType() === SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA
      ? String(condition.getCriteriaValues()[0] || '') : '';
    return formula.includes('M4=TRUE') || formula.includes('AttendanceTypes')
      || /=\s*"(?:O|\u25B3|\u25CB|\u25B2)"/.test(formula);
  };
  const preserved = existing.filter(rule => !isAttendanceRule(rule));
  const colors = [
    ['=M4="\u25B3"', '#f4cccc'],
    ['=M4="O"', '#d9ead3']
  ];
  const newRules = colors.map(([formula, color]) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula).setBackground(color).setRanges([range]).build());
  mainSheet.setConditionalFormatRules([...preserved, ...newRules]);
  properties.setProperty(rulesKey, '1');
}

function ensureAttendanceCountFormulas_(sheet, nameRows, lastColumn) {
  const lastMemberRow = Math.max(3, ...nameRows.map(item => item.row));
  if (lastMemberRow >= 4) {
    const occupied = new Set(nameRows.map(item => item.row));
    const expected = Array.from({length: lastMemberRow - 3}, (_, index) => {
      const row = index + 4;
      return [occupied.has(row)
        ? `=COUNTIF(M${row}:${columnLabel_(lastColumn)}${row},"O")+COUNTIF(M${row}:${columnLabel_(lastColumn)}${row},"\u25B3")`
        : ''];
    });
    const range = sheet.getRange(4, 9, expected.length, 1);
    const current = range.getFormulas();
    if (expected.some((row, index) => row[0] !== current[index]?.[0])) range.setFormulas(expected);
  }
  const labels = sheet.getRange(1, 11, sheet.getLastRow(), 1).getDisplayValues();
  const totalRow = labels.findIndex(row => ['전체 출석', '회원 출석'].includes(String(row[0] || '').trim())) + 1;
  if (totalRow <= lastMemberRow || lastColumn < 13) return;
  if (String(labels[totalRow]?.[0] || '').trim() !== '비회원 출석') sheet.insertRowAfter(totalRow);
  sheet.getRange(totalRow, 11, 2, 1).setValues([['회원 출석'], ['비회원 출석']]);
  // 합계는 이 시트(청년회 모임)의 O, △ 개수만 센다.
  const expected = ['O', '△'].map(mark => Array.from({length: lastColumn - 12}, (_, index) => {
    const column = columnLabel_(index + 13);
    return '=COUNTIF(' + column + '4:' + column + lastMemberRow + ',"' + mark + '")';
  }));
  const range = sheet.getRange(totalRow, 13, 2, expected[0].length);
  const current = range.getFormulas();
  if (expected.some((row, r) => row.some((formula, c) => formula !== current[r]?.[c]))) range.setFormulas(expected);
}

function columnLabel_(column) {
  let label = '';
  for (let current = column; current > 0; current = Math.floor((current - 1) / 26)) {
    label = String.fromCharCode(65 + (current - 1) % 26) + label;
  }
  return label;
}

function readMatrixAttendance_(ss, members, date, visibleRows) {
  const sheet = ss.getSheetByName(MAIN_ATTENDANCE_SHEET);
  if (!sheet) return [];
  const dateColumn = matrixDateColumn_(sheet, date);
  if (!dateColumn) return [];
  const matrixRows = visibleRows || matrixNameRows_(sheet);
  if (!matrixRows.length) return [];
  const lastRow = Math.max(...matrixRows.map(item => item.row));
  const values = sheet.getRange(4, dateColumn, lastRow - 3, 1).getValues();
  const timestamps = PropertiesService.getScriptProperties().getProperties();
  return members.map(member => {
    const candidates = matrixRows.filter(item => cleanName_(item.name) === cleanName_(member.name));
    const status = normalizeTag_(member.tag);
    const item = matrixRows.find(candidate => candidate.row === member.matrixRow) || candidates.find(candidate => nameKey_(candidate.name) === nameKey_(member.name))
      || candidates.find(candidate => statusHint_(candidate.name) === status)
      || (candidates.length === 1 ? candidates[0] : null);
    if (!item || !member.active || member.hidden) return null;
    const rawMark = values[item.row - 4][0];
    const mark = normalizeAttendanceMark_(rawMark, member.isMember);
    const checked = Boolean(mark);
    if (!member.isMember && !checked) return null;
    const timestamp = timestamps[matrixTimestampKey_(item.row, dateColumn)];
    return { memberId: member.id, status: checked ? 'present' : '',
      guest: mark === '\u25B3' ? { name: cleanName_(member.name), isMember: false } : undefined,
      updatedAt: timestamp || new Date(0).toISOString() };
  }).filter(Boolean);
}

function matrixNameRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return [];
  return sheet.getRange(4, 2, lastRow - 3, 6).getDisplayValues()
    .map((values, index) => ({ peerGroup: String(values[0] || '').trim(), name: String(values[1] || '').trim(),
      isMember: String(values[2] || '').trim() === LEGACY_MEMBER_TAG, groupName: String(values[5] || '').trim(), row: index + 4 }))
    .filter(item => item.name)
    // Sheet filters are a temporary view, not roster membership changes.
    // Only rows deliberately hidden by the user are excluded from attendance.
    .map(item => ({ ...item, hidden: item.isMember && sheet.isRowHiddenByUser(item.row) }));
}

function matrixDateColumn_(sheet, date) {
  const parts = String(date || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!parts || Number(parts[1]) !== 2027) return 0;
  const lastColumn = sheet.getLastColumn();
  if (!lastColumn) return 0;
  const months = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  const days = sheet.getRange(2, 1, 1, lastColumn).getDisplayValues()[0];
  let month = '';
  for (let index = 0; index < months.length; index++) {
    const heading = String(months[index] || '').trim().match(/^(\d{1,2})월$/);
    if (heading) month = heading[1];
    if (Number(month) === Number(parts[2]) && Number(days[index]) === Number(parts[3])) return index + 1;
  }
  return 0;
}

function matrixTimestampKey_(row, column) { return 'MATRIX_TS_' + row + '_' + column; }

function statusHint_(value) { const text = String(value || ''); if (text.includes('\uAD70\uBCF5\uBB34')) return '\uAD70\uBCF5\uBB34'; if (text.includes('\uC720\uD559')) return '\uC720\uD559'; return ''; }
function cleanName_(value) { return String(value || '').split(/[\n(]/, 1)[0].trim(); }
function nameKey_(value) { return String(value || '').replace(/[\n\r]/g, '').trim(); }
function normalizeTag_(value) {
  const tag = String(value || '').trim();
  if (tag === LEGACY_MEMBER_TAG) return MEMBER_TAG;
  return VALID_TAGS.includes(tag) ? tag : MEMBER_TAG;
}
function bool_(value) { return value === true || String(value).toLowerCase() === 'true'; }

function readRows_(ss, definition) {
  const sheet = ss.getSheetByName(definition.name);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const headers = sheet.getRange(1, 1, 1, definition.headers.length).getValues()[0].map(String);
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, definition.headers.length).getValues().map(values => {
    const row = {};
    headers.forEach((header, index) => { row[header] = values[index]; });
    if (definition === SHEETS.attendance) {
      row.status = row.status || (row['출석체크'] === true ? 'present' : '');
      row.date = row.date instanceof Date ? Utilities.formatDate(row.date, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(row.date || '');
    }
    return row;
  });
}

function writeRows_(sheet, headers, rows) {
  if (sheet.getMaxRows() < rows.length + 1) sheet.insertRowsAfter(sheet.getMaxRows(), rows.length + 1 - sheet.getMaxRows());
  const maxRows = sheet.getMaxRows();
  if (maxRows > 1) sheet.getRange(2, 1, maxRows - 1, headers.length).clearContent();
  if (headers[0] === 'date') {
    const validationRows = Math.max(rows.length, 1);
    sheet.getRange(2, 5, validationRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    sheet.getRange(2, 4, validationRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(VALID_STATUSES, true).setAllowInvalid(false).build());
  }
  if (rows.length) sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

function sheet_(definition) {
  const ss = sourceSpreadsheet_();
  return ss.getSheetByName(definition.name) || ss.insertSheet(definition.name);
}

function authorized_(key) {
  const expected = PropertiesService.getScriptProperties().getProperty('ACCESS_KEY');
  return Boolean(expected && key && String(key) === expected);
}

function output_(data, callback) {
  const json = JSON.stringify(data).replace(/</g, '\u003c');
  if (callback && /^[A-Za-z_$][\w$]*$/.test(callback)) {
    return ContentService.createTextOutput(`${callback}(${json});`).setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function normalizeStatus_(value) {
  const status = String(value || '').trim().toLowerCase();
  if (['출석', 'true', 'checked', 'present'].includes(status)) return 'present';
  if (['지각', 'late'].includes(status)) return 'late';
  if (['결석', 'false', 'absent'].includes(status)) return 'absent';
  return '';
}

function millis_(value) {
  const time = Date.parse(value || '');
  return Number.isFinite(time) ? time : 0;
}

function iso_(value) {
  const time = value instanceof Date ? value.getTime() : Date.parse(value || '');
  return Number.isFinite(time) ? new Date(time).toISOString() : new Date(0).toISOString();
}

function today_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function readDeveloperLogs_(params) {
  const expected = ATTENDANCE_SERVER_CONFIG.developerLogKey;
  if (!expected || params.developerToken !== expected) return {ok:false,error:"개발자 인증이 필요합니다."};
  const sheet = sourceSpreadsheet_().getSheetByName("MemberChangeLog");
  if (!sheet || sheet.getLastRow()<2) return {ok:true,logs:[],nextCursor:""};
  const end = params.cursor ? Math.min(Number(params.cursor),sheet.getLastRow()) : sheet.getLastRow();
  if (!Number.isInteger(end) || end<2) return {ok:false,error:"Invalid cursor"};
  const start=Math.max(2,end-49);
  return {ok:true,logs:sheet.getRange(start,1,end-start+1,9).getDisplayValues().reverse(),nextCursor:start>2?String(start-1):""};
}

/**
 * 출석 시트 A열(No.)에 태어난 해를 4자리로 채운다. B열 또래(예: 98, 02)를 보고 1998, 2002로 바꿔 넣는다.
 * 청년이 추가·수정·제적될 때도 자동으로 다시 채운다. 지금 바로 채우려면 Apps Script에서 fillNoColumn을 실행한다.
 */
function fillNoColumn() {
  const sheet = sourceSpreadsheet_().getSheetByName(MAIN_ATTENDANCE_SHEET);
  const count = fillNoColumn_(sheet);
  console.log(`No. 열 ${count}명 태어난 해 채움`);
  return count;
}

function fillNoColumn_(sheet) {
  if (!sheet || sheet.getLastRow() < 4) return 0;
  const header = sheet.getRange(1, 1, 3, 1).getDisplayValues().flat().map(value => value.replace(/\s/g, '').toLowerCase());
  if (!header.some(value => value === 'no' || value === 'no.')) throw new Error('A열 머리글이 No.가 아니에요.');
  const lastRow = Math.max(...matrixNameRows_(sheet).map(row => row.row), 3);
  if (lastRow < 4) return 0;
  const rows = sheet.getRange(4, 2, lastRow - 3, 2).getDisplayValues();
  let count = 0;
  const values = rows.map(([peerGroup, name]) => {
    const clean = cleanName_(name).replace(/\s/g, '');
    const peer = String(peerGroup || '').trim();
    if (!clean || /^(전체출석|합계|총계)$/.test(clean) || !/^\d{1,2}$/.test(peer)) return [''];
    const year = Number(peer);
    count++;
    return [year >= 50 ? 1900 + year : 2000 + year];
  });
  sheet.getRange(4, 1, values.length, 1).setNumberFormat('0').setValues(values);
  return count;
}
