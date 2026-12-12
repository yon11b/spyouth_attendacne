/**
 * Version: v17 (2026-12-12, member change audit log)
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
  Object.values(SHEETS).forEach(def => {
    const sheet = ss.getSheetByName(def.name) || ss.insertSheet(def.name);
    sheet.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, def.headers.length).setFontWeight('bold').setBackground('#6256d9').setFontColor('#ffffff');
    sheet.autoResizeColumns(1, def.headers.length);
  });
  const members = ss.getSheetByName(SHEETS.members.name);
  const tagRule = SpreadsheetApp.newDataValidation().requireValueInList(VALID_TAGS, true).setAllowInvalid(false).build();
  const activeRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  members.getRange(2, 3, Math.max(1, members.getMaxRows() - 1), 1).setDataValidation(tagRule);
  members.getRange(2, 5, Math.max(1, members.getMaxRows() - 1), 1).setDataValidation(activeRule);
  members.getRange(2, 7, Math.max(1, members.getMaxRows() - 1), 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

  const attendance = ss.getSheetByName(SHEETS.attendance.name);
  const statusRule = SpreadsheetApp.newDataValidation().requireValueInList(VALID_STATUSES, true).setAllowInvalid(false).build();
  const checkRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  attendance.getRange(2, 4, Math.max(1, attendance.getMaxRows() - 1), 1).setDataValidation(statusRule);
  attendance.getRange(2, 5, Math.max(1, attendance.getMaxRows() - 1), 1).setDataValidation(checkRule);

  const properties = PropertiesService.getScriptProperties();
  if (!properties.getProperty('ACCESS_KEY')) throw new Error('Apps Script 프로젝트 설정에서 ACCESS_KEY 스크립트 속성을 먼저 추가하세요.');
  return '완료: Members, Groups, Attendance 시트와 입력 규칙을 준비했습니다.';
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action !== 'pull' && params.action !== 'attendance') return output_({ ok: true, message: 'Attendance sync endpoint is ready.' });
  if (!authorized_(params.key)) return output_({ ok: false, error: '공유 코드가 올바르지 않습니다.' }, params.callback);
  try {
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
    syncIfChanged_('MEMBERS_SYNC_HASH_V2', payload.members || [], () => syncMembers_(payload.members || []));
    syncAttendance_(date, payload.attendance || []);
    appendMemberChangeLogs_(sourceSpreadsheet_(), payload.memberEvents || []);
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
  const roster = members.filter(member => member.isMember && !member.hidden);
  const visibleMembers = [...members];
  const attendance = readAttendance_(ss, members.filter(member => !member.hidden), date, rows);
  const knownIds = new Set(visibleMembers.map(member => member.id));
  attendance.filter(item => item.guest && item.status === 'present').forEach(item => {
    if (knownIds.has(item.memberId)) return;
    visibleMembers.push({ id: item.memberId, name: item.name, peerGroup: '', matrixRow: 0,
      tag: MEMBER_TAG, groupId: '', groupName: '', active: true, isMember: false, hidden: false,
      guest: true, updatedAt: new Date(0).toISOString() });
    knownIds.add(item.memberId);
  });
  return { ok: true, date, matrix: true, rosterSource: '2027-main-sheet', sourceSpreadsheetId: SOURCE_SPREADSHEET_ID,
    attendanceDateAvailable: Boolean(matrixDateColumn_(mainSheet, date)),
    supportsNonmemberAttendance: true, supportsDateOnlyAttendance: true,
    attendanceMemberIds: roster.map(member => member.id), members: visibleMembers, groups, attendance,
    memberChangeEventIds: readMemberChangeEventIds_(ss, requestedEventIds), serverTime: new Date().toISOString() };
}

function appendMemberChangeLogs_(ss, events) {
  if (!Array.isArray(events) || !events.length) return;
  const sheetName = 'MemberChangeLog';
  const headers = ['eventId', '기록 시각', '변경 유형', '이름', '회원 ID', '변경 전', '변경 후', '삭제 사유'];
  const sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#6256d9').setFontColor('#ffffff');
  }
  const lastRow = sheet.getLastRow();
  const existing = new Set(lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat() : []);
  const rows = [];
  events.forEach(event => {
    if (!event || !/^[A-Za-z0-9-]{8,80}$/.test(String(event.eventId || '')) || existing.has(event.eventId)) return;
    const type = event.type === 'created' ? '신규 등록'
      : event.type === 'deleted' ? '삭제'
      : event.type === 'membership_changed' ? '회원 상태 변경' : '';
    if (!type) return;
    rows.push([String(event.eventId), event.createdAt || new Date().toISOString(), type,
      cleanName_(event.name), String(event.memberId || ''),
      event.fromMember == null ? '' : (event.fromMember ? '회원' : '비회원'),
      event.toMember == null ? '' : (event.toMember ? '회원' : '비회원'),
      event.type === 'deleted' ? String(event.reason || '') : '']);
    existing.add(event.eventId);
  });
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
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
  removalItems.forEach(item => removeGuestAttendanceForMember_(ss, item.id));
  const removals = removalItems
    .map(item => members.get(item.id)).filter(Boolean).sort((a, b) => b.matrixRow - a.matrixRow);
  removals.forEach(member => {
    const groupSheet = ss.getSheetByName(GROUP_ROSTER_SHEET);
    if (groupSheet) syncGroupRoster_(groupSheet, member, '', false);
    const typeSheet = ss.getSheetByName('AttendanceTypes');
    if (typeSheet && member.matrixRow <= typeSheet.getLastRow()) typeSheet.deleteRow(member.matrixRow);
    sheet.deleteRow(member.matrixRow);
  });
  if (removals.length) members = new Map(matrixRoster_(sheet, groups).map(member => [member.id, member]));
  const updates = new Map();
  const membershipUpdates = new Map();
  const profiles = [];
  let needsGuestMigration = false;
  (incoming || []).forEach(item => {
    if (!item || item.active === false) return;
    let member = members.get(item.id);
    if (!member && item.isMember === true) {
      member = appendMatrixMember_(sheet, item);
      if (member) members.set(member.id, member);
    }
    if (!member) return;
    if (item.profileChanged === true) {
      const clean = cleanName_(item.name);
      if (!clean || clean.startsWith('=')) throw new Error('올바른 이름을 입력해 주세요.');
      const tag = normalizeTag_(item.tag);
      const fullName = clean + (tag === MEMBER_TAG ? '' : '(' + tag + ')');
      const identity = nameKey_(fullName) + '|' + member.peerGroup;
      if ([...members.values()].some(other => other.id !== member.id && cleanName_(other.name) === clean && other.peerGroup === member.peerGroup)
          || profiles.some(other => other.identity === identity && other.member.id !== member.id)) {
        throw new Error('같은 또래에 동일한 이름이 이미 있어요.');
      }
      profiles.push({member, fullName, identity, tag});
      if (fullName !== member.name) needsGuestMigration = true;
    }
    if (typeof item.isMember === 'boolean' && item.isMember !== member.isMember) {
      needsGuestMigration = true;
      const label = item.isMember ? LEGACY_MEMBER_TAG : '비회';
      if (!membershipUpdates.has(label)) membershipUpdates.set(label, []);
      membershipUpdates.get(label).push('D' + member.matrixRow);
    }
    const group = groups.find(group => group.active !== false && group.id === item.groupId);
    if (item.groupId && !group) return;
    const name = group?.name || '';
    if (name === member.groupName) return;
    if (!updates.has(name)) updates.set(name, []);
    updates.get(name).push('G' + member.matrixRow);
  });
  updates.forEach((cells, name) => sheet.getRangeList(cells).setValue(name));
  membershipUpdates.forEach((cells, label) => sheet.getRangeList(cells).setValue(label));
  profiles.forEach(({member, fullName, identity, tag}) => {
    // Keep attendance and pending edits attached to the same person after a rename.
    PropertiesService.getScriptProperties().setProperties({
      ['MEMBER_ID_' + encodeURIComponent(identity)]: member.id,
      ['MEMBER_TAG_' + encodeURIComponent(identity)]: tag
    });
    if (fullName !== member.name) {
      sheet.getRangeList(['C' + member.matrixRow]).setValue(fullName);
      renameGroupLeader_(ss, member, fullName);
    }
  });
  if (needsGuestMigration) {
    const sentById = new Map((incoming || []).filter(item => item && item.id).map(item => [item.id, item]));
    const migrationMembers = [...members.values()].map(member => {
      const sent = sentById.get(member.id);
      return sent && typeof sent.isMember === 'boolean'
        ? { ...member, isMember: sent.isMember, name: sent.name || member.name }
        : member;
    });
    migrateGuestAttendance_(ss, migrationMembers);
  }
}

function removeGuestAttendanceForMember_(ss, memberId) {
  const sheet = ss.getSheetByName('GuestAttendance');
  if (!sheet || sheet.getLastRow() < 2) return;
  const matches = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1)
    .createTextFinder(String(memberId)).matchEntireCell(true).findAll();
  matches.map(cell => cell.getRow()).sort((a, b) => b - a).forEach(row => sheet.deleteRow(row));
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

function groupBlocks_(values) {
  const headers = [];
  values.forEach((row, index) => {
    for (let column = 0; column < row.length - 1; column += 2) {
      const name = String(row[column] || '').trim();
      if (/^(?:[1-8]구역|새가족구역)$/.test(name)) headers.push({ name, row: index + 1, column: column + 1 });
    }
  });
  return headers.map(header => ({ ...header,
    endRow: Math.min(...headers.filter(other => other.row > header.row).map(other => other.row), values.length + 2)
  }));
}

function syncGroupRoster_(sheet, member, groupName, isMember) {
  const values = sheet.getDataRange().getDisplayValues();
  const blocks = groupBlocks_(values);
  const target = isMember && groupName ? blocks.find(block => block.name === groupName) : null;
  if (isMember && groupName && !target) throw new Error('구역편성표에 해당 구역이 없어요: ' + groupName);
  const normalizeName = value => cleanName_(value).replace(/[AB]$/, '');
  const matches = [];
  blocks.forEach(block => {
    for (let row = block.row + 1; row < block.endRow; row++) {
      const cells = values[row - 1] || [];
      const peer = String(cells[block.column - 1] || '').padStart(2, '0');
      if (peer === member.peerGroup && normalizeName(cells[block.column]) === normalizeName(member.name)) {
        matches.push({ row, column: block.column, group: block.name });
      }
    }
  });
  const keep = target && matches.find(match => match.group === target.name);
  matches.filter(match => match !== keep).forEach(match => sheet.getRange(match.row, match.column, 1, 2).clearContent());
  if (!target || keep) return;
  let destination = 0;
  for (let row = target.row + 1; row < target.endRow; row++) {
    const cells = values[row - 1] || [];
    if (!cells[target.column - 1] && !cells[target.column]) { destination = row; break; }
  }
  if (!destination) {
    destination = target.endRow;
    sheet.insertRowBefore(destination);
  } else if (destination > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), destination - sheet.getMaxRows());
  }
  sheet.getRange(target.row + 1, target.column, 1, 2)
    .copyTo(sheet.getRange(destination, target.column, 1, 2), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sheet.getRange(destination, target.column).setNumberFormat('@');
  sheet.getRange(destination, target.column, 1, 2).setValues([[member.peerGroup, nameKey_(member.name)]]);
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
    let guestArchive = null;
    const getGuestArchive = () => {
      if (guestArchive) return guestArchive;
      const archiveSheet = guestAttendanceSheet_(ss);
      const lastRow = archiveSheet.getLastRow();
      const rows = lastRow > 1 ? archiveSheet.getRange(2, 1, lastRow - 1, 5).getValues() : [];
      const index = new Map();
      rows.forEach((row, i) => {
        const archivedDate = row[0] instanceof Date
          ? Utilities.formatDate(row[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(row[0] || '');
        if (row[1]) index.set(archivedDate + '|' + String(row[1]), i);
      });
      guestArchive = { sheet: archiveSheet, rows, originalCount: rows.length, index, changed: new Set() };
      return guestArchive;
    };
    const hasGuestAttendanceForDate = (id, name) => {
      if (!ss.getSheetByName('GuestAttendance')) return false;
      const archive = getGuestArchive();
      const index = archive.index.get(date + '|' + String(id));
      if (index !== undefined) return archive.rows[index][3] === 'present';
      const matches = archive.rows.filter(row => {
        const archivedDate = row[0] instanceof Date
          ? Utilities.formatDate(row[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(row[0] || '');
        return archivedDate === date && cleanName_(row[2]) === cleanName_(name);
      });
      return matches.length === 1 && matches[0][3] === 'present';
    };
    const recordGuest = (id, name, status, updatedAt, insertIfMissing) => {
      if (!insertIfMissing && !ss.getSheetByName('GuestAttendance')) return;
      const archive = getGuestArchive();
      const key = date + '|' + id;
      const index = archive.index.get(key);
      const next = [date, id, name, status, iso_(updatedAt)];
      if (index === undefined) {
        if (!insertIfMissing) return;
        archive.index.set(key, archive.rows.length);
        archive.rows.push(next);
        archive.changed.add(archive.rows.length - 1);
        return;
      }
      const old = archive.rows[index];
      const oldDate = old[0] instanceof Date
        ? Utilities.formatDate(old[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(old[0] || '');
      const oldUpdatedAt = old[4] instanceof Date ? old[4].toISOString() : String(old[4] || '');
      if (oldDate === next[0] && String(old[1]) === String(next[1]) && String(old[2]) === String(next[2])
          && String(old[3] || '') === String(next[3]) && oldUpdatedAt === next[4]) return;
      archive.rows[index] = next;
      archive.changed.add(index);
    };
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
        recordGuest(String(item.memberId), name, normalizeStatus_(item.status), item.updatedAt, true);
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
      const archivedGuestAttendance = present && member.isMember
        ? hasGuestAttendanceForDate(item.memberId, member.name) : false;
      const currentGuestAttendance = appMarksGuest || !member.isMember;
      const existingMark = normalizeAttendanceMark_(existingMarks[row - 4]?.[0], member.isMember);
      const mark = present ? (existingMark || (archivedGuestAttendance || currentGuestAttendance ? '\u25B3' : 'O')) : '';
      updates.set(columnLabel + row, mark);
      timestamps[matrixTimestampKey_(row, dateColumn)] = iso_(item.updatedAt);
      if (mark === '\u25B3') recordGuest(String(item.memberId), cleanName_(member.name), 'present', item.updatedAt, true);
      else recordGuest(String(item.memberId), cleanName_(member.name), '', item.updatedAt, false);
    });
    const marks = [...new Set(updates.values())];
    marks.forEach(mark => {
      const cells = [...updates].filter(([, value]) => value === mark).map(([cell]) => cell);
      if (cells.length) sheet.getRangeList(cells).setValue(mark);
    });
    if (updates.size) PropertiesService.getScriptProperties().setProperties(timestamps);
    if (guestArchive && guestArchive.changed.size) {
      const existingIndexes = [...guestArchive.changed].filter(index => index < guestArchive.originalCount).sort((a, b) => a - b);
      for (let i = 0; i < existingIndexes.length;) {
        let end = i + 1;
        while (end < existingIndexes.length && existingIndexes[end] === existingIndexes[end - 1] + 1) end++;
        const firstIndex = existingIndexes[i];
        guestArchive.sheet.getRange(firstIndex + 2, 1, end - i, 5)
          .setValues(guestArchive.rows.slice(firstIndex, existingIndexes[end - 1] + 1));
        i = end;
      }
      if (guestArchive.rows.length > guestArchive.originalCount) {
        const appended = guestArchive.rows.slice(guestArchive.originalCount);
        guestArchive.sheet.getRange(guestArchive.originalCount + 2, 1, appended.length, 5).setValues(appended);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function readAttendance_(ss, members, date, visibleRows) {
  const matrix = readMatrixAttendance_(ss, members, date, visibleRows);
  const byName = new Map();
  members.forEach(member => {
    const key = cleanName_(member.name).toLocaleLowerCase();
    if (!byName.has(key)) byName.set(key, []);
    byName.get(key).push(member);
  });
  const combined = new Map(matrix.map(item => [item.memberId, item]));
  readGuestAttendance_(ss, date).forEach(item => {
    const matches = byName.get(cleanName_(item.name).toLocaleLowerCase()) || [];
    const target = matches.length === 1 ? matches[0] : null;
    const memberId = target ? target.id : item.memberId;
    const old = combined.get(memberId);
    if (!old || (!old.status && item.status === 'present')) {
      combined.set(memberId, { ...item, memberId, guest: old?.guest || !target || !target.isMember });
    }
  });
  return [...combined.values()];
}

function guestAttendanceSheet_(ss) {
  const name='GuestAttendance';
  let sheet=ss.getSheetByName(name);
  if(!sheet) { sheet=ss.insertSheet(name); sheet.getRange(1,1,1,5).setValues([['date','memberId','name','status','updatedAt']]); sheet.setFrozenRows(1); }
  return sheet;
}

function upsertGuestAttendance_(ss, date, id, name, status, updatedAt) {
  const sheet = guestAttendanceSheet_(ss);
  const last = sheet.getLastRow();
  const rows = last > 1 ? sheet.getRange(2, 1, last - 1, 5).getDisplayValues() : [];
  const index = rows.findIndex(row => row[0] === date && row[1] === id);
  const row = index >= 0 ? index + 2 : Math.max(2, last + 1);
  sheet.getRange(row, 1, 1, 5).setValues([[date, id, name, status, iso_(updatedAt)]]);
}

function updateGuestAttendanceIfExists_(ss, date, id, name, status, updatedAt) {
  const sheet = ss.getSheetByName('GuestAttendance');
  if (!sheet || sheet.getLastRow() < 2) return;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getDisplayValues();
  const index = rows.findIndex(row => row[0] === date && row[1] === id);
  if (index < 0) return;
  sheet.getRange(index + 2, 1, 1, 5).setValues([[date, id, name, status, iso_(updatedAt)]]);
}

function readGuestAttendance_(ss, date) {
  const sheet = ss.getSheetByName('GuestAttendance');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const matches = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
    .createTextFinder(String(date)).matchEntireCell(true).findAll();
  return matches.map(cell => sheet.getRange(cell.getRow(), 1, 1, 5).getValues()[0])
    .filter(row => String(row[0] || '') === String(date) && row[1] && row[2] && row[3] === 'present')
    .map(row => ({memberId:String(row[1]),name:String(row[2]),status:'present',tag:'??',isMember:false,active:true,groupId:'',peerGroup:'',updatedAt:iso_(row[4]),guest:true}));
}

function migrateGuestAttendance_(ss, members) {
  const sheet = ss.getSheetByName('GuestAttendance');
  if (!sheet || sheet.getLastRow() < 2) return;
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  const byName = new Map();
  members.filter(member => member.isMember).forEach(member => {
    const key = cleanName_(member.name).toLocaleLowerCase();
    if (!byName.has(key)) byName.set(key, []);
    byName.get(key).push(member);
  });
  let changed = false;
  values.forEach(row => {
    const matches = byName.get(cleanName_(row[2]).toLocaleLowerCase()) || [];
    if (matches.length !== 1 || row[1] === matches[0].id) return;
    row[1] = matches[0].id;
    row[2] = matches[0].name;
    changed = true;
  });
  if (changed) sheet.getRange(2, 1, values.length, 5).setValues(values);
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
  const totalRow = labels.findIndex(row => String(row[0] || '').trim() === '\uC804\uCCB4 \uCD9C\uC11D') + 1;
  if (totalRow <= lastMemberRow || lastColumn < 13) return;
  const expected = [Array.from({length: lastColumn - 12}, (_, index) => {
    const column = columnLabel_(index + 13);
    return `=COUNTIF(${column}4:${column}${lastMemberRow},"O")+COUNTIF(${column}4:${column}${lastMemberRow},"\u25B3")`;
  })];
  const range = sheet.getRange(totalRow, 13, 1, expected[0].length);
  const current = range.getFormulas();
  if (expected[0].some((formula, index) => formula !== current[0]?.[index])) range.setFormulas(expected);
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
