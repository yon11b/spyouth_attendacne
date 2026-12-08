(() => {
  'use strict';

  const LOCAL_CONFIG = globalThis.ATTENDANCE_CONFIG || {};
  const SOURCE_SPREADSHEET_ID = LOCAL_CONFIG.spreadsheetId || '';
  const STORAGE_KEY = 'attendance-app-2027-v1';
  const SYNC_CONFIG_KEY = 'attendance-google-sync-config-v1';
  const DEFAULT_SYNC_CONFIG = {
    url: LOCAL_CONFIG.syncUrl || '',
    key: LOCAL_CONFIG.syncKey || ''
  };
  const TAGS = ['\uC77C\uBC18', '\uAD70\uBCF5\uBB34', '\uC720\uD559', '\uAE30\uD0C0'];
  const MEMBER_TAG = '\uC77C\uBC18';
  const LEGACY_MEMBER_TAG = '\uD68C\uC6D0';
  const SYNC_POLL_MS = 30000;
  const $ = (selector, root = document) => root.querySelector(selector);
  const $$ = (selector, root = document) => [...root.querySelectorAll(selector)];
  const todayISO = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };
  const defaultMeetingISO = () => { const d = new Date(); if (d.getFullYear() !== 2027) return '2027-01-03'; d.setDate(d.getDate() - d.getDay()); return d.getFullYear() === 2027 ? `2027-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}` : '2027-01-03'; };
  const makeId = () => globalThis.crypto?.randomUUID?.() || `id-${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;

  let state = loadState();
  let selectedDate = defaultMeetingISO();
  let attendanceFilter = '\uC804\uCCB4';
  let attendanceFilterClicked = false;
  let memberFilter = '\uC804\uCCB4';
  let memberFilterClicked = false;
  let attendanceSort = 'name-asc';
  let toastTimer;
  let syncTimer;
  let syncBusy = false;
  let dateChangeBusy = false;
  let calendarMonth = Number(selectedDate.slice(5, 7)) - 1;
  let attendanceDirty = false;
  let lastSyncTime = null;

  function emptyState() {
    return { members: [], groups: [], attendance: {} };
  }

  function loadState() {
    try {
      const parsed = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
      if (parsed && Array.isArray(parsed.members) && Array.isArray(parsed.groups)) {
        parsed.attendance ||= {};
        parsed.members = parsed.members.map(normalizeMember);
        parsed.groups.forEach(group => { group.updatedAt ||= new Date(0).toISOString(); group.active = group.active !== false; });
        Object.values(parsed.attendance).forEach(day => Object.keys(day).forEach(id => {
          if (typeof day[id] === 'string') day[id] = { status: day[id], updatedAt: new Date(0).toISOString() };
          else day[id].updatedAt ||= new Date(0).toISOString();
        }));
        return parsed;
      }
    } catch (error) {
      console.warn('저장된 출석 데이터를 읽지 못했습니다.', error);
    }
    return emptyState();
  }

  function cleanPersonName(value) { return String(value || '').split(/[\n(]/, 1)[0].trim(); }

  function nameStatus(value) {
    return String(value || '').match(/\(\s*(군복무|유학|기타)\s*\)/)?.[1] || '';
  }

  function profileName(name, tag) {
    const clean = cleanPersonName(name);
    return clean ? clean + (tag === MEMBER_TAG ? '' : '(' + tag + ')') : '';
  }

  function normalizeTag(value) {
    const tag = String(value || '').trim();
    if (tag === LEGACY_MEMBER_TAG) return MEMBER_TAG;
    return TAGS.includes(tag) ? tag : TAGS[3];
  }

  function normalizeMember(member) {
    const cleanName = cleanPersonName(member.name);
    const legacyMember = String(member.tag || '').trim() === LEGACY_MEMBER_TAG;
    member.name = String(member.name || '').trim().replace(/[\r\n]+\s*(?=\((?:군복무|유학)\))/, '');
    member.tag = nameStatus(member.name) || normalizeTag(member.tag);
    member.isMember = member.isMember == null ? legacyMember : member.isMember === true || String(member.isMember).toLowerCase() === 'true';
    member.active = member.active !== false && String(member.active).toLowerCase() !== 'false';
    member.peerGroup = normalizePeerGroup(member.peerGroup);
    member.updatedAt ||= new Date(0).toISOString();
    return member;
  }

  function normalizePeerGroup(value) {
    const text = String(value ?? '').trim();
    return /^\d{1,2}$/.test(text) ? text.padStart(2, '0') : text;
  }

  function hasDuplicateMemberName(id, name) {
    const key = name.trim().toLowerCase();
    const existing = state.members.find(member => member.id === id);
    if (existing && existing.name.trim().toLowerCase() === key) return false;
    return state.members.some(member => member.active !== false && member.id !== id
      && member.name.trim().toLowerCase() === key);
  }

  function saveState(scheduleSync = true) {
    if (scheduleSync) { state.syncDirty = true; state.localRevision = (state.localRevision || 0) + 1; }
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (error) {
      showToast('저장 공간이 부족해요. CSV로 백업해 주세요.');
      console.error(error);
    }
    if (scheduleSync) queueSync();
  }

  function esc(value) {
    return String(value ?? '').replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
  }

  function showToast(message) {
    const toast = $('#toast');
    if (!toast) return;
    toast.textContent = message;
    toast.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toast.classList.remove('show'), 2300);
  }

  function getSyncConfig() {
    try {
      const saved = JSON.parse(localStorage.getItem(SYNC_CONFIG_KEY) || '{}');
      return {
        url: typeof saved?.url === 'string' && saved.url.trim() ? saved.url : DEFAULT_SYNC_CONFIG.url,
        key: typeof saved?.key === 'string' && saved.key.trim() ? saved.key : DEFAULT_SYNC_CONFIG.key
      };
    } catch { return { ...DEFAULT_SYNC_CONFIG }; }
  }

  function showSyncStatus(message, kind = 'idle') {
    const text = $('#syncStatusText');
    const dot = $('#syncStatusDot');
    if (text) text.textContent = message;
    if (dot) dot.dataset.state = kind;
  }

  function ensureSyncUI() {
    const attendancePage = $('#attendancePage');
    if (attendancePage && !$('#syncStrip')) {
      const strip = document.createElement('div');
      strip.id = 'syncStrip';
      strip.className = 'sync-strip';
      strip.innerHTML = '<span id="syncStatusDot" class="sync-dot" data-state="idle"></span><span id="syncStatusText">Google Sheets 연결 설정이 필요해요</span><button type="button" class="sync-button" id="syncNow">동기화</button>';
      $('#summaryCard')?.before(strip) || $('.summary-card', attendancePage)?.before(strip);
    }
    const settingsPage = $('#settingsPage');
    if (settingsPage && !$('#syncSettings')) {
      const panel = document.createElement('details');
      panel.id = 'syncSettings';
      panel.className = 'settings-card sync-settings';
      panel.innerHTML = '<summary>Google Sheets 동기화<span class="sync-settings-chevron" aria-hidden="true">⌄</span></summary><div class="sync-settings-body"><p>Apps Script 웹 앱 주소와 공유 코드를 저장하면 앱과 시트가 양방향으로 동기화돼요.</p><label for="syncUrl">웹 앱 URL</label><input id="syncUrl" type="url" placeholder="https://script.google.com/macros/s/.../exec" autocomplete="url"><label for="syncKey">공유 코드</label><input id="syncKey" type="password" placeholder="Apps Script에서 설정한 코드" autocomplete="current-password"><div class="sync-settings-actions"><button type="button" class="outline-button" id="saveSyncConfig">연결 저장</button><button type="button" class="primary-button" id="syncNowSettings">지금 동기화</button></div><small class="sync-last" id="syncLast">아직 동기화하지 않았어요.</small></div>';
      settingsPage.prepend(panel);
      const config = getSyncConfig();
      $('#syncUrl').value = config.url || '';
      $('#syncKey').value = config.key || '';
    }
    const config = getSyncConfig();
    if (config.url && config.key) showSyncStatus(lastSyncTime ? `동기화됨 · ${new Date(lastSyncTime).toLocaleTimeString('ko-KR', { hour: '2-digit', minute: '2-digit' })}` : '연결 확인 중', lastSyncTime ? 'ok' : 'busy');
  }

  function queueSync() {
    clearTimeout(syncTimer);
    if (!getSyncConfig().url || !getSyncConfig().key) return;
    showSyncStatus('변경 내용 동기화 대기 중', 'busy');
    syncTimer = setTimeout(() => syncNow({ quiet: true }), 700);
  }

  function jsonpPull(config, date) {
    return new Promise((resolve, reject) => {
      const callbackName = `attendanceSync_${Date.now()}_${Math.random().toString(36).slice(2)}`;
      const script = document.createElement('script');
      const timer = setTimeout(() => finish(new Error('시트 응답 시간이 초과됐어요. 잠시 후 다시 동기화해 주세요.')), 60000);
      function finish(error, data) {
        clearTimeout(timer);
        delete window[callbackName];
        script.remove();
        error ? reject(error) : resolve(data);
      }
      window[callbackName] = data => finish(null, data);
      script.onerror = () => finish(new Error('Google Sheets에 연결할 수 없어요. URL과 공유 코드를 확인해 주세요.'));
      const url = new URL(config.url);
      url.searchParams.set('action', 'pull');
      url.searchParams.set('key', config.key);
      url.searchParams.set('date', date);
      url.searchParams.set('callback', callbackName);
      url.searchParams.set('_', String(Date.now()));
      script.src = url.toString();
      document.head.append(script);
    });
  }

  async function pushSnapshot(config, date) {
    const day = ensureDay();
    const snapshot = {
      sourceSpreadsheetId: SOURCE_SPREADSHEET_ID,
      date,
        members: state.members.map(member => ({ ...member, profileChanged: (state.pendingMemberIds || []).includes(member.id) })),
      groups: state.groups,
      attendance: (state.attendanceDateAvailable === false ? [] : attendanceSyncMembers(date)).map(member => {
        const record = day[member.id] || {};
        return { memberId: member.id, status: record.status || '', updatedAt: record.updatedAt || new Date(0).toISOString(),
          guest: member.guest === true || !member.isMember ? { name: cleanPersonName(member.name), isMember: false } : undefined };
      })
    };
    const endpoint = new URL(config.url);
    endpoint.searchParams.set('action', 'push');
    endpoint.searchParams.set('key', config.key);
    await fetch(endpoint.toString(), {
      method: 'POST',
      mode: 'no-cors',
      credentials: 'omit',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(snapshot)
    });
  }

  function recordTime(record) {
    const time = Date.parse(record?.updatedAt || '');
    return Number.isFinite(time) ? time : 0;
  }

  function mergeById(localItems, remoteItems) {
    const merged = new Map((localItems || []).map(item => [item.id, item]));
    (remoteItems || []).forEach(remote => {
      const local = merged.get(remote.id);
      if (!local || recordTime(remote) >= recordTime(local)) merged.set(remote.id, remote);
    });
    return [...merged.values()];
  }

  function mergeRemoteData(remote, date, mergeAttendance = true) {
    if (!remote?.ok) throw new Error(remote?.error || '시트에서 데이터를 읽지 못했어요.');
    if (remote.sourceSpreadsheetId !== SOURCE_SPREADSHEET_ID || remote.rosterSource !== '2027-main-sheet' || !Array.isArray(remote.attendanceMemberIds)) {
      throw new Error('2027용 Code.gs를 배포하고 웹 앱 연결 주소를 확인해 주세요.');
    }
    const rosterIds = new Set(remote.attendanceMemberIds);
    const localMembers = new Map(state.members.map(member => [member.id, member]));
    const pendingIds = new Set(state.pendingMemberIds || []);
    const seen = new Set();
    state.members = (remote.members || []).filter(item => {
      if (seen.has(item.id)) return false;
      seen.add(item.id);
      return true;
    }).map(item => {
      const member = normalizeMember({ ...item });
      if (pendingIds.has(member.id) && localMembers.has(member.id)) {
        const local = localMembers.get(member.id);
        member.groupId = local.groupId;
        member.name = local.name;
        member.tag = local.tag;
        member.isMember = local.isMember;
        member.updatedAt = local.updatedAt;
        if (member.isMember && !member.hidden) rosterIds.add(member.id);
        else rosterIds.delete(member.id);
      }
      return member;
    });
    state.attendanceMemberIds = [...rosterIds];
    state.attendanceDateAvailable = remote.attendanceDateAvailable !== false;
    state.supportsNonmemberAttendance = remote.supportsNonmemberAttendance === true;
    state.groups = (state.syncDirty ? mergeById(state.groups, remote.groups) : remote.groups || []).map(item => ({ active: true, ...item }));
    state.attendance[date] ||= {};
    if (!mergeAttendance) return;
    state.attendance[date] = {};
    rosterIds.forEach(id => { state.attendance[date][id] = { status: '', updatedAt: new Date(0).toISOString() }; });
    const eligibleIds = new Set(state.members.filter(member => !member.hidden && member.active !== false).map(member => member.id));
    (remote.attendance || []).filter(item => eligibleIds.has(item.memberId)).forEach(item => {
      state.attendance[date][item.memberId] = item;
    });
  }

  async function syncNow({ quiet = false } = {}) {
    if (syncBusy) return;
    const config = getSyncConfig();
    if (!config.url || !config.key) {
      showSyncStatus('설정에서 Apps Script URL과 공유 코드를 입력해 주세요', 'error');
      if (!quiet) $('[data-page="settingsPage"]')?.click();
      return;
    }
    if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec(?:\?.*)?$/.test(config.url)) {
      showSyncStatus('Apps Script 배포 URL을 확인해 주세요', 'error');
      if (!quiet) showToast('URL은 /exec로 끝나는 웹 앱 주소여야 해요.');
      return;
    }
    syncBusy = true;
    showSyncStatus('Google Sheets와 동기화 중…', 'busy');
    try {
      const before = await jsonpPull(config, selectedDate);
      mergeRemoteData(before, selectedDate, !attendanceDirty);
      saveState(false);
      if (state.syncDirty) {
        const revision = state.localRevision || 0;
        const pending = new Map(state.members.filter(member => (state.pendingMemberIds || []).includes(member.id))
          .map(member => [member.id, { ...member }]));
        const guestRecords = attendanceSyncMembers(selectedDate).filter(member => !member.isMember)
          .map(member => ({ id: member.id, status: currentStatus(member.id) }));
        await pushSnapshot(config, selectedDate);
        const verified = await jsonpPull(config, selectedDate);
        if (!verified.ok) throw new Error(verified.error || '시트 저장을 확인하지 못했어요.');
        for (const record of guestRecords) {
          const savedStatus = (verified.attendance || []).find(item => item.memberId === record.id)?.status || '';
          if (savedStatus !== record.status) throw new Error('비회원 출석이 저장되지 않았어요. 최신 Code.gs를 배포한 뒤 다시 동기화해 주세요.');
        }
        for (const [id, sent] of pending) {
          const saved = (verified.members || []).find(member => member.id === id);
          if (!saved || saved.isMember !== sent.isMember || saved.groupId !== sent.groupId
              || cleanPersonName(saved.name) !== cleanPersonName(sent.name) || normalizeTag(saved.tag) !== normalizeTag(sent.tag)) {
            throw new Error('회원·구역 변경이 시트에 저장되지 않았어요. 최신 Code.gs 배포 후 다시 동기화해 주세요.');
          }
        }
        state.pendingMemberIds = (state.pendingMemberIds || []).filter(id =>
          !pending.has(id) || state.members.find(member => member.id === id)?.updatedAt !== pending.get(id).updatedAt);
        if ((state.localRevision || 0) === revision) { state.syncDirty = false; attendanceDirty = false; }
        mergeRemoteData(verified, selectedDate, !attendanceDirty);
      }
      saveState(false);
      lastSyncTime = Date.now();
      const stamp = new Date(lastSyncTime).toLocaleString('ko-KR', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' });
      showSyncStatus(`동기화됨 · ${stamp}`, 'ok');
      if ($('#syncLast')) $('#syncLast').textContent = `마지막 동기화: ${stamp}`;
      renderAll();
      if (!quiet) showToast('Google Sheets와 동기화했어요.');
      return true;
    } catch (error) {
      showSyncStatus(`동기화 실패 · ${error.message}`, 'error');
      if (!quiet) showToast(error.message || '동기화에 실패했어요.');
      console.error('Google Sheets sync failed', error);
      return false;
    } finally {
      syncBusy = false;
    }
  }

  function meetingDates() {
    const dates = [];
    for (const day = new Date(2027, 0, 3, 12); day.getFullYear() === 2027; day.setDate(day.getDate() + 7)) {
      dates.push(`2027-${String(day.getMonth() + 1).padStart(2, '0')}-${String(day.getDate()).padStart(2, '0')}`);
    }
    return dates;
  }

  async function changeAttendanceDate(date) {
    if (!meetingDates().includes(date) || date === selectedDate) return;
    if (syncBusy || dateChangeBusy) {
      return showToast('동기화가 끝나면 날짜를 바꿀 수 있어요.');
    }
    dateChangeBusy = true;
    clearTimeout(syncTimer);
    try {
      if (state.syncDirty && (!(await syncNow()) || state.syncDirty)) return;
      selectedDate = date;
      state.attendanceDateAvailable = false;
      renderAttendance();
      await syncNow();
    } finally {
      dateChangeBusy = false;
      renderAttendance();
    }
  }

  function calendarCells(month) {
    const offset = new Date(2027, month, 1, 12).getDay();
    const length = new Date(2027, month + 1, 0, 12).getDate();
    return Array.from({length: Math.ceil((offset + length) / 7) * 7}, (_, index) => {
      const day = index - offset + 1;
      if (day < 1 || day > length) return null;
      return { day, date: `2027-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`, selectable: index % 7 === 0 };
    });
  }

  function renderAttendanceCalendar() {
    $('#calendarMonth').textContent = `2027년 ${calendarMonth + 1}월`;
    $('#calendarPrevious').disabled = calendarMonth === 0;
    $('#calendarNext').disabled = calendarMonth === 11;
    $('#calendarDays').innerHTML = calendarCells(calendarMonth).map(cell => {
      if (!cell) return '<span class="calendar-blank" aria-hidden="true"></span>';
      return `<button type="button" class="calendar-day${cell.date === selectedDate ? ' selected' : ''}" data-calendar-date="${cell.date}" aria-label="${dateLabel(cell.date)}" aria-pressed="${cell.date === selectedDate}" ${cell.selectable ? '' : 'disabled'}>${cell.day}</button>`;
    }).join('');
  }

  function configureSync() {
    const url = $('#syncUrl')?.value.trim().replace(/\/$/, '') || '';
    const key = $('#syncKey')?.value.trim() || '';
    if (!url || !key) return showToast('웹 앱 URL과 공유 코드를 모두 입력해 주세요.');
    localStorage.setItem(SYNC_CONFIG_KEY, JSON.stringify({ url, key }));
    showToast('연결 정보를 저장했어요.');
    syncNow();
  }

  function attendanceMembers() {
    const ids = new Set(state.attendanceMemberIds || []);
    return state.members.filter(member => member.active !== false && !member.hidden
      && (ids.has(member.id) || (!member.isMember && currentStatus(member.id) === 'present')));
  }

  function attendanceSyncMembers(date) {
    const ids = new Set(state.attendanceMemberIds || []);
    const day = state.attendance[date] || {};
    return state.members.filter(member => member.active !== false && !member.hidden
      && (ids.has(member.id) || (!member.isMember && Object.prototype.hasOwnProperty.call(day, member.id))));
  }

  function stableMemberId(member) {
    return `2027-${encodeURIComponent(`${cleanPersonName(member.name)}|${normalizePeerGroup(member.peerGroup || '')}`)}`;
  }

  function migrateAttendanceId(fromId, toId) {
    if (fromId === toId) return;
    Object.values(state.attendance || {}).forEach(day => {
      if (!Object.prototype.hasOwnProperty.call(day, fromId)) return;
      if (!day[toId] || recordTime(day[fromId]) > recordTime(day[toId])) day[toId] = day[fromId];
      delete day[fromId];
    });
    state.attendanceMemberIds = [...new Set((state.attendanceMemberIds || []).map(id => id === fromId ? toId : id))];
    state.pendingMemberIds = (state.pendingMemberIds || []).filter(id => id !== fromId);
  }

  function renderGuestAttendance() {
    const query = ($('#guestSearch')?.value || '').trim().toLocaleLowerCase('ko-KR');
    const guests = state.members.filter(member => member.active !== false && !member.hidden && !member.isMember
      && (!query || member.name.toLocaleLowerCase('ko-KR').includes(query)))
      .sort((a, b) => a.name.localeCompare(b.name, 'ko'));
    $('#guestDateLabel').textContent = dateLabel(selectedDate);
    $('#guestList').innerHTML = guests.map(member => memberRow(member)).join('');
    $('#guestEmpty').hidden = guests.length > 0;
  }

  function dateLabel(iso) {
    const date = new Date(`${iso}T12:00:00`);
    return new Intl.DateTimeFormat('ko-KR', { year: 'numeric', month: 'long', day: 'numeric', weekday: 'short' }).format(date);
  }

  function ensureDay() {
    state.attendance[selectedDate] ||= {};
    return state.attendance[selectedDate];
  }

  function setStatus(memberId, status) {
    if (dateChangeBusy) return showToast('날짜별 출석을 불러오는 중이에요.');
    if (state.attendanceDateAvailable === false) return showToast('이 날짜는 2027 시트에 출석 열이 없어요. 날짜를 변경해 주세요.');
    const day = ensureDay();
    day[memberId] = { status: status || '', updatedAt: new Date().toISOString() };
    attendanceDirty = true;
    saveState();
    renderAttendance();
  }

  function currentStatus(memberId) {
    const record = ensureDay()[memberId];
    return typeof record === 'string' ? record : record?.status || '';
  }

  function statusText(status) {
    return ({ present: '출석', late: '지각', absent: '결석' })[status] || '체크';
  }

  function groupName(groupId) {
    return state.groups.find(group => group.active !== false && group.id === groupId)?.name || '미배정';
  }

  function renderFilters(container, current, onSelect, countedMembers = null) {
    if (!container) return;
    const filters = ['\uC804\uCCB4', ...TAGS.filter(tag => countedMembers !== null || state.members.some(member => member.active !== false && member.tag === tag))];
    container.innerHTML = filters.map(tag => {
      return `<button type="button" class="filter-chip${tag === current ? ' active selected' : ''}" data-filter="${esc(tag)}">${esc(tag)}</button>`;
    }).join('');
    container.onclick = event => {
      const button = event.target.closest('[data-filter]');
      if (!button) return;
      onSelect(button.dataset.filter);
    };
  }

  function memberRow(member, mode = 'attendance') {
    const status = currentStatus(member.id);
    const group = groupName(member.groupId);
    const avatar = esc((member.name || '?').trim().slice(0, 1));
    const peer = member.peerGroup ? `${esc(member.peerGroup)}\uB610\uB798` : '\uB610\uB798 \uBBF8\uB4F1\uB85D';
    if (mode === 'attendance') {
      return `<article class="member-row ${status}" data-member-id="${esc(member.id)}">
        <div class="member-avatar">${avatar}</div>
        <div class="member-info"><b>${esc(member.name)}</b><small>${member.isMember ? '' : '비회원 · '}${esc(group)} · ${peer} · ${esc(member.tag || TAGS[3])}</small></div>
        <button type="button" class="attendance-toggle ${status}" data-attendance-toggle="${esc(member.id)}" aria-label="${esc(member.name)} \uCD9C\uC11D: ${statusText(status)}">${statusText(status)}</button>
      </article>`;
    }
    return `<article class="member-row" data-member-id="${esc(member.id)}">
      <div class="member-avatar">${avatar}</div>
      <div class="member-info"><b>${esc(member.name)}</b><small>${peer} · ${esc(member.tag || TAGS[3])} · ${esc(group)}</small></div>
      <button type="button" data-edit-member="${esc(member.id)}">\uC218\uC815</button>
      <button type="button" data-delete-member="${esc(member.id)}">\uC0AD\uC81C</button>
    </article>`;
  }

  function comparePeople(a, b, mode) {
    const nameOrder = String(a.name || '').localeCompare(String(b.name || ''), 'ko');
    if (mode === 'name-desc') return -nameOrder;
    if (mode === 'group-asc' || mode === 'group-desc') {
      const groupA = state.groups.find(group => group.active !== false && group.id === a.groupId);
      const groupB = state.groups.find(group => group.active !== false && group.id === b.groupId);
      if (!groupA || !groupB) return Number(!groupA) - Number(!groupB) || nameOrder;
      const groupOrder = groupA.name.localeCompare(groupB.name, 'ko', { numeric: true });
      return (mode === 'group-desc' ? -groupOrder : groupOrder) || nameOrder;
    }
    return nameOrder;
  }

  function renderAttendance() {
    const registeredMembers = attendanceMembers().filter(member => member.isMember);
    const dates = meetingDates();
    const dateSelect = $('#attendanceDate');
    if (dateSelect) {
      dateSelect.textContent = `${dateLabel(selectedDate)} ▾`;
      dateSelect.disabled = dateChangeBusy;
    }
    if ($('#previousDate')) $('#previousDate').disabled = dateChangeBusy || selectedDate === dates[0];
    if ($('#nextDate')) $('#nextDate').disabled = dateChangeBusy || selectedDate === dates[dates.length - 1];
    renderFilters($('#attendanceFilters'), attendanceFilter, value => { attendanceFilter = value; attendanceFilterClicked = true; renderAttendance(); }, registeredMembers);
    const filterCount = $('#attendanceFilterCount');
    if (filterCount) {
      filterCount.hidden = !attendanceFilterClicked;
      filterCount.textContent = attendanceFilterClicked ? `${registeredMembers.filter(member => attendanceFilter === '전체' || member.tag === attendanceFilter).length}명` : '';
    }
    const list = $('#attendanceList');
    const empty = $('#emptyAttendance');
    if ($('#peopleSort')) $('#peopleSort').value = attendanceSort;
    const query = ($('#peopleSearch')?.value || '').trim().toLocaleLowerCase('ko-KR');
    const members = attendanceMembers()
      .filter(member => attendanceFilter === '\uC804\uCCB4' || member.tag === attendanceFilter)
      .filter(member => !query || member.name.toLocaleLowerCase('ko-KR').includes(query))
      .sort((a, b) => comparePeople(a, b, attendanceSort));
    const day = ensureDay();
    if (list) list.innerHTML = members.map(member => memberRow(member)).join('');
    const attendanceIds = new Set(attendanceMembers().map(member => member.id));
    if (empty) empty.classList.toggle('hidden', attendanceIds.size > 0);
    $('#searchEmpty')?.classList.toggle('hidden', attendanceIds.size === 0 || members.length > 0);
    const registeredIds = new Set(registeredMembers.map(member => member.id));
    const present = registeredMembers.filter(member => currentStatus(member.id) === 'present').length;
    const checked = Object.keys(day).filter(id => registeredIds.has(id) && Boolean(currentStatus(id))).length;
    $('#presentCount').textContent = String(present);
    $('#activeCount').textContent = String(registeredMembers.length);
    $('#checkedCount').textContent = String(checked);
    if ($('#guestPresentCount')) $('#guestPresentCount').textContent = `회원 ${attendanceMembers().filter(member => member.isMember && currentStatus(member.id) === 'present').length}명 · 비회원 ${attendanceMembers().filter(member => !member.isMember && currentStatus(member.id) === 'present').length}명 출석`;
    if ($('#guestAttendanceDialog')?.open) renderGuestAttendance();
    const percent = registeredMembers.length ? Math.round((present / registeredMembers.length) * 100) : 0;
    $('#progressText').textContent = `${percent}%`;
    const ring = $('#progressRing');
    if (ring) ring.style.setProperty('--progress', `${percent}%`);
    if (list) list.onclick = event => {
      const button = event.target.closest('[data-attendance-toggle]');
      if (!button) return;
      const id = button.dataset.attendanceToggle;
      const next = currentStatus(id) === 'present' ? '' : 'present';
      setStatus(id, next);
    };
  }

  function renderMembers() {
    const activeMembers = state.members.filter(member => member.active !== false);
    renderFilters($('#memberFilters'), memberFilter, value => { memberFilter = value; memberFilterClicked = true; renderMembers(); }, activeMembers);
    const filterCount = $('#memberFilterCount');
    if (filterCount) {
      filterCount.hidden = !memberFilterClicked;
      filterCount.textContent = memberFilterClicked ? `${activeMembers.filter(member => memberFilter === '전체' || member.tag === memberFilter).length}명` : '';
    }
    const query = ($('#memberSearch')?.value || '').trim().toLocaleLowerCase('ko-KR');
    const members = state.members.filter(member => member.active !== false
      && (memberFilter === '\uC804\uCCB4' || member.tag === memberFilter)
      && (!query || member.name.toLocaleLowerCase('ko-KR').includes(query)));
    const list = $('#memberList');
    if (list) list.innerHTML = members.map(member => memberRow(member, 'manage')).join('');
    $('#memberSearchEmpty')?.classList.toggle('hidden', members.length > 0);
    $('#memberTotal').textContent = `전체 ${state.members.filter(member => member.active !== false).length}명`;
    if (list) list.onclick = event => {
      const edit = event.target.closest('[data-edit-member]');
      const remove = event.target.closest('[data-delete-member]');
      if (edit) openMemberDialog(edit.dataset.editMember);
      if (remove) deleteMember(remove.dataset.deleteMember);
    };
  }

  function renderGroups() {
    const area = $('#groupArea');
    if (area) {
      area.innerHTML = state.groups.filter(group => group.active !== false && !/^\?+$/.test(group.name.trim()))
        .sort((a, b) => a.name.localeCompare(b.name, 'ko', { numeric: true })).map(group => {
        const members = state.members.filter(member => member.active !== false && member.isMember === true && member.groupId === group.id);
        return `<section class="group-card" data-group-id="${esc(group.id)}">
          <div class="group-card-header"><h3>${esc(group.name)} <span class="member-meta">${members.length}명</span></h3><button type="button" data-delete-group="${esc(group.id)}">그룹 삭제</button></div>
          <div class="member-chips">${members.length ? members.map(member => `<button type="button" class="member-chip" data-edit-member="${esc(member.id)}">${esc(member.name)}</button>`).join('') : '<span class="member-meta">아직 배정된 청년이 없어요</span>'}</div>
        </section>`;
      }).join('');
      area.onclick = event => {
        const edit = event.target.closest('[data-edit-member]');
        const remove = event.target.closest('[data-delete-group]');
        if (edit) openMemberDialog(edit.dataset.editMember);
        if (remove) deleteGroup(remove.dataset.deleteGroup);
      };
    }
    const unassigned = state.members.filter(member => member.active !== false && member.isMember === true && !state.groups.some(group => group.active !== false && group.id === member.groupId));
    $('#unassignedCount').textContent = String(unassigned.length);
    const unassignedList = $('#unassignedList');
    if (unassignedList) unassignedList.innerHTML = unassigned.length
      ? unassigned.map(member => `<button type="button" class="member-chip" data-edit-member="${esc(member.id)}">${esc(member.name)}</button>`).join('')
      : '<span class="member-meta">미배정 청년이 없어요</span>';
    if (unassignedList) unassignedList.onclick = event => {
      const edit = event.target.closest('[data-edit-member]');
      if (edit) openMemberDialog(edit.dataset.editMember);
    };
    const select = $('#memberGroup');
    if (select) {
      const value = select.value;
      select.innerHTML = '<option value="">미배정</option>' + state.groups.filter(group => group.active !== false).map(group => `<option value="${esc(group.id)}">${esc(group.name)}</option>`).join('');
      if ([...select.options].some(option => option.value === value)) select.value = value;
    }
  }

  function renderAll() {
    renderAttendance();
    renderMembers();
    renderGroups();
  }

  function showDialog(dialog) {
    if (!dialog) return;
    if (typeof dialog.showModal === 'function') dialog.showModal();
    else dialog.setAttribute('open', '');
  }

  function closeDialog(dialog) {
    if (!dialog) return;
    if (typeof dialog.close === 'function') dialog.close();
    else dialog.removeAttribute('open');
  }

  function openMemberDialog(memberId = '') {
    const form = $('#memberForm');
    const member = state.members.find(item => item.id === memberId);
    form?.reset();
    $('#memberId').value = member?.id || '';
    $('#memberName').value = member?.name || '';
    $('#memberTag').value = normalizeTag(member?.tag || TAGS[0]);
    $('#memberIsMember').checked = member ? member.isMember === true : true;
    renderGroups();
    $('#memberGroup').value = member?.groupId || '';
    $('#memberDialogTitle').textContent = member ? '청년 정보 수정' : '청년 추가';
    $('#deleteMember').classList.toggle('hidden', !member);
    showDialog($('#memberDialog'));
    setTimeout(() => $('#memberName')?.focus(), 50);
  }

  function deleteMember(id) {
    const member = state.members.find(item => item.id === id);
    if (!member || !confirm(`${member.name} 청년을 삭제할까요? 출석 기록도 함께 삭제됩니다.`)) return;
    member.active = false;
    member.updatedAt = new Date().toISOString();
    saveState();
    renderAll();
    closeDialog($('#memberDialog'));
    showToast('청년을 삭제했어요.');
  }

  function deleteGroup(id) {
    const group = state.groups.find(item => item.id === id);
    if (!group || !confirm(`“${group.name}” 그룹을 삭제할까요? 소속 청년은 미배정으로 이동합니다.`)) return;
    group.active = false;
    group.updatedAt = new Date().toISOString();
    state.members.forEach(member => { if (member.groupId === id) { member.groupId = ''; member.updatedAt = new Date().toISOString(); } });
    saveState();
    renderAll();
    showToast('그룹을 삭제했어요.');
  }

  function parseCSV(text) {
    const rows = [];
    let row = [], cell = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const char = text[i];
      if (char === '"' && quoted && text[i + 1] === '"') { cell += '"'; i++; }
      else if (char === '"') quoted = !quoted;
      else if (char === ',' && !quoted) { row.push(cell); cell = ''; }
      else if ((char === '\n' || char === '\r') && !quoted) {
        if (char === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); cell = '';
        if (row.some(value => value.trim())) rows.push(row);
        row = [];
      } else cell += char;
    }
    row.push(cell);
    if (row.some(value => value.trim())) rows.push(row);
    return rows;
  }

  function rowsToMembers(rows) {
    if (!rows.length) return [];
    const headers = rows[0].map(value => value.trim().toLowerCase());
    const findColumn = names => headers.findIndex(header => names.some(name => header === name || header.includes(name)));
    const nameIndex = findColumn(['\uC774\uB984', '\uC131\uBA85', 'name']);
    const tagIndex = findColumn(['\uBD84\uB958', '\uC0C1\uD0DC', 'tag', 'category']);
    const memberIndex = findColumn(['\uD68C\uC6D0\uC5EC\uBD80', 'ismember', 'member']);
    const peerIndex = findColumn(['\uB610\uB798', 'peergroup', 'peer']);
    const groupIndex = findColumn(['\uC18C\uC18D', '\uADF8\uB8F9', 'group']);
    if (nameIndex < 0) throw new Error('CSV needs a name column.');
    return rows.slice(1).map(row => ({
      name: (row[nameIndex] || '').trim(),
      tag: normalizeTag(row[tagIndex] || TAGS[3]),
      isMember: memberIndex >= 0 ? String(row[memberIndex] || '').toLowerCase() === 'true' : String(row[tagIndex] || '') === LEGACY_MEMBER_TAG,
      peerGroup: (row[peerIndex] || '').trim(),
      groupName: (row[groupIndex] || '').trim()
    })).filter(member => member.name);
  }

  function importMembers(text) {
    const incoming = rowsToMembers(parseCSV(text));
    if (!incoming.length) throw new Error('가져올 청년 데이터가 없어요.');
    let added = 0;
    incoming.forEach(item => {
      if (state.members.some(member => member.name.trim().toLowerCase() === item.name.toLowerCase())) return;
      let groupId = '';
      if (item.groupName) {
        let group = state.groups.find(entry => entry.active !== false && entry.name === item.groupName);
        if (!group) { group = { id: makeId(), name: item.groupName, active: true, updatedAt: new Date().toISOString() }; state.groups.push(group); }
        groupId = group.id;
      }
      state.members.push(normalizeMember({ id: makeId(), name: item.name, tag: item.tag, isMember: item.isMember, peerGroup: item.peerGroup || '', groupId, active: true, updatedAt: new Date().toISOString() }));
      added++;
    });
    saveState();
    renderAll();
    return { added, skipped: incoming.length - added };
  }

  function csvCell(value) {
    const text = String(value ?? '');
    return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
  }

  function download(filename, content, type = 'text/plain;charset=utf-8') {
    const blob = new Blob(['\uFEFF', content], { type });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function exportMembersCSV() {
    const lines = [['이름', '분류', '소속'], ...state.members.map(member => [member.name, member.tag || '기타', groupName(member.groupId)])];
    download('청년부_명단.csv', lines.map(row => row.map(csvCell).join(',')).join('\r\n'), 'text/csv;charset=utf-8');
  }

  function getSheetCSVUrl(raw) {
    const url = new URL(raw);
    const match = url.pathname.match(/\/spreadsheets\/d\/([^/]+)/);
    if (!match) throw new Error('Google 스프레드시트 링크를 확인해 주세요.');
    const gid = url.searchParams.get('gid') || '0';
    return `https://docs.google.com/spreadsheets/d/${match[1]}/export?format=csv&gid=${encodeURIComponent(gid)}`;
  }

  function ensurePeopleUI() {
    const search = $('#peopleSearch');
    if (search) { search.placeholder = '\uC774\uB984 \uAC80\uC0C9'; search.setAttribute('aria-label', search.placeholder); }
    const sort = $('#peopleSort');
    const labels = ['이름 가나다순', '이름 역순', '구역 오름차순', '구역 내림차순'];
    if (sort) [...sort.options].forEach((option, index) => { option.textContent = labels[index] || option.textContent; });
    const tagSelect = $('#memberTag');
    if (tagSelect) [...tagSelect.options].forEach((option, index) => { option.value = TAGS[index]; option.textContent = TAGS[index]; });
    const memberText = $('#memberIsMember')?.parentElement?.querySelector('span');
    if (memberText) memberText.textContent = '\uD68C\uC6D0\uC73C\uB85C \uD45C\uC2DC (\uC0C1\uD0DC \uBD84\uB958\uC640 \uBCC4\uAC1C)';
    const noResult = $('#searchEmpty');
    if (noResult) noResult.textContent = '\uAC80\uC0C9 \uACB0\uACFC\uAC00 \uC5C6\uC5B4\uC694.';
  }

  function bindEvents() {
    $$('.nav-item').forEach(button => button.addEventListener('click', () => {
      const pageId = button.dataset.page;
      $$('.page').forEach(page => page.classList.toggle('active', page.id === pageId));
      $$('.nav-item').forEach(item => item.classList.toggle('selected', item === button));
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }));

    $('#peopleSearch')?.addEventListener('input', renderAttendance);
    $('#memberSearch')?.addEventListener('input', renderMembers);
    $('#peopleSort')?.addEventListener('change', event => { attendanceSort = event.target.value; renderAttendance(); });
    $('#settingsBtn').addEventListener('click', () => $('[data-page="settingsPage"]')?.click());
    $('#attendanceDate').addEventListener('click', () => {
      calendarMonth = Number(selectedDate.slice(5, 7)) - 1;
      renderAttendanceCalendar();
      showDialog($('#attendanceCalendar'));
    });
    $('#calendarPrevious').addEventListener('click', () => { if (calendarMonth > 0) { calendarMonth--; renderAttendanceCalendar(); } });
    $('#calendarNext').addEventListener('click', () => { if (calendarMonth < 11) { calendarMonth++; renderAttendanceCalendar(); } });
    $('#calendarClose').addEventListener('click', () => closeDialog($('#attendanceCalendar')));
    $('#attendanceCalendar').addEventListener('click', event => {
      if (event.target === $('#attendanceCalendar')) closeDialog($('#attendanceCalendar'));
    });
    $('#calendarDays').addEventListener('click', event => {
      const button = event.target.closest('[data-calendar-date]');
      if (!button || button.disabled) return;
      if (syncBusy || dateChangeBusy) return showToast('동기화가 끝나면 날짜를 바꿀 수 있어요.');
      closeDialog($('#attendanceCalendar'));
      changeAttendanceDate(button.dataset.calendarDate);
    });
    $('#previousDate').addEventListener('click', () => {
      const dates = meetingDates();
      changeAttendanceDate(dates[dates.indexOf(selectedDate) - 1]);
    });
    $('#nextDate').addEventListener('click', () => {
      const dates = meetingDates();
      changeAttendanceDate(dates[dates.indexOf(selectedDate) + 1]);
    });
    $('#resetAttendance').addEventListener('click', () => {
      if (dateChangeBusy) return showToast('날짜별 출석을 불러오는 중이에요.');
      if (state.attendanceDateAvailable === false) return showToast('시트에 출석 열이 있는 날짜를 선택해 주세요.');
      if (!Object.keys(ensureDay()).length || !confirm(`${dateLabel(selectedDate)} 출석 체크를 초기화할까요?`)) return;
      const day = ensureDay();
      attendanceDirty = true;
      attendanceMembers().forEach(member => { day[member.id] = { status: '', updatedAt: new Date().toISOString() }; });
      saveState(); renderAttendance(); showToast('출석 체크를 초기화했어요.');
    });
    $('#guestAttendance').addEventListener('click', () => {
      if (dateChangeBusy) return showToast('날짜별 출석을 불러오는 중이에요.');
      if (!state.supportsNonmemberAttendance) return showToast('비회원 출석을 저장하려면 최신 Code.gs를 배포하고 동기화해 주세요.');
      if (state.attendanceDateAvailable === false) return showToast('이 날짜의 출석을 먼저 동기화해 주세요.');
      $('#guestSearch').value = '';
      renderGuestAttendance();
      showDialog($('#guestAttendanceDialog'));
    });
    $('#guestSearch').addEventListener('input', renderGuestAttendance);
    $('#guestAddForm').addEventListener('submit', event => {
      event.preventDefault();
      const name = $('#guestNewName').value.trim();
      if (!name) return;
      const normalizedName = cleanPersonName(name).toLocaleLowerCase('ko-KR');
      const member = state.members.find(item => item.active !== false && cleanPersonName(item.name).toLocaleLowerCase('ko-KR') === normalizedName)
        || normalizeMember({id:stableMemberId({name,peerGroup:''}),name,tag:TAGS[3],isMember:false,active:true,groupId:'',peerGroup:'',guest:true,updatedAt:new Date().toISOString()});
      if (!state.members.some(item => item.id === member.id)) state.members.push(member);
      ensureDay()[member.id] = {status:'present',updatedAt:new Date().toISOString()};
      attendanceDirty = true;
      saveState();
      $('#guestNewName').value = '';
      $('#guestSearch').value = '';
      renderAttendance();
      renderGuestAttendance();
    });
    $('#guestClose').addEventListener('click', () => closeDialog($('#guestAttendanceDialog')));
    $('#guestAttendanceDialog').addEventListener('click', event => {
      if (event.target === $('#guestAttendanceDialog')) closeDialog($('#guestAttendanceDialog'));
    });
    $('#guestList').addEventListener('click', event => {
      const button = event.target.closest('[data-attendance-toggle]');
      if (!button) return;
      setStatus(button.dataset.attendanceToggle, currentStatus(button.dataset.attendanceToggle) === 'present' ? '' : 'present');
    });

    $('#addMember').addEventListener('click', () => openMemberDialog());
    $('#memberName').addEventListener('input', () => {
      const hint = nameStatus($('#memberName').value);
      if (hint) $('#memberTag').value = hint;
    });
    $('#memberTag').addEventListener('change', () => {
      $('#memberName').value = profileName($('#memberName').value, normalizeTag($('#memberTag').value));
    });
    $('#memberForm').addEventListener('submit', event => {
      event.preventDefault();
      const id = $('#memberId').value;
      const tag = normalizeTag($('#memberTag').value);
      const name = profileName($('#memberName').value, tag);
      const isMember = $('#memberIsMember').checked;
      const groupId = $('#memberGroup').value;
      if (!name) return;
      if (hasDuplicateMemberName(id, name)) {
        return showToast('같은 이름이 이미 명단에 있어요.');
      }
      if (id) {
        const member = state.members.find(item => item.id === id);
        const newId = member.isMember === false && isMember ? stableMemberId({...member,name}) : id;
        Object.assign(member, { id:newId, name, tag, isMember, groupId, active: true, updatedAt: new Date().toISOString() });
        if (isMember) member.guest = false;
        migrateAttendanceId(id,newId);
        state.pendingMemberIds = [...new Set([...(state.pendingMemberIds || []), newId])];
        const attendanceIds = new Set(state.attendanceMemberIds || []);
        if (isMember && !member.hidden) attendanceIds.add(newId);
        else attendanceIds.delete(newId);
        state.attendanceMemberIds = [...attendanceIds];
      } else {
        state.members.push({ id: makeId(), name, tag, isMember, groupId, active: true, updatedAt: new Date().toISOString() });
      }
      saveState(); renderAll(); closeDialog($('#memberDialog'));
      showToast(id ? '청년 정보를 수정했어요.' : '청년을 추가했어요.');
    });
    $('#deleteMember').addEventListener('click', () => deleteMember($('#memberId').value));
    $('#cancelMember').addEventListener('click', () => closeDialog($('#memberDialog')));
    $('#memberDialog').addEventListener('click', event => {
      if (event.target === event.currentTarget || event.target.closest('.close-dialog')) closeDialog(event.currentTarget);
    });

    $('#addGroup').addEventListener('click', () => { $('#groupForm').reset(); showDialog($('#groupDialog')); setTimeout(() => $('#groupName')?.focus(), 50); });
    $('#groupForm').addEventListener('submit', event => {
      event.preventDefault();
      const name = $('#groupName').value.trim();
      if (!name) return;
      if (state.groups.some(group => group.name.toLowerCase() === name.toLowerCase())) return showToast('같은 이름의 그룹이 있어요.');
      state.groups.push({ id: makeId(), name, active: true, updatedAt: new Date().toISOString() });
      saveState(); renderAll(); closeDialog($('#groupDialog')); showToast('그룹을 추가했어요.');
    });
    $('#cancelGroup').addEventListener('click', () => closeDialog($('#groupDialog')));
    $('#groupDialog').addEventListener('click', event => {
      if (event.target === event.currentTarget || event.target.closest('.close-dialog')) closeDialog(event.currentTarget);
    });

    $('#importOpen').addEventListener('click', () => {
      $('#importStatus').textContent = '';
      $('#csvFile').value = '';
      showDialog($('#importDialog'));
    });
    $('#cancelImport').addEventListener('click', () => closeDialog($('#importDialog')));
    $('#importDialog').addEventListener('click', event => {
      if (event.target === event.currentTarget || event.target.closest('.close-dialog')) closeDialog(event.currentTarget);
    });
    $('#csvFile').addEventListener('change', async event => {
      const file = event.target.files?.[0];
      if (!file) return;
      try {
        const result = importMembers(await file.text());
        $('#importStatus').textContent = `${result.added}명 추가, ${result.skipped}명 중복으로 건너뜀`;
        showToast('CSV 명단을 가져왔어요.');
      } catch (error) {
        $('#importStatus').textContent = error.message;
      }
    });
    $('#loadSheet').addEventListener('click', async () => {
      const status = $('#importStatus');
      const input = $('#sheetUrl').value.trim();
      if (!input) { status.textContent = '스프레드시트 링크를 입력해 주세요.'; return; }
      status.textContent = '명단을 불러오는 중…';
      try {
        const response = await fetch(getSheetCSVUrl(input));
        if (!response.ok) throw new Error('시트에 접근할 수 없어요. 공유 설정을 확인해 주세요.');
        const result = importMembers(await response.text());
        status.textContent = `${result.added}명 추가, ${result.skipped}명 중복으로 건너뜀`;
        showToast('스프레드시트 명단을 가져왔어요.');
      } catch (error) {
        status.textContent = `${error.message} 공개 링크 또는 CSV 파일 가져오기를 이용해 주세요.`;
      }
    });

    $('#exportCsv').addEventListener('click', exportMembersCSV);
    $('#templateCsv').addEventListener('click', () => download('청년부_명단_양식.csv', '이름,분류,소속\r\n홍길동,회원,1구역', 'text/csv;charset=utf-8'));
    $('#backupExport').addEventListener('click', () => download(`출석부_백업_${todayISO()}.json`, JSON.stringify({ version: 1, exportedAt: new Date().toISOString(), ...state }, null, 2), 'application/json;charset=utf-8'));
    $('#deleteAll').addEventListener('click', () => {
      if (!confirm('청년 명단, 그룹, 모든 출석 기록을 이 기기에서 삭제할까요? 이 작업은 되돌릴 수 없어요.')) return;
      const now = new Date().toISOString();
      state.members.forEach(member => { member.active = false; member.updatedAt = now; });
      state.groups.forEach(group => { group.active = false; group.updatedAt = now; });
      Object.values(state.attendance).forEach(day => Object.keys(day).forEach(id => { day[id] = { status: '', updatedAt: now }; }));
      saveState(); renderAll(); showToast('저장된 데이터를 모두 삭제했어요.');
    });

    $('#saveSyncConfig')?.addEventListener('click', configureSync);
    $('#syncNow')?.addEventListener('click', () => syncNow());
    $('#syncNowSettings')?.addEventListener('click', () => syncNow());

    document.addEventListener('keydown', event => {
      if (event.key === 'Escape') $$('.sheet-dialog[open]').forEach(closeDialog);
    });
  }

  ensureSyncUI();
  if ($('#organizationName')) $('#organizationName').textContent = LOCAL_CONFIG.organizationName || '청년부';
  ensurePeopleUI();
  bindEvents();
  renderAll();
  if (getSyncConfig().url && getSyncConfig().key) syncNow({ quiet: true });
  setInterval(() => {
    if (!document.hidden && getSyncConfig().url && getSyncConfig().key) syncNow({ quiet: true });
  }, SYNC_POLL_MS);
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden && getSyncConfig().url && getSyncConfig().key) syncNow({ quiet: true });
  });
})();
