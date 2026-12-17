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
  const TAGS = ['\uC77C\uBC18', '\uAD70\uBCF5\uBB34', '\uC720\uD559'];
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


  const developerLogs = [];
  let developerUntil = 0;
  let developerToken = '';
  let logCursor = '';
  let logsBusy = false;
  let developerAttempts = 0;
  let developerRetryAt = 0;
  function formatLogTime(value) {
    const text = String(value || '').trim();
    if (!text) return '';
    // Convert timestamps with an explicit timezone; preserve ambiguous sheet text.
    if (!/(?:Z|[+-]\d{2}:?\d{2})$/i.test(text)) return text;
    const date = new Date(text);
    if (Number.isNaN(date.getTime())) return text;
    return new Intl.DateTimeFormat('ko-KR', {
      timeZone: 'Asia/Seoul', year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false
    }).format(date);
  }

  async function loadSheetLogs(reset = false) {
    if (Date.now() >= developerUntil || logsBusy) return;
    const token = developerToken;
    logsBusy = true;
    if (reset) { logCursor = ''; $('#sheetLogs').replaceChildren(); }
    $('#sheetLogsStatus').textContent = '로그를 불러오는 중…';
    try {
      const data = await jsonpPull(getSyncConfig(), selectedDate, 'logs', [], {developerToken:token, cursor:logCursor});
      if (token !== developerToken || Date.now() >= developerUntil) return;
      if (!data.ok || !Array.isArray(data.logs)) throw new Error();
      data.logs.forEach(row => {
        const article = document.createElement('article');
        article.className = 'settings-card';
        const fields = [['기록 시각 (한국 시간)',formatLogTime(row[1])],['변경 유형',row[2]],['이름',row[3]],['변경 전',row[5]],['변경 후',row[6]],['제적 사유',row[7]],['비고',row[8]]];
        fields.filter(([,value]) => value).forEach(([label,value]) => { const p=document.createElement('p'); p.textContent=label+' · '+value; article.append(p); });
        $('#sheetLogs').append(article);
      });
      logCursor = data.nextCursor || '';
      $('#moreSheetLogs').hidden = !logCursor;
      $('#sheetLogsStatus').textContent = $('#sheetLogs').children.length ? '' : '저장된 로그가 없어요.';
    } catch { if (token === developerToken) $('#sheetLogsStatus').textContent = '로그를 불러오지 못했어요. 연결과 서버 배포를 확인해 주세요.'; }
    finally { logsBusy=false; }
  }
  function logEvent(code) {
    const labels = {start:'앱 실행',sync:'동기화 성공',failure:'동기화 실패',api:'API 요청 오류',error:'앱 실행 오류'};
    if (!labels[code]) return;
    developerLogs.push(formatLogTime(new Date().toISOString()) + ' · ' + labels[code]);
    if (developerLogs.length > 200) developerLogs.shift();
    renderDeveloperLogs();
  }
  function renderDeveloperLogs() {
    const unlocked = Date.now() < developerUntil;
    if ($('#logsTab')) $('#logsTab').hidden = !unlocked;
    $('.bottom-nav')?.classList.toggle('developer-nav', unlocked);
    if (!unlocked) {
      developerToken = '';
      if ($('#sheetLogs')) $('#sheetLogs').replaceChildren();
      if ($('#logsPage')?.classList.contains('active')) $('[data-page="settingsPage"]')?.click();
    }
    if ($('#developerPanel')) $('#developerPanel').hidden = !unlocked;
    if ($('#developerLogs')) $('#developerLogs').textContent = unlocked ? developerLogs.join('\n') : '';
  }
  async function unlockDeveloper() {
    const input = $('#developerPassword');
    const password = input.value;
    input.value = '';
    if (Date.now() < developerRetryAt) return showToast('잠시 후 다시 시도해 주세요.');
    if (!LOCAL_CONFIG.developerVerifier) return showToast('개발자 비밀번호 설정 후 앱을 다시 빌드해 주세요.');
    $('#developerUnlock').disabled = true;
    try {
      const [salt, expected] = LOCAL_CONFIG.developerVerifier.split(':');
      const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveBits']);
      const bits = await crypto.subtle.deriveBits({name:'PBKDF2',salt:Uint8Array.from(salt.match(/../g),x=>parseInt(x,16)),iterations:600000,hash:'SHA-256'},key,256);
      const actual = Array.from(new Uint8Array(bits),x=>x.toString(16).padStart(2,'0')).join('');
      if (actual !== expected) {
        developerAttempts++;
        if (developerAttempts >= 5) { developerRetryAt = Date.now()+60000; developerAttempts=0; }
        return showToast('비밀번호가 올바르지 않아요.');
      }
      developerAttempts=0;
      developerUntil=Date.now()+300000;
      developerToken=actual;
      closeDialog($('#developerDialog'));
      renderDeveloperLogs();
      $('#logsTab')?.click();
    } catch { showToast('개발자 인증을 사용할 수 없어요.'); }
    finally { $('#developerUnlock').disabled=false; }
  }
  window.addEventListener('error', () => logEvent('error'));
  window.addEventListener('unhandledrejection', () => logEvent('error'));

  let state = loadState();
  let selectedDate = defaultMeetingISO();
  let attendanceFilter = '\uC804\uCCB4';
  let attendanceFilterClicked = false;
  let attendanceKindFilter = 'all';
  let memberFilter = '\uC804\uCCB4';
  let memberFilterClicked = false;
  let attendanceSort = 'name-asc';
  let memberSort = 'default';
  let toastTimer;
  let syncTimer;
  let syncBusy = false;
  let supportsDateOnlyAttendance = false;
  let dateChangeBusy = false;
  const pendingAttendanceVerifications = new Set();
  let calendarMonth = Number(selectedDate.slice(5, 7)) - 1;
  let attendanceDirty = false;
  let lastSyncTime = null;

  function emptyState() {
    return { members: [], groups: [], attendance: {}, groupLeaders: {} };
  }

  function loadState() {
    try {
      const parsed = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
      if (parsed && Array.isArray(parsed.members) && Array.isArray(parsed.groups)) {
        parsed.attendance ||= {};
        parsed.groupLeaders ||= {};
        parsed.pendingMemberEvents ||= [];
        parsed.members = parsed.members.map(normalizeMember);
        const inactiveIds = parsed.members.filter(member => member.active === false).map(member => member.id);
        if (inactiveIds.length) {
          parsed.pendingMemberIds = [...new Set([...(parsed.pendingMemberIds || []), ...inactiveIds])];
          parsed.syncDirty = true;
        }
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

  function memberDetailText(member) {
    const group = state.groups.find(item => item.id === member.groupId)?.name || '미배정';
    return [`회원: ${member.isMember ? '회원' : '비회원'}`, `분류: ${member.tag || TAGS[0]}`,
      `또래: ${member.peerGroup || '미등록'}`, `구역: ${group}`].join(' / ');
  }

  function queueMemberEvent(event) {
    state.pendingMemberEvents ||= [];
    if (event.type === 'created' && !event.toText) {
      const member = state.members.find(item => item.id === event.memberId);
      if (member) event = { ...event, toText: memberDetailText(member) };
    }
    state.pendingMemberEvents.push({ ...event, eventId: makeId(), createdAt: new Date().toISOString() });
  }

  function nameStatus(value) {
    return String(value || '').match(/\(\s*(\uAD70\uBCF5\uBB34|\uC720\uD559)\s*\)/)?.[1] || '';
  }

  function profileName(name, tag) {
    const clean = cleanPersonName(name);
    return clean ? clean + (tag === MEMBER_TAG ? '' : '(' + tag + ')') : '';
  }

  function normalizeTag(value) {
    const tag = String(value || '').trim();
    if (tag === LEGACY_MEMBER_TAG) return MEMBER_TAG;
    return TAGS.includes(tag) ? tag : TAGS[0];
  }

  function normalizeMember(member) {
    const cleanName = cleanPersonName(member.name);
    const legacyMember = String(member.tag || TAGS[0]).trim() === LEGACY_MEMBER_TAG;
    member.name = String(member.name || '').trim().replace(/\s*\(\s*\uAE30\uD0C0\s*\)\s*$/, '').replace(/[\r\n]+\s*(?=\((?:\uAD70\uBCF5\uBB34|\uC720\uD559)\))/, '');
    member.tag = nameStatus(member.name) || normalizeTag(member.tag);
    member.isMember = member.isMember == null ? legacyMember : member.isMember === true || String(member.isMember).toLowerCase() === 'true';
    member.active = member.active !== false && String(member.active).toLowerCase() !== 'false';
    member.peerGroup = normalizePeerGroup(member.peerGroup);
    member.updatedAt ||= new Date(0).toISOString();
    member.addedAt = member.addedAt || '';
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
    // 열린 창(모달) 위에도 보이도록 최상단 레이어로 다시 띄운다.
    if (typeof toast.showPopover === 'function') {
      toast.popover = 'manual';
      if (toast.matches(':popover-open')) toast.hidePopover();
      toast.showPopover();
    } else {
      (document.querySelector('dialog[open]') || document.body).append(toast);
    }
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

  function jsonpPull(config, date, action = 'pull', eventIds = [], extras = {}) {
    return new Promise((resolve, reject) => {
      const callbackName = `attendanceSync_${Date.now()}_${Math.random().toString(36).slice(2)}`;
      const script = document.createElement('script');
      const timer = setTimeout(() => finish(new Error('시트 응답 시간이 초과됐어요. 잠시 후 다시 동기화해 주세요.')), 60000);
      function finish(error, data) {
        clearTimeout(timer);
        delete window[callbackName];
        script.remove();
        if (error || data?.ok === false) logEvent('api');
        error ? reject(error) : resolve(data);
      }
      window[callbackName] = data => finish(null, data);
      script.onerror = () => finish(new Error('Google Sheets에 연결할 수 없어요. URL과 공유 코드를 확인해 주세요.'));
      const url = new URL(config.url);
      Object.entries(extras).forEach(([key,value]) => url.searchParams.set(key,value));
      url.searchParams.set('action', action);
      url.searchParams.set('key', config.key);
      url.searchParams.set('date', date);
      if (eventIds.length) url.searchParams.set('eventIds', eventIds.join(','));
      url.searchParams.set('callback', callbackName);
      url.searchParams.set('_', String(Date.now()));
      script.src = url.toString();
      document.head.append(script);
    });
  }

  async function pushSnapshot(config, date, dateAvailable = state.attendanceDateAvailable) {
    const day = state.attendance[date] ||= {};
    const snapshot = {
      sourceSpreadsheetId: SOURCE_SPREADSHEET_ID,
      date,
        members: state.members.map(member => ({ ...member, profileChanged: (state.pendingMemberIds || []).includes(member.id) })),
      groups: state.groups,
      attendance: (dateAvailable === false ? [] : attendanceSyncMembers(date)).map(member => {
        const record = day[member.id] || {};
        return { memberId: member.id, status: record.status || '', updatedAt: record.updatedAt || new Date(0).toISOString(),
          guest: member.guest === true || !member.isMember ? { name: cleanPersonName(member.name), isMember: false } : undefined };
      }),
      memberEvents: state.pendingMemberEvents || []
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
      if (!member.addedAt && localMembers.get(member.id)?.addedAt) member.addedAt = localMembers.get(member.id).addedAt;
      if (pendingIds.has(member.id) && localMembers.has(member.id)) {
        const local = localMembers.get(member.id);
        member.groupId = local.groupId;
        member.name = local.name;
        member.peerGroup = local.peerGroup;
        member.tag = local.tag;
        member.isMember = local.isMember;
        member.active = local.active;
        member.updatedAt = local.updatedAt;
        if (member.isMember && !member.hidden && member.active !== false) rosterIds.add(member.id);
        else rosterIds.delete(member.id);
      }
      return member;
    });
    const retainedIds = new Set(state.members.map(member => member.id));
    [...pendingIds, ...(state.pendingGuestIds || [])].forEach(id => {
      if (retainedIds.has(id) || !localMembers.has(id)) return;
      const local = localMembers.get(id);
      state.members.push({ ...local });
      retainedIds.add(id);
      if (local.isMember && !local.hidden && local.active !== false) rosterIds.add(id);
    });
    state.attendanceMemberIds = [...rosterIds];
    state.attendanceDateAvailable = remote.attendanceDateAvailable !== false;
    state.supportsNonmemberAttendance = remote.supportsNonmemberAttendance === true;
    supportsDateOnlyAttendance = remote.supportsDateOnlyAttendance === true;
    state.groupLeaders = remote.groupLeaders && typeof remote.groupLeaders === 'object' ? remote.groupLeaders : (state.groupLeaders || {});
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

  function mergeRemoteAttendance(remote, date) {
    if (!remote?.ok || remote.sourceSpreadsheetId !== SOURCE_SPREADSHEET_ID
        || remote.rosterSource !== '2027-main-sheet' || !Array.isArray(remote.attendance)) {
      throw new Error(remote?.error || '날짜 출석 데이터를 불러오지 못했어요.');
    }
    state.attendanceDateAvailable = remote.attendanceDateAvailable !== false;
    state.supportsNonmemberAttendance = true;
    if (pendingAttendanceDates().includes(date)) return;
    const rosterIds = new Set(state.attendanceMemberIds || state.members
      .filter(member => member.isMember && !member.hidden && member.active !== false).map(member => member.id));
    const day = {};
    rosterIds.forEach(id => { day[id] = { status: '', updatedAt: new Date(0).toISOString() }; });
    const knownIds = new Set(state.members.map(member => member.id));
    const eligibleIds = new Set(state.members.filter(member => !member.hidden && member.active !== false).map(member => member.id));
    remote.attendance.forEach(item => {
      if (!item?.memberId || item.status !== 'present') return;
      if (eligibleIds.has(item.memberId)) day[item.memberId] = item;
      else if (item.guest?.name && !knownIds.has(item.memberId)) {
        state.members.push({ id: item.memberId, name: item.guest.name, peerGroup: '', matrixRow: 0, tag: TAGS[0],
          groupId: '', groupName: '', active: true, isMember: false, hidden: false, guest: true, updatedAt: item.updatedAt });
        knownIds.add(item.memberId);
        day[item.memberId] = item;
      }
    });
    state.attendance[date] = day;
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
    const syncDate = pendingAttendanceDates().find(date => !pendingAttendanceVerifications.has(date)) || selectedDate;
    syncBusy = true;
    showSyncStatus('Google Sheets와 동기화 중…', 'busy');
    let pushedRevision = null;
    try {
      const startedDate = selectedDate;
      const before = await jsonpPull(config, syncDate);
      // 동기화 도중 사용자가 날짜를 바꿨고 보낼 변경도 없다면, 이전 날짜 기준의 pull 결과는 버린다.
      // (새 날짜는 changeAttendanceDate → loadAttendanceDate가 이미 따로 불러오는 중)
      if (selectedDate !== startedDate && !state.syncDirty) {
        showSyncStatus(lastSyncTime ? `동기화됨 · ${new Date(lastSyncTime).toLocaleString('ko-KR', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' })}` : '연결 확인 중', lastSyncTime ? 'ok' : 'busy');
        return false;
      }
      // 보낼 변경이 있으면 syncDate 기준으로 병합·전송은 하되, 화면에 보이는 다른 날짜의 상태는 덮어쓰지 않는다.
      const viewingOtherDate = selectedDate !== syncDate;
      const viewedDateAvailable = state.attendanceDateAvailable;
      const viewedGuests = viewingOtherDate
        ? state.members.filter(member => member.guest === true && (state.attendance[selectedDate] || {})[member.id])
        : [];
      mergeRemoteData(before, syncDate, !pendingAttendanceDates().includes(syncDate));
      const syncDateAvailable = before.attendanceDateAvailable !== false;
      if (viewingOtherDate) {
        state.attendanceDateAvailable = viewedDateAvailable;
        const keptIds = new Set(state.members.map(member => member.id));
        viewedGuests.forEach(guest => { if (!keptIds.has(guest.id)) state.members.push(guest); });
      }
      saveState(false);
      if (state.syncDirty) {
        const revision = state.localRevision || 0;
        const pending = new Map(state.members.filter(member => (state.pendingMemberIds || []).includes(member.id))
          .map(member => [member.id, { ...member }]));
        const syncDay = state.attendance[syncDate] || {};
        const guestRecords = attendanceSyncMembers(syncDate).filter(member => !member.isMember)
          .map(member => ({ id: member.id, status: syncDay[member.id]?.status || '' }));
        const memberEvents = [...(state.pendingMemberEvents || [])];
        await pushSnapshot(config, syncDate, syncDateAvailable);
        pushedRevision = revision;
        pendingAttendanceVerifications.add(syncDate);
        setTimeout(() => verifySyncInBackground(config, syncDate, revision, pending, guestRecords, memberEvents), 0);
      }
      saveState(false);
      logEvent('sync');
      lastSyncTime = Date.now();
      const stamp = new Date(lastSyncTime).toLocaleString('ko-KR', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' });
      showSyncStatus(`동기화됨 · ${stamp}`, 'ok');
      if ($('#syncLast')) $('#syncLast').textContent = `마지막 동기화: ${stamp}`;
      renderAll();
      if (!quiet) showToast(state.syncDirty ? '시트에 저장 요청을 보냈어요.' : 'Google Sheets와 동기화했어요.');
      return true;
    } catch (error) {
      showSyncStatus(`동기화 실패 · ${error.message}`, 'error');
      if (!quiet) showToast(error.message || '동기화에 실패했어요.');
      logEvent('failure');
      return false;
    } finally {
      syncBusy = false;
      if (pushedRevision !== null && state.syncDirty
          && ((state.localRevision || 0) !== pushedRevision
            || pendingAttendanceDates().some(date => !pendingAttendanceVerifications.has(date)))) queueSync();
    }
  }

  async function verifySyncInBackground(config, date, revision, pending, guestRecords, memberEvents) {
    try {
      const verified = await jsonpPull(config, date, 'pull', memberEvents.map(event => event.eventId));
      if (!verified.ok) throw new Error(verified.error || '시트 저장 확인에 실패했어요.');
      if ((state.localRevision || 0) !== revision) return;
      for (const record of guestRecords) {
        const savedStatus = (verified.attendance || []).find(item => item.memberId === record.id)?.status || '';
        if (savedStatus !== record.status) throw new Error('비회원 출석이 저장되지 않았어요. 최신 Code.gs를 배포한 뒤 다시 동기화해 주세요.');
      }
      for (const [id, sent] of pending) {
        const saved = (verified.members || []).find(member => member.id === id);
        if (sent.active === false) {
          if (saved && !saved.guest) throw new Error('청년 삭제가 시트에 저장되지 않았어요. 최신 Code.gs를 배포한 뒤 다시 동기화해 주세요.');
          continue;
        }
        if (!saved || saved.isMember !== sent.isMember || saved.groupId !== sent.groupId || normalizePeerGroup(saved.peerGroup) !== normalizePeerGroup(sent.peerGroup)
            || cleanPersonName(saved.name) !== cleanPersonName(sent.name) || normalizeTag(saved.tag) !== normalizeTag(sent.tag)) {
          throw new Error('회원·구역 변경이 시트에 저장되지 않았어요. 최신 Code.gs 배포 후 다시 동기화해 주세요.');
        }
      }
      const confirmedEventIds = new Set(verified.memberChangeEventIds || []);
      const unconfirmedEvents = memberEvents.filter(event => !confirmedEventIds.has(event.eventId));
      if (unconfirmedEvents.length) throw new Error('변경 로그가 시트에 저장되지 않았어요. 최신 Code.gs를 배포한 뒤 다시 동기화해 주세요.');
      const sentEventIds = new Set(memberEvents.map(event => event.eventId));
      state.pendingMemberEvents = (state.pendingMemberEvents || []).filter(event =>
        !sentEventIds.has(event.eventId) || !confirmedEventIds.has(event.eventId));
      state.pendingMemberIds = (state.pendingMemberIds || []).filter(id =>
        !pending.has(id) || state.members.find(member => member.id === id)?.updatedAt !== pending.get(id).updatedAt);
      const sentGuestIds = new Set(guestRecords.map(record => record.id));
      state.pendingGuestIds = (state.pendingGuestIds || []).filter(id => !sentGuestIds.has(id));
      clearAttendancePending(date);
      state.syncDirty = pendingAttendanceDates().length > 0 || (state.pendingMemberEvents || []).length > 0;
      attendanceDirty = state.syncDirty;
      if (selectedDate === date) mergeRemoteData(verified, date, true);
      saveState(false);
      if (selectedDate === date) renderAll();
      if (state.syncDirty) queueSync();
    } catch (error) {
      if ((state.localRevision || 0) !== revision) return;
      markAttendancePending(date);
      state.syncDirty = true;
      attendanceDirty = true;
      saveState(false);
      showSyncStatus(`저장 확인 실패 · ${error.message}`, 'error');
      if ($('#syncLast')) $('#syncLast').textContent = '저장 확인에 실패했어요. 다시 동기화해 주세요.';
      showToast(error.message || '시트 저장 확인에 실패했어요. 다시 동기화해 주세요.');
      logEvent('failure');
    } finally {
      pendingAttendanceVerifications.delete(date);
      if (state.syncDirty && pendingAttendanceDates().some(item => !pendingAttendanceVerifications.has(item))) queueSync();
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
    // 진행 중인 동기화나 이전 날짜 로드를 기다리지 않고 새 날짜를 바로 불러온다.
    // 늦게 도착한 이전 응답은 syncNow / loadAttendanceDate에서 selectedDate를 비교해 버린다.
    dateChangeBusy = true;
    clearTimeout(syncTimer);
    selectedDate = date;
    state.attendanceDateAvailable = false;
    renderAttendance();
    await loadAttendanceDate(date);
  }

  async function loadAttendanceDate(date) {
    try {
      const config = getSyncConfig();
      if (!config.url || !config.key) throw new Error('Google Sheets 연결 설정이 필요해요.');
      const remote = await jsonpPull(config, date, supportsDateOnlyAttendance ? 'attendance' : 'pull');
      if (!remote.ok) throw new Error(remote.error || '날짜 출석을 불러오지 못했어요.');
      if (selectedDate !== date) return;
      if (remote.supportsDateOnlyAttendance === true && Array.isArray(remote.attendance)
          && remote.rosterSource === '2027-main-sheet') {
        mergeRemoteAttendance(remote, date);
      } else {
        mergeRemoteData(remote, date, !pendingAttendanceDates().includes(date));
      }
      saveState(false);
    } catch (error) {
      if (selectedDate === date) {
        state.attendanceDateAvailable = false;
        showSyncStatus(`날짜 불러오기 실패 · ${error.message}`, 'error');
        showToast(error.message || '날짜 출석을 불러오지 못했어요.');
      }
    } finally {
      if (selectedDate === date) {
        dateChangeBusy = false;
        renderAttendance();
        if (state.syncDirty && pendingAttendanceDates().some(item => !pendingAttendanceVerifications.has(item))) queueSync();
      }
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
    state.pendingGuestIds = [...new Set((state.pendingGuestIds || []).map(id => id === fromId ? toId : id))];
  }

  function renderGuestAttendance() {
    const query = ($('#guestSearch')?.value || '').trim().toLocaleLowerCase('ko-KR');
    const guests = state.members.filter(member => member.active !== false && !member.hidden && !member.isMember
      && (!query || member.name.toLocaleLowerCase('ko-KR').includes(query)))
      .sort((a, b) => a.name.localeCompare(b.name, 'ko'));
    $('#guestDateLabel').textContent = dateLabel(selectedDate);
    $('#guestList').innerHTML = guests.map(member => memberRow(member)).join('');
    $('#guestEmpty').hidden = guests.length > 0;
    const exactMatch = guests.some(member => cleanPersonName(member.name).toLocaleLowerCase('ko-KR') === query);
    $('#guestRegister').hidden = !query || exactMatch;
    $('#guestRegister').textContent = query ? `“${$('#guestSearch').value.trim()}” 이름 등록하고 출석 체크` : '';
  }

  function dateLabel(iso) {
    const date = new Date(`${iso}T12:00:00`);
    return new Intl.DateTimeFormat('ko-KR', { year: 'numeric', month: 'long', day: 'numeric', weekday: 'short' }).format(date);
  }

  function ensureDay() {
    state.attendance[selectedDate] ||= {};
    return state.attendance[selectedDate];
  }

  function pendingAttendanceDates() {
    return [...new Set((Array.isArray(state.pendingAttendanceDates) ? state.pendingAttendanceDates : [])
      .filter(date => meetingDates().includes(date)))];
  }

  function markAttendancePending(date) {
    state.pendingAttendanceDates = [...new Set([...pendingAttendanceDates(), date])];
    attendanceDirty = true;
  }

  function clearAttendancePending(date) {
    state.pendingAttendanceDates = pendingAttendanceDates().filter(item => item !== date);
    attendanceDirty = state.pendingAttendanceDates.length > 0;
  }

  function setStatus(memberId, status) {
    if (dateChangeBusy) return showToast('날짜별 출석을 불러오는 중이에요.');
    if (state.attendanceDateAvailable === false) return showToast('이 날짜는 2027 시트에 출석 열이 없어요. 날짜를 변경해 주세요.');
    const day = ensureDay();
    day[memberId] = { status: status || '', updatedAt: new Date().toISOString() };
    markAttendancePending(selectedDate);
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
    const filters = container.id === 'attendanceFilters' ? ['전체', ...TAGS.filter(tag => tag !== MEMBER_TAG), '비회원'] : ['전체', ...TAGS];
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
      return `<article class="member-row ${status} member-row-editable" data-member-id="${esc(member.id)}" role="button" tabindex="0" aria-label="${esc(member.name)} 정보 수정">
        <div class="member-avatar">${avatar}</div>
        <div class="member-info"><div class="member-name-line"><b>${esc(member.name)}</b><span class="membership-badge ${member.isMember ? 'member' : 'nonmember'}">${member.isMember ? '\uD68C\uC6D0' : '\uBE44\uD68C\uC6D0'}</span></div><small>${esc(group)} \u00B7 ${peer} \u00B7 ${esc(member.tag || TAGS[0])}</small></div>
        <button type="button" class="attendance-toggle ${status}" data-attendance-toggle="${esc(member.id)}" aria-label="${esc(member.name)} \uCD9C\uC11D: ${statusText(status)}">${statusText(status)}</button>
      </article>`;
    }
    return `<article class="member-row" data-member-id="${esc(member.id)}">
      <div class="member-avatar">${avatar}</div>
      <div class="member-info"><div class="member-name-line"><b>${esc(member.name)}</b><span class="membership-badge ${member.isMember ? 'member' : 'nonmember'}">${member.isMember ? '\uD68C\uC6D0' : '\uBE44\uD68C\uC6D0'}</span></div><small>${esc(group)} \u00B7 ${peer} \u00B7 ${esc(member.tag || TAGS[0])}</small></div>
      <button type="button" data-edit-member="${esc(member.id)}">\uC218\uC815</button>
      <button type="button" data-delete-member="${esc(member.id)}">\uC81C\uC801</button>
    </article>`;
  }

  function peerYear(value) {
    const text = normalizePeerGroup(value);
    if (!/^\d{2}$/.test(text)) return null;
    const year = Number(text);
    return year >= 50 ? 1900 + year : 2000 + year;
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
    if (mode === 'peer-asc' || mode === 'peer-desc') {
      const yearA = peerYear(a.peerGroup);
      const yearB = peerYear(b.peerGroup);
      if (yearA === null || yearB === null) return Number(yearA === null) - Number(yearB === null) || nameOrder;
      const peerOrder = yearA - yearB;
      return (mode === 'peer-desc' ? -peerOrder : peerOrder) || nameOrder;
    }
    return nameOrder;
  }

  function renderAttendance() {
    const allAttendanceMembers = attendanceMembers();
    const registeredMembers = allAttendanceMembers.filter(member => member.isMember);
    const dates = meetingDates();
    const dateSelect = $('#attendanceDate');
    if (dateSelect) {
      dateSelect.textContent = `${dateLabel(selectedDate)} ▾`;
      dateSelect.disabled = false;
    }
    if ($('#previousDate')) $('#previousDate').disabled = selectedDate === dates[0];
    if ($('#nextDate')) $('#nextDate').disabled = selectedDate === dates[dates.length - 1];
    renderFilters($('#attendanceFilters'), attendanceFilter, value => { attendanceFilter = value; attendanceFilterClicked = true; renderAttendance(); }, registeredMembers);
    const filterCount = $('#attendanceFilterCount');
    if (filterCount) {
      filterCount.hidden = !attendanceFilterClicked;
      const counted = allAttendanceMembers.filter(member =>
        (attendanceKindFilter === 'all' || (attendanceKindFilter === 'member' ? member.isMember : !member.isMember) && currentStatus(member.id) === 'present') &&
        (attendanceFilter === '전체' || (attendanceFilter === '비회원' ? !member.isMember : member.tag === attendanceFilter)));
      const registered = counted.filter(member => member.isMember).length;
      const guests = counted.filter(member => !member.isMember && currentStatus(member.id) === 'present').length;
      filterCount.textContent = attendanceFilterClicked ? (registered + guests) + '명' : '';
    }
    const list = $('#attendanceList');
    const empty = $('#emptyAttendance');
    if ($('#peopleSort')) $('#peopleSort').value = attendanceSort;
    const query = ($('#peopleSearch')?.value || '').trim().toLocaleLowerCase('ko-KR');
    const members = allAttendanceMembers
      .filter(member => attendanceKindFilter === 'all' || (attendanceKindFilter === 'member' ? member.isMember && currentStatus(member.id) === 'present' : !member.isMember && currentStatus(member.id) === 'present'))
      .filter(member => attendanceFilter === '전체' || (attendanceFilter === '비회원' ? !member.isMember : member.tag === attendanceFilter))
      .filter(member => !query || member.name.toLocaleLowerCase('ko-KR').includes(query))
      .sort((a, b) => comparePeople(a, b, attendanceSort));
    if (list) {
      const registered = members.filter(member => member.isMember);
      const guests = members.filter(member => !member.isMember);
      list.innerHTML = registered.map(member => memberRow(member)).join('') +
        guests.map(member => memberRow(member)).join('');
    }
    const attendanceIds = new Set(allAttendanceMembers.map(member => member.id));
    if (empty) empty.classList.toggle('hidden', attendanceIds.size > 0);
    $('#searchEmpty')?.classList.toggle('hidden', attendanceIds.size === 0 || members.length > 0);
    const present = registeredMembers.filter(member => currentStatus(member.id) === 'present').length;
    $('#presentCount').textContent = String(present);
    $('#activeCount').textContent = String(registeredMembers.length);
    if ($('#guestPresentCount')) {
      const memberPresentCount = allAttendanceMembers.filter(member => member.isMember && currentStatus(member.id) === 'present').length;
      const guestPresentCount = allAttendanceMembers.filter(member => !member.isMember && currentStatus(member.id) === 'present').length;
      $('#guestPresentCount').innerHTML =
        '<button type="button" class="attendance-kind-button' + (attendanceKindFilter === 'member' ? ' selected' : '') + '" data-attendance-kind="member" aria-pressed="' + (attendanceKindFilter === 'member') + '">\uD68C\uC6D0 ' + memberPresentCount + '\uBA85 \uCD9C\uC11D</button>' +
        '<span> · </span>' +
        '<button type="button" class="attendance-kind-button' + (attendanceKindFilter === 'guest' ? ' selected' : '') + '" data-attendance-kind="guest" aria-pressed="' + (attendanceKindFilter === 'guest') + '">\uBE44\uD68C\uC6D0 ' + guestPresentCount + '\uBA85 \uCD9C\uC11D</button>';
    }
    if ($('#guestAttendanceDialog')?.open) renderGuestAttendance();
    const percent = registeredMembers.length ? Math.round((present / registeredMembers.length) * 100) : 0;
    $('#progressText').textContent = `${percent}%`;
    const ring = $('#progressRing');
    if (ring) ring.style.setProperty('--progress', `${percent}%`);
    if (list) list.onclick = event => {
      const button = event.target.closest('[data-attendance-toggle]');
      if (button) {
        const id = button.dataset.attendanceToggle;
        const next = currentStatus(id) === 'present' ? '' : 'present';
        setStatus(id, next);
        return;
      }
      const row = event.target.closest('.member-row[data-member-id]');
      if (row) openMemberDialog(row.dataset.memberId);
    };
    if (list) list.onkeydown = event => {
      if ((event.key !== 'Enter' && event.key !== ' ') || event.target.closest('[data-attendance-toggle]')) return;
      const row = event.target.closest('.member-row[data-member-id]');
      if (!row) return;
      event.preventDefault();
      openMemberDialog(row.dataset.memberId);
    };
  }

  function renderMembers() {
    const activeMembers = state.members.filter(member => member.active !== false);
    renderFilters($('#memberFilters'), memberFilter, value => { memberFilter = value; memberFilterClicked = true; renderMembers(); }, activeMembers);
    const filterCount = $('#memberFilterCount');
    if (filterCount) {
      filterCount.hidden = !memberFilterClicked;
      filterCount.textContent = memberFilterClicked ? activeMembers.filter(member => memberFilter === '\uC804\uCCB4' || member.tag === memberFilter).length + '\uBA85' : '';
    }
    const query = ($('#memberSearch')?.value || '').trim().toLocaleLowerCase('ko-KR');
    const members = state.members.filter(member => member.active !== false
      && (memberFilter === '\uC804\uCCB4' || member.tag === memberFilter)
      && (!query || member.name.toLocaleLowerCase('ko-KR').includes(query)));
    if (memberSort === 'recent') {
      const addedTime = member => Date.parse(member.addedAt || '') || 0;
      members.sort((a, b) => addedTime(b) - addedTime(a) || (Number(b.matrixRow) || 0) - (Number(a.matrixRow) || 0));
    }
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
        const leaderName = cleanPersonName(state.groupLeaders?.[group.name] || '').toLocaleLowerCase('ko-KR');
        const members = state.members.filter(member => member.active !== false && member.groupId === group.id)
          .sort((a, b) => {
            const aIsLeader = leaderName && cleanPersonName(a.name).toLocaleLowerCase('ko-KR') === leaderName;
            const bIsLeader = leaderName && cleanPersonName(b.name).toLocaleLowerCase('ko-KR') === leaderName;
            return Number(Boolean(bIsLeader)) - Number(Boolean(aIsLeader));
          });
        return `<section class="group-card" data-group-id="${esc(group.id)}">
          <div class="group-card-header"><h3>${esc(group.name)} <span class="member-meta">${members.length}명</span></h3><button type="button" data-delete-group="${esc(group.id)}">그룹 삭제</button></div>
          <div class="member-chips">${members.length ? members.map(member => {
            const isLeader = leaderName && cleanPersonName(member.name).toLocaleLowerCase('ko-KR') === leaderName;
            return `<button type="button" class="member-chip${isLeader ? ' group-leader-chip' : ''}" data-edit-member="${esc(member.id)}">${isLeader ? '<span class="group-leader-badge">구역장</span>' : ''}${esc(member.name)}</button>`;
          }).join('') : '<span class="member-meta">아직 배정된 청년이 없어요</span>'}</div>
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
    $('#memberPeerGroup').value = member?.peerGroup || '';
    $('#memberTag').value = normalizeTag(member?.tag || TAGS[0]);
    $('#memberIsMember').checked = member ? member.isMember === true : true;
    renderGroups();
    $('#memberGroup').value = member?.groupId || '';
    $('#memberDialogTitle').textContent = member ? '청년 정보 수정' : '청년 추가';
    $('#deleteMember').classList.toggle('hidden', !member);
    showDialog($('#memberDialog'));
    $('#memberDialogTitle')?.focus();
  }

  function deleteMember(id) {
    const member = state.members.find(item => item.id === id);
    if (!member) return;
    $('#deleteMemberName').textContent = `${member.name} 청년 제적 사유를 선택해 주세요.`;
    $('#deleteMemberReason').value = '';
    $('#deleteMemberNote').value = '';
    closeDialog($('#memberDialog'));
    showDialog($('#deleteMemberDialog'));
    $('#deleteMemberConfirm').dataset.memberId = id;
  }

  function confirmDeleteMember() {
    const id = $('#deleteMemberConfirm').dataset.memberId;
    const member = state.members.find(item => item.id === id);
    const reason = $('#deleteMemberReason').value;
    const note = $('#deleteMemberNote').value.trim();
    if (!member) return closeDialog($('#deleteMemberDialog'));
    if (!reason) return showToast('제적 이유를 선택해 주세요.');
    state.pendingMemberEvents = (state.pendingMemberEvents || []).filter(event =>
      !(event.type === 'created' && event.memberId === id));
    queueMemberEvent({ type: 'deleted', memberId: id, name: cleanPersonName(member.name), fromMember: member.isMember === true,
      toMember: null, reason, note });
    member.active = false;
    member.updatedAt = new Date().toISOString();
    state.pendingMemberIds = [...new Set([...(state.pendingMemberIds || []), id])];
    state.attendanceMemberIds = (state.attendanceMemberIds || []).filter(memberId => memberId !== id);
    // Keep historical attendance when a person leaves the roster.
    state.pendingGuestIds = (state.pendingGuestIds || []).filter(memberId => memberId !== id);
    saveState();
    renderAll();
    closeDialog($('#deleteMemberDialog'));
    showToast('청년을 제적했어요.');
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
      tag: normalizeTag(row[tagIndex] || TAGS[0]),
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
      const newMember = normalizeMember({ id: makeId(), name: item.name, tag: item.tag, isMember: item.isMember, peerGroup: item.peerGroup || '', groupId, active: true, updatedAt: new Date().toISOString(), addedAt: new Date().toISOString() });
      state.members.push(newMember);
      state.pendingMemberIds = [...new Set([...(state.pendingMemberIds || []), newMember.id])];
      queueMemberEvent({ type: 'created', memberId: newMember.id, name: cleanPersonName(newMember.name), fromMember: null, toMember: newMember.isMember, reason: '' });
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
    const lines = [['이름', '분류', '소속'], ...state.members.map(member => [member.name, member.tag || TAGS[0], groupName(member.groupId)])];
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
    const labels = ['이름 가나다순', '이름 역순', '구역 오름차순', '구역 내림차순', '또래 오름차순', '또래 내림차순'];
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
      if (pageId === 'logsPage' && Date.now() >= developerUntil) return;
      if (pageId === 'logsPage') loadSheetLogs(true);
      $$('.page').forEach(page => page.classList.toggle('active', page.id === pageId));
      $$('.nav-item').forEach(item => item.classList.toggle('selected', item === button));
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }));

    $('#peopleSearch')?.addEventListener('input', renderAttendance);
    $('#guestPresentCount')?.addEventListener('click', event => {
      const button = event.target.closest('[data-attendance-kind]');
      if (!button || button.disabled) return;
      attendanceKindFilter = attendanceKindFilter === button.dataset.attendanceKind ? 'all' : button.dataset.attendanceKind;
      renderAttendance();
    });
    $('#memberSearch')?.addEventListener('input', renderMembers);
    $('#memberSort')?.addEventListener('change', event => { memberSort = event.target.value; renderMembers(); });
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
      markAttendancePending(selectedDate);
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
    $('#guestRegister').addEventListener('click', () => {
      const name = $('#guestSearch').value.trim();
      if (!name) return;
      const normalizedName = cleanPersonName(name).toLocaleLowerCase('ko-KR');
      const member = state.members.find(item => item.active !== false && cleanPersonName(item.name).toLocaleLowerCase('ko-KR') === normalizedName)
        || normalizeMember({id:stableMemberId({name,peerGroup:''}),name,tag:TAGS[0],isMember:false,active:true,groupId:'',peerGroup:'',guest:true,updatedAt:new Date().toISOString(),addedAt:new Date().toISOString()});
      if (!state.members.some(item => item.id === member.id)) {
        state.members.push(member);
        queueMemberEvent({ type: 'created', memberId: member.id, name: cleanPersonName(member.name), fromMember: null, toMember: false, reason: '' });
      }
      if (!member.isMember) state.pendingGuestIds = [...new Set([...(state.pendingGuestIds || []), member.id])];
      ensureDay()[member.id] = {status:'present',updatedAt:new Date().toISOString()};
      markAttendancePending(selectedDate);
      saveState();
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
      const peerGroup = normalizePeerGroup($('#memberPeerGroup').value);
      const isMember = $('#memberIsMember').checked;
      const groupId = $('#memberGroup').value;
      if (!name) return;
      if (hasDuplicateMemberName(id, name)) {
        return showToast('같은 이름이 이미 명단에 있어요.');
      }
      if (id) {
        const member = state.members.find(item => item.id === id);
        const wasMember = member.isMember === true;
        const groupLabel = value => state.groups.find(group => group.id === value)?.name || '미배정';
        const fieldChanges = [
          ['이름', cleanPersonName(member.name), cleanPersonName(name)],
          ['또래', member.peerGroup || '미등록', peerGroup || '미등록'],
          ['분류', member.tag || TAGS[0], tag],
          ['구역', groupLabel(member.groupId), groupLabel(groupId)]
        ].filter(([, before, after]) => before !== after);
        // 회원 상태 변경은 시트의 기존 행과 출석 이력을 그대로 사용한다.
        const newId = id;
        if (fieldChanges.length) queueMemberEvent({ type: 'updated', memberId: newId, name: cleanPersonName(name),
          fromText: fieldChanges.map(([label, before]) => `${label}: ${before}`).join(' / '),
          toText: fieldChanges.map(([label, , after]) => `${label}: ${after}`).join(' / ') });
        Object.assign(member, { id:newId, name, peerGroup, tag, isMember, groupId, active: true, updatedAt: new Date().toISOString() });
        if (wasMember !== isMember) queueMemberEvent({ type: 'membership_changed', memberId: newId, name: cleanPersonName(name), fromMember: wasMember, toMember: isMember, reason: '' });
        if (isMember) member.guest = false;
        migrateAttendanceId(id,newId);
        state.pendingMemberIds = [...new Set([...(state.pendingMemberIds || []), newId])];
        const attendanceIds = new Set(state.attendanceMemberIds || []);
        if (isMember && !member.hidden) attendanceIds.add(newId);
        else attendanceIds.delete(newId);
        state.attendanceMemberIds = [...attendanceIds];
      } else {
        const newId = makeId();
        state.members.push({ id: newId, name, peerGroup, tag, isMember, groupId, active: true, updatedAt: new Date().toISOString(), addedAt: new Date().toISOString() });
        state.pendingMemberIds = [...new Set([...(state.pendingMemberIds || []), newId])];
        queueMemberEvent({ type: 'created', memberId: newId, name: cleanPersonName(name), fromMember: null, toMember: isMember, reason: '' });
      }
      saveState(); renderAll(); closeDialog($('#memberDialog'));
      showToast(id ? '청년 정보를 수정했어요.' : '청년을 추가했어요.');
    });
    $('#deleteMember').addEventListener('click', () => deleteMember($('#memberId').value));
    $('#deleteMemberConfirm').addEventListener('click', confirmDeleteMember);
    $('#deleteMemberCancel').addEventListener('click', () => closeDialog($('#deleteMemberDialog')));
    $('#deleteMemberClose').addEventListener('click', () => closeDialog($('#deleteMemberDialog')));
    $('#deleteMemberDialog').addEventListener('click', event => {
      if (event.target === event.currentTarget) closeDialog(event.currentTarget);
    });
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
  $('#userMode').addEventListener('click', () => { developerUntil=0; renderDeveloperLogs(); });
  $('#refreshSheetLogs').addEventListener('click', () => loadSheetLogs(true));
  $('#moreSheetLogs').addEventListener('click', () => loadSheetLogs());
  let developerTapCount = 0;
  let developerLastTap = 0;
  $('#developerEntry')?.addEventListener('click', () => {
    const now = Date.now();
    developerTapCount = now - developerLastTap > 1500 ? 1 : developerTapCount + 1;
    developerLastTap = now;
    if (developerTapCount >= 5) {
      developerTapCount = 0;
      showDialog($('#developerDialog'));
    }
  });
  $('#developerClose')?.addEventListener('click', () => closeDialog($('#developerDialog')));
  $('#developerDialog')?.addEventListener('close', () => {
    $('#developerPassword').value = '';
    renderDeveloperLogs();
  });
  $('#developerUnlock')?.addEventListener('click', unlockDeveloper);
  $('#developerLock')?.addEventListener('click', () => { developerUntil=0; renderDeveloperLogs(); });
  $('#developerClear')?.addEventListener('click', () => { if (Date.now()<developerUntil) developerLogs.length=0; renderDeveloperLogs(); });
  document.addEventListener('visibilitychange', () => { if (document.hidden) { developerUntil=0; closeDialog($('#developerDialog')); renderDeveloperLogs(); } });
  setInterval(renderDeveloperLogs, 1000);
  logEvent('start');
  renderAll();
  if (getSyncConfig().url && getSyncConfig().key) syncNow({ quiet: true });
  setInterval(() => {
    if (!document.hidden && getSyncConfig().url && getSyncConfig().key) syncNow({ quiet: true });
  }, SYNC_POLL_MS);
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden && getSyncConfig().url && getSyncConfig().key) syncNow({ quiet: true });
  });
})();
