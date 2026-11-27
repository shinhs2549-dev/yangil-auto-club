/**
 * 선생님 차량 케어 — 신청(index.html) + 추천서(recommend.html) 저장 서버
 * 사용법: 구글 시트의 [확장 프로그램 > Apps Script]에 붙여넣기
 * ※ 코드를 고친 뒤에는 [배포 > 배포 관리 > 수정 > 새 버전]으로 다시 배포해야 반영됩니다.
 */

const SHEET_NAME = '신청';
const REC_SHEET = '추천서';
const NOTIFY_EMAIL = true;   // 신청·추천서 제출 시 내 메일로 알림 (끄려면 false)

const HEADERS = [
  '접수번호', '접수일시', '진행상태', '담당학생',
  '성함', '연락처', '차량번호',
  '제조사', '차종', '연식', '연료', '엔진·트림', '주행거리(km)', '차대번호',
  '요청항목', '타이어 규격', '타이어 메모', '최근 교체 이력', '증상·요청사항', '비고'
];
const REC_HEADERS = [
  '접수번호', '최종 저장', '조사 학생', '차량', '항목 수', '판단 요약',
  '종합 의견', '검토 상태', '지도교사 의견', '원본 데이터(수정 금지)'
];
const STATUS = ['접수', '학생 배정', '추천서 작성중', '검토중', '전달 완료'];

/* 텔레그램 알림 — 토큰·채팅방 ID는 코드에 쓰지 말고
   [프로젝트 설정 ⚙️ > 스크립트 속성]에 TELEGRAM_TOKEN, TELEGRAM_CHAT_ID로 저장
   추천서 페이지 암호 — 같은 곳에 STUDENT_PASS(동아리 학생용), TEACHER_PASS(지도교사용)로 저장
   (이 파일은 GitHub에 공개되어 있으니 암호를 코드에 적지 마세요) */
const RECOMMEND_URL = 'https://shinhs2549-dev.github.io/yangil-auto-club/car-care/recommend.html';

/* ================= 요청 처리 ================= */

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === 'rec') {
      // 추천서는 동아리 암호가 있어야 저장, 검토는 지도교사 암호만
      const role = roleOf_(d.key);
      delete d.key;
      if (role === 'locked') return json_({ ok: false, auth: false, locked: true });
      if (!role || (d.mode === 'review' && role !== 'teacher')) return json_({ ok: false, auth: false });
      saveRec_(d);
    }
    else saveRequest_(d);
    return json_({ ok: true, id: d.id });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const q = (e && e.parameter) || {};
  // 신청 페이지용: 접수됐는지 여부만 알려줌 (내용은 보내지 않음)
  if (q.check) return json_({ ok: true, exists: rowOf_(getSheet_(), String(q.check).trim().toUpperCase()) > 0 });
  if (!(q.auth || q.list || q.id)) return ContentService.createTextOutput('차량 케어 서버 작동 중');
  // 이 아래는 동아리 암호가 있어야 볼 수 있음
  const role = roleOf_(q.key);
  if (role === 'locked') return json_({ ok: false, auth: false, locked: true });
  if (!role) return json_({ ok: false, auth: false });
  if (q.auth) return json_({ ok: true, role: role });
  if (q.list) return json_({ ok: true, list: listRequests_() });
  const id = String(q.id || '').trim().toUpperCase();
  const request = findRequest_(id);
  const rec = findRec_(id);
  return json_({ ok: !!(request || rec), request: request, rec: rec });
}

/** 암호 확인 → 'teacher' / 'student' / '' / 'locked'
 *  틀린 암호가 10분 안에 30번 넘게 들어오면 10분 동안 모두 잠금 (짧은 숫자 암호를 하나씩 맞춰 보는 것 방지) */
const MAX_FAILS = 30, LOCK_SEC = 600;
function roleOf_(key) {
  const k = String(key || '').trim();
  if (!k) return '';
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('authFails') || 0);
  if (fails >= MAX_FAILS) return 'locked';
  const p = PropertiesService.getScriptProperties();
  const teacher = String(p.getProperty('TEACHER_PASS') || '').trim();
  const student = String(p.getProperty('STUDENT_PASS') || '').trim();
  if (teacher && k === teacher) return 'teacher';
  if (student && k === student) return 'student';
  cache.put('authFails', String(fails + 1), LOCK_SEC);
  return '';
}

/** 처음 한 번 실행해서 시트와 권한을 준비 */
function setup() {
  getSheet_();
  getRecSheet_();
  const p = PropertiesService.getScriptProperties();
  const miss = ['STUDENT_PASS', 'TEACHER_PASS'].filter(k => !String(p.getProperty(k) || '').trim());
  if (miss.length) console.log('스크립트 속성에 암호를 넣어 주세요: ' + miss.join(', '));
  SpreadsheetApp.getActive().toast(miss.length ? '시트 준비 완료 · 암호 미설정: ' + miss.join(', ') : '신청·추천서 시트 준비 완료');
}

/* ================= 신청 ================= */

function saveRequest_(d) {
  const s = v => safe_(v || '');
  const sh = getSheet_();
  const id = String(d.id || '').toUpperCase();
  if (!id) throw new Error('접수번호 없음');
  if (rowOf_(sh, id) > 0) return;   // 같은 신청이 다시 전송된 경우 한 번만 저장
  sh.appendRow([
    s(id), new Date(), '접수', '',
    s(d.name), s(d.contact), s(d.plate),
    s(d.maker), s(d.model), /^\d{4}$/.test(String(d.year)) ? Number(d.year) : s(d.year), s(d.fuel), s(d.trim),
    d.km ? Number(d.km) : '', s(d.vin),
    s(d.items), s(d.tireSize), s(d.tireNote), s(d.history), s(d.memo), ''
  ]);
  if (NOTIFY_EMAIL) {
    mail_(`[차량 케어] 새 신청 ${d.id} · ${d.model}`, [
      `접수번호: ${d.id}`,
      `신청자: ${d.name}`,
      `차량번호: ${d.plate || '-'}`,
      `차량: ${d.maker} ${d.model} (${d.year}, ${d.fuel}) ${d.trim || ''}`,
      `주행거리: ${d.km ? Number(d.km).toLocaleString() : '-'} km`,
      `요청항목: ${d.items}`,
      d.tireSize ? `타이어 규격: ${d.tireSize}` : '',
      d.memo ? `요청사항: ${d.memo}` : ''
    ]);
  }
  // 단톡방에는 성함·연락처를 보내지 않음
  tg_([
    '🚗 새 차량 케어 신청',
    `접수번호: ${d.id}`,
    `차량: ${d.maker} ${d.model} (${d.year}, ${d.fuel})${d.trim ? ' ' + d.trim : ''}`,
    `차량번호: ${d.plate || '-'}`,
    `주행거리: ${d.km ? Number(d.km).toLocaleString() + ' km' : '-'}`,
    `요청 항목: ${d.items}`,
    d.tireSize ? `타이어 규격: ${d.tireSize}` : '',
    '',
    `추천서 작성 👉 ${RECOMMEND_URL}`
  ]);
}

/** 접수 목록 (최신순, 성함·연락처 제외) */
function listRequests_() {
  const rows = getSheet_().getDataRange().getValues();
  const c = name => HEADERS.indexOf(name);
  const recRows = getRecSheet_().getDataRange().getValues();
  const recStatus = {};
  for (let i = 1; i < recRows.length; i++) {
    recStatus[String(recRows[i][0]).toUpperCase()] = recRows[i][REC_HEADERS.indexOf('검토 상태')];
  }
  const out = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const id = String(r[0]).toUpperCase();
    if (!id) continue;
    const d = r[c('접수일시')];
    out.push({
      id: id,
      date: d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', 'MM/dd') : '',
      car: [r[c('제조사')], r[c('차종')], r[c('연식')]].filter(String).join(' '),
      plate: String(r[c('차량번호')] || ''),
      items: String(r[c('요청항목')] || ''),
      status: r[c('진행상태')] || '접수',
      rec: recStatus[id] || ''
    });
  }
  return out;
}

/** 학생에게 보여줄 정보만 반환 (성함·연락처 제외) */
function findRequest_(id) {
  const sh = getSheet_();
  const rows = sh.getDataRange().getValues();
  const c = name => HEADERS.indexOf(name);
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    if (String(r[0]).toUpperCase() !== id) continue;
    return {
      id: id,
      plate: String(r[c('차량번호')] || ''),
      maker: r[c('제조사')], model: r[c('차종')], year: String(r[c('연식')]),
      fuel: r[c('연료')], trim: r[c('엔진·트림')], km: r[c('주행거리(km)')],
      vin: r[c('차대번호')], items: r[c('요청항목')],
      tireSize: r[c('타이어 규격')], tireNote: r[c('타이어 메모')],
      history: r[c('최근 교체 이력')], memo: r[c('증상·요청사항')]
    };
  }
  return null;
}

/* ================= 추천서 ================= */

function saveRec_(d) {
  const sh = getRecSheet_();
  const id = String(d.id || '').toUpperCase();
  if (!id) throw new Error('접수번호 없음');

  const v = d.vehicle || {};
  const items = d.items || [];
  const at = rowOf_(sh, id);
  const review = Object.assign({}, d.review || {});
  // 학생 제출로는 지도교사 의견을 바꾸지 않음 (시트에 있던 의견 유지)
  if (d.mode !== 'review' && at > 0) {
    review.comment = String(sh.getRange(at, REC_HEADERS.indexOf('지도교사 의견') + 1).getValue() || '');
  }
  d.review = review;
  const row = [
    id, new Date(), safe_(d.students || ''),
    safe_([v.plate, v.maker, v.model, v.year].filter(Boolean).join(' ')),
    items.length,
    safe_(items.map(i => `${i.item}: ${i.decision}`).join(' / ')),
    safe_(d.summary || ''),
    d.mode === 'review' ? (review.status || '검토중') : '검토 대기',
    safe_(review.comment || ''),
    JSON.stringify(d)
  ];

  if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);

  updateRequestStatus_(id, d);

  if (NOTIFY_EMAIL && d.mode !== 'review') {
    mail_(`[차량 케어] 추천서 제출 ${id} · ${v.model || ''}`, [
      `접수번호: ${id}`,
      `조사 학생: ${d.students}`,
      `차량: ${[v.maker, v.model, v.year].filter(Boolean).join(' ')}`,
      `항목: ${items.map(i => `${i.item}(${i.decision})`).join(', ')}`,
      '',
      `검토 페이지: ${RECOMMEND_URL}?review`
    ]);
  }
  if (d.mode !== 'review') {
    tg_([
      '📝 추천서 제출',
      `접수번호: ${id}`,
      `차량: ${[v.maker, v.model, v.year].filter(Boolean).join(' ')}`,
      `조사: ${d.students}`,
      `항목: ${items.map(i => `${i.item}(${i.decision})`).join(', ')}`,
      '→ 지도교사 검토 대기'
    ]);
  } else if (review.status === '수정 요청') {
    tg_([
      '🔁 추천서 수정 요청',
      `접수번호: ${id} · ${[v.maker, v.model].filter(Boolean).join(' ')}`,
      `조사: ${d.students}`,
      review.comment ? `지도교사 의견: ${review.comment}` : '',
      '',
      `수정하기 👉 ${RECOMMEND_URL}`
    ]);
  }
}

function findRec_(id) {
  const sh = getRecSheet_();
  const rows = sh.getDataRange().getValues();
  const c = REC_HEADERS.indexOf('원본 데이터(수정 금지)');
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toUpperCase() !== id) continue;
    try {
      const d = JSON.parse(rows[i][c]);
      // 시트에서 직접 고친 검토 상태·의견을 우선 반영
      d.review = {
        status: rows[i][REC_HEADERS.indexOf('검토 상태')] || (d.review && d.review.status) || '검토중',
        comment: rows[i][REC_HEADERS.indexOf('지도교사 의견')] || (d.review && d.review.comment) || ''
      };
      return d;
    } catch (e) { return null; }
  }
  return null;
}

/** 신청 시트의 담당학생·진행상태 자동 갱신 */
function updateRequestStatus_(id, d) {
  const sh = getSheet_();
  const r = rowOf_(sh, id);
  if (r < 1) return;
  if (d.students) sh.getRange(r, 4).setValue(safe_(d.students));
  const cur = sh.getRange(r, 3).getValue();
  if (d.mode !== 'review' && ['접수', '학생 배정', '추천서 작성중'].indexOf(cur) >= 0) {
    sh.getRange(r, 3).setValue('검토중');
  }
}

/* ================= 시트 준비 ================= */

function getSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    styleHeader_(sh, HEADERS);
    const col = name => HEADERS.indexOf(name) + 1;
    sh.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(1, col('주행거리(km)'), sh.getMaxRows(), 1).setNumberFormat('#,##0');
    sh.getRange(1, col('차대번호'), sh.getMaxRows(), 1).setNumberFormat('@');
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build();
    sh.getRange(2, 3, 999, 1).setDataValidation(rule);
  } else {
    migrateHeaders_(sh);
  }
  return sh;
}

/** 예전 시트에 '차량번호' 열이 없으면 '연락처' 오른쪽에 끼워 넣음 (기존 데이터는 그대로 유지) */
function migrateHeaders_(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  if (head.indexOf('차량번호') >= 0) return;
  const after = head.indexOf('연락처') + 1;
  if (after < 1) return;
  sh.insertColumnAfter(after);
  sh.getRange(1, after + 1).setValue('차량번호');
}

function getRecSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(REC_SHEET);
  if (!sh) {
    sh = ss.insertSheet(REC_SHEET);
    styleHeader_(sh, REC_HEADERS);
    sh.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.setColumnWidth(REC_HEADERS.length, 80);
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['검토 대기', '검토중', '수정 요청', '검토 완료'], true).build();
    sh.getRange(2, REC_HEADERS.indexOf('검토 상태') + 1, 999, 1).setDataValidation(rule);
  }
  return sh;
}

function styleHeader_(sh, headers) {
  sh.appendRow(headers);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
}

/* ================= 텔레그램 ================= */

/** 전송 결과를 문자열로 돌려줌 ('OK' 또는 실패 이유) */
function tg_(lines, retried) {
  const p = PropertiesService.getScriptProperties();
  const token = (p.getProperty('TELEGRAM_TOKEN') || '').trim();
  const chat = (p.getProperty('TELEGRAM_CHAT_ID') || '').trim();
  if (!token) return log_('텔레그램: 스크립트 속성에 TELEGRAM_TOKEN이 없어요.');
  if (!chat) return log_('텔레그램: TELEGRAM_CHAT_ID가 없어요. findTelegramChatId를 먼저 실행하세요.');
  try {
    const res = UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({
        chat_id: chat,
        text: lines.filter(l => l !== null && l !== undefined && l !== false).join('\n').replace(/\n{3,}/g, '\n\n'),
        disable_web_page_preview: true
      })
    });
    const body = JSON.parse(res.getContentText() || '{}');
    if (body.ok) return 'OK';
    // 그룹이 슈퍼그룹으로 바뀌면 방 ID가 바뀜 → 새 ID로 저장 후 한 번 더 시도
    const moved = body.parameters && body.parameters.migrate_to_chat_id;
    if (moved && !retried) {
      p.setProperty('TELEGRAM_CHAT_ID', String(moved));
      return tg_(lines, true);
    }
    return log_(`텔레그램 오류 ${res.getResponseCode()}: ${body.description || res.getContentText()}`);
  } catch (e) {
    return log_('텔레그램 전송 실패: ' + e);
  }
}

function log_(m) { console.log(m); return m; }

/** ① 봇을 단톡방에 넣고 단톡방에 /start 를 한 번 보낸 뒤 실행 → 채팅방 ID를 찾아 자동 저장 */
function findTelegramChatId() {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('TELEGRAM_TOKEN');
  if (!token) throw new Error('스크립트 속성에 TELEGRAM_TOKEN을 먼저 저장하세요.');
  const res = JSON.parse(UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/getUpdates`, { muteHttpExceptions: true }).getContentText());
  if (!res.ok) throw new Error('토큰이 올바르지 않아요: ' + res.description);
  const chats = {};
  (res.result || []).forEach(u => {
    const m = u.message || u.my_chat_member || u.channel_post;
    if (m && m.chat && m.chat.type !== 'private') chats[m.chat.id] = m.chat.title;
  });
  const ids = Object.keys(chats);
  if (!ids.length) throw new Error('단톡방을 찾지 못했어요. 봇을 단톡방에 초대하고 /start 를 보낸 뒤 다시 실행하세요.');
  ids.forEach(id => console.log(`${chats[id]} → ${id}`));
  p.setProperty('TELEGRAM_CHAT_ID', ids[ids.length - 1]);
  console.log(`저장 완료: ${chats[ids[ids.length - 1]]} (${ids[ids.length - 1]})`);
}

/** ② 테스트 메시지 보내기 */
function testTelegram() {
  const p = PropertiesService.getScriptProperties();
  console.log('TELEGRAM_TOKEN: ' + (p.getProperty('TELEGRAM_TOKEN') ? '있음' : '없음'));
  console.log('TELEGRAM_CHAT_ID: ' + (p.getProperty('TELEGRAM_CHAT_ID') || '없음'));
  const r = tg_(['✅ 차량 케어 알림 연결 완료', '앞으로 새 신청과 추천서 소식이 이 방으로 옵니다.']);
  if (r !== 'OK') throw new Error(r);
  console.log('전송 성공! 단톡방을 확인하세요.');
}

/* ================= 유틸 ================= */

/** 메일 알림 — 실패해도 저장·텔레그램은 계속 진행 */
function mail_(subject, lines) {
  try {
    const me = Session.getEffectiveUser().getEmail();
    if (!me) return log_('메일: 받는 주소를 알 수 없어요.');
    MailApp.sendEmail(me, subject, lines.filter(Boolean).concat(['', SpreadsheetApp.getActive().getUrl()]).join('\n'));
  } catch (e) {
    log_('메일 전송 실패: ' + e);
  }
}

// 시트가 값을 바꾸지 않게 항상 글자로 저장
// (연락처 앞자리 0, 엔진 "2.0", 차종 "9-3"이 날짜로 바뀌는 것, =로 시작하는 수식 방지)
function safe_(v) {
  v = String(v);
  return v === '' ? '' : "'" + v;
}

/** 접수번호가 있는 행 번호(1부터). 없으면 -1 */
function rowOf_(sh, id) {
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (String(ids[i][0]).toUpperCase() === id) return i + 1;
  }
  return -1;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
