// 매체 이용 일지 - 전자칠판 입력용 웹앱 (구글 시트에 연결된 Apps Script)

const PURPOSES = ['정보 검색', '소통', '여가', '자료 제작', '기타'];
const PRE_LEVELS = ['안 씀', '조금', '많이'];   // 자기 전 1시간 매체 사용 → 0, 1, 2
const CLASS_SIZE = 18; // 학급 인원 ('번호' 탭이 비어 있을 때만 씀)

// 머리글이 이것과 다른 예전 탭은 '_이전'을 붙여 보관하고 새로 만든다
const TAIL_HEAD = ['자기 전 매체', '자기 전 매체(0~2)', '아침 컨디션(1~5)'];
const SHEETS = {
  log: {
    name: '기록',
    head: ['입력시각', '번호', '날짜', '요일', '매체', '이용시간(분)', '목적'].concat(TAIL_HEAD),
  },
  day: {
    name: '일별요약',
    head: ['입력시각', '번호', '날짜', '요일', '총 이용시간(분)', '매체 수']
      .concat(PURPOSES.map(p => p + '(분)'))
      .concat(TAIL_HEAD),
  },
  ids: { name: '번호', head: ['번호'] },
};

// 날짜 열은 시트가 멋대로 날짜형으로 바꾸지 않도록 텍스트로 쓴다
const TEXT_HEADS = ['날짜'];

// 학생별 평균 탭 (엔트리 분석용). 기간을 비워 두면 전체 기록으로 계산한다.
// 예: 기록 주간만 쓰려면 SUMMARY_FROM = '2026-10-05', SUMMARY_TO = '2026-10-11'
const SUMMARY_NAME = '학생별평균';
const SUMMARY_FROM = '';
const SUMMARY_TO = '';

// 처음 한 번 실행하면 시트 세 개를 만든다. (안 해도 첫 입력 때 자동으로 만들어짐)
// 편집기 함수 목록의 기본값이 되도록 맨 위에 둔다.
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('시트에 연결되지 않은 프로젝트예요. 시트의 [확장 프로그램 → Apps Script]에서 다시 만들어 주세요.');
  Object.keys(SHEETS).forEach(getSheet_);
  updateSummary();
  Logger.log('시트 준비 완료: "%s" → 탭: %s', ss.getName(), ss.getSheets().map(s => s.getName()).join(', '));
  Logger.log('주소: %s', ss.getUrl());
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('매체 이용 일지')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, user-scalable=no');
}

function getConfig() {
  return { ids: validIds_(), status: getStatus() };
}

// 오늘 입력한 학생 수 (입력시각이 오늘인 번호)
function getStatus() {
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const doneIds = {};
  getSheet_('day').getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] instanceof Date && Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') === today) doneIds[normId_(r[1])] = true;
  });
  const ids = validIds_();
  if (ids.length) return { total: ids.length, done: ids.filter(id => doneIds[id]).length };
  return { total: CLASS_SIZE, done: Math.min(Object.keys(doneIds).length, CLASS_SIZE) };
}

// 이 번호가 최근에 이미 입력한 날짜 목록 (날짜 고르기 화면에 표시)
function getMyDates(id) {
  id = normId_(id);
  const rows = getSheet_('day').getDataRange().getValues().slice(1);
  return rows.filter(r => normId_(r[1]) === id).map(r => normDate_(r[2]));
}

function submitEntry(entry) {
  const e = validate_(entry);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const log = getSheet_('log');
    const day = getSheet_('day');
    const exists = getMyDates(e.id).indexOf(e.date) !== -1;
    if (exists && !entry.overwrite) return { status: 'exists' };
    if (exists) {
      deleteRows_(log, e.id, e.date);
      deleteRows_(day, e.id, e.date);
    }

    const now = new Date();
    const tail = [e.pre, PRE_LEVELS.indexOf(e.pre), e.mood];
    const logRows = e.items.length
      ? e.items.map(it => [now, Number(e.id), e.date, e.dow, it.media, it.min, it.purpose].concat(tail))
      : [[now, Number(e.id), e.date, e.dow, '없음', 0, ''].concat(tail)];
    const byPurpose = PURPOSES.map(p =>
      e.items.filter(it => it.purpose === p).reduce((s, it) => s + it.min, 0));
    const total = e.items.reduce((s, it) => s + it.min, 0);
    const dayRow = [now, Number(e.id), e.date, e.dow, total, e.items.length]
      .concat(byPurpose).concat(tail);

    appendRows_(log, 'log', logRows);
    appendRows_(day, 'day', [dayRow]);
    updateSummary();
    return { status: 'ok', progress: getStatus() };
  } finally {
    lock.releaseLock();
  }
}

// '일별요약'을 학생 번호별로 평균 내서 '학생별평균' 탭을 통째로 다시 쓴다.
// 편집기에서 직접 실행해도 된다 (기간을 바꾼 뒤 등).
function updateSummary() {
  const day = getSheet_('day');
  const rows = day.getDataRange().getValues();
  const head = rows.shift();
  const col = name => head.indexOf(name);
  const C = {
    id: col('번호'), date: col('날짜'), total: col('총 이용시간(분)'),
    pre: col('자기 전 매체(0~2)'), mood: col('아침 컨디션(1~5)'),
    purpose: PURPOSES.slice(0, 4).map(p => col(p + '(분)')),
  };
  const by = {};
  rows.forEach(r => {
    const d = normDate_(r[C.date]);
    if ((SUMMARY_FROM && d < SUMMARY_FROM) || (SUMMARY_TO && d > SUMMARY_TO)) return;
    const id = normId_(r[C.id]);
    if (!id) return;
    const s = by[id] || (by[id] = { n: 0, total: 0, pre: 0, mood: 0, purpose: [0, 0, 0, 0] });
    s.n++;
    s.total += Number(r[C.total]) || 0;
    s.pre += Number(r[C.pre]) || 0;
    s.mood += Number(r[C.mood]) || 0;
    C.purpose.forEach((c, i) => { s.purpose[i] += Number(r[c]) || 0; });
  });
  const round1 = v => Math.round(v * 10) / 10;
  const out = [['학생', '기록 일수', '하루 평균 이용 시간(분)']
    .concat(PURPOSES.slice(0, 4).map(p => p + ' 비율(%)'))
    .concat(['자기 전 사용(0~2)', '아침 컨디션(1~5)'])];
  Object.keys(by).sort((a, b) => Number(a) - Number(b)).forEach(id => {
    const s = by[id];
    out.push([id + '번', s.n, round1(s.total / s.n)]
      .concat(s.purpose.map(m => s.total ? round1(m / s.total * 100) : 0))
      .concat([Math.round(s.pre / s.n * 100) / 100, Math.round(s.mood / s.n * 100) / 100]));
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SUMMARY_NAME) || ss.insertSheet(SUMMARY_NAME);
  sh.clearContents();
  sh.getRange(1, 1, out.length, out[0].length).setValues(out);
  sh.getRange(1, 1, 1, out[0].length).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function validate_(x) {
  if (!x) throw new Error('빈 입력');
  const id = normId_(x.id);
  if (!/^\d{1,3}$/.test(id)) throw new Error('번호 오류');
  const ids = validIds_();
  if (ids.length && ids.indexOf(id) === -1) throw new Error('없는 번호');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(x.date))) throw new Error('날짜 오류');
  const items = (x.items || []).slice(0, 15).map(it => ({
    media: String(it.media).slice(0, 20),
    min: Math.max(0, Math.min(1440, Math.round(Number(it.min) || 0))),
    purpose: PURPOSES.indexOf(it.purpose) !== -1 ? it.purpose : '기타',
  }));
  // 그날 매체를 하나도 안 썼으면 자기 전 사용도 '안 씀'
  const pre = items.length ? x.pre : '안 씀';
  if (PRE_LEVELS.indexOf(pre) === -1) throw new Error('자기 전 사용 오류');
  const mood = Math.round(Number(x.mood));
  if (!(mood >= 1 && mood <= 5)) throw new Error('컨디션 점수 오류');
  return { id, date: x.date, dow: String(x.dow || '').slice(0, 1), items, pre, mood };
}

function getSheet_(key) {
  const def = SHEETS[key];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(def.name);
  if (sh && key !== 'ids' && sh.getLastColumn() > 0) {
    // 문항이 바뀐 예전 탭이면 지우지 않고 이름만 바꿔 보관한다
    const cur = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    if (cur.join('|') !== def.head.join('|')) {
      let old = def.name + '_이전', n = 2;
      while (ss.getSheetByName(old)) old = def.name + '_이전' + n++;
      sh.setName(old);
      sh = null;
    }
  }
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.setFrozenRows(1);
  }
  if (sh.getLastColumn() === 0) {
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold');
  }
  return sh;
}

// 텍스트 열은 서식을 먼저 걸고 쓴다
function appendRows_(sh, key, rows) {
  const start = sh.getLastRow() + 1;
  SHEETS[key].head.forEach((h, i) => {
    if (TEXT_HEADS.indexOf(h) !== -1) sh.getRange(start, i + 1, rows.length, 1).setNumberFormat('@');
  });
  sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}

function deleteRows_(sh, id, date) {
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (normId_(rows[i][1]) === id && normDate_(rows[i][2]) === date) sh.deleteRow(i + 1);
  }
}

function validIds_() {
  const sh = getSheet_('ids');
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 1).getValues()
    .map(r => normId_(r[0]))
    .filter(v => v !== '');
}

function normId_(v) {
  const s = String(v).trim();
  return /^\d+$/.test(s) ? String(Number(s)) : s;
}

function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v);
}
