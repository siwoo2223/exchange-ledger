/**
 * 환전 장부 — 구글 시트 저장소
 *
 * 설치 방법
 * 1. 새 구글 시트를 만든다.
 * 2. 메뉴 [확장 프로그램] → [Apps Script]를 연다.
 * 3. 원래 있던 코드를 지우고 이 파일 내용을 통째로 붙여 넣는다.
 * 4. 아래 PASSWORD를 나만 아는 비밀번호로 바꾼다.
 * 5. [배포] → [새 배포] → 유형 [웹 앱]
 *      실행 사용자: 나 / 액세스 권한: 모든 사용자
 * 6. 나온 웹 앱 URL을 환전 장부 앱의 [장부] 탭 → [구글 시트 연결]에 넣는다.
 */

const PASSWORD = '여기에-비밀번호';   // ← 꼭 바꾸세요
const SHEET_NAME = '거래';
const HEADERS = ['id', '날짜', '메모', '방향', '환전금액(페소)', '손님 레이트', '우수리', '보낸곳', '차액(원)', '순차익(원)', '수정시각', '보낸곳 데이터'];

// 정산: 누구에게 얼마를 줬는지. 남은 금액 = 순차익 합계 − 정산 합계.
const SETTLE_SHEET = '정산';
const SETTLE_HEADERS = ['id', '날짜', '이름', '금액(페소)', '메모', '수정시각'];

function sheet_(name = SHEET_NAME, headers = HEADERS) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rowToSettle_(r) {
  return { id: Number(r[0]), date: dateText_(r[1]), name: String(r[2] || ''), amount: Number(r[3]), memo: String(r[4] || '') };
}
function settleToRow_(x) {
  return [x.id, "'" + x.date, x.name || '', x.amount, x.memo || '', new Date()];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 시트가 날짜 글자를 날짜 값으로 바꿔 저장하므로, 읽을 때 다시 yyyy-MM-dd 글자로 돌린다.
function dateText_(v) {
  return (v && typeof v.getTime === 'function') ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v);
}

function rowToEntry_(r) {
  return {
    id: Number(r[0]), date: dateText_(r[1]), memo: String(r[2] || ''), dir: r[3] === '페소→원화' ? 'sell' : 'buy',
    amount: Number(r[4]), rate: Number(r[5]), cut: Number(r[6] || 0), sources: JSON.parse(r[11] || '[]'),
  };
}

function entryToRow_(e) {
  const exchanged = e.amount * e.rate;
  const srcTotal = e.sources.reduce((s, x) => s + x.amount * x.rate, 0);
  const gross = (e.dir === 'sell' ? -1 : 1) * (exchanged - srcTotal);
  const srcText = e.sources.map(s => `${s.name} ${s.rate} × ${s.amount}`).join(' / ');
  // 날짜 앞에 ' 를 붙여 시트가 날짜 값으로 바꾸지 않고 글자 그대로 두게 한다.
  return [e.id, "'" + e.date, e.memo || '', e.dir === 'sell' ? '페소→원화' : '원화→페소', e.amount, e.rate, e.cut || 0,
          srcText, Math.round(gross), Math.round(gross - (e.cut || 0)), new Date(), JSON.stringify(e.sources)];
}

// 전체 기록 읽기: GET ?key=비밀번호
function doGet(e) {
  if (e.parameter.key !== PASSWORD) return json_({ ok: false, error: '비밀번호가 맞지 않아요' });
  const values = sheet_().getDataRange().getValues().slice(1).filter(r => r[0] !== '');
  const settles = sheet_(SETTLE_SHEET, SETTLE_HEADERS).getDataRange().getValues().slice(1).filter(r => r[0] !== '');
  return json_({ ok: true, entries: values.map(rowToEntry_), settlements: settles.map(rowToSettle_) });
}

// 쓰기: POST { key, action: 'upsert' | 'delete' | 'replaceAll' | 'settleUpsert' | 'settleDelete', entry, id, entries, settle }
function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  if (body.key !== PASSWORD) return json_({ ok: false, error: '비밀번호가 맞지 않아요' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);   // 두 기기가 동시에 저장해도 줄이 꼬이지 않게
  try {
    const sh = sheet_();
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => Number(r[0]));

    if (body.action === 'settleUpsert' || body.action === 'settleDelete') {
      const st = sheet_(SETTLE_SHEET, SETTLE_HEADERS);
      const sids = st.getRange(1, 1, st.getLastRow(), 1).getValues().map(r => Number(r[0]));
      const id = Number(body.action === 'settleUpsert' ? body.settle.id : body.id);
      const row = sids.indexOf(id);
      if (body.action === 'settleDelete') { if (row > 0) st.deleteRow(row + 1); }
      else if (row > 0) st.getRange(row + 1, 1, 1, SETTLE_HEADERS.length).setValues([settleToRow_(body.settle)]);
      else st.appendRow(settleToRow_(body.settle));
    } else if (body.action === 'upsert') {
      const row = ids.indexOf(Number(body.entry.id));
      if (row > 0) sh.getRange(row + 1, 1, 1, HEADERS.length).setValues([entryToRow_(body.entry)]);
      else sh.appendRow(entryToRow_(body.entry));
    } else if (body.action === 'delete') {
      const row = ids.indexOf(Number(body.id));
      if (row > 0) sh.deleteRow(row + 1);
    } else if (body.action === 'replaceAll') {
      if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
      body.entries.forEach(x => sh.appendRow(entryToRow_(x)));
    } else {
      return json_({ ok: false, error: '알 수 없는 요청이에요' });
    }
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
