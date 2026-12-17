/**
 * 신친소 환율 맞히기 – 구글 스프레드시트 저장용 Apps Script
 *
 * 설정
 *  1) 스프레드시트에서 [확장 프로그램] → [Apps Script]를 열고 이 파일 내용을 그대로 붙여 넣습니다.
 *  2) [프로젝트 설정(톱니바퀴)] → [스크립트 속성]에 ADMIN_KEY 를 추가하고 관리자 비밀번호를 값으로 넣습니다.
 *  3) [배포] → [새 배포] → 유형 "웹 앱", 실행 계정 "나", 액세스 "모든 사용자" → 배포.
 *  4) 나온 웹 앱 URL(…/exec)을 사이트의 config.js 에 넣습니다.
 *
 * 참가자가 직접 제출·수정할 수 있는 마감 시각 (한국 시간). 이후에는 관리자만 수정할 수 있습니다.
 */
const DEADLINE = '2026-12-18T23:59:59+09:00';

const G2 = '2기', G1 = '1기', CFG = '설정';
const G2_HEAD = ['이름', '예측 종가', '근거', '비밀번호(암호화)', '처음 제출', '마지막 수정'];
const G1_HEAD = ['이름', '예측 종가', '근거·메모'];

function doGet() {
  return out(list_());
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const admin = isAdmin_(d.key);
    switch (d.action) {
      case 'list': return out(list_());
      case 'submit': return out(withLock_(() => submit_(d, admin)));
      case 'adminCheck':
        if (!admin) throw new Error('관리자 비밀번호가 맞지 않아요.');
        return out({ ok: true });
      case 'delete': needAdmin_(admin); return out(withLock_(() => del_(d.name)));
      case 'setG2Actual': needAdmin_(admin); cfgSet_('g2actual', d.value === '' ? '' : Number(d.value)); return out({ ok: true });
      case 'saveG1': needAdmin_(admin); return out(withLock_(() => saveG1_(d.g1 || {})));
      default: throw new Error('알 수 없는 요청이에요.');
    }
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- 읽기 ---------- */
function list_() {
  const g2 = rows_(sheet_(G2, G2_HEAD)).map(r => ({ name: String(r[0]), rate: Number(r[1]), reason: String(r[2] || '') }))
    .filter(r => r.name && !isNaN(r.rate));
  const g1 = rows_(sheet_(G1, G1_HEAD)).map(r => ({ name: String(r[0]), rate: r[1] === '' ? '' : Number(r[1]), note: String(r[2] || '') }))
    .filter(r => r.name);
  const c = cfg_();
  return {
    ok: true, g2,
    g1: { rows: g1, actual: c.g1actual ?? '', winner: c.g1winner ?? '', memo: c.g1memo ?? '' },
    g2actual: c.g2actual ?? '', deadline: DEADLINE, now: Date.now()
  };
}

/* ---------- 제출 · 수정 ---------- */
function submit_(d, admin) {
  const name = clean_(d.name, 20), reason = clean_(d.reason, 600), orig = clean_(d.orig, 20);
  const rate = Math.round(Number(d.rate) * 100) / 100;
  const pin = String(d.pin || '');
  if (!name) throw new Error('이름을 적어 주세요.');
  if (!(rate >= 500 && rate <= 3000)) throw new Error('예측 종가를 숫자로 적어 주세요.');
  if (!admin && Date.now() > new Date(DEADLINE).getTime()) throw new Error('제출 기간이 끝났어요. 수정이 필요하면 관리자에게 알려 주세요.');
  if (!admin && !/^\d{4}$/.test(pin)) throw new Error('수정용 비밀번호 숫자 4자리를 적어 주세요.');

  const sh = sheet_(G2, G2_HEAD), data = sh.getDataRange().getValues();
  const find = n => data.findIndex((r, i) => i > 0 && String(r[0]) === n);
  const idx = find(orig || name);
  const now = new Date();
  if (idx > 0) {
    if (!admin && data[idx][3] !== hash_(pin)) throw new Error('비밀번호가 맞지 않아요. 같은 이름이 이미 있다면 다른 이름(예: 홍길동2)을 써 주세요.');
    if (orig && orig !== name && find(name) > 0) throw new Error('이미 같은 이름으로 제출한 사람이 있어요.');
    sh.getRange(idx + 1, 1, 1, 3).setValues([[safe_(name), rate, safe_(reason)]]);
    sh.getRange(idx + 1, 6).setValue(now);
  } else {
    if (orig) throw new Error('수정할 예측을 찾지 못했어요. 새로고침 후 다시 시도해 주세요.');
    sh.appendRow([safe_(name), rate, safe_(reason), admin && !pin ? '' : hash_(pin), now, now]);
  }
  return { ok: true };
}

function del_(name) {
  const sh = sheet_(G2, G2_HEAD), data = sh.getDataRange().getValues();
  const idx = data.findIndex((r, i) => i > 0 && String(r[0]) === String(name));
  if (idx > 0) sh.deleteRow(idx + 1);
  return { ok: true };
}

function saveG1_(g1) {
  const sh = sheet_(G1, G1_HEAD);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
  const rows = (g1.rows || []).map(r => [safe_(clean_(r.name, 20)), r.rate === '' || r.rate == null ? '' : Number(r.rate), safe_(clean_(r.note, 600))])
    .filter(r => r[0]);
  if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
  cfgSet_('g1actual', g1.actual === '' || g1.actual == null ? '' : Number(g1.actual));
  cfgSet_('g1winner', safe_(clean_(g1.winner, 20)));
  cfgSet_('g1memo', safe_(clean_(g1.memo, 200)));
  return { ok: true };
}

/* ---------- 도우미 ---------- */
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function isAdmin_(key) { const k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY'); return !!k && String(key || '') === k; }
function needAdmin_(admin) { if (!admin) throw new Error('관리자만 할 수 있어요.'); }
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(10000); try { return fn(); } finally { l.releaseLock(); } }
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, max); }
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; } // 수식으로 해석되지 않게
function hash_(pin) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'shinchinso-fx:' + pin, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(b);
}
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
function rows_(sh) { const v = sh.getDataRange().getValues(); return v.slice(1); }
function cfg_() {
  const sh = sheet_(CFG, ['항목', '값']), o = {};
  rows_(sh).forEach(r => { if (r[0]) o[String(r[0])] = r[1]; });
  return o;
}
function cfgSet_(k, v) {
  const sh = sheet_(CFG, ['항목', '값']), data = sh.getDataRange().getValues();
  const idx = data.findIndex((r, i) => i > 0 && r[0] === k);
  if (idx > 0) sh.getRange(idx + 1, 2).setValue(v); else sh.appendRow([k, v]);
}
