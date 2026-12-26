/**
 * 성현교회 2027 사업계획 — 운영위원회 전용 서버
 * ─────────────────────────────────────────────
 * 「2027 사업계획」 구글시트를 읽어서 보여 줍니다.
 *  · 비밀번호가 맞을 때만 시트 내용을 보내 줍니다. 읽기 전용이라 이 서버로는 시트를 고칠 수 없습니다.
 *  · 「추진과제」 탭의 표시 칸이 '숨김'인 줄은 보내지 않습니다.
 *  · 시트를 다른 사람에게 공유하지 않아도 됩니다.
 *
 * ▼ 아래 비밀번호를 정하고 저장한 뒤, 웹 앱으로 배포하세요. (주보 관리자 비밀번호와 다르게)
 */
const PASSWORD  = '여기에-운영위원회-비밀번호를-적으세요';
const SHEET_ID  = '1fFAZY9upg0OKArDtUFtLmlff5RiHufXlYT_ksR7h8is';   // 2027 사업계획 시트
const FOLDER_ID = '1OlISdsv6OUnzYUBRFR7Sx985JA2ufd0a';   // 자료실로 보여 줄 드라이브 폴더

const TABS = { basic: '기본정보', tasks: '추진과제', org: '조직', schedule: '연간일정', budget: '예산' };
const MAX_BYTES = 30 * 1024 * 1024;

function doGet() { return json_({ ok: true, app: '성현교회 사업계획 서버' }); }

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  if (PASSWORD.indexOf('여기에') === 0) return json_({ ok: false, error: 'setup' });
  if (!req || req.pw !== PASSWORD) { Utilities.sleep(1500); return json_({ ok: false, error: 'auth' }); }
  try {
    if (req.action === 'load') return json_(load_());
    if (req.action === 'file') return json_(file_(String(req.id || '')));
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  }
}

function load_() {
  const ss = SpreadsheetApp.openById(SHEET_ID), out = { ok: true };
  Object.keys(TABS).forEach(k => {
    const sh = ss.getSheetByName(TABS[k]);
    let rows = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues() : [];
    if (k === 'tasks') rows = rows.filter(r => r[7] !== '숨김').map(r => r.slice(0, 7));
    out[k] = rows.filter(r => r.join('').trim());
  });
  out.files = files_();
  out.updated = DriveApp.getFileById(ss.getId()).getLastUpdated().toISOString();
  return out;
}

function files_() {
  const out = [], it = DriveApp.getFolderById(FOLDER_ID).getFiles(), self = SHEET_ID;
  while (it.hasNext()) {
    const f = it.next();
    if (f.getId() !== self) out.push({ id: f.getId(), name: f.getName(), size: f.getSize(), date: f.getLastUpdated().toISOString() });
  }
  return out.sort((a, b) => a.name.localeCompare(b.name, 'ko', { numeric: true }));
}

function file_(id) {
  if (!files_().some(f => f.id === id)) return { ok: false, error: 'forbidden' };   // 자료 폴더 안의 파일만
  const f = DriveApp.getFileById(id);
  let name = f.getName(), blob;
  if (f.getMimeType().indexOf('application/vnd.google-apps') === 0) { blob = f.getAs('application/pdf'); name += '.pdf'; }
  else blob = f.getBlob();
  const bytes = blob.getBytes();
  if (bytes.length > MAX_BYTES) return { ok: false, error: 'too_big' };
  return { ok: true, name: name, mime: blob.getContentType() || 'application/octet-stream', data: Utilities.base64Encode(bytes) };
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** 배포 전에 한 번 실행해서 권한을 허락하는 용도 */
function 처음_실행() {
  const d = load_();
  Logger.log('준비 완료: 추진과제 ' + d.tasks.length + '건, 자료 ' + d.files.length + '개');
}
