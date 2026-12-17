/**
 * 취업지원부 게시판 - 질문·답변 공용 저장소 (Google Apps Script)
 *
 * 구글 시트 하나에 질문·답변을 저장하고, 사진은 구글 드라이브 폴더에 저장합니다.
 * 모든 기기(태블릿, 휴대폰, PC)가 같은 질문·답변을 보게 됩니다.
 *
 * 설치: README의 "질문·답변 공유 설정"을 따라 하세요.
 */
const SHEET = 'QA';
const PHOTO_FOLDER = '취업지원부 게시판 사진';
const MAX_TEXT = 300, MAX_NAME = 12, MAX_IMGS = 3, MAX_IMG_BYTES = 900 * 1024;

/** 시트에 붙은 프로젝트면 그 시트, 따로 만든 프로젝트면 '취업지원부 질문답변' 시트를 만들어 씀 */
function book_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ss) return ss;
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  ss = SpreadsheetApp.create('취업지원부 질문답변');
  p.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/** 처음 한 번 실행해서 권한을 허용하고 시트를 만듦 (편집기에서 이 함수를 골라 실행) */
function setup() {
  const s = sheet_();
  savePhotoFolder_();
  Logger.log('준비 완료: ' + s.getParent().getUrl());
}

function savePhotoFolder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}

function sheet_() {
  const ss = book_();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['id', 'parent', 'name', 'text', 'imgs', 'at', 'deleted']);
    s.setFrozenRows(1);
  }
  return s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 목록: 지워지지 않은 질문과 답변 */
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1).filter(r => r[0] && !r[6]);
  const qs = {}, ans = [];
  rows.forEach(r => {
    const o = { id: String(r[0]), name: String(r[2] || '익명'), text: String(r[3] || ''),
                imgs: r[4] ? JSON.parse(r[4]) : [], at: Number(r[5]) || 0 };
    if (r[1]) ans.push([String(r[1]), o]); else qs[o.id] = Object.assign(o, { a: [] });
  });
  ans.sort((x, y) => x[1].at - y[1].at).forEach(([p, o]) => { if (qs[p]) qs[p].a.push(o); });
  return out_({ ok: true, qs: Object.values(qs) });
}

/** 쓰기: {op:'add', parent?, name, text, imgs:[dataURL]} / {op:'del', id} */
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad json' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const s = sheet_();
    if (b.op === 'add') {
      const text = String(b.text || '').slice(0, MAX_TEXT).trim();
      const imgs = (Array.isArray(b.imgs) ? b.imgs : []).slice(0, MAX_IMGS).map(savePhoto_).filter(Boolean);
      if (!text && !imgs.length) return out_({ ok: false, error: 'empty' });
      const parent = b.parent ? String(b.parent) : '';
      if (parent && !findRow_(s, parent)) return out_({ ok: false, error: 'no question' });
      const id = Utilities.getUuid();
      s.appendRow([id, parent, String(b.name || '익명').slice(0, MAX_NAME), text || '(사진)', JSON.stringify(imgs), Date.now(), '']);
      return out_({ ok: true, id: id });
    }
    if (b.op === 'del') {
      const id = String(b.id || '');
      const vals = s.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) {
        // 질문을 지우면 그 질문의 답변도 함께 지움 (시트에는 남기고 deleted 표시)
        if (String(vals[i][0]) === id || String(vals[i][1]) === id) s.getRange(i + 1, 7).setValue(1);
      }
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'unknown op' });
  } finally {
    lock.releaseLock();
  }
}

function findRow_(s, id) {
  return s.getDataRange().getValues().some((r, i) => i > 0 && String(r[0]) === id && !r[6]);
}

/** data:image/jpeg;base64,... 를 드라이브에 저장하고 미리보기 주소를 돌려줌 */
function savePhoto_(u) {
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+/=]+)$/.exec(String(u || ''));
  if (!m) return null;
  const bytes = Utilities.base64Decode(m[1]);
  if (bytes.length > MAX_IMG_BYTES) return null;
  const f = savePhotoFolder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', 'qa-' + Date.now() + '.jpg'));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w1000';
}
