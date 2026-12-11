/****************************************************************
 * 오산돌봄 접수함 (급여제공 일정표 · 주간 업무보고 제출 받기)
 * - 앱의 [사무실로 제출] 버튼이 보낸 이미지를 드라이브에 저장하고
 *   '제출기록' 시트에 한 줄씩 적습니다.
 * - 시트 메뉴 [오산돌봄]에서 제출현황표와 출력용 PDF를 만듭니다.
 ****************************************************************/

/* ===== 사무실에서 바꾸는 곳 ===== */
const ORG_CODE = '123456';          // 조합 코드 (앱에도 같은 번호를 넣어요)
const ROOT_FOLDER_NAME = '제출서류'; // 드라이브에 만든 보관 폴더 이름
/* ================================ */

const SHEET_LOG = '제출기록';
const SHEET_ROSTER = '명단';
const SHEET_STATUS = '제출현황';
const TYPES = ['일정표', '업무보고'];

/* ---------- 앱에서 제출 받기 ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    if (String(d.code) !== ORG_CODE) return out_({ ok: false, msg: '조합 코드가 맞지 않아요' });
    if (TYPES.indexOf(d.type) < 0) return out_({ ok: false, msg: '서류 종류가 맞지 않아요' });
    if (!/^\d{4}-\d{2}$/.test(d.ym || '')) return out_({ ok: false, msg: '월 정보가 없어요' });
    if (!d.image) return out_({ ok: false, msg: '이미지가 없어요' });

    const clean = s => String(s || '').replace(/[\\/:*?"<>|]/g, '').trim();
    const no = nno_(d.no), worker = clean(d.worker), user = clean(d.user), staff = clean(d.staff);

    // 폴더: 제출서류 / 2027-01 / 일정표
    const folder = sub_(sub_(root_(), d.ym), d.type);
    const now = new Date();
    const stamp = Utilities.formatDate(now, 'Asia/Seoul', 'MMdd_HHmm');
    const name = `${d.ym}_${user || '이용자'}_${worker || '선생님'}_${d.type}_${stamp}.png`;
    const bytes = Utilities.base64Decode(String(d.image).replace(/^data:image\/\w+;base64,/, ''));
    const file = folder.createFile(Utilities.newBlob(bytes, 'image/png', name));

    // 재제출 여부
    const log = sheet_(SHEET_LOG, ['제출시각', '월', '서류', '번호', '선생님', '이용자', '전담인력', '파일', '비고']);
    const rows = log.getDataRange().getValues().slice(1);
    const again = rows.some(r => ym_(r[1]) === d.ym && r[2] === d.type && nno_(r[3]) === no && r[5] === user);
    log.appendRow([now, "'" + d.ym, d.type, "'" + no, worker, user, staff, file.getUrl(), again ? '재제출' : '']);

    return out_({ ok: true, time: Utilities.formatDate(now, 'Asia/Seoul', 'M월 d일 HH:mm'), again });
  } catch (err) {
    return out_({ ok: false, msg: '접수 중 오류: ' + err.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* 주소를 브라우저로 열었을 때 확인용 */
function doGet() {
  return ContentService.createTextOutput('오산돌봄 접수함이 정상적으로 열려 있어요.');
}

/* ---------- 시트 메뉴 ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('오산돌봄')
    .addItem('제출현황표 만들기', 'makeStatus')
    .addItem('출력용 PDF 만들기', 'makePdf')
    .addToUi();
}

/* 명단과 제출기록을 비교해 '제출현황' 시트를 다시 만듭니다 */
function makeStatus() {
  const ui = SpreadsheetApp.getUi();
  const ym = askMonth_(ui);
  if (!ym) return;
  const miss = makeStatusFor_(ym);
  ui.alert(`${ym} 제출현황을 만들었어요.\n명단 ${miss[0]}건 중 미제출이 있는 줄: ${miss[1]}건\n명단과 맞지 않는 제출: ${miss[2]}건 (맨 아래 표시)`);
}
function makeStatusFor_(ym) {
  const roster = sheet_(SHEET_ROSTER, ['번호', '선생님', '이용자', '전담인력']).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).trim() || String(r[1]).trim());
  const log = sheet_(SHEET_LOG, ['제출시각', '월', '서류', '번호', '선생님', '이용자', '전담인력', '파일', '비고'])
    .getDataRange().getValues().slice(1).filter(r => ym_(r[1]) === ym);

  // 명단 한 줄과 제출 한 건이 같은지: 이용자 이름(숫자·띄어쓰기 빼고) + (번호 또는 선생님 이름)
  const match = (m, r) => nm_(m[2]) === nm_(r[5]) &&
    ((nno_(m[0]) && nno_(m[0]) === nno_(r[3])) || (nm_(m[1]) && nm_(m[1]) === nm_(r[4])));
  const used = new Set();
  const last = (m, type) => {
    const hit = [];
    log.forEach((r, i) => { if (r[2] === type && match(m, r)) { hit.push(r); used.add(i); } });
    if (!hit.length) return '';
    hit.sort((a, b) => b[0] - a[0]);
    return Utilities.formatDate(new Date(hit[0][0]), 'Asia/Seoul', 'M/d HH:mm');
  };

  const out = [['전담인력', '번호', '선생님', '이용자', '일정표', '업무보고']];
  roster.sort((a, b) => String(a[3]).localeCompare(String(b[3])) || String(a[1]).localeCompare(String(b[1])))
    .forEach(r => {
      const a = last(r, '일정표'), b = last(r, '업무보고');
      out.push([r[3], nno_(r[0]), r[1], r[2], a ? '✓ ' + a : '미제출', b ? '✓ ' + b : '미제출']);
    });

  // 명단과 맞는 줄이 없는 제출 → 맨 아래에 따로
  const extra = log.filter((r, i) => !used.has(i)).sort((a, b) => a[0] - b[0]);

  const ss = SpreadsheetApp.getActive();
  let st = ss.getSheetByName(SHEET_STATUS);
  if (st) st.clear(); else st = ss.insertSheet(SHEET_STATUS);
  st.clearConditionalFormatRules();
  st.getRange(1, 1).setValue(`${ym} 제출현황 (만든 시각 ${Utilities.formatDate(new Date(), 'Asia/Seoul', 'M/d HH:mm')})`).setFontWeight('bold').setFontSize(13);
  st.getRange(2, 1, out.length, 6).setNumberFormat('@').setValues(out);
  st.getRange(2, 1, 1, 6).setFontWeight('bold').setBackground('#e7ebf0');
  st.setFrozenRows(2);
  const body = st.getRange(3, 5, Math.max(out.length - 1, 1), 2);
  st.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('미제출').setBackground('#fde8e8').setFontColor('#c22424').setRanges([body]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✓').setFontColor('#157347').setRanges([body]).build()
  ]);

  const r0 = out.length + 4;
  st.getRange(r0 - 1, 1).setValue(`명단과 맞지 않는 제출 ${extra.length}건 (번호·선생님 이름이 명단과 다르거나, 명단에 없는 이용자)`)
    .setFontWeight('bold').setFontSize(13).setFontColor(extra.length ? '#b45309' : '#157347');
  if (extra.length) {
    const ex = [['전담인력', '번호', '선생님', '이용자', '서류', '제출시각', '파일']].concat(extra.map(r =>
      [r[6], nno_(r[3]), r[4], r[5], r[2], Utilities.formatDate(new Date(r[0]), 'Asia/Seoul', 'M/d HH:mm'), r[7]]));
    st.getRange(r0, 1, ex.length, 7).setNumberFormat('@').setValues(ex);
    st.getRange(r0, 1, 1, 7).setFontWeight('bold').setBackground('#fef3c7');
  }
  st.autoResizeColumns(1, 7);
  ss.setActiveSheet(st);
  const miss = out.slice(1).filter(r => r[4] === '미제출' || r[5] === '미제출').length;
  return [out.length - 1, miss, extra.length];
}

/* 한 달치 이미지를 PDF 한 파일로 묶어 월 폴더에 저장합니다 */
function makePdf() {
  const ui = SpreadsheetApp.getUi();
  const ym = askMonth_(ui);
  if (!ym) return;
  const t = ui.prompt('서류 종류', '일정표 또는 업무보고 를 적어 주세요', ui.ButtonSet.OK_CANCEL);
  if (t.getSelectedButton() !== ui.Button.OK) return;
  const type = t.getResponseText().trim();
  if (TYPES.indexOf(type) < 0) { ui.alert('일정표 또는 업무보고 중 하나를 적어 주세요'); return; }
  const s = ui.prompt('전담인력 (선택)', '한 담당자 것만 뽑으려면 이름을 적고, 전체는 비워 두세요', ui.ButtonSet.OK_CANCEL);
  if (s.getSelectedButton() !== ui.Button.OK) return;
  const staff = s.getResponseText().trim();

  // 같은 선생님·이용자는 마지막 제출본만
  const log = sheet_(SHEET_LOG, []).getDataRange().getValues().slice(1)
    .filter(r => ym_(r[1]) === ym && r[2] === type && (!staff || r[6] === staff));
  const latest = {};
  log.forEach(r => { const k = r[3] + '|' + r[4] + '|' + r[5]; if (!latest[k] || latest[k][0] < r[0]) latest[k] = r; });
  const list = Object.values(latest).sort((a, b) => String(a[6]).localeCompare(String(b[6])) || String(a[4]).localeCompare(String(b[4])));
  if (!list.length) { ui.alert('해당하는 제출 서류가 없어요'); return; }

  const title = `${ym}_${type}${staff ? '_' + staff : ''}_출력용`;
  const doc = DocumentApp.create(title);
  const body = doc.getBody();
  // A4 한 장에 꽉 차게: 문서 여백 0, 문단 간격 0
  const W = 595.3, H = 841.9;
  body.setPageWidth(W).setPageHeight(H);
  body.setMarginTop(0).setMarginBottom(0).setMarginLeft(0).setMarginRight(0);
  let n = 0;
  list.forEach(r => {
    const id = String(r[7]).match(/[-\w]{25,}/);
    if (!id) return;
    const p = n === 0 ? body.getParagraphs()[0] : body.appendParagraph('');
    p.setSpacingBefore(0).setSpacingAfter(0).setLineSpacing(1)
      .setIndentStart(0).setIndentEnd(0).setIndentFirstLine(0)
      .setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    const img = p.appendInlineImage(DriveApp.getFileById(id[0]).getBlob());
    // A4 한 장을 꽉 채움 (가로·세로를 쪽 크기에 맞춰 늘림, 6pt 여유는 빈 페이지 방지용)
    img.setWidth(Math.floor(W)).setHeight(Math.floor(H - 6));
    n++;
  });
  // 장 사이 나누기 (이미지와 같은 문단 끝에 넣어 빈 페이지가 생기지 않게)
  const ps = body.getParagraphs();
  for (let i = 0; i < ps.length - 1; i++) if (ps[i].getNumChildren()) ps[i].appendPageBreak();
  doc.saveAndClose();
  const pdf = sub_(root_(), ym).createFile(DriveApp.getFileById(doc.getId()).getAs('application/pdf').setName(title + '.pdf'));
  DriveApp.getFileById(doc.getId()).setTrashed(true);
  ui.alert(`${list.length}장을 PDF로 묶었어요.\n드라이브 '${ROOT_FOLDER_NAME} / ${ym}' 폴더의 "${title}.pdf"를 열어 인쇄하세요.\n\n${pdf.getUrl()}`);
}

/* ---------- 도우미 ---------- */
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
/* 번호는 숫자만 남기고 4자리로 맞춤 (시트에서 앞의 0이 빠져도 같게 봄) */
/* 월 칸이 날짜로 바뀌어 있어도 '2027-01' 글자로 맞춤 */
function ym_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM');
  return String(v || '').replace(/^'/, '').trim();
}
/* 이름 비교용: 숫자·띄어쓰기·기호를 빼고 한글만 (이승우17 → 이승우) */
function nm_(s) {
  return String(s || '').replace(/[^가-힣a-zA-Z]/g, '');
}
function nno_(s) {
  const d = String(s || '').replace(/\D/g, '');
  return d ? d.padStart(4, '0') : '';
}
function root_() {
  const it = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_FOLDER_NAME);
}
function sub_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function sheet_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); if (header.length) sh.appendRow(header); }
  return sh;
}
function askMonth_(ui) {
  const n = new Date(), def = Utilities.formatDate(n, 'Asia/Seoul', 'yyyy-MM');
  const r = ui.prompt('어느 달인가요?', `예: ${def}  (비워 두면 ${def})`, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return '';
  const v = r.getResponseText().trim() || def;
  if (!/^\d{4}-\d{2}$/.test(v)) { ui.alert('2027-01 처럼 적어 주세요'); return ''; }
  return v;
}

