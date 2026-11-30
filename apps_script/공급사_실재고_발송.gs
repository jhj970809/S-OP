/**
 * 공급사별 실재고 파일 생성 + Gmail 임시보관함 초안 작성
 *
 * 대상 시트: 11월 마감 공급사 실재고 공유 (포맷)
 * 설치: 시트 상단 [확장 프로그램] > [Apps Script] > 이 코드 붙여넣기 > 저장 > 시트 새로고침
 * 사용: 시트 메뉴 [재고 공유] > [1. 공급사별 파일 생성 (Top N 전체)]
 *
 * 동작
 *  - '공급사 재고금액' 탭의 Top N 공급사를 순서대로 '공급사 발송용' 탭에 넣고,
 *    결과를 값으로 복사해 공급사별 구글 시트 파일을 만듭니다 (다른 공급사 데이터는 들어가지 않음).
 *  - 파일은 "공급사 실재고_YYYY-MM-DD 마감" 폴더에 모입니다.
 *  - CREATE_DRAFTS=true면 xlsx를 첨부한 메일 초안을 Gmail 임시보관함에 만듭니다. 자동 발송은 하지 않습니다.
 *  - 진행 내역은 '발송 로그' 탭에 남고, 시간 제한(6분)으로 중간에 멈추면 다시 실행하면 이어서 진행합니다.
 */

const CONFIG = {
  FOLDER_ID: '',            // 특정 폴더에 만들려면 폴더 ID 입력. 비우면 내 드라이브에 폴더 자동 생성
  COMPANY: '파마스퀘어',     // 메일 발신자 표시명, 본문 서명
  CREATE_DRAFTS: true,      // Gmail 임시보관함 초안 생성 여부
  REPLY_DUE_DAYS: 7,        // 회신 기한: 실행일 + N일
  MAX_RUNTIME_MS: 5 * 60 * 1000, // 5분 넘으면 멈추고 다음 실행에서 이어서
};

const TAB = {
  SETTING: '설정',
  RANK: '공급사 재고금액',
  OUT: '공급사 발송용',
  LOG: '발송 로그',
};

// '공급사 재고금액' 탭 열 위치 (1부터)
const RANK_COL = { NAME: 2, AMOUNT: 3, SKU: 4, QTY: 5, MANAGER: 9, EMAIL: 10 };
const RANK_FIRST_ROW = 4;
// '공급사 발송용' 탭
const OUT_SUPPLIER_CELL = 'B3';
const OUT_HEADER_ROW = 8;
const OUT_COLS = 12;
const EMPTY_TEXT = '해당 공급사 재고 없음';

const LOG_HEADER = ['마감일', '순위', '공급사', '파일', '이메일', '메일 초안', '생성 시각', '비고'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('재고 공유')
    .addItem('1. 공급사별 파일 생성 (Top N 전체)', 'runAll')
    .addItem('2. 발송용 탭에서 선택한 공급사만 생성', 'runSelected')
    .addSeparator()
    .addItem('이번 마감일 로그 지우기 (처음부터 다시)', 'resetLog')
    .addToUi();
}

/** Top N 전체 생성. 로그에 이미 있는 공급사는 건너뜀 */
function runAll() {
  const started = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const closeDate = getCloseDate_(ss);
  const suppliers = getRankList_(ss);
  if (suppliers.length === 0) {
    ui.alert('공급사 재고금액 탭에 공급사가 없습니다. 체크 탭과 raw 데이터를 확인하세요.');
    return;
  }

  const done = getDoneSet_(ss, closeDate);
  const todo = suppliers.filter(s => !done.has(s.name));
  if (todo.length === 0) {
    ui.alert(`${closeDate} 마감 기준 ${suppliers.length}개 공급사 파일이 모두 생성돼 있습니다.\n다시 만들려면 [이번 마감일 로그 지우기] 후 실행하세요.`);
    return;
  }

  const out = ss.getSheetByName(TAB.OUT);
  const original = out.getRange(OUT_SUPPLIER_CELL).getValue();
  const folder = getFolder_(closeDate);
  let made = 0;
  let stoppedEarly = false;

  try {
    for (const s of todo) {
      if (Date.now() - started > CONFIG.MAX_RUNTIME_MS) {
        stoppedEarly = true;
        break;
      }
      exportOne_(ss, s, folder, closeDate);
      made++;
    }
  } finally {
    out.getRange(OUT_SUPPLIER_CELL).setValue(original);
  }

  const remain = todo.length - made;
  const msg = stoppedEarly
    ? `${made}개 생성. 실행 시간 제한으로 ${remain}개가 남았습니다.\n메뉴에서 다시 실행하면 이어서 진행합니다.`
    : `${made}개 공급사 파일을 만들었습니다.\n폴더: ${folder.getUrl()}` +
      (CONFIG.CREATE_DRAFTS ? '\n메일은 Gmail 임시보관함에서 확인 후 발송하세요.' : '');
  ui.alert(msg);
}

/** 발송용 탭 B3에 선택된 공급사 하나만 생성 (로그 무시하고 새로 만듦) */
function runSelected() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = String(ss.getSheetByName(TAB.OUT).getRange(OUT_SUPPLIER_CELL).getValue()).trim();
  if (!name) {
    SpreadsheetApp.getUi().alert('공급사 발송용 탭 B3에서 공급사를 먼저 선택하세요.');
    return;
  }
  const closeDate = getCloseDate_(ss);
  const info = getRankList_(ss).find(s => s.name === name) || { rank: '', name, amount: 0, sku: 0, qty: 0, manager: '', email: '' };
  const folder = getFolder_(closeDate);
  exportOne_(ss, info, folder, closeDate);
  SpreadsheetApp.getUi().alert(`${name} 파일을 만들었습니다.\n폴더: ${folder.getUrl()}`);
}

/** 이번 마감일 로그만 삭제 */
function resetLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const closeDate = getCloseDate_(ss);
  const ok = ui.alert(`${closeDate} 마감 로그를 지울까요?\n(이미 만든 파일과 메일 초안은 지워지지 않습니다)`, ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const log = getLogSheet_(ss);
  const last = log.getLastRow();
  if (last < 2) return;
  const rows = log.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (rows[i][0] === closeDate) log.deleteRow(i + 2);
  }
}

// ---------------------------------------------------------------------------

function exportOne_(ss, s, folder, closeDate) {
  const out = ss.getSheetByName(TAB.OUT);
  out.getRange(OUT_SUPPLIER_CELL).setValue(s.name);
  SpreadsheetApp.flush();

  const lastRow = Math.max(out.getLastRow(), OUT_HEADER_ROW + 1);
  const values = out.getRange(1, 1, lastRow, OUT_COLS).getValues();
  const firstData = values[OUT_HEADER_ROW][0];
  if (firstData === EMPTY_TEXT || firstData === '') {
    writeLog_(ss, [closeDate, s.rank, s.name, '', s.email, '', now_(ss), '재고 없음, 건너뜀']);
    return;
  }

  // 1) 새 파일에 발송용 탭 서식을 복사하고 값으로 덮어쓰기
  const fileName = `${closeDate} 마감 실재고_${s.name}`;
  const newSs = SpreadsheetApp.create(fileName);
  const sheet = out.copyTo(newSs).setName('재고 확인');
  newSs.deleteSheet(newSs.getSheets()[0]);
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearContent().clearDataValidations();
  sheet.getRange(1, 1, lastRow, OUT_COLS).setValues(values);

  // 2) 차이(K열)는 공급사가 J열을 채우면 계산되도록 수식으로
  const dataRows = lastRow - OUT_HEADER_ROW;
  sheet.getRange(OUT_HEADER_ROW + 1, 11, dataRows, 1)
    .setFormulaR1C1('=IF(RC10="","",RC10-RC7)');
  sheet.setActiveSelection('J' + (OUT_HEADER_ROW + 1));
  SpreadsheetApp.flush();

  const file = DriveApp.getFileById(newSs.getId());
  file.moveTo(folder);

  // 3) 메일 초안
  let draftNote = '';
  if (CONFIG.CREATE_DRAFTS) {
    if (s.email) {
      const xlsx = exportXlsx_(newSs.getId(), fileName);
      GmailApp.createDraft(s.email, mailSubject_(closeDate, s), mailBody_(ss, closeDate, s), {
        name: CONFIG.COMPANY,
        attachments: [xlsx],
      });
      draftNote = '초안 생성';
    } else {
      draftNote = '이메일 없음';
    }
  }

  writeLog_(ss, [closeDate, s.rank, s.name, newSs.getUrl(), s.email, draftNote, now_(ss), '']);
}

function exportXlsx_(fileId, name) {
  const url = `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`;
  const res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    throw new Error(`xlsx 변환 실패 (${res.getResponseCode()}): ${name}`);
  }
  return res.getBlob().setName(name + '.xlsx');
}

function mailSubject_(closeDate, s) {
  return `[${CONFIG.COMPANY}] ${closeDate} 마감 실재고 확인 요청 - ${s.name.replace(/\[.*\]$/, '')}`;
}

function mailBody_(ss, closeDate, s) {
  const due = new Date();
  due.setDate(due.getDate() + CONFIG.REPLY_DUE_DAYS);
  const dueText = Utilities.formatDate(due, ss.getSpreadsheetTimeZone(), 'M월 d일');
  const greet = s.manager ? `${s.manager}님` : '담당자님';
  const fmt = n => Number(n || 0).toLocaleString('ko-KR');
  return [
    `${greet} 안녕하세요, ${CONFIG.COMPANY}입니다.`,
    '',
    `연말 재고 정산에 앞서 ${closeDate} 마감 기준 귀사 위탁 상품의 실재고를 먼저 공유드립니다.`,
    '수불 대사 전에 참고용으로 드리는 수치이며, 확정 수치는 아닙니다.',
    '',
    `- SKU ${fmt(s.sku)}개 / 수량 ${fmt(s.qty)}EA / 재고금액 ${fmt(s.amount)}원`,
    '- 위치별(창고, 매장, 이동중, 불용) 수량은 첨부 파일에 있습니다.',
    '',
    `귀사 기준 수량과 차이가 있으면 첨부 파일의 '공급사 확인수량'과 '차이 사유' 칸에 기재해 ${dueText}까지 회신 부탁드립니다.`,
    '',
    '감사합니다.',
    CONFIG.COMPANY,
  ].join('\n');
}

// ---------------------------------------------------------------------------

function getCloseDate_(ss) {
  const v = ss.getSheetByName(TAB.SETTING).getRange('B3').getValue();
  if (!(v instanceof Date)) throw new Error('설정 탭 B3(재고 마감일)이 날짜가 아닙니다.');
  return Utilities.formatDate(v, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}

function getRankList_(ss) {
  const sh = ss.getSheetByName(TAB.RANK);
  const last = sh.getLastRow();
  if (last < RANK_FIRST_ROW) return [];
  const rows = sh.getRange(RANK_FIRST_ROW, 1, last - RANK_FIRST_ROW + 1, RANK_COL.EMAIL).getValues();
  return rows
    .filter(r => String(r[RANK_COL.NAME - 1]).trim() !== '')
    .map(r => ({
      rank: r[0],
      name: String(r[RANK_COL.NAME - 1]).trim(),
      amount: r[RANK_COL.AMOUNT - 1],
      sku: r[RANK_COL.SKU - 1],
      qty: r[RANK_COL.QTY - 1],
      manager: String(r[RANK_COL.MANAGER - 1] || '').trim(),
      email: String(r[RANK_COL.EMAIL - 1] || '').trim(),
    }));
}

function getFolder_(closeDate) {
  if (CONFIG.FOLDER_ID) return DriveApp.getFolderById(CONFIG.FOLDER_ID);
  const props = PropertiesService.getDocumentProperties();
  const key = 'folder_' + closeDate;
  const saved = props.getProperty(key);
  if (saved) {
    try {
      const f = DriveApp.getFolderById(saved);
      if (!f.isTrashed()) return f;
    } catch (e) { /* 폴더가 지워졌으면 새로 만듦 */ }
  }
  const folder = DriveApp.createFolder(`공급사 실재고_${closeDate} 마감`);
  props.setProperty(key, folder.getId());
  return folder;
}

function getLogSheet_(ss) {
  let log = ss.getSheetByName(TAB.LOG);
  if (!log) {
    log = ss.insertSheet(TAB.LOG, 4);
    log.getRange(1, 1, 1, LOG_HEADER.length).setValues([LOG_HEADER])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
    log.setFrozenRows(1);
    log.setColumnWidth(3, 260);
    log.setColumnWidth(4, 320);
    log.setColumnWidth(5, 220);
  }
  return log;
}

function getDoneSet_(ss, closeDate) {
  const log = getLogSheet_(ss);
  const last = log.getLastRow();
  const set = new Set();
  if (last < 2) return set;
  log.getRange(2, 1, last - 1, 4).getDisplayValues().forEach(r => {
    if (r[0] === closeDate && r[3]) set.add(r[2]);
  });
  return set;
}

function writeLog_(ss, row) {
  const log = getLogSheet_(ss);
  log.getRange(log.getLastRow() + 1, 1, 1, row.length)
    .setNumberFormats([row.map(() => '@')])
    .setValues([row.map(v => String(v))]);
}

function now_(ss) {
  return Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
}
