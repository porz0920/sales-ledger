// ===== 설정 =====
// 앱 접속 비밀번호. 아래 따옴표 안을 원하는 비밀번호로 바꾼 뒤 저장하고 "새 버전"으로 배포하세요.
// 앱의 ⚙️ 설정 화면에서 같은 비밀번호를 한 번 입력하면 됩니다.
const API_KEY = '여기에_비밀번호_입력';

const SHEET_LOTS = '재고목록';
const SHEET_SALES = '판매내역';
const SHEET_META = '_메타';

function getOrCreateSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let lotSheet = ss.getSheetByName(SHEET_LOTS);
  if (!lotSheet) {
    lotSheet = ss.insertSheet(SHEET_LOTS);
    lotSheet.appendRow(['ID', '매입일', '품목명', '메모', '개당원가', '총입고수량', '남은개수']);
    lotSheet.setFrozenRows(1);
  }

  let saleSheet = ss.getSheetByName(SHEET_SALES);
  if (!saleSheet) {
    saleSheet = ss.insertSheet(SHEET_SALES);
    saleSheet.appendRow([
      'ID', '판매유형', '재고ID', '판매일', '품목명', '상품메모',
      '개당원가', '개당판매가', '수량', '택배비', '수수료', '거래메모',
      '택배여부', '구매자', '수령인', '배송지주소', '송장번호'
    ]);
    saleSheet.setFrozenRows(1);
  }

  let metaSheet = ss.getSheetByName(SHEET_META);
  if (!metaSheet) {
    metaSheet = ss.insertSheet(SHEET_META);
    metaSheet.getRange('A1:B1').setValues([['updatedAt', 0]]);
  }

  return { lotSheet, saleSheet, metaSheet };
}

function fmtDateVal_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function readLedgerData_() {
  const { lotSheet, saleSheet, metaSheet } = getOrCreateSheets_();

  const lotData = lotSheet.getDataRange().getValues();
  const lots = [];
  for (let i = 1; i < lotData.length; i++) {
    const r = lotData[i];
    if (!r[0] && !r[2]) continue;
    lots.push({
      id: String(r[0] || ''),
      date: fmtDateVal_(r[1]),
      name: String(r[2] || ''),
      memo: String(r[3] || ''),
      unitCost: Number(r[4]) || 0,
      initialQty: Number(r[5]) || 0,
      remainQty: Number(r[6]) || 0
    });
  }

  const saleData = saleSheet.getDataRange().getValues();
  const sales = [];
  for (let i = 1; i < saleData.length; i++) {
    const r = saleData[i];
    if (!r[0] && !r[4]) continue;
    const isParcel = String(r[12]).toUpperCase() === 'TRUE' || r[12] === true || r[12] === '택배거래';
    sales.push({
      id: String(r[0] || ''),
      saleType: String(r[1] || (r[2] ? 'stock' : 'direct')),
      lotId: r[2] ? String(r[2]) : null,
      date: fmtDateVal_(r[3]),
      itemName: String(r[4] || ''),
      itemMemo: String(r[5] || ''),
      unitCost: Number(r[6]) || 0,
      salePrice: Number(r[7]) || 0,
      qty: Number(r[8]) || 0,
      shippingFee: Number(r[9]) || 0,
      platformFee: Number(r[10]) || 0,
      memo: String(r[11]) || '',
      isShipping: isParcel,
      buyerName: String(r[13] || ''),
      shipName: String(r[14] || ''),
      shipAddress: String(r[15] || ''),
      shipTracking: String(r[16] || '')
    });
  }

  const updatedAt = Number(metaSheet.getRange('B1').getValue()) || 0;
  return { status: 'ok', updatedAt, lots, sales };
}

function writeLedgerData_(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const { lotSheet, saleSheet, metaSheet } = getOrCreateSheets_();

    // 덮어쓰기 방지: 이 기기가 마지막으로 받은 시트 버전(baseVersion)과
    // 지금 시트 버전이 다르면, 다른 기기에서 먼저 저장한 것이므로 거절합니다.
    const currentVersion = Number(metaSheet.getRange('B1').getValue()) || 0;
    const baseVersion = Number(payload.baseVersion) || 0;
    if (!payload.force && currentVersion && baseVersion !== currentVersion) {
      return { status: 'conflict', updatedAt: currentVersion };
    }

    const lots = Array.isArray(payload.lots) ? payload.lots : [];
    const sales = Array.isArray(payload.sales) ? payload.sales : [];
    const updatedAt = Math.max(Date.now(), currentVersion + 1);

    lotSheet.clearContents();
    const lotRows = [['ID', '매입일', '품목명', '메모', '개당원가', '총입고수량', '남은개수']];
    lots.forEach(l => {
      lotRows.push([
        String(l.id || ''),
        String(l.date || ''),
        String(l.name || ''),
        String(l.memo || ''),
        Number(l.unitCost) || 0,
        Number(l.initialQty) || 0,
        Number(l.remainQty) || 0
      ]);
    });
    lotSheet.getRange(1, 1, lotRows.length, 7).setValues(lotRows);
    if (lotRows.length > 1) {
      lotSheet.getRange(2, 2, lotRows.length - 1, 1).setNumberFormat('@');
    }

    saleSheet.clearContents();
    const saleRows = [[
      'ID', '판매유형', '재고ID', '판매일', '품목명', '상품메모',
      '개당원가', '개당판매가', '수량', '택배비', '수수료', '거래메모',
      '택배여부', '구매자', '수령인', '배송지주소', '송장번호'
    ]];
    sales.forEach(s => {
      saleRows.push([
        String(s.id || ''),
        String(s.saleType || (s.lotId ? 'stock' : 'direct')),
        String(s.lotId || ''),
        String(s.date || ''),
        String(s.itemName || ''),
        String(s.itemMemo || ''),
        Number(s.unitCost) || 0,
        Number(s.salePrice) || 0,
        Number(s.qty) || 0,
        Number(s.shippingFee) || 0,
        Number(s.platformFee) || 0,
        String(s.memo || ''),
        Boolean(s.isShipping),
        String(s.buyerName || ''),
        String(s.shipName || ''),
        String(s.shipAddress || ''),
        String(s.shipTracking || '')
      ]);
    });
    saleSheet.getRange(1, 1, saleRows.length, 17).setValues(saleRows);
    if (saleRows.length > 1) {
      saleSheet.getRange(2, 4, saleRows.length - 1, 1).setNumberFormat('@');
    }

    metaSheet.getRange('A1:B1').setValues([['updatedAt', updatedAt]]);
    return { status: 'ok', updatedAt };
  } finally {
    lock.releaseLock();
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkKey_(key) {
  return API_KEY && API_KEY !== '여기에_비밀번호_입력' && String(key || '') === API_KEY;
}

// 데이터 읽기: GET .../exec?action=read&key=비밀번호
// (화면은 GitHub Pages에서 열리므로 여기서는 데이터만 돌려줍니다 → 구글 배너 없음)
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action !== 'read') {
    return jsonOut_({ status: 'ok', message: '스마트 매출장부 데이터 서버입니다.' });
  }
  if (!checkKey_(p.key)) return jsonOut_({ status: 'error', code: 'auth', message: '비밀번호가 맞지 않습니다.' });
  try {
    return jsonOut_(readLedgerData_());
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.toString() });
  }
}

// 데이터 저장: POST .../exec  (본문 JSON에 key, baseVersion 포함)
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!checkKey_(body.key)) return jsonOut_({ status: 'error', code: 'auth', message: '비밀번호가 맞지 않습니다.' });
    return jsonOut_(writeLedgerData_(body));
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.toString() });
  }
}
