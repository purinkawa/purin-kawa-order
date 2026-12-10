const ORDER_SHEET = 'Orders';
const SETTLEMENT_SHEET = 'Settlements';
const SHIPPING_FEE = 4000;

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) || 'settlement';
  if (page === 'admin') return HtmlService.createHtmlOutputFromFile('Admin').setTitle('Purin Kawa Admin');
  if (page === 'settlement') return HtmlService.createHtmlOutputFromFile('Settlement').setTitle('Purin Kawa Settlement');
  return HtmlService.createHtmlOutput('Purin Kawa');
}

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sheet = getSheet_(ORDER_SHEET, ['접수시각','박스금액','수량','최애 캐릭터','차애 캐릭터','요청사항','인스타그램','공지확인','개인정보동의']);
    sheet.appendRow([new Date(), data.boxPrice || '', Number(data.quantity || 1), data.favorite || '', data.second || '', data.request || '', data.instagram || '', data.noticeAgree || '', data.privacyAgree || '']);
    return json_({ok:true});
  } catch (err) {
    return json_({ok:false, error:String(err)});
  }
}

function getAdminData(password) {
  requireAdmin_(password);
  const orders = rowsAsObjects_(getSheet_(ORDER_SHEET, ['접수시각','박스금액','수량','최애 캐릭터','차애 캐릭터','요청사항','인스타그램','공지확인','개인정보동의']));
  const settlements = rowsAsObjects_(getSheet_(SETTLEMENT_SHEET, ['생성시각','정산ID','토큰','인스타그램','주문자표시명','상품내역','상품금액','조정금액','배송비','최종금액','결제상태','안내사항']));
  return {orders:orders, settlements:settlements};
}

function saveSettlement(password, data) {
  requireAdmin_(password);
  if (!data || !String(data.instagram || '').trim()) throw new Error('인스타그램 ID를 입력해 주세요.');
  const sheet = getSheet_(SETTLEMENT_SHEET, ['생성시각','정산ID','토큰','인스타그램','주문자표시명','상품내역','상품금액','조정금액','배송비','최종금액','결제상태','안내사항']);
  const id = String(data.id || '').trim();
  const values = sheet.getDataRange().getValues();
  let row = -1;
  if (id) for (let i=1;i<values.length;i++) if (String(values[i][1]) === id) { row=i+1; break; }
  const token = row > 0 ? String(values[row-1][2]) : Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'');
  const itemAmount = Math.max(0, Math.round(Number(data.itemAmount || 0)));
  const adjustment = Math.round(Number(data.adjustment || 0));
  const total = Math.max(0, itemAmount + adjustment + SHIPPING_FEE);
  const record = [row > 0 ? values[row-1][0] : new Date(), row > 0 ? id : Utilities.getUuid(), token, String(data.instagram).trim(), String(data.customerName || '').trim(), String(data.items || '').trim(), itemAmount, adjustment, SHIPPING_FEE, total, String(data.status || '입금 전'), String(data.memo || '').trim()];
  if (row > 0) sheet.getRange(row,1,1,record.length).setValues([record]);
  else sheet.appendRow(record);
  return {ok:true, id:record[1], token:token, url:ScriptApp.getService().getUrl() + '?page=settlement&t=' + token, total:total};
}

function getSettlement(token) {
  token = String(token || '').trim();
  if (!/^[a-f0-9]{64}$/i.test(token)) return {ok:false};
  const sheet = getSheet_(SETTLEMENT_SHEET, ['생성시각','정산ID','토큰','인스타그램','주문자표시명','상품내역','상품금액','조정금액','배송비','최종금액','결제상태','안내사항']);
  const values = sheet.getDataRange().getValues();
  for (let i=1;i<values.length;i++) {
    if (String(values[i][2]) === token) {
      return {ok:true, customerName:values[i][4], instagram:values[i][3], items:values[i][5], itemAmount:values[i][6], adjustment:values[i][7], shipping:values[i][8], total:values[i][9], status:values[i][10], memo:values[i][11]};
    }
  }
  return {ok:false};
}

function requireAdmin_(password) {
  const saved = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!saved) throw new Error('관리자 비밀번호가 설정되지 않았습니다. Apps Script 스크립트 속성에 ADMIN_PASSWORD를 추가해 주세요.');
  if (String(password || '') !== saved) throw new Error('비밀번호가 올바르지 않습니다.');
}

function getSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('스프레드시트에 연결된 Apps Script인지 확인해 주세요.');
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) sheet.appendRow(headers);
  return sheet;
}

function rowsAsObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h,i) => obj[h] = row[i] instanceof Date ? Utilities.formatDate(row[i], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : row[i]);
    return obj;
  });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
