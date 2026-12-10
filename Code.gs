const SHEET_NAME = 'Orders';
function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(['접수시각','박스금액','수량','최애 캐릭터','차애 캐릭터','제외 희망','요청사항','인스타그램','성함/입금자명','연락처','우편번호','주소','상세주소','배송요청','공지확인','개인정보동의']);
  sheet.appendRow([new Date(),data.boxPrice,data.quantity,data.favorite,data.second,data.exclude,data.request,data.instagram,data.customer,data.phone,data.postcode,data.address,data.addressDetail,data.deliveryMemo,data.noticeAgree,data.privacyAgree]);
  return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
}