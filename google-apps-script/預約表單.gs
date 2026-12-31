/**
 * 中山附醫職業衛生護理中心｜網站線上預約表單
 * 收到預約時：1) 寫入這份試算表的「預約紀錄」工作表  2) 寄通知信到中心信箱
 */
const SHEET_ID = '（預約紀錄試算表 ID，見 Apps Script 專案）';
const TO = 'cshohn@csh.org.tw';
const SHEET_NAME = '預約紀錄';
const FIELDS = ['姓名', '公司名稱', '聯絡電話', '方便聯絡時段', '員工人數', '需求項目', '需求說明'];

function doPost(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.website) return json_({ ok: true });            // 擋機器人：隱藏欄位有值就略過
    if (!p['姓名'] || !p['聯絡電話']) return json_({ ok: false, error: '缺少必填欄位' });

    const clean = v => {                                     // 限長度、防試算表公式注入
      let s = String(v || '').slice(0, 1000).trim();
      if (/^[=+\-@]/.test(s)) s = "'" + s;
      return s;
    };
    const values = FIELDS.map(f => clean(p[f]));

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(['送出時間'].concat(FIELDS).concat(['處理狀態']));
      sh.setFrozenRows(1);
      sh.getRange('B:I').setNumberFormat('@');             // 純文字，電話開頭的 0 才不會不見
    }
    sh.appendRow([new Date()].concat(values).concat(['待聯繫']));

    const body = FIELDS.map((f, i) => f + '：' + values[i]).join('\n')
      + '\n\n預約紀錄試算表：' + ss.getUrl()
      + '\n（本信由中心網站預約表單自動寄出）';
    MailApp.sendEmail({
      to: TO,
      subject: '【網站線上預約】' + (values[1] || values[0]) + '－' + values[5],
      body: body
    });
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
