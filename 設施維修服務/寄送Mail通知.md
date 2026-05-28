```javascript
function sendFormSubmitEmail(e) {
  // 1. 設定收件者信箱與信件主旨
  // 請學生將此處替換為自己或負責人的有效信箱
  var emailAddress = "lws91826@yahoo.com.tw"; 
  var subject = "【自動通知】收到一筆新的報修/請假申請";

  // 2. 利用事件物件 e 取得剛寫入資料的範圍與列數
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = e.range; // 取得剛被表單編輯的範圍
  var row = range.getRow(); // 取得新進資料所在的列數

  // 3. 讀取特定格子的數值 (假設試算表 B 欄是姓名，C 欄是事由)
  var name = sheet.getRange(row, 3).getValue();
  var reason = sheet.getRange(row, 4).getValue();

  // 4. 組合信件內容
  var message = "系統收到一筆新申請：\n" +
                "申請人：" + name + "\n" +
                "事由：" + reason + "\n" +
                "請盡速至試算表確認！";

  // 5. 使用 MailApp 發送 Email
  MailApp.sendEmail(emailAddress, subject, message);
}
```

