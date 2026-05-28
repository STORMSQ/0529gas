```javascript
function doGet() {
  var template =  HtmlService.createHtmlOutputFromFile('新書抽獎畫面');
  return template;

}

function getSerialNumber()
{
  //var spreadsheetId = '1E-XsApa5XqfK9Lra7mMppd4mTJGgR7RLnyyadgJeUUI';
  //var sheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName('form-reply');
  var sheet = SpreadsheetApp.getActiveSheet();
  var data = sheet.getDataRange().getValues();
  var unselectedData = data.filter(function(row) {
    return !row[3];  // 第四列是"是否已抽獎"列，如果值为false，則選取
  });

  if (unselectedData.length > 0) {
    var selectedRow = unselectedData[Math.floor(Math.random() * unselectedData.length)];
    var serialNumber = selectedRow[2];
    var name = selectedRow[1];


    // 更新“是否已抽獎”列的值为true
    var index = data.findIndex(row => row[1] === name && row[2] === serialNumber);
    sheet.getRange(index + 1, 4).setValue(true);
    SpreadsheetApp.flush()
    // 返回姓名和電話號碼
    return [name, String(serialNumber).padStart(3,'0')];
  }
  return null;

}


function sendLineMessage(e) {
  // 1. 設定 LINE Messaging API 的憑證 
  var channelToken = "p5c0/u0L5WePnYSaO9w8tsne7Zn/4S4mtmbEtUoGXTkY7NHh0uMqVEGYQO6EWhRgDcukLEq2AAYhBAO7OKJAMU+D2vcKHjm5mvQZfk4e/PWrNSFdukunaLmzHEDSOoE7Rf0BTnTGR8DDnrzn09kZEgdB04t89/1O/w1cDnyilFU="; 
  var userId = "U24bb14e907e64aab8c3043b6191f8757"; 



  // 2. 取得剛寫入資料的範圍與列數 (與寄信教學的概念相同)
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = e.range; // 取得剛被表單編輯的範圍
  var row = range.getRow(); // 取得新進資料所在的列數

  sheet.getRange(row,4).setValue(false)

  // 3. 讀取試算表中的申請人(B欄)與事由(C欄)
  var name = sheet.getRange(row, 2).getValue();
  var phone = sheet.getRange(row, 3).getValue();

  // 4. 組合要發送到 LINE 的訊息內容
  var messageText = "【系統自動通知】\n" +
                    "收到一筆新的通知：\n" +
                    "申請人：" + name + "\n" +
                    "手機號碼：" + phone;

  // 5. 設定 UrlFetchApp 的 API 請求內容 (此段為外部知識)
  var url = "https://api.line.me/v2/bot/message/push";
  var options = {
    "method": "post",
    "headers": {
      "Content-Type": "application/json",
      "Authorization": "Bearer " + channelToken
    },
    "payload": JSON.stringify({
      "to": userId,
      "messages": [{
        "type": "text",
        "text": messageText
      }]
    })
  };

  // 6. 使用 UrlFetchApp 串接外部 API 發送訊息
  UrlFetchApp.fetch(url, options);
}
```

