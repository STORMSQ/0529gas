```javascript
function sendLineMessage(e) {
  // 1. 設定 LINE Messaging API 的憑證 (請學生填入講師發放的測試資訊)
  var channelToken = "輸入自己的token"; 
  var userId = "輸入自己的id"; 

  // 2. 取得剛寫入資料的範圍與列數 (與寄信教學的概念相同)
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = e.range; // 取得剛被表單編輯的範圍
  var row = range.getRow(); // 取得新進資料所在的列數

  // 3. 讀取試算表中的申請人(B欄)與事由(C欄)
  var name = sheet.getRange(row, 2).getValue();
  var email= sheet.getRange(row, 3).getValue();
  var phone= sheet.getRange(row, 4).getValue();

  // 4. 組合要發送到 LINE 的訊息內容
  var messageText = "【系統自動通知】\n" +
                    "收到一筆新報名：\n" +
                    "申請人：" + name + "\n" +
                    "Email：" + email + "\n" +
                    "電話：" + phone ;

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

