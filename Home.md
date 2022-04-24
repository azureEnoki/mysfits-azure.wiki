Welcome to the mysfits-azure wiki!

Temp snipet below...
`
function sendMail() {
  // From,From name,To,CC,BCC,件名,氏名,金額,Check
  const sheet = SpreadsheetApp.getActiveSheet();
  const lastRow = sheet.getLastRow();

  if(lastRow>500) return;

  for (let i = 1; i < lastRow; i++) {
    const fromAddress = sheet.getRange(i + 1, 1).getValue();  //From
    const fromName = sheet.getRange(i + 1, 2).getValue();     //From name
    const bcc = sheet.getRange(i + 1, 5).getValue();
    const options = { from: fromAddress, name: fromName , bcc: bcc };

    const mailAddress = sheet.getRange(i + 1, 3).getValue();  //To
    const subject = sheet.getRange(i + 1, 6).getValue();      //件名
    const name = sheet.getRange(i+1,7).getValue();            //氏名
    const amount = sheet.getRange(i+1,8).getDisplayValue();   //金額
    const body = 
`${name}さんのスケジュールはこちらです。

日程：2022年4月24日
金額：${amount}

https://assetstore.unity.com/packages/tools/terrain/digger-pro-realtime-terrain-digging-149753`;

    GmailApp.sendEmail(mailAddress, subject, body, options);
    sheet.getRange(i + 1, 9).setValue("✓");                 //送信チェックに入力
    Logger.log(`${i}件目送信完了しました`);
  }

  Logger.log("メールの送信が完了しました");
}
`