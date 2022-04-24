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

### vba
`
'プログラム0｜変数設定の指定
Option Explicit
'プログラム1｜プログラム開始
Sub SendMail1()
    'プログラム2｜シート設定
    Dim ws As Worksheet
    Set ws = Worksheets("Sheet1")
    'プログラム3｜Outlookアプリケーションを起動
    Dim outlookObj As Outlook.Application
    Set outlookObj = CreateObject("Outlook.Application")
    'プログラム4｜Outlookメールを作成
    Dim mymail As Outlook.MailItem
    Set mymail = outlookObj.CreateItem(olMailItem)
    'プログラム5｜メール情報を設定
    mymail.BodyFormat = 3        'リッチテキストに変更
    mymail.To = ws.Range("B2").Value   'To宛先
    mymail.CC = ws.Range("C2").Value   'cc宛先
    mymail.BCC = ws.Range("D2").Value  'bcc宛先
    mymail.Subject = ws.Range("E2").Value     '件名
    'プログラム6｜メール本文を設定
    Dim mailbody As String, credit As String
    mailbody = ws.Range("F2").Value
    credit = ws.Range("G2").Value
    mymail.Body = mailbody & vbCrLf & vbCrLf & credit
    'プログラム7｜メールにファイルを添付
    Dim attachedfile As String
    attachedfile = ThisWorkbook.Path & "\" & ws.Range("B9").Value
    If Not attachedfile = "" Then
        'mymail.Attachments.Add Source:=attachedfile
    End If
    'プログラム8｜メール表示
    mymail.Display     'メール表示(ここでは誤送信を防ぐために表示だけにして、メール送信はしない)
    'プログラム9｜メール保存
    'mymail.Save        '下書き保存
    'プログラム10｜メール送信
    mymail.Send
    'プログラム11｜オブジェクト解放
    Set outlookObj = Nothing
    Set mymail = Nothing
'プログラム12｜プログラム終了
End Sub
`