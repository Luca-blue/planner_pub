function writeToastToCell(message, title = '', duration = 3) {
/*
トースト通知を表示し、ログに記録する

Args:
	message(String): トースト通知に表示するメッセージ
	title(String): トースト通知のタイトル
	duration(number): トースト通知の表示時間（秒）

Returns:
	None
*/
  if(generalConfig.log === 'Disabled') return;
  // トースト通知を表示
  activeSpreadsheet.toast(message, title, duration);
  if(generalConfig.log === 'Toast')return;
  // タイムスタンプ付きメッセージを作成
  const timestamp = new Date().toLocaleTimeString('ja-JP');
  // セッティングのログ欄に書き込み
  writeSettingLog(timestamp, message, title);
  // ログのシートに書き込み
  writeLog(timestamp, title + message);
}



function writeSettingLog(timestamp, message, title){
/*
Settingsシートのログ欄にメッセージを記録し、リッチテキスト形式で整形する

Args:
	timestamp(String): タイムスタンプ
	message(String): ログに記録するメッセージ
	title(String): ログのタイトル

Returns:
	None
*/
  const Settings = getSettings();
  const fullMessage = `[${timestamp}] ${title ? title + '\n' : ''}${message}`;
  // 一度に範囲を読み書きして呼び出し回数を削減
  const range = Settings.getRange('O6:O8');
  const values = range.getValues().flat();
  // O6 -> O8
  if (values[0]) values[2] = values[0];
  // 新しいメッセージをO6に
  values[0] = fullMessage;
  // まとめて書き戻す（2次元配列に戻す）
  range.setValues(values.map(v => [v]));


  /* 高速化のため不使用

  // タイムスタンプと題名を太字にする（簡潔版）
  const timestampText = `[${timestamp}] `;
  const prefixLength = timestampText.length + (title ? title.length + 1 : 0); // +1 は題名後の改行を含める場合
  const finalRich = SpreadsheetApp.newRichTextValue()
    .setText(fullMessage)
    .setTextStyle(0, prefixLength, SpreadsheetApp.newTextStyle().setBold(true).build())
    .build();
  // O3 のリッチテキストだけ個別にセット
  Settings.getRange('O6').setRichTextValue(finalRich);

  */
}



function writeLog(times, message){
/*
Logsシートにログエントリを追加する

Args:
	times(String): タイムスタンプ
	message(String): ログに記録するメッセージ

Returns:
	None
*/
  if (generalConfig.log !== 'All') return;  
  let timestamp = times;
  if(timestamp === null || timestamp === '') timestamp = new Date().toLocaleTimeString('ja-JP');
  const Logs = getLogs();
  // 改行が複数あっても全て置換（CRLF/CR/LF 対応）
  const msg = String(message).replace(/\r\n|\r|\n/g, ' / ');
  Logs.insertRowsBefore(3,1);
  Logs.getRange(3, 2, 1, 3).setValues([[timestamp, executionId, msg]]);
}
