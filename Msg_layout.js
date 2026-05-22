function msg_layout(ml_value){
/*
メッセージレイアウトの更新

Args:
	ml_value(Array[Array[String]]): メッセージレイアウト設定

Returns:
	None
*/
  console.time('msg_layout');
  writeLog('', '[INFO, msg_layout] メッセージレイアウトの更新を開始');
  const output = getOutput();
  if (ml_value[0] === 'Landscape'){
    writeLog('', '[INFO, msg_layout] レイアウトモード: 横向き');
    output.hideColumns(43,2);
    if (ml_value[1] === 'Enabled') {
      writeLog('', '[INFO, msg_layout] テンプレートメッセージ: 有効');
      output.showRows(2,1)
    }else {
      writeLog('', '[INFO, msg_layout] テンプレートメッセージ: 無効');
      output.hideRows(2,1)
    }
    if (ml_value[2] === 'Enabled') {
      writeLog('', '[INFO, msg_layout] カスタムメッセージ: 有効');
      output.showRows(3,1)
    }else{
      writeLog('', '[INFO, msg_layout] カスタムメッセージ: 無効');
      output.hideRows(3,1)
    }
  }else if (ml_value[0] === 'Portrait'){
    writeLog('', '[INFO, msg_layout] レイアウトモード: 縦向き');
    output.hideRows(2,2);
    if (ml_value[1] === 'Enabled') {
      writeLog('', '[INFO, msg_layout] テンプレートメッセージ: 有効');
      output.showColumns(44,1);
    }else{
      writeLog('', '[INFO, msg_layout] テンプレートメッセージ: 無効');
      output.hideColumns(44,1);
    }
    if (ml_value[2] === 'Enabled') {
      writeLog('', '[INFO, msg_layout] カスタムメッセージ: 有効');
      output.showColumns(43,1);
    }else{
      writeLog('', '[INFO, msg_layout] カスタムメッセージ: 無効');
      output.hideColumns(43,1);
    }
  }
  writeToastToCell('メッセージレイアウトを更新が完了', '[INFO, msg_layout] ', 10);
  console.timeEnd('msg_layout');
}
