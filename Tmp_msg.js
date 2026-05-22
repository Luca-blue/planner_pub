function tmp_msg(values = 0){
/*
テンプレートメッセージを挿入する

Args:
	values(Arr[strings]): [[checkBox_value1, tmp_msg1],[checkBox_value2, tmp_msg2], .........] を想定

Returns:
	None
*/
  console.time('tmp_msg');
  writeLog('', '[INFO, tmp_msg] テンプレートメッセージの処理を開始');
  const json_output_sheet = props.getProperty('sheet_cache');
  const output_sheet_data = JSON.parse(json_output_sheet);
  let target_row_width = 0;
  for(let calcNum = 2; calcNum <= 42; calcNum++){
    const column_state = parseFloat(output_sheet_data["column_display_data"][calcNum]);
    const width = parseFloat(output_sheet_data["width_data"][calcNum]);
    target_row_width += column_state * width;
  }
  writeLog('', `[INFO, tmp_msg] キャッシュよりセルの合計幅を計算 - ${target_row_width}px`);

  // 固定30行を取得
  let toast = 0;
  if(values === 0){
    const Tmp_msg = getTmpMsg();
    values = Tmp_msg.getRange(3, 2, 30, 2).getValues();
    toast = 1;
  }
    
  const msgArray = [];
  for(let i = 0; i < values.length; i++){
    const C_value = values[i][1];
    if (C_value === "" || C_value === null) break;
    if (boolean(values[i][0]) === true) {
      msgArray.push(C_value);
    }
  }
  
  if(msgArray.length === 0) {
    writeLog('', '[ERROR, tmp_msg] 処理を中止: 全てのテンプレートメッセージが無効');
    console.timeEnd('tmp_msg');
    return;
  }
  
  writeLog('', `[INFO, tmp_msg] ${msgArray.length}個のテンプレートメッセージが有効`);
  const output = getOutput();
  const wrappedText = msgArray.map(x => wrapTextWithIndent(x, target_row_width)).join('\n');
  const rawText = msgArray.join('\n');
  
  output.getRange('B2').setValue(wrappedText);
  output.getRange('AR4').setValue(rawText);
  if(toast === 0) writeToastToCell('テンプレートメッセージの挿入を完了', '[INFO, tmp_msg] ', 10);
  if(toast === 1) writeToastToCell('列の幅に合わせてテンプレートメッセージの折り返し位置を更新', '[INFO, tmp_msg] ', 10);
  console.timeEnd('tmp_msg');
}



function wrapTextWithIndent(text, cellWidth, indent = '　') {
/*
列の幅に合わせてテキストを折り返す

Args:
	text(string): 折り返すテキスト
	cellWidth(number): セルの幅（ピクセル）
	indent(string): インデント文字（デフォルト: 全角スペース）

Returns:
	wrappedText(string): 折り返されたテキスト
*/
  console.time('wrapTextWithIndent');
  const charWidth = 15.5; // 全角文字の幅（ピクセル）
  const maxLength = Math.floor(cellWidth / charWidth);
  if (text.length <= maxLength) {
    console.timeEnd('wrapTextWithIndent');
    return text;
  }
  let result = '';
  let currentLine = '';
  for (let i = 0; i < text.length; i++) {
    currentLine += text[i];
    if (currentLine.length >= maxLength) {
      // 区切りの良い位置を探す
      let breakPoint = findBreakPoint(currentLine);
      if (breakPoint > 0) {
        result += (result ? '\n' + indent : '') + currentLine.substring(0, breakPoint);
        currentLine = currentLine.substring(breakPoint);
      } else {
        result += (result ? '\n' + indent : '') + currentLine;
        currentLine = '';
      }
    }
  }
  if (currentLine) {
    result += (result ? '\n' + indent : '') + currentLine;
  }
  console.timeEnd('wrapTextWithIndent');
  return result;
}



function findBreakPoint(line) {
/*
区切りの良い位置を見つける

Args:
	line(string): 検索対象のテキスト行

Returns:
	breakPoint(number): 改行すべき位置（見つからない場合は-1）
*/
  console.time('findBreakPoint');
  // 後ろから区切り文字を探す
  const breakChars = ['、', '。', '，', '．', 'が', 'を', 'に', 'で', 'と', 'の', 'は', 'も', 'や', 'から', 'まで', 'させて', ' ', '　'];
  
  for (let i = line.length - 1; i >= Math.floor(line.length * 0.8); i--) {
    for (let breakChar of breakChars) {
      if (line.substring(i - breakChar.length + 1, i + 1) === breakChar) {
        console.timeEnd('findBreakPoint');
        return i + 1; // 区切り文字の直後で改行
      }
    }
  }
  console.timeEnd('findBreakPoint');
  return -1; // 見つからなければ強制改行
}
