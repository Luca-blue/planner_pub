function getOutput() {
/*
Outputシートを取得する。Outputシートは削除・再作成されるため、毎回この関数で取得する必要がある

Args:
	None

Returns:
	output(object-sheet): Outputという名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.OUTPUT);
}



function getSettings() {
/*
Settingsシートを取得する。Settingsシートは複数ファイルから参照されるため、この関数で統一して取得する

Args:
    None

Returns:
    settings(object-sheet): Settingsという名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.SETTINGS);
}



function getList1() {
/*
List1シートを取得する。Settingsシートは複数ファイルから参照されるため、この関数で統一して取得する

Args:
    None

Returns:
    settings(object-sheet): List1という名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.LIST1);
}



function getList2() {
/*
List2シートを取得する。Settingsシートは複数ファイルから参照されるため、この関数で統一して取得する

Args:
    None

Returns:
    settings(object-sheet): List2という名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.LIST2);
}



function getLogs() {
/*
Logsシートを取得する

Args:
  None

Returns:
  logs(object-sheet): Logsという名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.LOGS);
}



function getTmpMsg() {
/*
Tmp_msgシートを取得する

Args:
  None

Returns:
  tmpMsg(object-sheet): Tmp_msgという名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.TMP_MSG);
}



function getVQ() {
/*
VQシートを取得する

Args:
  None

Returns:
  vq(object-sheet): VQという名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.VQ);
}



function getVQSettings() {
/*
VQ_Settingsシートを取得する

Args:
  None

Returns:
  vqSettings(object-sheet): VQ_Settingsという名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.VQ_SETTINGS);
}



function getGFGen() {
/*
GF-Genシートを取得する

Args:
  None

Returns:
  gfGen(object-sheet): GF-Genという名前のシート
*/
  return activeSpreadsheet.getSheetByName(SHEET_NAMES.GF_GEN);
}



function p_path(dirPath) {
/*
指定したパスのフォルダを取得する関数

Args:
  dirPath(string) : パス(ex. xxx/yyy/zzzzz)

Returns:
  folders(object-folder) : パスで指定されたディレクトリのフォルダオブジェクト
*/
  writeLog('', `[INFO, p_path] パスの解析を開始 - パス: ${dirPath}`);
  const pathArray = (dirPath || '').split('/').filter(Boolean);
  if (pathArray.length === 0) {
    writeToastToCell('パスが未定義', '[ERROR, p_path] ', 10);
    return null;
  }
  writeLog('', `[INFO, p_path] パスを${pathArray.length}個の要素に分解`);

  let folders = DriveApp.getRootFolder();

  for (let i = 0; i < pathArray.length; i++){
    const dirName = pathArray[i];
    const parentName = folders.getName();

    // 同名フォルダ群（イテレーター）を取得
    const it = folders.getFoldersByName(dirName); // オブジェクト: FolderIterator
    if (!it.hasNext()) {
      writeToastToCell( `不明なディレクトリ - ディレクトリ名: ${dirName}, 親ディレクトリ: ${parentName}`, '[ERROR, p_path] ', 10);
      return null;
    }

    // 1件取得して次へ進む
    const nextFolder = it.next(); // オブジェクト: Folder
    const hasDup = it.hasNext();  // 残りがあれば重複
    if (hasDup) {
      writeToastToCell( `同名ディレクトリが重複して存在 - ディレクトリ名: ${dirName}, 親ディレクトリ: ${parentName} (先頭を使用)`, '[WARN, p_path] ', 10);
    }
    folders = nextFolder;
  }

  writeLog('', `[INFO, p_path] フォルダの取得に成功しました - 最終フォルダ名: ${folders.getName()}`);
  return folders; // 最終到達フォルダ
}



function coolDown1(delayMs) {
/*
クールダウン関数1
引数の時間内で行われた最後の処理のみtrue

Args:
  delayMs(int): クールタイム(1000ms = 1s)

Returns:
  boolean: クールタイム中 → false, クールタイム終了後 → true
*/
  const now = new Date().getTime().toString();
  props.setProperty('last_edit_time1', now);
  Utilities.sleep(delayMs);
  const props_edit_time = props.getProperty('last_edit_time1');
  if(props_edit_time === now) {
    return true;
  }
  else {
    writeLog("", `[INFO, coolDown1] 処理をスキップ(クールダウン1): ${delayMs}ms`)
    return false;
  }
}
function coolDown2(delayMs){
/*
クールダウン関数2
引数の時間内で行われた最後の処理のみtrue

Args:
  delayMs(int): クールタイム(1000ms = 1s)

Returns:
  boolean: クールタイム中 → false, クールタイム終了後 → true
*/
  const now = new Date().getTime().toString();
  props.setProperty('last_edit_time2', now);
  Utilities.sleep(delayMs);
  const props_edit_time = props.getProperty('last_edit_time2');
  if(props_edit_time === now) {
    return true;
  }
  else {
    writeLog("", `[INFO, coolDown2] 処理をスキップ(クールダウン2): ${delayMs}ms`)
    return false;
  }
}



function boolean(val) {
/*
指定された引数をブール値に変換する関数

Args:
  val(string, boolean)

Returns:
  boolean
*/
  const true_array = [
    true,
    'TRUE',
    'Enabled',
    'Landscape'
  ];
  const false_array = [
    false,
    'FALSE',
    'Disabled',
    'Portrait'
  ];
  
  if (true_array.includes(val)) return true;
  if (false_array.includes(val)) return false;
  else {
    writeLog("", `[WARN, boolean] "boolean"関数への規定値以外の入力(${val})を検知`);
    return val;
  }
}



function isCheckboxChecked(value) {
/*
チェックボックス値を正規化する

Args:
  value(any)

Returns:
  boolean: チェック済みならtrue
*/
  return value === true || value === 'true' || value === 'TRUE';
}



function check_cell(startColumn,startRow,endColumn,endRow) {
/*
指定された範囲のセル番号(ex:A2)を配列化する関数

Args:
  startColumn(int): 開始列
  startRow(int): 開始行
  endColumn(int): 終了列
  endRow(int): 終了行

Returns:
  target_cell(List[string]): セル番号の配列(ex. ["A2", "A3", "B2", "B3", "C2", "C3"])
*/
  const target_cell = [];
  for(let i = startRow; i <= endRow; i++){
    for(let j = startColumn; j <= endColumn; j++){
      // alphabet配列は0始まりのため-1する
      if (j > 0 && j <= alphabet.length) {
        target_cell.push(alphabet[j-1]+i);
      }
    }
  }
  return target_cell;
}



function deleteSheet_by_name(delete_sheet_name){
/*
指定されたシート名のシートを削除する関数
allow_sheet_name 配列にある名前のみ削除を許可

Args:
  delete_sheet_name(string): 削除するシート名

Returns:
  None: 指定されたシートの削除のみ行う
*/
  writeLog('', `[INFO, deleteSheet_by_name] シートの削除を開始 - 対象シート: ${delete_sheet_name}`);
  if(!delete_sheet_name) return;
  const del_sheet = activeSpreadsheet.getSheetByName(delete_sheet_name);
  if(!del_sheet) {
    writeToastToCell(`シートの削除に失敗: 不明なシート - シート名: ${delete_sheet_name}`, '[WARN, deleteSheet_by_name] ', 10);
    return;
  }
  // 注意: allow_sheet_name 配列にある名前のみ削除を許可
  const allow_sheet_name = ['Output'];
  if(!allow_sheet_name.includes(delete_sheet_name)){
    writeLog('', );
    writeToastToCell(`処理を中止: 許可リストに存在しないシート - シート名: ${delete_sheet_name}`, '[ERROR, deleteSheet_by_name] ', 10);
    return error;
  }
  else if(allow_sheet_name.includes(delete_sheet_name)){
    try {
    activeSpreadsheet.deleteSheet(del_sheet);
    writeToastToCell(`シート"${delete_sheet_name}"を削除`, '[INFO, deleteSheet_by_name] ', 10);
    } catch (e) {
    writeLog(`[ERROR, deleteSheet_by_name] 処理を中止: シートの削除に失敗 - ${e.message}`);
    return error;
    }
  }
}



function copySheet_by_name(copy_sheet_name,new_sheet_name){
/*
指定されたシート名のシートをコピーする関数

Args:
  copt_sheet_name(string): コピーするシート名
  new_sheer_name(strings): 設定するシート名

Returns:
  None: 指定されたシートのコピーのみ行う
*/
  writeLog('', `[INFO, copySheet_by_name] シートのコピーを開始します - コピー元: ${copy_sheet_name}, コピー先: ${new_sheet_name}`);
  if(!copy_sheet_name || !new_sheet_name) return;
  const copy_sheet = activeSpreadsheet.getSheetByName(copy_sheet_name);
  if(!copy_sheet) {
    writeLog('', );
    writeToastToCell(`不明なコピー元シート - シート名: ${copy_sheet_name}`, '[ERROR, copySheet_by_name] ', 10);
    return;
  }
  const copied = copy_sheet.copyTo(activeSpreadsheet);
  // 名前衝突対策
  try {
    copied.setName(new_sheet_name);
    writeLog('', `[INFO, copySheet_by_name] シート名を設定 - シート名: ${new_sheet_name}`);
  } catch (e) {
    const safeName = new_sheet_name + '_' + Date.now();
    copied.setName(safeName);
    writeLog('', `[WARN, copySheet_by_name] 代替名を使用 要因:シート名の衝突 - 代替名: ${safeName}, エラー: ${e.message}`);
  }
  // タブを先頭（左端）に移動する
    try {
      activeSpreadsheet.setActiveSheet(copied);
      activeSpreadsheet.moveActiveSheet(1);
      writeLog('', '[INFO, copySheet_by_name] コピーしたシートを先頭に移動');
    } catch (e) {
      writeToastToCell(`処理を中止: タブの移動に失敗 - エラー: ${e.message}`, '[ERROR, copySheet_by_name] ', 10);
    }
}



function isRowHidden(rowNumber, sheet = "") {
/*
行が非表示がチェックする関数

Args:
  rowNumber(int): 非表示か確認する行番号
  sheet(object-sheet): 対象シート存在しない場合はoutputシートを自動取得

Returns:
  boolean: 非表示 → true, 表示 → false
*/
  if(sheet === "") sheet = getOutput();
  return sheet.isRowHiddenByUser(rowNumber);
}



function isColumnHidden(columnNumber, sheet = "") {
/*
列が非表示がチェックする関数

Args:
  columnNumber(int): 非表示か確認する列番号
  sheet(object-sheet): 対象シート存在しない場合はoutputシートを自動取得

Returns:
  boolean: 非表示 → true, 表示 → false
*/
  if(sheet === "") sheet = getOutput();
  return sheet.isColumnHiddenByUser(columnNumber);
}


