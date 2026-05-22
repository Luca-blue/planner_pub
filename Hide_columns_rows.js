function hideColumns(setting_value) {
/*
セッティングの情報をもとにOutputの列を非表示にする

Args:
	setting_value(Arr[boolean]): 指定された範囲のセッティングシートのセル情報が入っている配列 / 1次元配列のみ対応
	
Returns:
	None
*/
  console.time('hideColumns');
  writeLog('', '[INFO, hideColumns] 列の表示/非表示設定の適用を開始');
  const output = getOutput();
  const columnBlocks = COLUMN_BLOCKS_ALL;
  const blockNames = Object.keys(columnBlocks);
  const blockRanges = Object.values(columnBlocks);

  if(!locks.tryLock(10000)) {
    writeLog('', '[ERROR, hideColumns] ほかの処理が実行中のため中断');
    console.timeEnd('hideColumns');
    return;
  }
  try{
    const outputSheetCache = readOutputSheetCache_();
    for(let i = 0; i < blockRanges.length; i++){
      const shouldShow = setting_value[i];
      const startColumn = blockRanges[i][0];
      const columnCount = blockRanges[i][1];
      const isHidden = isColumnHidden(startColumn, output);

      if(shouldShow === true && isHidden){
        output.showColumns(startColumn, columnCount);
        writeColumnToggleToast_(blockNames[i], startColumn, columnCount, true, '[INFO, hideColumns] ');
        updateColumnDisplayCache_(outputSheetCache, startColumn, columnCount, true);
      }
      else if(shouldShow === false && !isHidden){
        output.hideColumns(startColumn, columnCount);
        writeColumnToggleToast_(blockNames[i], startColumn, columnCount, false, '[INFO, hideColumns] ');
        updateColumnDisplayCache_(outputSheetCache, startColumn, columnCount, false);
      }
    }
    persistOutputSheetCache_(outputSheetCache, '[INFO, hideColumns] 列の表示/非表示情報のキャッシュの更新を完了');
  }finally{
    locks.releaseLock();
  }
  console.timeEnd('hideColumns');
}



function hideRows(activeCell, checkBox_value) {
/*
セッティングの情報をもとにOutputの行を非表示にする

Args:
	activeCell(string): アクティブセルのアドレス
	checkBox_value(number): チェックボックスの値

Returns:
	None
*/
  console.time('hideRows');
  writeLog('', `[INFO, hideRows] 行の表示/非表示設定の適用を開始`);
  const output = getOutput();
  const settingsRowNumber = extractSettingsRowNumber_(activeCell);

  if(!locks.tryLock(10000)) {
    writeLog('', '[ERROR, hideRows] ほかの処理が実行中のため中断');
    console.timeEnd('hideRows');
    return;
  }

  try{
    const outputSheetCache = readOutputSheetCache_();
    const rowRange = resolveOutputRowRangeFromSettingsRow_(settingsRowNumber);
    if (!rowRange) {
      return;
    }
    const rowStart = rowRange[0];
    const rowCount = rowRange[1];

    if(checkBox_value === false){
      output.hideRows(rowStart, rowCount);
      writeRowsToggleToast_(rowStart, rowCount, false, '[INFO, hideRows] ');
      updateRowDisplayCache_(outputSheetCache, rowStart, rowCount, false);
    } else if(checkBox_value === true) {
      output.showRows(rowStart, rowCount);
      writeRowsToggleToast_(rowStart, rowCount, true, '[INFO, hideRows] ');
      updateRowDisplayCache_(outputSheetCache, rowStart, rowCount, true);
    }
    persistOutputSheetCache_(outputSheetCache, '[INFO, hideRows] 行の表示/非表示情報のキャッシュの更新を完了');
  }finally{
    locks.releaseLock();
  }
  console.timeEnd('hideRows');
}



function autoHideColumns(list1_data_array){
/*
リストをもとに空白の列を自動で閉じる関数

Args:
  list1_data_array(Arr[any]): リスト1の対象範囲内の値を取得した配列 / 1次元配列のみ対応

Retuens:
  None
*/
  console.time('autoHideColumns');
  writeLog('', '[INFO, autoHideColumns] List1をもとに空欄列の自動列表示/非表示処理を開始');
  const output = getOutput();
  const settings = getSettings();
  const columnBlocks = COLUMN_BLOCKS_MAIN;
  const blockNames = Object.keys(columnBlocks);
  const blockRanges = Object.values(columnBlocks);

  if(!locks.tryLock(10000)) {
    writeLog('', '[ERROR, autoHideColumns] ほかの処理が実行中のため中断');
    console.timeEnd('autoHideColumns');
    return;
  }

  try{
    const outputSheetCache = readOutputSheetCache_();

    for(let subject = 0; subject < blockRanges.length; subject++) {
      let shouldShow = false;
      for(let tarIdx = subject * 8; tarIdx < subject * 8 + 6; tarIdx++) {
        if(list1_data_array[tarIdx] !== "") {
          shouldShow = true;
          break;
        }
      }
      const startColumn = blockRanges[subject][0];
      const columnCount = blockRanges[subject][1];
      const isHidden = isColumnHidden(startColumn, output);
      if(shouldShow === true && isHidden) {
        output.showColumns(startColumn, columnCount);
        settings.getRange(resolveAutoHideSettingsCell_(subject)).setValue(true);
        writeToastToCell(`${blockNames[subject]}を表示にしました`, '[INFO, autoHideColumns] ', 10);
        updateColumnDisplayCache_(outputSheetCache, startColumn, columnCount, true);
      }
      else if(shouldShow === false && !isHidden) {
        output.hideColumns(startColumn, columnCount);
        settings.getRange(resolveAutoHideSettingsCell_(subject)).setValue(false);
        writeToastToCell(`${blockNames[subject]}を非表示にしました`, '[INFO, autoHideColumns] ', 10);
        updateColumnDisplayCache_(outputSheetCache, startColumn, columnCount, false);
      }
    }
    persistOutputSheetCache_(outputSheetCache, '[INFO, autoHideColumns] 列の表示/非表示情報のキャッシュの更新を完了');
  }finally{
    locks.releaseLock();
  }
  console.timeEnd('autoHideColumns');
}



function autoHideRows(list2_data_array) {
/*
List2に書き込まれていない場合、該当行を自動で閉じる

Args:
	list2_data_array(Arr[any]): リスト2の対象範囲内の値を取得した配列 / 1次元配列のみ対応

Returns:
	None
*/
  console.time('autoHideRows');
  writeLog('', '[INFO, list2] List2の自動行表示/非表示処理を開始');
  const output = getOutput();

  if(!locks.tryLock(10000)) {
    writeLog('', '[ERROR, autoHideRows] ほかの処理が実行中のため中断');
    console.timeEnd('autoHideRows');
    return;

  }
  try{
    const outputSheetCache = readOutputSheetCache_();
    for(let dateR = 0; dateR < 6; dateR++){
      let shouldShow = false;
      for(let tarIdx = dateR; tarIdx < list2_data_array.length; tarIdx+=8){
        if(list2_data_array[tarIdx] !== ""){
          shouldShow = true;
          break;
        };
      }
      const targetRow = 10 + 8 * dateR;
      if (shouldShow === true && isRowHidden(targetRow, output)){
        output.showRows(targetRow,1);
        writeToastToCell(`${targetRow}行目を表示しました`, `[INFO, list2] `, 10);
        updateRowDisplayCache_(outputSheetCache, targetRow, 1, true);
      }
      else if (shouldShow === false && !isRowHidden(targetRow, output)){
        output.hideRows(targetRow,1);
        writeToastToCell(`${targetRow}行目を非表示にしました`, `[INFO, list2] `, 10);
        updateRowDisplayCache_(outputSheetCache, targetRow, 1, false);
      }
    }
    persistOutputSheetCache_(outputSheetCache, '[INFO, list2] 行の表示/非表示情報のキャッシュの更新を完了');
  }finally{
    locks.releaseLock();
  }
  writeLog('', '[INFO, list2] List2の自動行表示/非表示処理を完了');
  console.timeEnd('autoHideRows');
}



function readOutputSheetCache_() {
  const jsonOutputSheet = props.getProperty('sheet_cache');
  return JSON.parse(jsonOutputSheet);
}



function persistOutputSheetCache_(outputSheetCache, logPrefix) {
  const jsonOutputSheet = JSON.stringify(outputSheetCache);
  props.setProperty('sheet_cache', jsonOutputSheet);
  writeLog('', `${logPrefix} - ${jsonOutputSheet}`);
}



function writeColumnToggleToast_(blockName, startColumn, columnCount, isVisible, title) {
  if (columnCount > 1) {
    const action = isVisible ? '表示にしました' : '非表示しました';
    writeToastToCell(`${blockName}(${startColumn}-${startColumn + columnCount - 1}列目)を${action}`, title, 10);
    return;
  }
  const action = isVisible ? '表示しました' : '非表示しました';
  writeToastToCell(`${blockName}(${startColumn}列目)を${action}`, title, 10);
}



function writeRowsToggleToast_(startRow, rowCount, isVisible, title) {
  if (rowCount > 1) {
    const action = isVisible ? '表示しました' : '非表示にしました';
    writeToastToCell(`${startRow}-${startRow + rowCount - 1}行目を${action}`, title, 10);
    return;
  }
  const action = isVisible ? '表示しました' : '非表示にしました';
  writeToastToCell(`${startRow}行目を${action}`, title, 10);
}



function updateColumnDisplayCache_(outputSheetCache, startColumn, columnCount, isVisible) {
  const displayValue = isVisible ? 1 : 0;
  for(let column = startColumn; column < startColumn + columnCount; column++){
    outputSheetCache.column_display_data[column] = displayValue;
  }
}



function updateRowDisplayCache_(outputSheetCache, startRow, rowCount, isVisible) {
  const displayValue = isVisible ? 1 : 0;
  for(let row = startRow; row < startRow + rowCount; row++){
    outputSheetCache.row_display_data[row] = displayValue;
  }
}



function extractSettingsRowNumber_(activeCell) {
  const match = /^B(\d+)$/.exec(activeCell || '');
  return match ? Number(match[1]) : null;
}



function resolveOutputRowRangeFromSettingsRow_(settingsRowNumber) {
  if (settingsRowNumber === null) {
    return null;
  }
  const minSettingsRow = 4;
  const maxSettingsRow = 9;
  if (settingsRowNumber < minSettingsRow || settingsRowNumber > maxSettingsRow) {
    return null;
  }
  const blockIndex = settingsRowNumber - minSettingsRow;
  const outputRowStart = 5 + blockIndex * 8;
  return [outputRowStart, 8];
}



function resolveAutoHideSettingsCell_(subjectIndex) {
  return `${alphabet[3 + 2 * subjectIndex]}2`;
}
