function backupSheetFormatting(sheet, pdfFormat, output_sheet_data) {
/*
シートの書式をバックアップします

Args:
  sheet(object-sheet): バックアップ対象のシート

Returns:
  backup(object): 行高、列幅、フォントサイズを含むバックアップオブジェクト
*/
  console.time('backupSheetFormatting');
  writeLog('', `[INFO, backupSheetFormatting] シート書式バックアップを開始 - シート名: ${sheet.getName()}`);
  let row_height_backups = [], col_width_backups = [];
  if (pdfFormat["use_cache_backups"] === true && Object.keys(output_sheet_data).length !== 0){
    row_height_backups = output_sheet_data.height_data.slice(1); 
    col_width_backups = output_sheet_data.width_data.slice(1); 
  }else  {
    writeLog('', `[INFO, backupSheetFormatting] バックアップ対象範囲 - 行数：${numRows}, 列数：${numCols}`);
        for (let r = 1; r <= numRows; r++) {
      try {
          row_height_backups.push(sheet.getRowHeight(r)); 
      } catch (e) { 
          row_height_backups.push(null); 
          writeLog('',`[WARN, backupSheetFormatting] ${r}行の高さの取得に失敗。該当行をスキップ`);
      }
    }
    for (let c = 1; c <= numCols; c++) {
      try { 
          col_width_backups.push(sheet.getColumnWidth(c)); 
      } catch (e) {
          col_width_backups.push(null); 
          writeLog('',`[WARN, backupSheetFormatting] ${c}列の幅の取得に失敗。該当列をスキップ`);
      }
    }
  }
  const dataRange = sheet.getRange(1, 1, numRows, numCols);// データ範囲を取得
  const fontSizes = dataRange.getFontSizes(); // 2D array
  writeLog('', '[INFO, backupSheetFormatting] シートの書式バックアップが完了');
  console.timeEnd('backupSheetFormatting');
  return {
    numRows: numRows,
    numCols: numCols,
    rowHeights: row_height_backups,
    colWidths: col_width_backups,
    fontSizes: fontSizes
  };
}



function restoreSheetFormatting(sheet, backup) {
/*
バックアップから書式を復元します

Args:
  sheet(object-sheet): 復元対象のシート
  backup(object): バックアップされた書式情報

Returns:
  None
*/
  console.time('restoreSheetFormatting');
  if (!backup) {
    console.timeEnd('restoreSheetFormatting');
    return;
  }
  writeLog('', `[INFO, restoreSheetFormatting] バックアップの読み込みを開始 - シート名：${sheet.getName()}`);
  const numRows = backup.numRows;
  const numCols = backup.numCols;

  for (let r = 1; r <= numRows; r++) {
    try {
      const h = backup.rowHeights[r - 1];
      if (h !== null && h !== undefined) sheet.setRowHeight(r, h);
    } catch (e) { /* 無視 */ }
  }

  for (let c = 1; c <= numCols; c++) {
    try {
      const w = backup.colWidths[c - 1];
      if (w !== null && w !== undefined) sheet.setColumnWidth(c, w);
    } catch (e) { /* 無視 */ }
  }

  try {
    if (backup.fontSizes && backup.fontSizes.length > 0) {
      const dataRange = sheet.getRange(1, 1, numRows, numCols);
      dataRange.setFontSizes(backup.fontSizes);
    }
  } catch (e) { /* 無視 */ }
  
  writeLog('', '[INFO, restoreSheetFormatting] バックアップの読み込みが完了');
  console.timeEnd('restoreSheetFormatting');
}
