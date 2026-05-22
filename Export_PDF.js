function export_as_PDF() {
/*
ActiveSpreadsheetのOutput シートをPDFとして出力し、設定されたディレクトリに保存する

Args:
	None

Returns:
	None
*/
  console.time('export_as_PDF');
  writeToastToCell('PDF出力を開始', '[INFO, export_as_PDF]' , 10);
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const settings_sheet = getSettings();
  const output_sheet = getOutput();

  if(!settings_sheet || !output_sheet){
    writeToastToCell('処理を中止: シート(Settings,Output)が未定義', '[ERROR, export_as_PDF] ', 2);
    return; // SettingsまたはOutputシートが見つからない場合は早期リターン
  }
  const pdfFormat = getPdfSettings(settings_sheet);
  const dirPath = pdfFormat['dir_path'];
  const scaling = pdfFormat['scale'];
  let output_sheet_data = {};

  if (pdfFormat["name"] === "Yesterday"){
    const date = new Date();
    date.setDate(date.getDate() - 1);
    const formattedDate = Utilities.formatDate(date, "JST", "MM月dd日");
    pdfName = `${formattedDate}~学習計画表`
  }else if (pdfFormat["name"] === "Today"){
    const date = new Date();
    const formattedDate = Utilities.formatDate(date, "Asia/Tokyo", "MM月dd日");
    pdfName = `${formattedDate}~学習計画表`
  }else pdfName = pdfFormat['name'];

  if (pdfFormat["use_cache_backups"] === true || pdfFormat["use_cache_compute"] === true){
    const json_output_sheet = props.getProperty('sheet_cache');
    output_sheet_data = JSON.parse(json_output_sheet);
  }

  const archive_folder = p_path(dirPath);
  if (!archive_folder) {
    writeToastToCell(`処理を中止: ディレクトリパスの解析に失敗(パス: ${dirPath})`, '[ERROR, export_as_PDF] ', 10);
    return;
  }
  writeLog('', `[INFO, export_as_PDF] ディレクトリパスの解析が完了 - フォルダ名: ${archive_folder}`);

  let sp = 1;
  let reductionRate = 100;
  let rates;
  let backup;
  let needsFlush = false;

  // 設定をもとに縮小の方法を決定
  if (scaling !== 0) rates = computeReductionRate(output_sheet, pdfFormat, output_sheet_data);
  if (scaling === 3){
    backup = backupSheetFormatting(output_sheet, pdfFormat, output_sheet_data);
    reductionRate = rates.rd;
    sp = rates.sc;
    applyReductionRate(output_sheet, reductionRate, backup);
    needsFlush = true;
  }
  else if (scaling === 2) {
    sp = rates;
  }
  else if (scaling === true){
    backup = backupSheetFormatting(output_sheet, pdfFormat, output_sheet_data);
    applyReductionRate(output_sheet, rates, backup);
    needsFlush = true;
  }
  if (needsFlush) SpreadsheetApp.flush(); // ensure format changes are committed before exporting
  try {
    const fileId = activeSpreadsheet.getId();
    const sheetId = output_sheet.getSheetId();
    writeLog('', `[INFO, export_as_PDF] PDF生成用URLの構築を開始 - ファイルID: ${fileId}, シートID: ${sheetId}`);                                                                						

    const url =
      'https://docs.google.com/spreadsheets/d/' + fileId + '/export' +
      '?format=pdf' +
      `&gid=${sheetId}` +
      `&portrait=${pdfFormat['paper_orientation']}` +
      `&size=${pdfFormat['paper_size']}` +
      `&fitw=${pdfFormat['fit_to_width']}` +
      `&fith=${pdfFormat['fit_to_height']}` +
      `&top_margin=${pdfFormat['top_margin']}` +
      `&bottom_margin=${pdfFormat['bottom_margin']}` +
      `&left_margin=${pdfFormat['left_margin']}` +
      `&right_margin=${pdfFormat['right_margin']}` +
      '&scale=5' +
      `&spct=${sp}` +
      `&gridlines=${pdfFormat['gridlines']}` +
      '&sheetnames=false' +
      '&printtitle=false' +
      '&fzr=false' +
      '&attachment=false';

    writeLog('',`[INFO, export_as_PDF] PDF生成用URLの構築を完了 - 生成URL: ${url}`);

    
    const token = ScriptApp.getOAuthToken();
    writeLog('', '[INFO, export_as_PDF] PDF生成のためにGoogle APIを呼出');
    const response = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
    writeLog('', '[INFO, export_as_PDF] PDFデータの取得に成功 / PDFファイルの作成を開始');
    const blob = response.getBlob().setName(pdfName + '.pdf');
    archive_folder.createFile(blob);
    writeToastToCell(`PDFファイルの生成が完了\nファイル名: ${pdfName}.pdf, 保存先ディレクトリ: ${archive_folder}`, '[INFO, export_as_PDF] ', 10);
    
    // List1/List2データをJSONバックアップ
    try {
      saveListDataAsJson(pdfName);
    } catch (backupError) {
      writeLog('', `[WARN, export_as_PDF] バックアップエラー（PDF出力は成功）: ${backupError.message}`);
    }
    
  } catch (e) {
    writeToastToCell(`処理を中止: ${e}`, '[ERROR, export_as_PDF] ', 10);
    throw e;
  } finally {
    if (scaling !== 0){
      restoreSheetFormatting(output_sheet, backup);
    }
  }
  writeLog('', '[INFO, export_as_PDF] PDFの出力処理が正常に完了');
  console.timeEnd('export_as_PDF');
  return;
}



function computeReductionRate(sheet, pdfFormat, output_sheet_data) {
/*
シートのサイズとPDF設定に基づいて、必要な縮小率を計算する

Args:
	sheet(object-sheet): 縮小率を計算する対象のシート
	pdfFormat(Dist{string:any}): PDF出力設定を格納するオブジェクト

Returns:
	縮小設定(Dist{string:number}): sc: URL縮小率(数値), rd: シート縮小率(数値)
*/
  console.time('computeReductionRate');
  writeLog('', '[INFO, computeReductionRate] 縮小率の計算を開始');
  const paperSizesArray = [
      ['A0',    46.81, 33.11],
      ['A1',    33.11, 23.39],
      ['A2',    23.39, 16.54],
      ['A3',    16.54, 11.69],
      ['A4',    11.69,  8.27],
      ['A5',     8.27,  5.83],
      ['A6',     5.83,  4.13],
      ['B4',    13.90,  9.84],
      ['B5',     9.84,  6.93],
      ['B6',     6.93,  4.92],
      ['Letter',11.00,  8.50],
      ['Legal', 14.00,  8.50],
      ['Tabloid',17.00, 11.00],
      ['Envelope DL',4.33, 8.66]
  ];
  //const scaleStagesArray = [0.50, 0.75, 0.90, 1.00, 1.25, 1.50, 2.00, 4.00];

  const inchToPixels = 96; // 1インチあたりのピクセル数
  writeLog('', `[INFO, computeReductionRate] データ範囲 - 行数: ${numRows}, 列数: ${numCols}`);

  // コンフィグからPDFの設定を適用
  let i = paperSizesArray.findIndex(p => p[0] === pdfFormat['paper_size']);
  if (i === -1) {
    i = paperSizesArray.findIndex(p => p[0] === 'A4');
    writeLog('', `[WARN, computeReductionRate] 不明な用紙サイズを検出 / 用紙サイズを変更(${pdfFormat['paper_size']} → 'A4')`)
  }

  let totalHeight = 0, totalWidth = 0, usedCache = '';

  //対象の高さ/幅を計算(キャッシュ使用)
  
  if (pdfFormat["use_cache_compute"] === true){
    for(let calcNumH = 1; calcNumH < output_sheet_data["row_display_data"].length; calcNumH++){
      const height = parseFloat(output_sheet_data["height_data"][calcNumH]);
      const row_state = parseFloat(output_sheet_data["row_display_data"][calcNumH]);
      totalHeight += height * row_state;
    }
    for(let calcNumW = 1; calcNumW < output_sheet_data["column_display_data"].length; calcNumW++){
      const width = parseFloat(output_sheet_data["width_data"][calcNumW]);
      const col_state = parseFloat(output_sheet_data["column_display_data"][calcNumW]);
      totalWidth += width * col_state;
    }
    usedCache = "(cache)";
  }

  
  //対象の高さ/幅を計算(キャッシュ不使用)
  else if (pdfFormat["use_cache_compute"] === false){
    for (let r = 1; r <= numRows; r++) {
      if(!sheet.isRowHiddenByUser(r)) totalHeight += sheet.getRowHeight(r);
    }
    for (let c = 1; c <= numCols; c++) {
      if(!sheet.isColumnHiddenByUser(c)) totalWidth += sheet.getColumnWidth(c);
    }
  }

  let paperWidth, paperHeight;
  if (pdfFormat['paper_orientation'] === 2){
    if(totalHeight >= totalWidth) pdfFormat['paper_orientation'] = true;
    else pdfFormat['paper_orientation'] = false;
  }
  if (pdfFormat['paper_orientation'] === true) {
    paperWidth = paperSizesArray[i][2];   // 短辺
    paperHeight = paperSizesArray[i][1];  // 長辺
    writeLog('', `[INFO, computeReductionRate] レイアウト: 縦 / 用紙サイズ: ${paperSizesArray[i][0]}`);
  } else {
    paperWidth = paperSizesArray[i][1];   // 長辺
    paperHeight = paperSizesArray[i][2];  // 短辺
    writeLog('', `[INFO, computeReductionRate] レイアウト: 横 / 用紙サイズ: ${paperSizesArray[i][0]}`);
  }

  paperWidth = inchToPixels * (paperWidth - pdfFormat['left_margin'] - pdfFormat['right_margin']);
  paperHeight = inchToPixels * (paperHeight - pdfFormat['top_margin'] - pdfFormat['bottom_margin']);

  const portraitReductionRate = paperHeight / totalHeight;
  const landscapeReductionRate = paperWidth / totalWidth;
  let reductionRate = Math.min(portraitReductionRate, landscapeReductionRate); // 両方向を満たす縮小率
  let priorityPaperLength, prioritySheetLength, scaleRate = 1.0, buffer = 0.03;
  
  // 優先方向のログ出力（必要に応じて調整）
  if(portraitReductionRate < landscapeReductionRate) {
    priorityPaperLength = paperHeight;
    prioritySheetLength = totalHeight;
    buffer = 1  - pdfFormat.buffer;
    writeLog("",`[INFO, computeReductionRate] 必要総縮小率 - 優先: 縦\n縮小率: ${(100 * reductionRate).toFixed(1)}%\n(シートサイズ: ${totalHeight}x${totalWidth}${usedCache})`);
  } else {
    priorityPaperLength = paperWidth;
    prioritySheetLength = totalWidth;
    buffer = (1 - pdfFormat.buffer) * 0.989 ;
    writeLog("", `[INFO, computeReductionRate] 必要総縮小率 - 優先: 横\n縮小率: ${(100 * reductionRate).toFixed(1)}%\n(シートサイズ: ${totalHeight}x${totalWidth}${usedCache})`);
  }

  // 設定scale(Combined)の場合のみ、URL縮小率を設定し、縮小率を更新
  if (pdfFormat['scale'] === 3 && reductionRate < 1){
    writeLog('', '[INFO, computeReductionRate] URL縮小を含めた縮小率の計算を開始');
    for (let stage = 0.1; stage < 5; stage += 0.2){
      if (stage <= reductionRate) scaleRate = stage;
      else break;
    }
    reductionRate = priorityPaperLength / (prioritySheetLength * scaleRate);

    if (reductionRate < 1 || 2 < reductionRate) writeToastToCell('処理を中止: 縮小率の計算で異常値を検出', '[ERROR, computeReductionRate] ', 10);
  }
  // bufferを適用
  reductionRate *= (buffer);
  writeToastToCell(`縮小率の計算が完了 - URL縮小率: ${(100 * scaleRate).toFixed(1)}%(buffer: ${pdfFormat['buffer']}), シート縮小率: ${(100 * reductionRate).toFixed(3)}%`, '[INFO, computeReductionRate] ', 10);
  console.timeEnd('computeReductionRate');
  return{
      sc : scaleRate,
      rd : reductionRate
    }
}



function applyReductionRate(output_sheet, reductionRate, backups) {
/*
計算された縮小率をOutput シートに適用する

Args:
	output_sheet(object-sheet): 縮小率を適用する対象のシート
	reductionRate(number): 適用する縮小率(0.0-1.0)
	backups(Dict{string:any}): 元のフォーマット情報(行高、列幅など)を格納する

Returns:
	None
*/
  console.time('applyReductionRate');
  writeLog('', `[INFO, applyReductionRate] シート"Output"への縮小率の適用を開始 - 縮小率: ${(100 * reductionRate).toFixed(1)}%`);

// 前処理
  const h = backups.rowHeights;
  const w = backups.colWidths;
  
  // 行高と列幅を計算し保存
  const dataRange = output_sheet.getRange(1, 1, numRows, numCols);// データ範囲を取得
  const neH = h.map(r => Math.max(1, Math.floor(r * reductionRate)));
  const neW = w.map(c => Math.max(1, Math.floor(c * reductionRate)));

  // フォントサイズ（データ範囲）
  const fontSizes = dataRange.getFontSizes().map(row => row.slice()); 
  for (let i = 0; i < fontSizes.length; i++) {
    for (let j = 0; j < fontSizes[0].length; j++) {
      const fs = fontSizes[i][j];
      if (typeof fs === 'number' && !isNaN(fs)) {
        fontSizes[i][j] = Math.max(6, Math.floor(fs * reductionRate)); // 最小フォントサイズ 6
      }
    }
  }

// 反映を開始
  for (let i = 0; i < neH.length; i++){
    try {
      if (neH[i] !== null && neH[i] !== undefined) {
        output_sheet.setRowHeight(i + 1, neH[i]);
      }
    } catch (e) { 
      writeLog("", '[WARN, applyReductionRate] 一部の新しい行高データが存在しない為、スキップ'); 
    }
  }
  for (let j = 0; j < neW.length; j++){
    try {
      if (neW[j] !== null && neW[j] !== undefined) {
        output_sheet.setColumnWidth(j + 1, neW[j]);
      }
    } catch (e) {
      writeLog("", '[WARN, applyReductionRate] 一部の新しい列幅データが存在しない為、スキップ'); 
    }
  }
  dataRange.setFontSizes(fontSizes);
  writeLog('', '[INFO, applyReductionRate] シート"Output"への縮小率の適用が完了');
  console.timeEnd('applyReductionRate');
}



function getPdfSettings(settings_sheet) {
/*
Settings シートからPDF出力設定を読み取る

Args:
	settings_sheet(object-sheet): PDF設定が記載されているシート

Returns:
	pdfConfig(Dict{string:any}): PDF出力に必要な各種設定値を格納するオブジェクト
*/
  console.time('getPdfSettings');
  writeLog('', '[INFO, getPdfSettings] PDF設定の読み取りを開始します');
  const start_column = 'B';
  const settings_start_row = 51;
  const configNameArray = [
    'dir_path',
    'name',
    'paper_size',
    'paper_orientation',
    'top_margin',
    'right_margin',
    'left_margin',
    'bottom_margin',
    'buffer',
    'fit_to_width',
    'fit_to_height',
    'scale',
    'gridlines',
    'use_cache_compute',
    'use_cache_backups'
  ]
  const startCell = `${start_column}${settings_start_row}`;
  const endRow = settings_start_row + configNameArray.length - 1;
  const endCell = `${start_column}${endRow}`;
  const sheet_pdf_cfg = settings_sheet
    .getRange(`${startCell}:${endCell}`)
    .getValues()
    .map(row => expanded_boolean(row[0])); // 1列分を取り出して boolean 関数で変換
  const pdfConfig = {};
  for(let i = 0; i < configNameArray.length; i++) pdfConfig[configNameArray[i]] =  sheet_pdf_cfg[i];
  const needPerseFloat = [					
    'top_margin',							
    'right_margin',							
    'left_margin',							
    'bottom_margin',							
    'buffer' 							
  ]
  for(const name of needPerseFloat) pdfConfig[name] = parseFloat(pdfConfig[name]);

  // spctがscaleが5かつfitw有効でないと動作しないため自動で有効にする
  const scaling = pdfConfig['scale'];
  if((scaling === 2 || scaling === 3) && pdfConfig['fit_to_width'] === false){
    pdfConfig['fit_to_width'] = true;
    writeLog('', '[WARN, getPdfSettings] Auto_scale(Enabled(combined)またはEnabled(via_export_URL))を有効にするには、fit_to_width を有効にする必要がある為、自動で変更')
  }
  
  writeLog('', `[INFO, getPdfSettings] PDF出力の設定を読み取りました\n${JSON.stringify(pdfConfig)}`)
  console.timeEnd('getPdfSettings');
  return pdfConfig;
}



function expanded_boolean(val) {
/*
入力値を拡張ブール値に変換する(true/false/0/1/2/3など)

Args:
	val(any): 変換する入力値

Returns:
	変換値(boolean|number): true/false/0/1/2/3のいずれか、またはそのまま返却
*/
  console.time('expanded_boolean');
  const true_array = [
    true,
    'TRUE',
    'Enabled',
    'Portrait'
  ];
  const false_array = [
    false,
    'FALSE',
    'Disabled',
    'Landscape'
  ];
  const zero_array = [
    'Disabled '
  ];
  const one_array = [
    'Enabled (via_sheet_scaling)'
  ];
  const two_array = [
    'Enabled (via_export_URL)',
    'Auto'
  ];
  const three_array = [
    'Enabled (combined)'
  ]

  if (true_array.includes(val)) {
    console.timeEnd('expanded_boolean');
    return true;
  }
  if (false_array.includes(val)) {
    console.timeEnd('expanded_boolean');
    return false;
  }
  if (zero_array.includes(val)) {
    console.timeEnd('expanded_boolean');
    return 0;
  }
  if (one_array.includes(val)) {
    console.timeEnd('expanded_boolean');
    return 1;
  }
  if (two_array.includes(val)) {
    console.timeEnd('expanded_boolean');
    return 2;
  }
  if (three_array.includes(val)) {
    console.timeEnd('expanded_boolean');
    return 3;
  }

  console.timeEnd('expanded_boolean');
  return val; // チェックボックス以外や未設定
}