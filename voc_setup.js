/*
-----------------------------------------------------------------------------------------------------------------------
VQ セットアップスクリプト
初回セットアップと設定シートの作成
*/

function initVQSettingsSheet() {
  /*
  VQ_Settingsシートを初期化する
  既に存在する場合は上書きせずそのまま使用
  
  Returns:
    None
  */
  
  let sheet = getVQSettings();

  if (!sheet) {
    sheet = activeSpreadsheet.insertSheet(VQ_SETTINGS_SHEET_NAME);
    writeLog('', `[INFO] initVQSettingsSheet - ${VQ_SETTINGS_SHEET_NAME}シートを作成`);
  } else {
    writeLog('', `[INFO] initVQSettingsSheet - ${VQ_SETTINGS_SHEET_NAME}シートは既に存在`);
  }

  const settings = [
    ['キー',              '値', '説明'],
    ['words_file_id',     '', '単語JSONのGoogleドライブファイルID'],
    ['questions_file_id', '', '問題JSONのGoogleドライブファイルID'],
  ];

  sheet.clearContents();
  sheet.getRange(1, 1, settings.length, 3).setValues(settings);

  // ヘッダー装飾
  const header = sheet.getRange(1, 1, 1, 3);
  header.setBackground('#333333')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');    
  sheet.setRowHeight(1, 35); // ヘッダー行の高さを調整
  
  // 列幅調整
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 340);
  sheet.setColumnWidth(3, 300);

  writeToastToCell('VQ_Settingsシートを作成しました。B列にファイルIDを入力してください', '[INFO] initVQSettingsSheet', 5);
}


function initVQSheet() {
  /*
  VQシート（検索シート）を初期化する
  
  Returns:
    None
  */
  
  let sheet = getVQ();
  
  if (!sheet) {
    sheet = activeSpreadsheet.insertSheet(VQ_SHEET_NAME);
    writeLog('', `[INFO] initVQSheet - ${VQ_SHEET_NAME}シートを作成`);
  } else {
    writeLog('', `[INFO] initVQSheet - ${VQ_SHEET_NAME}シートは既に存在`);
  }
  
  // ヘッダー設定（Constants.jsのVQ_CONFIGに基づく）
  const headers = ['ID/単語', '問題タイプ', 'ID', '単語', '意味', '品詞', 'ランク', '例文', '訳'];
  const headerRow = VQ_CONFIG.HEADER_ROW;
  sheet.getRange(headerRow, 1, 1, headers.length).setValues([headers]);
  
  // ヘッダー装飾
  const headerRange = sheet.getRange(headerRow, 1, 1, headers.length);
  headerRange.setBackground('#333333')
             .setFontColor('#ffffff')
             .setFontWeight('bold')        
             .setHorizontalAlignment('center');    
  sheet.setRowHeight(1, 35); // ヘッダー行の高さを調整
    
  // 列幅調整
  sheet.setColumnWidth(1, 75); // A列：入力欄
  sheet.setColumnWidth(2, 85); // B列：問題タイプ
  sheet.setColumnWidth(3, 75); // C列：ID
  sheet.setColumnWidth(4, 120); // D列：単語
  sheet.setColumnWidth(5, 200); // E列：意味
  sheet.setColumnWidth(6, 80);  // F列：品詞
  sheet.setColumnWidth(7, 50);  // G列：ランク
  sheet.setColumnWidth(8, 300); // H列：例文
  sheet.setColumnWidth(9, 300); // I列：訳
  
  // 入力エリア（A列のデータ開始行以降）の背景色を設定
  const dataStartRow = VQ_CONFIG.DATA_START_ROW;
  sheet.getRange(dataStartRow, 1, 200, 1).setBackground('#f3f3f3'); // 200行分設定
            
  // 問題タイプエリアを設定
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['A', 'B'], true) // true = ドロップダウン表示
    .setAllowInvalid(false)   // リスト外の値を拒否
    .build();
  sheet.getRange(dataStartRow, 2, 200, 1).setDataValidation(rule).setHorizontalAlignment('center');// 200行分設定
    
  writeToastToCell('VQシートを作成しました。A列に単語IDまたは単語を入力してください', '[INFO] initVQSheet', 3);
}


function firstTimeVQSetup() {
  /*
  VQ機能の初回セットアップを実行
  権限取得と設定シート・検索シートの作成
  
  Returns:
    None
  */
  
  const ui = SpreadsheetApp.getUi();

  try {
    // 設定シートと検索シートを作成
    initVQSettingsSheet();
    initVQSheet();
    
    writeToastToCell('VQセットアップが完了しました', '[INFO] firstTimeVQSetup', 5);

  } catch (e) {
    const errorMsg = `VQセットアップエラー: ${e.message}`;
    writeToastToCell(errorMsg, '[ERROR] firstTimeVQSetup', 5);
    ui.alert('エラー', errorMsg, ui.ButtonSet.OK);
  }
}
