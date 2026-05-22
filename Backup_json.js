/*
-----------------------------------------------------------------------------------------------------------------------
JSON Backup/Restore スクリプト
スプレッドシートのデータをBackupシートにJSON形式で保存・復元する
*/

// ===== バックアップID生成・判定 =====

function generateBackupId() {
  /*
  ユニークなバックアップIDを生成する
  形式: YYYYMMDD_HHMMSS_XXXX（タイムスタンプ + ランダム4桁）
  
  Returns:
    string: バックアップID（例: 20260405_143025_1234）
  */
  
  const now = new Date();
  const dateStr = Utilities.formatDate(now, "JST", "yyyyMMdd_HHmmss");
  const random = Math.floor(Math.random() * 10000).toString().padStart(4, '0');
  return `${dateStr}_${random}`;
}


function isBackupId(value) {
  /*
  値がバックアップID形式（YYYYMMDD_HHMMSS_XXXX）かどうかを判定
  
  Args:
    value: チェックする値
  
  Returns:
    boolean: ID形式ならtrue、それ以外（Name等）ならfalse
  */
  
  if (!value) return false;
  
  // 空白・不可視文字を除去して正規化
  const normalized = String(value).replace(/[\s\u200B-\u200D\uFEFF]/g, '');
  
  // YYYYMMDD_HHMMSS_XXXX 形式をチェック
  const idPattern = /^\d{8}_\d{6}_\d{4}$/;
  
  return idPattern.test(normalized);
}


// ===== バックアップ名取得 =====

function getListBackupName() {
  /*
  List1/List2バックアップの名前を取得する（PDF出力設定の名前と同じロジック）
  
  Returns:
    string: バックアップ名
  */
  
  const settingsSheet = getSettings();
  if (!settingsSheet) {
    writeLog('', '[WARN] getListBackupName - Settingsシートが見つからないため、デフォルト名を使用');
    return `Backup_${Utilities.formatDate(new Date(), "JST", "yyyyMMdd_HHmmss")}`;
  }
  
  // PDF設定から名前を取得（B52）
  const nameValue = settingsSheet.getRange('B52').getValue();
  
  if (nameValue === "Yesterday") {
    const date = new Date();
    date.setDate(date.getDate() - 1);
    const formattedDate = Utilities.formatDate(date, "JST", "MM月dd日");
    return `${formattedDate}~学習計画表`;
  } else if (nameValue === "Today") {
    const date = new Date();
    const formattedDate = Utilities.formatDate(date, "Asia/Tokyo", "MM月dd日");
    return `${formattedDate}~学習計画表`;
  } else {
    return nameValue;
  }
}


// ===== Backupシート管理 =====

function getBackupSheet() {
  /*
  Backupシートを取得、存在しない場合は作成する
  既存シートがある場合はID列を追加してマイグレーション
  
  Returns:
    Sheet: Backupシート
  */
  
  let sheet = activeSpreadsheet.getSheetByName(BACKUP_CONFIG.SHEET_NAME);
  
  if (!sheet) {
    // 新規作成
    sheet = activeSpreadsheet.insertSheet(BACKUP_CONFIG.SHEET_NAME);
    
    // ヘッダーを設定（5列構造）
    const headers = ['ID', 'Name', 'Timestamp', 'Type', 'JSON Data'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // ヘッダー装飾
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#333333')
               .setFontColor('#ffffff')
               .setFontWeight('bold')
               .setHorizontalAlignment('center');
    
    // 列幅調整
    sheet.setColumnWidth(1, 150);  // ID
    sheet.setColumnWidth(2, 250);  // Name
    sheet.setColumnWidth(3, 180);  // Timestamp
    sheet.setColumnWidth(4, 100);  // Type
    sheet.setColumnWidth(5, 600);  // JSON Data
    
    writeLog('', '[INFO] getBackupSheet - Backupシートを作成（5列構造）');
  } else {
    // 既存シートのマイグレーション確認
    const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    // 4列構造（旧形式）の場合はマイグレーション
    if (headerRow.length === 4 && headerRow[0] === 'Name') {
      writeLog('', '[INFO] getBackupSheet - 旧形式検出、マイグレーション開始');
      
      // ID列を挿入
      sheet.insertColumnBefore(1);
      
      // ヘッダー更新
      const newHeaders = ['ID', 'Name', 'Timestamp', 'Type', 'JSON Data'];
      sheet.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders]);
      
      // ヘッダー装飾
      const headerRange = sheet.getRange(1, 1, 1, newHeaders.length);
      headerRange.setBackground('#333333')
                 .setFontColor('#ffffff')
                 .setFontWeight('bold')
                 .setHorizontalAlignment('center');
      
      // 列幅調整
      sheet.setColumnWidth(1, 150);  // ID
      sheet.setColumnWidth(2, 250);  // Name
      
      // 既存データにIDを生成して設定
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        const generatedIds = [];
        for (let i = 2; i <= lastRow; i++) {
          const backupId = generateBackupId();
          const name = sheet.getRange(i, 2).getValue();  // B列: Name
          sheet.getRange(i, 1).setValue(String(backupId));  // 明示的に文字列化
          generatedIds.push(`  行${i}: ${name} → ID: ${backupId}`);
          Utilities.sleep(10);  // 衝突防止のため少し待機
        }
        writeLog('', `[INFO] getBackupSheet - ${lastRow - 1}件のバックアップにIDを付与:\n${generatedIds.join('\n')}`);
      }
      
      writeLog('', '[INFO] getBackupSheet - マイグレーション完了');
    }
  }
  
  return sheet;
}


// ===== JSON保存・読込の共通処理 =====

function saveJsonToBackupSheet(name, type, data) {
  /*
  JSONデータをBackupシートに保存する
  常に新規行として追加（上書きしない）
  
  Args:
    name(string): バックアップ名
    type(string): データタイプ（'LIST' または 'GFGEN'）
    data(object): 保存するデータ
  
  Returns:
    string: 生成されたバックアップID
  */
  
  const sheet = getBackupSheet();
  const backupId = generateBackupId();
  const timestamp = new Date().toISOString();
  const jsonString = JSON.stringify(data);
  
  // 常に新規行として追加（すべて文字列として明示的に保存）
  const newRow = sheet.getLastRow() + 1;
  sheet.getRange(newRow, 1, 1, 5).setValues([[
    String(backupId),      // ID - 文字列化
    String(name),          // Name - 文字列化
    String(timestamp),     // Timestamp - 文字列化
    String(type),          // Type - 文字列化
    jsonString             // JSON Data - 既に文字列
  ]]);
  
  writeLog('', `[INFO] saveJsonToBackupSheet - ${type}バックアップ保存: ${name} (ID: ${backupId}, 行${newRow})`);
  
  return backupId;
}


function loadJsonFromBackupSheetById(backupId) {
  /*
  BackupシートからJSONデータをIDで読み込む
  
  Args:
    backupId(string): バックアップID
  
  Returns:
    object: パースされたJSONデータ、見つからない場合はnull
  */
  
  const sheet = getBackupSheet();
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  
  // 入力IDを正規化（空白、改行、不可視文字を除去）
  const normalizedSearchId = String(backupId).replace(/[\s\u200B-\u200D\uFEFF]/g, '');
  
  // デバッグ: 検索するIDをログ出力
  writeLog('', `[DEBUG] loadJsonFromBackupSheetById - 検索ID: "${backupId}" → 正規化後: "${normalizedSearchId}" (length: ${normalizedSearchId.length})`);
  
  for (let i = 1; i < values.length; i++) {  // ヘッダーをスキップ
    const rawStoredId = values[i][0];
    if (!rawStoredId) continue;  // 空行はスキップ
    
    // 保存されているIDを正規化（空白、改行、不可視文字を除去）
    const normalizedStoredId = String(rawStoredId).replace(/[\s\u200B-\u200D\uFEFF]/g, '');
    
    // デバッグ: 最初の数行のみ詳細ログ出力
    if (i <= 3) {
      writeLog('', `[DEBUG] loadJsonFromBackupSheetById - 行${i + 1}: ID "${rawStoredId}" → 正規化後: "${normalizedStoredId}" (match: ${normalizedStoredId === normalizedSearchId})`);
    }
    
    if (normalizedStoredId === normalizedSearchId) {  // A列: ID
      try {
        const jsonData = JSON.parse(values[i][4]);  // E列: JSON Data
        writeLog('', `[INFO] loadJsonFromBackupSheetById - バックアップ読込: ID ${normalizedSearchId} (行${i + 1})`);
        return jsonData;
      } catch (error) {
        throw new Error(`JSON解析エラー (行${i + 1}): ${error.message}`);
      }
    }
  }
  
  // 見つからなかった場合、全IDを列挙してログ出力
  const allIds = [];
  for (let i = 1; i < values.length; i++) {
    if (values[i][0]) {
      allIds.push(String(values[i][0]).replace(/[\s\u200B-\u200D\uFEFF]/g, ''));
    }
  }
  writeLog('', `[WARN] loadJsonFromBackupSheetById - バックアップが見つかりません: ID "${normalizedSearchId}"`);
  writeLog('', `[INFO] loadJsonFromBackupSheetById - 利用可能なID (${allIds.length}件): ${allIds.slice(0, 5).join(', ')}${allIds.length > 5 ? '...' : ''}`);
  
  return null;
}


function loadJsonFromBackupSheet(name, type) {
  /*
  BackupシートからJSONデータを読み込む
  同じNameとTypeのバックアップが複数ある場合は最新（タイムスタンプが最新）を返す
  
  Args:
    name(string): バックアップ名
    type(string): データタイプ（'LIST' または 'GFGEN'）
  
  Returns:
    object: パースされたJSONデータ、見つからない場合はnull
  */
  
  const sheet = getBackupSheet();
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  
  // 同じNameとTypeのバックアップを全て取得
  const matches = [];
  for (let i = 1; i < values.length; i++) {  // ヘッダーをスキップ
    if (values[i][1] === name && values[i][3] === type) {  // B列: Name, D列: Type
      matches.push({
        id: values[i][0],           // A列: ID
        timestamp: values[i][2],    // C列: Timestamp
        data: values[i][4],         // E列: JSON Data
        row: i + 1
      });
    }
  }
  
  if (matches.length === 0) {
    writeLog('', `[WARN] loadJsonFromBackupSheet - バックアップが見つかりません: ${name} (${type})`);
    return null;
  }
  
  // タイムスタンプで降順ソート（最新を取得）
  matches.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  
  const latest = matches[0];
  
  try {
    const jsonData = JSON.parse(latest.data);
    writeLog('', `[INFO] loadJsonFromBackupSheet - ${type}バックアップ読込: ${name} (ID: ${latest.id}, 最新, 行${latest.row})`);
    return jsonData;
  } catch (error) {
    throw new Error(`JSON解析エラー: ${error.message}`);
  }
}


function listBackups(name, type) {
  /*
  指定したNameとTypeのバックアップ一覧を取得
  
  Args:
    name(string): バックアップ名（null の場合は全て）
    type(string): データタイプ（null の場合は全て）
  
  Returns:
    Array: バックアップ情報の配列（タイムスタンプ降順）
  */
  
  const sheet = getBackupSheet();
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  
  const backups = [];
  for (let i = 1; i < values.length; i++) {  // ヘッダーをスキップ
    const backup = {
      id: values[i][0],           // A列: ID
      name: values[i][1],         // B列: Name
      timestamp: values[i][2],    // C列: Timestamp
      type: values[i][3],         // D列: Type
      row: i + 1
    };
    
    // フィルタリング
    if (name && backup.name !== name) continue;
    if (type && backup.type !== type) continue;
    
    backups.push(backup);
  }
  
  // タイムスタンプで降順ソート
  backups.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  
  writeLog('', `[INFO] listBackups - ${backups.length}件のバックアップを取得 (Name: ${name || 'all'}, Type: ${type || 'all'})`);
  
  return backups;
}


// ===== List1/List2バックアップ =====

function saveListDataAsJson(pdfName) {
  /*
  List1とList2のデータをJSON形式で保存する
  
  Args:
    pdfName(string): 保存名（PDFの名前と同じ）
  
  Returns:
    string: 生成されたバックアップID
  */
  
  writeLog('', `[INFO] saveListDataAsJson - List1/List2バックアップ開始: ${pdfName}`);
  
  try {
    const list1Sheet = getList1();
    const list2Sheet = getList2();
    
    if (!list1Sheet || !list2Sheet) {
      throw new Error('List1またはList2シートが見つかりません');
    }
    
    const data = {
      List1: {},
      List2: {}
    };
    
    // List1のデータを取得
    const list1Ranges = BACKUP_CONFIG.LIST_BACKUP.RANGES.LIST1;
    for (const rangeNotation of list1Ranges) {
      data.List1[rangeNotation] = list1Sheet.getRange(rangeNotation).getValues();
    }
    
    // List2のデータを取得
    const list2Ranges = BACKUP_CONFIG.LIST_BACKUP.RANGES.LIST2;
    for (const rangeNotation of list2Ranges) {
      data.List2[rangeNotation] = list2Sheet.getRange(rangeNotation).getValues();
    }
    
    // JSONとして保存
    const backupId = saveJsonToBackupSheet(pdfName, 'LIST', data);
    
    writeToastToCell(`List1/List2をバックアップ: ${pdfName} (ID: ${backupId})`, '[INFO] saveListDataAsJson', 3);
    
    return backupId;
    
  } catch (error) {
    const errorMsg = `List1/List2バックアップエラー: ${error.message}`;
    writeToastToCell(errorMsg, '[ERROR] saveListDataAsJson', 5);
    writeLog('', `[ERROR] saveListDataAsJson - ${error.stack}`);
    return null;
  }
}


function loadListDataFromJson(nameOrId) {
  /*
  BackupシートからList1/List2のデータを復元する
  値のみを復元し、書式は引き継がない
  入力値がID形式の場合は自動的にID復元を実行
  
  Args:
    nameOrId(string): バックアップ名またはバックアップID
  
  Returns:
    None
  */
  
  // ID形式かどうかを判定
  if (isBackupId(nameOrId)) {
    writeLog('', `[INFO] loadListDataFromJson - ID形式を検出、ID復元を実行: ${nameOrId}`);
    loadListDataFromJsonById(nameOrId);
    return;
  }
  
  // 以下、Name指定の復元処理
  writeLog('', `[INFO] loadListDataFromJson - List1/List2復元開始（Name指定）: ${nameOrId}`);
  
  try {
    const data = loadJsonFromBackupSheet(nameOrId, 'LIST');
    
    if (!data) {
      throw new Error(`バックアップ "${nameOrId}" が見つかりません`);
    }
    
    const list1Sheet = getList1();
    const list2Sheet = getList2();
    
    if (!list1Sheet || !list2Sheet) {
      throw new Error('List1またはList2シートが見つかりません');
    }
    
    // List1のデータを復元
    if (data.List1) {
      for (const rangeNotation in data.List1) {
        list1Sheet.getRange(rangeNotation).setValues(data.List1[rangeNotation]);
      }
    }
    
    // List2のデータを復元
    if (data.List2) {
      for (const rangeNotation in data.List2) {
        list2Sheet.getRange(rangeNotation).setValues(data.List2[rangeNotation]);
      }
    }
    
    writeToastToCell(`List1/List2を復元: ${nameOrId}`, '[INFO] loadListDataFromJson', 3);
    
  } catch (error) {
    const errorMsg = `List1/List2復元エラー: ${error.message}`;
    writeToastToCell(errorMsg, '[ERROR] loadListDataFromJson', 5);
    writeLog('', `[ERROR] loadListDataFromJson - ${error.stack}`);
  }
}


function loadListDataFromJsonById(backupId) {
  /*
  BackupシートからList1/List2のデータをIDで復元する
  
  Args:
    backupId(string): バックアップID
  
  Returns:
    None
  */
  
  writeLog('', `[INFO] loadListDataFromJsonById - List1/List2復元開始: ID ${backupId}`);
  
  try {
    const jsonData = loadJsonFromBackupSheetById(backupId);
    
    if (!jsonData) {
      writeToastToCell(`バックアップが見つかりません: ID ${backupId}`, '[ERROR] loadListDataFromJsonById', 5);
      return;
    }
    
    const list1Sheet = getList1();
    const list2Sheet = getList2();
    
    if (!list1Sheet || !list2Sheet) {
      throw new Error('List1またはList2シートが見つかりません');
    }
    
    // List1データを復元（値のみ）
    for (const rangeNotation in jsonData.List1) {
      const values = jsonData.List1[rangeNotation];
      list1Sheet.getRange(rangeNotation).setValues(values);
    }
    
    // List2データを復元（値のみ）
    for (const rangeNotation in jsonData.List2) {
      const values = jsonData.List2[rangeNotation];
      list2Sheet.getRange(rangeNotation).setValues(values);
    }
    
    writeToastToCell(`List1/List2を復元: ID ${backupId}`, '[INFO] loadListDataFromJsonById', 3);
    
  } catch (error) {
    const errorMsg = `List1/List2復元エラー: ${error.message}`;
    writeToastToCell(errorMsg, '[ERROR] loadListDataFromJsonById', 5);
    writeLog('', `[ERROR] loadListDataFromJsonById - ${error.stack}`);
  }
}


// ===== GF-Genバックアップ =====

function saveGFGenDataAsJson(customName) {
  /*
  GF-GenシートのデータをJSON形式で保存する
  保存名はG9とM2から決定
  
  Args:
    customName(string|null): カスタム保存名（nullの場合はG9/M2から決定）
  
  Returns:
    string: 生成されたバックアップID
  */
  
  try {
    const gfGenSheet = getGFGen();
    
    if (!gfGenSheet) {
      throw new Error(`${SHEET_NAMES.GF_GEN}シートが見つかりません`);
    }
    
    // 保存名を決定
    let saveName = customName;
    if (!saveName) {
      const modeCell = BACKUP_CONFIG.GFGEN_BACKUP.SAVE_NAME_MODE_CELL;
      const mode = String(gfGenSheet.getRange(modeCell).getValue()).trim();
      
      if (mode === 'Same as GF') {
        const fallbackCell = BACKUP_CONFIG.GFGEN_BACKUP.SAVE_NAME_FALLBACK;
        saveName = String(gfGenSheet.getRange(fallbackCell).getValue()).trim();
      } else {
        const nameCell = BACKUP_CONFIG.GFGEN_BACKUP.SAVE_NAME_CELL;
        saveName = String(gfGenSheet.getRange(nameCell).getValue()).trim();
      }
    }
    
    if (!saveName) {
      saveName = 'GF-Gen_Backup_' + new Date().getTime();
    }
    
    writeLog('', `[INFO] saveGFGenDataAsJson - GF-Genバックアップ開始: ${saveName}`);
    
    const data = {};
    
    // 各範囲のデータを取得
    const ranges = BACKUP_CONFIG.GFGEN_BACKUP.RANGES;
    for (const rangeNotation of ranges) {
      data[rangeNotation] = gfGenSheet.getRange(rangeNotation).getValues();
    }
    
    // JSONとして保存
    const backupId = saveJsonToBackupSheet(saveName, 'GFGEN', data);
    
    writeToastToCell(`GF-Genをバックアップ: ${saveName} (ID: ${backupId})`, '[INFO] saveGFGenDataAsJson', 3);
    
    return backupId;
    
  } catch (error) {
    const errorMsg = `GF-Genバックアップエラー: ${error.message}`;
    writeToastToCell(errorMsg, '[ERROR] saveGFGenDataAsJson', 5);
    writeLog('', `[ERROR] saveGFGenDataAsJson - ${error.stack}`);
    return null;
  }
}


function loadGFGenDataFromJson(nameOrId) {
  /*
  BackupシートからGF-Genのデータを復元する
  値のみを復元し、書式は引き継がない
  入力値がID形式の場合は自動的にID復元を実行
  
  Args:
    nameOrId(string): バックアップ名またはバックアップID
  
  Returns:
    None
  */
  
  // ID形式かどうかを判定
  if (isBackupId(nameOrId)) {
    writeLog('', `[INFO] loadGFGenDataFromJson - ID形式を検出、ID復元を実行: ${nameOrId}`);
    loadGFGenDataFromJsonById(nameOrId);
    return;
  }
  
  // 以下、Name指定の復元処理
  writeLog('', `[INFO] loadGFGenDataFromJson - GF-Gen復元開始（Name指定）: ${nameOrId}`);
  
  try {
    const data = loadJsonFromBackupSheet(nameOrId, 'GFGEN');
    
    if (!data) {
      throw new Error(`バックアップ "${nameOrId}" が見つかりません`);
    }
    
    const gfGenSheet = getGFGen();
    
    if (!gfGenSheet) {
      throw new Error(`${SHEET_NAMES.GF_GEN}シートが見つかりません`);
    }
    
    // データを復元
    for (const rangeNotation in data) {
      gfGenSheet.getRange(rangeNotation).setValues(data[rangeNotation]);
    }
    
    writeToastToCell(`GF-Genを復元: ${nameOrId}`, '[INFO] loadGFGenDataFromJson', 3);
    
  } catch (error) {
    const errorMsg = `GF-Gen復元エラー: ${error.message}`;
    writeToastToCell(errorMsg, '[ERROR] loadGFGenDataFromJson', 5);
    writeLog('', `[ERROR] loadGFGenDataFromJson - ${error.stack}`);
  }
}


function loadGFGenDataFromJsonById(backupId) {
  /*
  BackupシートからGF-GenのデータをIDで復元する
  値のみを復元し、書式は引き継がない
  
  Args:
    backupId(string): バックアップID
  
  Returns:
    None
  */
  
  writeLog('', `[INFO] loadGFGenDataFromJsonById - GF-Gen復元開始: ID ${backupId}`);
  
  try {
    const jsonData = loadJsonFromBackupSheetById(backupId);
    
    if (!jsonData) {
      writeToastToCell(`バックアップが見つかりません: ID ${backupId}`, '[ERROR] loadGFGenDataFromJsonById', 5);
      return;
    }
    
    const gfGenSheet = getGFGen();
    
    if (!gfGenSheet) {
      throw new Error(`${SHEET_NAMES.GF_GEN}シートが見つかりません`);
    }
    
    // データを復元
    for (const rangeNotation in jsonData) {
      gfGenSheet.getRange(rangeNotation).setValues(jsonData[rangeNotation]);
    }
    
    writeToastToCell(`GF-Genを復元: ID ${backupId}`, '[INFO] loadGFGenDataFromJsonById', 3);
    
  } catch (error) {
    const errorMsg = `GF-Gen復元エラー: ${error.message}`;
    writeToastToCell(errorMsg, '[ERROR] loadGFGenDataFromJsonById', 5);
    writeLog('', `[ERROR] loadGFGenDataFromJsonById - ${error.stack}`);
  }
}


// ===== ユーティリティ関数 =====

function getLatestBackupInfo(name = null, type = null) {
  /*
  最新のバックアップ情報を取得
  
  Args:
    name(string): バックアップ名でフィルタ（null の場合は全て）
    type(string): データタイプでフィルタ（null の場合は全て）
  
  Returns:
    object: バックアップ情報（id, name, timestamp, type）、見つからない場合はnull
  */
  
  const backups = listBackups(name, type);
  
  if (backups.length === 0) {
    writeLog('', `[INFO] getLatestBackupInfo - バックアップが見つかりません (Name: ${name || 'all'}, Type: ${type || 'all'})`);
    return null;
  }
  
  const latest = backups[0];  // 既にタイムスタンプ降順でソート済み
  writeLog('', `[INFO] getLatestBackupInfo - 最新バックアップ: ${latest.name} (ID: ${latest.id}, ${latest.timestamp})`);
  
  return latest;
}


function showBackupList(type = null, limit = 10) {
  /*
  バックアップ一覧をログに表示
  
  Args:
    type(string): データタイプでフィルタ（null の場合は全て）
    limit(number): 表示件数（デフォルト: 10）
  
  Returns:
    None
  */
  
  const backups = listBackups(null, type);
  
  if (backups.length === 0) {
    writeToastToCell('バックアップが見つかりません', '[INFO] showBackupList', 3);
    return;
  }
  
  const displayCount = Math.min(limit, backups.length);
  let message = `バックアップ一覧 (${backups.length}件中${displayCount}件表示):\n`;
  
  for (let i = 0; i < displayCount; i++) {
    const b = backups[i];
    const date = new Date(b.timestamp);
    const dateStr = Utilities.formatDate(date, 'JST', 'yyyy/MM/dd HH:mm:ss');
    message += `\n[${i + 1}] ${b.type} | ${b.name} | ${dateStr}\n    ID: ${b.id}`;
  }
  
  writeLog('', message);
  writeToastToCell(`バックアップ一覧をログに出力しました (${displayCount}件)`, '[INFO] showBackupList', 3);
}
