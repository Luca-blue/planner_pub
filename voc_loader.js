/*
-----------------------------------------------------------------------------------------------------------------------
VQ データローダー
JSONデータをキャッシュを使って効率的に読み込む
*/

// ===== データ取得の公開関数 =====

function getWordData() {
  /*
  単語データを取得する（キャッシュから、またはDriveから）
  
  Returns:
    object: 単語データのJSONオブジェクト
  */
  return _loadJson(VQ_CONFIG.CACHE_KEY_WORDS, _getConfig('words_file_id'));
}


function getQuestionData() {
  /*
  問題データを取得する（キャッシュから、またはDriveから）
  
  Returns:
    object: 問題データのJSONオブジェクト
  */
  return _loadJson(VQ_CONFIG.CACHE_KEY_QUESTIONS, _getConfig('questions_file_id'));
}


// ===== 内部関数（JSONロード処理）=====

function _loadJson(cacheKey, fileId) {
  /*
  JSONデータをキャッシュまたはDriveから読み込む
  大きなJSONはチャンク分割してキャッシュに保存
  
  Args:
    cacheKey(string): キャッシュのキー名
    fileId(string): Google DriveのファイルID
  
  Returns:
    object: パース済みJSONオブジェクト
  */
  
  const cache = CacheService.getScriptCache();

  // チャンク数を確認
  const chunkCount = cache.get(cacheKey + '_chunks');

  if (chunkCount) {
    // キャッシュから分割データを結合して返す
    const numChunks = Number(chunkCount);
    const keys = Array.from({length: numChunks}, (_, i) => cacheKey + '_' + i);
    const chunks = cache.getAll(keys);
    const raw = keys.map(k => chunks[k] || '').join('');
    
    if (raw) {
      writeLog('', `[INFO] _loadJson - キャッシュからデータを読み込み: ${cacheKey} (${numChunks}チャンク)`);
      return JSON.parse(raw);
    }
  }

  // キャッシュになければDriveから取得
  writeToastToCell(`Driveからデータを読み込み中: ${cacheKey}`, '[INFO] _loadJson', 3);
  
  try {
    const raw = DriveApp.getFileById(fileId).getBlob().getDataAsString();
    _saveToCache(cacheKey, raw);
    writeToastToCell(`データの読み込み完了: ${cacheKey}`, '[INFO] _loadJson', 2);
    return JSON.parse(raw);
  } catch (err) {
    const errorMsg = `Driveからの読み込み失敗: ${err.message}`;
    writeToastToCell(errorMsg, '[ERROR] _loadJson', 5);
    throw new Error(errorMsg);
  }
}


function _saveToCache(cacheKey, raw) {
  /*
  データをチャンク分割してキャッシュに保存
  
  Args:
    cacheKey(string): キャッシュのキー名
    raw(string): 保存する生データ（JSON文字列）
  
  Returns:
    None
  */
  
  const cache = CacheService.getScriptCache();
  const chunkSize = VQ_CONFIG.CHUNK_SIZE;

  // チャンクに分割
  const chunks = [];
  for (let i = 0; i < raw.length; i += chunkSize) {
    chunks.push(raw.substring(i, i + chunkSize));
  }

  // 各チャンクをキャッシュに保存
  const entries = {};
  chunks.forEach((chunk, i) => {
    entries[cacheKey + '_' + i] = chunk;
  });
  entries[cacheKey + '_chunks'] = String(chunks.length);
  
  cache.putAll(entries, VQ_CONFIG.CACHE_DURATION);
  writeLog('', `[INFO] _saveToCache - キャッシュに保存: ${cacheKey} (${chunks.length}チャンク, ${VQ_CONFIG.CACHE_DURATION}秒)`);
}


// ===== キャッシュクリア =====

function clearVQCache() {
  /*
  VQ関連のキャッシュを全てクリアする
  
  Returns:
    None
  */
  
  const cache = CacheService.getScriptCache();
  const keysToRemove = [
    VQ_CONFIG.CACHE_KEY_WORDS,
    VQ_CONFIG.CACHE_KEY_QUESTIONS,
    VQ_CONFIG.CACHE_KEY_WORDS + '_chunks',
    VQ_CONFIG.CACHE_KEY_QUESTIONS + '_chunks'
  ];
  
  // チャンクも含めて削除
  const wordChunks = cache.get(VQ_CONFIG.CACHE_KEY_WORDS + '_chunks');
  const questionChunks = cache.get(VQ_CONFIG.CACHE_KEY_QUESTIONS + '_chunks');
  
  if (wordChunks) {
    for (let i = 0; i < Number(wordChunks); i++) {
      keysToRemove.push(VQ_CONFIG.CACHE_KEY_WORDS + '_' + i);
    }
  }
  
  if (questionChunks) {
    for (let i = 0; i < Number(questionChunks); i++) {
      keysToRemove.push(VQ_CONFIG.CACHE_KEY_QUESTIONS + '_' + i);
    }
  }
  
  cache.removeAll(keysToRemove);
  
  // VQ設定のプロパティもクリア
  props.deleteProperty('config_words_file_id');
  props.deleteProperty('config_questions_file_id');
  
  writeToastToCell('VQキャッシュをクリアしました', '[INFO] clearVQCache', 4);
}


// ===== 設定の読み込み =====

function _getConfig(key) {
  /*
  VQ_Settingsシートから設定を読み込む
  プロパティにキャッシュして高速化
  セルの位置はConstants.jsのVQ_CONFIGで定義
  
  Args:
    key(string): 設定キー（'words_file_id' or 'questions_file_id'）
  
  Returns:
    string: 設定値（ファイルID）
  */
  
  const propKey = 'config_' + key;

  // プロパティキャッシュから取得
  const cached = props.getProperty(propKey);
  if (cached) {
    return cached;
  }

  // シートから取得
  const sheet = getVQSettings();
  if (!sheet) {
    const errorMsg = `「${VQ_SETTINGS_SHEET_NAME}」シートが見つかりません`;
    writeToastToCell(errorMsg, '[ERROR] _getConfig', 5);
    throw new Error(errorMsg);
  }

  // Constants.jsで定義された位置から設定を読み取る
  const keyCol = VQ_CONFIG.SETTINGS_KEY_COL;
  const valueCol = VQ_CONFIG.SETTINGS_VALUE_COL;
  const startRow = VQ_CONFIG.SETTINGS_DATA_START_ROW;
  
  const data = sheet.getDataRange().getValues();
  
  // データ開始行から検索
  for (let i = startRow - 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[keyCol - 1]).trim() === key) {
      const value = String(row[valueCol - 1]).trim();
      if (!value) {
        const errorMsg = `"${key}" が空です。ファイルIDを入力してください`;
        writeToastToCell(errorMsg, '[ERROR] _getConfig', 5);
        throw new Error(errorMsg);
      }
      props.setProperty(propKey, value);
      writeLog('', `[INFO] _getConfig - 設定を読み込み: ${key} = ${value} (行${i + 1})`);
      return value;
    }
  }
  
  const errorMsg = `設定キー "${key}" が見つかりません`;
  writeToastToCell(errorMsg, '[ERROR] _getConfig', 5);
  throw new Error(errorMsg);
}
