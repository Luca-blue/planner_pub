/*
-----------------------------------------------------------------------------------------------------------------------
VQ (Vocabulary & Question) メインスクリプト
単語検索・問題検索の中心的な処理を管理
*/

// ===== シートとセルの設定（ここで一元管理）=====
const VQ_SHEET_NAME = SHEET_NAMES.VQ;
const VQ_SETTINGS_SHEET_NAME = SHEET_NAMES.VQ_SETTINGS;
const VQ_INPUT_COL = VQ_CONFIG.INPUT_COLUMN;
const VQ_OUTPUT_ID_COL = VQ_CONFIG.OUTPUT_ID_COL;            // C列：ID
const VQ_OUTPUT_DATA_COL = VQ_CONFIG.OUTPUT_DATA_START_COL;  // D列：データ開始
const VQ_HEADER_ROW = VQ_CONFIG.HEADER_ROW;
const VQ_DATA_START_ROW = VQ_CONFIG.DATA_START_ROW;

// ===== 単語情報を表示 =====

function showWordInfo(sheet, wordId, outputRow) {
  /*
  A列に入力された単語IDまたは単語から情報を検索し、同じ行のB列以降に1行で表示する
  
  Args:
    sheet(object-sheet): 対象のVQシート
    wordId(string): 検索する単語のIDまたは単語そのもの
    outputRow(number): 出力する行番号
  
  Returns:
    None
  */
  
  if (!sheet || !wordId) {
    writeToastToCell('シートまたは単語IDが未定義', '[ERROR] showWordInfo', 3);
    return;
  }

  let data;
  try {
    data = getWordData();
  } catch (err) {
    const errorMsg = `単語データの取得に失敗: ${err.message}`;
    writeToastToCell(errorMsg, '[ERROR] showWordInfo', 5);
    sheet.getRange(outputRow, VQ_OUTPUT_COL).setValue(errorMsg);
    return;
  }

  // IDでの検索を試みる
  let entry = data[wordId];
  
  // IDで見つからない場合は単語そのもので検索
  if (!entry) {
    const searchWord = String(wordId).toLowerCase().trim();
    for (const id in data) {
      if (data[id].word && data[id].word.toLowerCase() === searchWord) {
        entry = data[id];
        break;
      }
    }
  }

  // それでも見つからない場合
  if (!entry) {
    const notFoundMsg = `該当する単語が見つかりません: ${wordId}`;
    writeLog('', `[INFO] showWordInfo - ${notFoundMsg}`);
    // C～I列（ID + 6データ列）を1回で設定（最適化）
    const errorOutput = [['', notFoundMsg, '', '', '', '', '']];
    sheet.getRange(outputRow, VQ_OUTPUT_ID_COL, 1, 7).setValues(errorOutput);
    return;
  }

  // C列にID、D列以降に1行で情報を表示
  const foundId = Object.keys(data).find(id => data[id] === entry) || wordId;
  
  // C～I列（ID + 6データ列）を1回で設定（最適化）
  const fullOutput = [[
    foundId,                                  // C列: ID
    entry.word        || '',                  // D列: word
    entry.meaning     || '',                  // E列: meaning
    entry.pos         || '',                  // F列: pos
    entry.rank        || '',                  // G列: rank
    (entry.example     || []).join(' / '),    // H列: example
    (entry.translation || []).join(' / ')     // I列: translation
  ]];
  
  sheet.getRange(outputRow, VQ_OUTPUT_ID_COL, 1, 7).setValues(fullOutput);
  writeLog('', `[INFO] showWordInfo - 単語情報を表示: ${entry.word || wordId} (行${outputRow})`);
}


// ===== バッチ処理で複数単語を一括検索 =====

function handleBatchWordLookup(sheet, startRow, numRows) {
  /*
  複数行の単語を一括で検索して表示する（高速化のためバッチ処理）
  
  Args:
    sheet(object-sheet): VQシート
    startRow(number): 開始行
    numRows(number): 処理する行数
  
  Returns:
    None
  */
  
  writeLog('', `[INFO] handleBatchWordLookup - バッチ処理開始: ${numRows}行 (行${startRow}〜${startRow + numRows - 1})`);
  
  // 単語データを一度だけ取得
  let data;
  try {
    data = getWordData();
  } catch (err) {
    const errorMsg = `単語データの取得に失敗: ${err.message}`;
    writeToastToCell(errorMsg, '[ERROR] handleBatchWordLookup', 5);
    return;
  }
  
  // 入力値を一括取得
  const inputRange = sheet.getRange(startRow, VQ_INPUT_COL, numRows, 1);
  const inputValues = inputRange.getValues();
  
  // 出力用の2次元配列を準備（ID用とデータ用）
  const idOutputValues = [];
  const dataOutputValues = [];
  
  // 各行を処理
  for (let i = 0; i < numRows; i++) {
    const wordId = String(inputValues[i][0]).trim();
    
    if (!wordId) {
      // 空欄の場合は空の配列を追加
      idOutputValues.push(['']);
      dataOutputValues.push(['', '', '', '', '', '']);
      continue;
    }
    
    // IDで検索
    let entry = data[wordId];
    let foundId = wordId;
    
    // IDで見つからない場合は単語名で検索
    if (!entry) {
      const searchWord = wordId.toLowerCase();
      for (const id in data) {
        if (data[id].word && data[id].word.toLowerCase() === searchWord) {
          entry = data[id];
          foundId = id;
          break;
        }
      }
    }
    
    // 見つからない場合
    if (!entry) {
      idOutputValues.push(['']);
      dataOutputValues.push([`該当なし: ${wordId}`, '', '', '', '', '']);
      continue;
    }
    
    // IDを追加
    idOutputValues.push([foundId]);
    
    // データを配列に追加
    dataOutputValues.push([
      entry.word        || '',
      entry.meaning     || '',
      entry.pos         || '',
      entry.rank        || '',
      (entry.example     || []).join(' / '),
      (entry.translation || []).join(' / ')
    ]);
  }
  
  // 一括で出力（高速化）
  // C列にID
  const idOutputRange = sheet.getRange(startRow, VQ_OUTPUT_ID_COL, numRows, 1);
  idOutputRange.setValues(idOutputValues);
  
  // D列以降にデータ
  const dataOutputRange = sheet.getRange(startRow, VQ_OUTPUT_DATA_COL, numRows, 6);
  dataOutputRange.setValues(dataOutputValues);
  
  writeLog('', `[INFO] handleBatchWordLookup - バッチ処理完了: ${numRows}行処理`);
  writeToastToCell(`${numRows}件の単語を検索しました`, '[INFO] handleBatchWordLookup', 2);
}


// ===== VQシート用のonEdit処理（Main.jsから呼び出される）=====

function handleVQEdit(e) {
  /*
  VQシートでのセル編集を処理する（Main.jsのonEditWithAuth内から呼び出される）
  A列のどの行でも入力可能で、同じ行のB列以降に結果を表示
  複数行の一括入力にも対応（バッチ処理で高速化）
  
  Args:
    e(object-oneditEvent): 編集イベント情報
  
  Returns:
    None
  */
  
  const range = e.range;
  const startColumn = range.getColumn();
  const startRow = range.getRow();
  const numRows = range.getNumRows();
  const numColumns = range.getNumColumns();
  
  // A列（INPUT_COLUMN）以外は処理しない
  if (startColumn !== VQ_INPUT_COL || numColumns !== 1) return;
  
  // ヘッダー行は処理しない
  if (startRow <= VQ_HEADER_ROW) return;
  
  const sheet = getVQ();
  
  // 単一セルの場合は従来通りの処理
  if (numRows === 1) {
    const wordId = String(range.getValue()).trim();
    
    // 空欄なら同じ行の出力エリアをクリア
    if (!wordId) {
      sheet.getRange(startRow, VQ_OUTPUT_COL, 1, 6).clearContent();
      return;
    }
    
    // 同じ行のB列以降に結果を表示
    showWordInfo(sheet, wordId, startRow);
    return;
  }
  
  // 複数行の場合はバッチ処理
  handleBatchWordLookup(sheet, startRow, numRows);
}

