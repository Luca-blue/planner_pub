/*
-----------------------------------------------------------------------------------------------------------------------
VQ GF-Gen連携スクリプト
GF-Gen 3.0シートからデータを取得し、VQシートのA列に自動入力する
*/

// ===== メイン処理 =====

function handleGFGenEdit(e) {
  /*
  GF-Genシートでのセル編集を処理する（Main.jsのonEditWithAuth内から呼び出される）
  C4またはC6のチェックボックスがオンになったらデータ処理を実行
  C4またはC7のチェックボックスがオンになったらForm作成を実行
  
  Args:
    e(object-oneditEvent): 編集イベント情報
  
  Returns:
    None
  */
  
  const range = e.range;
  const activeCell = range.getA1Notation();
  const value = e.value;
  
  // チェックボックスがオンになった場合のみ実行
  const isChecked = value === true || value === 'true' || value === 'TRUE';
  if (!isChecked) return;
  
  const sheet = getGFGen();
  
  // データ取り込みトリガー（C4, C6）
  if (GF_GEN_CONFIG.TRIGGER_CELLS.includes(activeCell)) {
    try {
      // データ処理を実行
      processGFGenData(sheet);
      
      // 完了後、チェックボックスをオフ
      range.setValue(false);
      
      // 追加された単語を検索してVQで表示
      writeToastToCell('GF-Genデータの取り込みが完了しました', '[INFO] handleGFGenEdit', 3);
      const startRow = VQ_CONFIG.DATA_START_ROW;
      const vq_sheet = getVQ();
      const lastRow = vq_sheet.getLastRow();
      const numRows = lastRow - startRow + 1;
      handleBatchWordLookup(vq_sheet, startRow, numRows);
      
    } catch (error) {
      // エラー時もチェックボックスをオフ
      range.setValue(false);
      writeToastToCell(`データ取り込みエラー: ${error.message}`, '[ERROR] handleGFGenEdit', 5);
    }
  }
  
  // Form作成トリガー（C4, C7）
  if (GF_GEN_CONFIG.FORM_CREATE_TRIGGERS.includes(activeCell)) {
    try {
      // Google Form作成
      createGoogleForm();
      
      // 完了後、チェックボックスをオフ
      range.setValue(false);
      
    } catch (error) {
      // エラー時もチェックボックスをオフ
      range.setValue(false);
      writeToastToCell(`Form作成エラー: ${error.message}`, '[ERROR] handleGFGenEdit', 5);
    }
  }
  
  // GF-Genバックアップ保存（C8, C4, C7）
  if (BACKUP_CONFIG.GFGEN_BACKUP.SAVE_TRIGGER_CELLS.includes(activeCell)) {
    try {
      saveGFGenDataAsJson(null);  // 保存名は自動決定
      range.setValue(false);
        
    } catch (error) {
      range.setValue(false);
      writeLog('', `[ERROR] handleGFGenEdit - バックアップエラー: ${error.message}`);
    }
  }
  
  // GF-Genバックアップ復元 - 自動判定（C10）
  // G11の値がID形式ならID復元、それ以外はName復元
  if (activeCell === BACKUP_CONFIG.GFGEN_BACKUP.LOAD_TRIGGER_CELL && isChecked) {
    try {
      const nameOrId = String(sheet.getRange(BACKUP_CONFIG.GFGEN_BACKUP.LOAD_NAME_CELL).getValue()).trim();
      if (nameOrId) {
        loadGFGenDataFromJson(nameOrId);  // 内部で自動判定
      } else {
        writeToastToCell('復元する名前またはIDを入力してください（G11）', '[INFO] handleGFGenEdit', 3);
      }
      
      // 完了後、チェックボックスをオフ
      range.setValue(false);
      
    } catch (error) {
      range.setValue(false);
      writeLog('', `[ERROR] handleGFGenEdit - 復元エラー: ${error.message}`);
    }
  }
}


function processGFGenData(gfGenSheet) {
  /*
  GF-Genシートからデータを取得し、VQシートに書き込む
  
  Args:
    gfGenSheet(object-sheet): GF-Genシート
  
  Returns:
    None
  */
  
  writeLog('', '[INFO] processGFGenData - データ処理を開始');
  
  if (!gfGenSheet) {
    throw new Error(`${SHEET_NAMES.GF_GEN}シートが見つかりません`);
  }
  
  // 番号範囲を取得（自動補填）
  const numbers = getNumberRanges(gfGenSheet);
  writeLog('', `[INFO] processGFGenData - 番号データ取得完了: ${numbers.length}件`);
  
  // テキスト・単語を取得
  const texts = getTextData(gfGenSheet);
  writeLog('', `[INFO] processGFGenData - テキストデータ取得完了: ${texts.length}件`);
  
  // データを結合（番号 → テキストの順）
  const allData = [...numbers, ...texts];
  
  if (allData.length === 0) {
    writeToastToCell('取り込むデータがありません', '[INFO] processGFGenData', 3);
    return;
  }
  
  // VQシートに書き込み
  writeToVQSheet(allData);
  
  writeLog('', `[INFO] processGFGenData - 処理完了: 合計${allData.length}件のデータをVQシートに書き込み`);
}


// ===== 番号範囲の取得と補填 =====

function getNumberRanges(sheet) {
  /*
  番号範囲を取得し、開始から終了までの数字を自動補填する
  
  Args:
    sheet(object-sheet): GF-Genシート
  
  Returns:
    Array<number>: 補填された全ての番号
  */
  
  const allNumbers = [];
  
  // E26:H28を1回で取得（最適化）
  let numberRangeValues;
  try {
    numberRangeValues = sheet.getRange('E26:H28').getValues();
    // numberRangeValues[0] = [E26, F26, G26, H26]
    // numberRangeValues[1] = [E27, F27, G27, H27]
    // numberRangeValues[2] = [E28, F28, G28, H28]
  } catch (error) {
    writeLog('', `[ERROR] getNumberRanges - 範囲取得エラー: ${error.message}`);
    return allNumbers;
  }
  
  for (let i = 0; i < GF_GEN_CONFIG.NUMBER_RANGES.length; i++) {
    const rangeConfig = GF_GEN_CONFIG.NUMBER_RANGES[i];
    const rowIndex = i;  // 0, 1, 2
    
    try {
      const startValue = numberRangeValues[rowIndex][0];  // E列（インデックス0）
      let endValue = numberRangeValues[rowIndex][1];      // F列（インデックス1）
        
      if (!endValue) {
        endValue = numberRangeValues[rowIndex][3];        // H列（インデックス3）
      }
          
      // 空欄ならスキップ
      if (!startValue || !endValue) {
        writeLog('', `[INFO] getNumberRanges - 範囲${i + 1}（行${26 + rowIndex}）はスキップ（空欄）`);
        continue;
      }
      
      // 数値に変換
      const start = Number(startValue);
      const end = Number(endValue);
      
      // 数値でない場合はスキップ
      if (isNaN(start) || isNaN(end)) {
        writeLog('', `[WARN] getNumberRanges - 範囲${i + 1}は数値ではありません（${startValue}, ${endValue}）`);
        continue;
      }
      
      // 開始 > 終了の場合はスキップ
      if (start > end) {
        writeLog('', `[WARN] getNumberRanges - 範囲${i + 1}は開始>終了です（${start} > ${end}）`);
        continue;
      }
      
      // 範囲を補填
      const count = end - start + 1;
      for (let num = start; num <= end; num++) {
        allNumbers.push(num);
      }
      
      writeLog('', `[INFO] getNumberRanges - 範囲${i + 1}（${start}〜${end}）: ${count}件追加`);
      
    } catch (error) {
      writeLog('', `[ERROR] getNumberRanges - 範囲${i + 1}の処理エラー: ${error.message}`);
      continue;
    }
  }
  
  return allNumbers;
}


// ===== テキストデータの取得 =====

function getTextData(sheet) {
  /*
  指定範囲からテキスト・単語データを取得する
  空欄はフィルタリングして除外
  
  Args:
    sheet(object-sheet): GF-Genシート
  
  Returns:
    Array<string>: 取得したテキスト・単語
  */
  
  const allTexts = [];
  
  // L17:T32を1回で取得（最適化）
  try {
    const allTextValues = sheet.getRange('L17:T32').getValues();
    // L列: インデックス0, O列: インデックス3, R列: インデックス6
    const targetColumns = [0, 3, 6];
    
    for (let colIndex of targetColumns) {
      const columnValues = allTextValues
        .map(row => row[colIndex])         // 該当列を抽出
        .map(v => String(v).trim())
        .filter(v => v !== '' && v !== 'null' && v !== 'undefined');
      
      allTexts.push(...columnValues);
      
      const columnLabel = ['L', 'O', 'R'][targetColumns.indexOf(colIndex)];
      writeLog('', `[INFO] getTextData - ${columnLabel}列: ${columnValues.length}件追加`);
    }
    
  } catch (error) {
    writeLog('', `[ERROR] getTextData - テキスト範囲取得エラー: ${error.message}`);
  }
  
  return allTexts;
}


// ===== VQシートへの書き込み =====

function writeToVQSheet(data) {
  /*
  VQシートのA列にデータを一括書き込み
  既存データは全てクリア
  
  Args:
    data(Array): 書き込むデータ（番号またはテキスト）
  
  Returns:
    None
  */
  
  const vqSheet = getVQ();
  
  if (!vqSheet) {
    throw new Error(`${SHEET_NAMES.VQ}シートが見つかりません`);
  }
  
  const startRow = VQ_CONFIG.DATA_START_ROW;
  const inputCol = VQ_CONFIG.INPUT_COLUMN;
  
  // 既存データをクリア（データ開始行から下全て）
  const lastRow = vqSheet.getLastRow();
  if (lastRow >= startRow) {
    const clearRowCount = lastRow - startRow + 1;
    vqSheet.getRange(startRow, inputCol, clearRowCount, 1).clearContent();
    writeLog('', `[INFO] writeToVQSheet - 既存データをクリア: ${clearRowCount}行`);
  }
  
  // データを2次元配列に変換
  const values = data.map(item => [item]);
  
  // 一括書き込み
  const targetRange = vqSheet.getRange(startRow, inputCol, values.length, 1);
  targetRange.setValues(values);
  
  writeLog('', `[INFO] writeToVQSheet - VQシートに${values.length}件書き込み完了`);
}
