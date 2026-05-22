/*
過去に使用していたが、現在は使用していない関数を保存しておくファイル
*/



function updateWidthCache() {
/*
B列からAP列の幅を計算しキャッシュを更新する

Args:
	None

Returns:
	None
*/
  writeLog("", '[INFO, updateWidthCache] B-AP列幅のキャッシュの更新を開始');
  const output = getOutput();
  let totalWidth = 0;
  for (let col = 2; col <= 42; col++) {
    if (!output.isColumnHiddenByUser(col)) {
      totalWidth += output.getColumnWidth(col);
    }
  }
  // PropertiesServiceに保存（実行をまたいでも保持される）
  props.setProperty('cachedWidth', totalWidth.toString());
  writeLog("", `[INFO, updateWidthCache] 列幅のキャッシュを更新が完了 - 合計幅: ${totalWidth}px`);
}



function getMergedCellWidth() {
/*
列幅の合計を計算する

Args:
	None

Returns:
	totalWidth(number): 列幅の合計（ピクセル）
*/
  // PropertiesServiceから取得
  const cached = props.getProperty('cachedWidth');
  if (cached !== null && cached !== '') {
    writeLog('', `[INFO, getMergedCellWidth] 列幅をキャッシュから取得 - 幅: ${cached}px`);
    return parseFloat(cached);  // キャッシュがあれば即返す（0秒）
  }
  // キャッシュがなければ計算
  writeLog('', '[WARN, getMergedCellWidth] 列幅のキャッシュが存在しないため、新規計算開始');
  updateWidthCache();
  const newCached = props.getProperty('cachedWidth');
  return parseFloat(newCached);
}
