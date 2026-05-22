function merge(merge_column,merge_row){
/*
セルを自動で結合する。指定された位置からセル範囲を結合し、背景色を設定してトースト通知を表示する

Args:
	merge_column(number): 結合する列グループのインデックス
	merge_row(number): 結合する行グループのインデックス

Returns:
	None
*/
  console.time('merge');
  const merge_start_column = 3 + merge_column * 8;
  const merge_start_row = 5 + merge_row * 8;
  writeLog("", `[INFO, merge] ${alphabet[merge_start_column-1]}${merge_start_row}:${alphabet[merge_start_column+5]}${merge_start_row + 7}の結合を開始`);
  const output = getOutput();
  const merge_range = output.getRange(merge_start_row, merge_start_column, 8, 7);
  merge_range.clearContent();
  merge_range.merge();
  merge_range.setBackground('#eaeaea');
  writeToastToCell(`${alphabet[merge_start_column-1]}${merge_start_row}:${alphabet[merge_start_column+5]}${merge_start_row + 7}の結合が完了`, '[INFO, merge] ', 10);
  console.timeEnd('merge');
}



function autoMerge(list1_data_array){
/*
リストをもとに空白の列を自動で閉じる関数

Args:
  list1_data_array(Arr[any]): リスト1の対象範囲内の値を取得した配列 / 1次元配列のみ対応

Retuens:
  None
*/
  console.time('autoMerge');
  const output = getOutput();
  for(let merge_column = 0; merge_column < 5; merge_column++) {
    for(let merge_row = 0; merge_row < 6; merge_row++) {
      if(output.isColumnHiddenByUser(merge_column*8+7)) break;
      const tarIdx = merge_column * 8 + merge_row;
      if(list1_data_array[tarIdx] === "") merge(merge_column, merge_row);
    }
  }
  console.timeEnd('autoMerge');
}