function background(sheet_list1 = ""){
/*
指定されたシートの背景色を自動変更する

Args:
  sheet(object-sheet): 背景色を変更するシート

Returns:
  None
*/
  console.time('background');
  if(sheet_list1 === "") sheet_list1 = getList1();
  writeLog('', '[INFO, background] 背景色の変更を開始');
  const output = getOutput();
  const checking_cells_array = sheet_list1.getRange(RANGES.LIST1_CHECK).getValues().flat();

  for(let subject = 0; subject < 5; subject++) {
    const column = 4 + 8 * subject;
    for(let dateR = 0; dateR < 6; dateR++){
      const row = 11 + 8 * dateR;
      const checking_cell = checking_cells_array[8*subject+dateR];
      if(checking_cell === "1年" || checking_cell === "地理"){
        fillRange(output,row,column,subject,0);
      }
      else if (checking_cell === "2年" || checking_cell === "歴史") {
        fillRange(output,row,column,subject,1);
      }
      else if(checking_cell === "3年" || checking_cell === "公民"){
        fillRange(output,row,column,subject,2);
      }
    }
    writeToastToCell(`変更中：${6*(subject+1)}/30 `,'[INFO, background] ', 3);
  }
  writeToastToCell('背景色の変更が完了','[INFO, background] ', 3);
  console.timeEnd('background');
}



function fillRange(sheetName,startRow,startColumn,i,colorNumber){
/*
指定された範囲に背景色を適用する補助関数

Args:
  sheetName(object-sheet): 背景色を適用するシート
  startRow(number): 開始行番号
  startColumn(number): 開始列番号
  i(number): 色のセットインデックス（0-4）
  colorNumber(number): 色のバリエーションインデックス（0-2）

Returns:
  None
*/
  console.time('fillRange');
  const colors = [
    ['#F8F0FF', '#DDBFEF', '#C18FDF'],
    ['#E8F4FD', '#B3DBFF', '#7DBFFF'],
    ['#FFF0F5', '#FFCCE0', '#FFA5C8'],
    ['#F0F8F0', '#BFECC0', '#8FD991'],
    ['#FFFBF0', '#FFE9A8', '#FFD666']
  ];
  sheetName.getRange(startRow, startColumn, 1, 5).setBackground(colors[i][colorNumber]);
  sheetName.getRange(startRow - 5, startColumn + 1, 1, 4).setBackground(colors[i][colorNumber]);
  sheetName.getRange(startRow - 4, startColumn + 1, 4, 1).setBackground(colors[i][colorNumber]);
  sheetName.getRange(startRow - 4, startColumn + 4, 4, 1).setBackground(colors[i][colorNumber]);
  sheetName.getRange(startRow - 3, startColumn, 3, 1).setBackground(colors[i][colorNumber]);
  console.timeEnd('fillRange');
  return;
}
