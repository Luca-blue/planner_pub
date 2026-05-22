function reset(sheet) {
/*
指定されたシートのリストをクリアし、指定行に下線を引き、チェックボックスをOFFに戻す

Args:
	sheet(object-sheet): リストをクリアするシート
	range(object-range): チェックボックスのセル

Returns:
	None
*/
    console.time('reset');
    writeLog('', `[INFO, reset] リスト"${sheet.getName()}"のクリアを開始`);
    const clearRangeList = ['G3:O40', 'C3:E40']; // クリアする範囲
    const borderRows = [8, 16, 24, 32, 40];   // 下線を引く行
    const borderStartCol = 1;                 // A列
    const borderEndCol = 16;                  // P列

    // 1) G3:O40 と C3:E40 をクリア
    sheet.getRangeList(clearRangeList).clearContent();

    // 2) A〜Pの指定行の下側に枠線
    const numCols = borderEndCol - borderStartCol + 1;
    borderRows.forEach(row => {
    const r = sheet.getRange(row, borderStartCol, 1, numCols);
    r.setBorder(
        null, null, true, null, null, null,
        'black',
        SpreadsheetApp.BorderStyle.SOLID_MEDIUM
    );
    });
    writeLog('', `[INFO, reset] リスト"${sheet.getName()}"のクリアが完了`);
    // トースト通知
    writeToastToCell(`リスト"${sheet.getName()}"のクリアが完了`, `[INFO, reset] `, 3);
    console.timeEnd('reset');
}



function auto_fill(list1_data_array){
/*
リストをもとに自動で補填する関数

Args:
  list1_data_array(Arr[any]): リスト1の対象範囲内の値を取得した配列 / 2次元配列のみ対応

Retuens:
  None
*/
    const allow_letter = [
        ["[", "[", "]"], 
        ["(", "(", ")"], 
        ["要", "要点", ""]
    ];
    const trimmed_list1_array = list1_data_array.map(row => row.filter(x => x !== ""));
    for(let row = 0; row < list1_data_array.length - 1; row++){
        if (trimmed_list1_array[row].length !== 0 
            && trimmed_list1_array[row+1].length !== 0 
            && trimmed_list1_array[row].length === 1){
            const end = trimmed_list1_array[row][trimmed_list1_array[row].length-1];
            const next_begin = trimmed_list1_array[row+1][0];
            const end_first_letter = String(end).slice(0,1);
            const begin_first_letter = String(next_begin).slice(0,1);
            let filled = false;
            for(let letter = 0; letter < allow_letter.length; letter++){
                const end_letter_num = Number(String(end).replaceAll(allow_letter[letter][1], "").replaceAll(allow_letter[letter][2], ""));
                const begin_letter_num = Number(String(next_begin).replaceAll(allow_letter[letter][1], "").replaceAll(allow_letter[letter][2], ""));
                if (end_first_letter === allow_letter[letter][0]
                    && begin_first_letter === allow_letter[letter][0]
                    && String(end).length === String(next_begin).length
                    && begin_letter_num - end_letter_num > 1
                    && begin_letter_num - end_letter_num <= 8){
                    const padded = [];
                    for(let needed_num = begin_letter_num - 1; needed_num >= end_letter_num ; needed_num--){
                        padded.unshift(`${allow_letter[letter][1]}${needed_num}${allow_letter[letter][2]}`);
                    }
                    list1_data_array[row] = padded.concat(new Array(8 - padded.length).fill(""));
                    filled = true;
                    break;
                }
            }
            if (!filled){
                list1_data_array[row] = trimmed_list1_array[row].concat(new Array(8 - trimmed_list1_array[row].length).fill(""));
            }
        }else{
            list1_data_array[row] = trimmed_list1_array[row].concat(new Array(8 - trimmed_list1_array[row].length).fill(""));
        }
    }
    return list1_data_array;
}
