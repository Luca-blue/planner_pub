function updateRangeCacheForOutput(){
/*
アウトプットシートの書き込み範囲を全て確認しキャッシュとしてサーバープロパティに保存する関数

Args:
	None

Returns:
	None: すべてプロパティサービスに保存
*/
    console.time('updateRangeCacheForOutput');
    if (!locks.tryLock(10000)) {
        writeLog('', `[WARN, updateRangeCacheForOutput] ほかの処理が実行中のため中断`);
        console.timeEnd('updateRangeCacheForOutput');
        return;
        }
        try {
        writeToastToCell(`キャッシュの更新を開始`, '[INFO updateRangeCacheForOutput] ', 10);

        console.time('get_output_infomation');
        const output_sheet = getOutput();

        let total_height  = 0, total_width = 0;
        let row_display_data = [""], column_display_data = [""], height_data = [""], width_data = [""];

        console.time('height');
        for (let r = 1; r <= numRows; r++) {
            row_display_data[r] = output_sheet.isRowHiddenByUser(r) ? 0 : 1;
            let row_height;
            try {row_height = output_sheet.getRowHeight(r);}
            catch(e) {
                row_height = 0;
                writeToastToCell('処理を中止: キャッシュの更新中に問題が発生', '[ERROR updateRangeCacheForOutput]', 10); 
                return;
            }
            height_data[r] = row_height;
            total_height += row_height;
        }
        height_data[0] = total_height;
        console.timeEnd('height');

        console.time('width');
        for (let c = 1; c <= numCols; c++) {
            column_display_data[c] = output_sheet.isColumnHiddenByUser(c) ? 0 : 1;
            let column_width;
            try {column_width = output_sheet.getColumnWidth(c);}
            catch(e){
                column_width = 0;
                writeToastToCell('処理を中止: キャッシュの更新中に問題が発生', '[ERROR updateRangeCacheForOutput]', 10);
                return;
            }
            width_data[c] = column_width;
            total_width += column_width;
        }
        width_data[0] = total_width;
        console.timeEnd('width');

        const output_sheet_data = {
            "row_display_data"  : row_display_data,
            "column_display_data" : column_display_data,
            "height_data" : height_data,
            "width_data" : width_data
        }
        const json_output_sheet = JSON.stringify(output_sheet_data);
        props.setProperty('sheet_cache', json_output_sheet);
        console.timeEnd('get_output_infomation');
        console.log(json_output_sheet);
        writeToastToCell(`キャッシュの更新を完了`, '[INFO updateRangeCacheForOutput] ', 10);
        writeLog("", `[INFO updateRangeCacheForOutput] キャッシュデータ - ${json_output_sheet}`);
        }finally{
        locks.releaseLock();
        console.timeEnd('updateRangeCacheForOutput');
    }
}



function quick_update_cache(option = 0) { 
/*
アウトプットシートの書き込み範囲のよく変更がある部分のみを確認しキャッシュを更新する関数
簡易的であり高速onEdit内でも使用可、基本この関数を使用し不具合発生時のみすべて更新を行う

Args:
	None

Returns:
	None: すべてプロパティサービスに保存
*/
    console.time('quick_update_cache');
    // マジックナンバー定義
    const fixedCols = [2, 43, 44];     // AQ, AR
    const fixedRows = [2, 3];       // 行2, 行3
    const blockColStart = 7;        // 列ブロックの開始列
    const blockColOffset = 3;       // ブロック内の2番目の列オフセット
    const blockRowStart = 7;        // 行ブロックの開始行
    const blockRowOffset = 3;       // ブロック内の最後の行オフセット
    const blockColInterval = 8;     // 列ブロックの間隔
    const blockRowInterval = 8;     // 行ブロックの間隔

    if (!locks.tryLock(500)) {
        writeLog('', `[WARN, quick_update_cache] ほかの処理が実行中のため中断 - ${lastSheetName} → ${activeSheetName}`);
        return;
    }

    try {
    option === 1
        ? writeToastToCell('簡易キャッシュ更新を開始', '[INFO quick_update_cache]', 10)
        : writeLog("", `[INFO quick_update_cache] 簡易キャッシュ更新を開始`);
    const output_sheet = getOutput();

    let json_output_sheet = props.getProperty('sheet_cache');
    // キャッシュが空の場合は最低限の構造を用意しておく
    if (!json_output_sheet) {
        json_output_sheet = JSON.stringify({
        column_display_data: {},
        row_display_data: {},
        width_data: {},
        height_data: {}
        });
    }
    const output_sheet_data = JSON.parse(json_output_sheet);

    // 固定で扱う列/行を明示的に処理
    try {
        // AQ (43) / AR (44)
        for (const col of fixedCols) {
        if (col <= numCols) {
            output_sheet_data.column_display_data[col] = output_sheet.isColumnHiddenByUser(col) ? 0 : 1;
            output_sheet_data.width_data[col] = output_sheet.getColumnWidth(col);
        }
        }

        // 行 2 / 3
        for (const row of fixedRows) {
        if (row <= numRows) {
            output_sheet_data.row_display_data[row] = output_sheet.isRowHiddenByUser(row) ? 0 : 1;
            output_sheet_data.height_data[row] = output_sheet.getRowHeight(row);
        }
        }
    }catch(e){
        writeLog("", '[WARN quick_update_cache] 固定列/行の取得で問題発生: '+ e.message);
    }

    // 列方向のブロック処理
    for (let main = blockColStart; main <= numCols; main += blockColInterval) {
        const sub = main + blockColOffset;
        try {
            //メインのみ一列非表示だった場合その科目まとめて非表示と見なす
            const main_value = output_sheet.isColumnHiddenByUser(main) ? 0 : 1;
            for (let tarArrNum = main - 4; tarArrNum <= main + 2; tarArrNum++) {
                output_sheet_data.column_display_data[tarArrNum] = main_value;
            }
            output_sheet_data.width_data[main] = output_sheet.getColumnWidth(main);
            output_sheet_data.column_display_data[sub] = output_sheet.isColumnHiddenByUser(sub) ? 0 : 1;
            output_sheet_data.width_data[sub] = output_sheet.getColumnWidth(sub);
        }
        catch(e){
            writeLog("", '[ERROR quick_update_cache] 列幅取得で問題発生: '+ e.message);
        }
    }

    // 行方向のブロック処理
    for (let row = blockRowStart; row <= numRows; row += blockRowInterval) {
        const rowEnd = Math.min(row + blockRowOffset, numRows);
        for (let r = row; r <= rowEnd; r++){
            try {
                output_sheet_data.row_display_data[r] = output_sheet.isRowHiddenByUser(r) ? 0 : 1;
                output_sheet_data.height_data[r] = output_sheet.getRowHeight(r);
            }catch(e){
                writeLog("", '[ERROR quick_update_cache] 行高さ取得で問題発生(行:'+ r +'): '+ e.message);
            }
        }
    }

    json_output_sheet = JSON.stringify(output_sheet_data);
    props.setProperty('sheet_cache', json_output_sheet);
    console.log(json_output_sheet);
    option === 1
        ? writeToastToCell('簡易キャッシュ更新を完了', '[INFO quick_update_cache]', 10)
        : writeLog("", `[INFO quick_update_cache] 簡易キャッシュ更新を完了 - ${json_output_sheet}`);
    }finally{
    locks.releaseLock();
    console.timeEnd('quick_update_cache');
    }
}