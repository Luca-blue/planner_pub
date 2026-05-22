function init(){
/*
Settings(全般)とOutputシート情報をプロパティサービスに保存する関数。主に初回起動のみの使用

Args:
	None

Returns:
	None: すべてプロパティサービスに保存
*/
    console.time('init');
    SpreadsheetApp.getActiveSpreadsheet().toast('処理を開始します。この処理は数分かかる場合があります', '初回起動処理/初期化処理', 30); 
    props.setProperty('last_sheet', `Output,${Date.now().toString()}`);
    console.time('get_settings(general)');
    let generalConfig = {};
    const TSC_keys = Object.keys(TSC);
    const TSC_values = Object.values(TSC);
    const data_array = getSettings().getRange(`${TSC_values[0]}:${TSC_values[TSC_values.length-1]}`).getValues().flat();

    for(let tarArrayNum = 0; tarArrayNum < data_array.length; tarArrayNum++) generalConfig[TSC_keys[tarArrayNum]] = data_array[tarArrayNum];

    const json_generalConfig = JSON.stringify(generalConfig);
    props.setProperty('Settings(general)', json_generalConfig);
    console.timeEnd('get_settings(general)');
    

    console.time('get_output_infomation');
    const output_sheet = getOutput();
    
    // output_sheetがnullの場合はエラー
    if (!output_sheet) {
        SpreadsheetApp.getActiveSpreadsheet().toast('Outputシートが見つかりません', '初回起動処理/初期化処理', 10);
        console.timeEnd('init');
        return;
    }
    
    // numRowsとnumColsを定義
    const numRows = output_sheet.getMaxRows();
    const numCols = output_sheet.getMaxColumns();
    
    let total_height = 0, total_width = 0;
    let row_display_data = [""], column_display_data = [""], height_data = [""], width_data = [""];

    console.time('height');
    for (let r = 1; r <= numRows; r++) {
        row_display_data.push(output_sheet.isRowHiddenByUser(r) ? 0 : 1);
        let row_height;
        try {row_height = output_sheet.getRowHeight(r);}
        catch(e) {
            row_height = 0;
            SpreadsheetApp.getActiveSpreadsheet().toast('処理中にエラーが発生しました。再度実行してください', '初回起動処理/初期化処理', 10); 
            console.timeEnd('init');
            return;
        }
        height_data.push(row_height);
        total_height += row_height;
    }
    height_data[0] = total_height;
    console.timeEnd('height');

    console.time('width');
    for (let c = 1; c <= numCols; c++) {
        column_display_data.push(output_sheet.isColumnHiddenByUser(c) ? 0 : 1);
        let column_width;
        try {column_width = output_sheet.getColumnWidth(c);}
        catch(e){
            column_width = 0;
            SpreadsheetApp.getActiveSpreadsheet().toast('処理中にエラーが発生しました。再度実行してください', '初回起動処理/初期化処理', 10); 
            console.timeEnd('init');
            return;
        }
        width_data.push(column_width);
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
    SpreadsheetApp.getActiveSpreadsheet().toast('処理が完了しました', '初回起動処理/初期化処理', 10); 
    console.timeEnd('init');
}



function clear_all_cache(){
/*
サーバープロパティを全削除する関数。並行してinit関数の使用を推奨

Args:
	None

Returns:
	None
*/
    console.time('clear_all_cache');
    PropertiesService.getScriptProperties().deleteAllProperties();
    SpreadsheetApp.getActiveSpreadsheet().toast('キャッシュを全て削除しました', '初期化処理', 10);
    console.timeEnd('clear_all_cache');
}
