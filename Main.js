/*
-----------------------------------------------------------------------------------------------------------------------
グローバル宣言*/
const alphabet = [
  'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M',
  'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z',
  'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL', 'AM',
  'AN', 'AO', 'AP'
  ];
const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
const locks = LockService.getScriptLock();
const props = PropertiesService.getScriptProperties();
const executionId = Utilities.getUuid().substring(0, 8);


// Outputシート関連
/*(未使用)
const colBlock = 8;
const rowBlock = 8;
const subjectBlock = 5;
const dateBlock = 6;
*/
const numRows = 52;
const numCols = 44; 

// セッティングのチェックボックスの位置を保存
const start_column = 'B';
const functions_start_row = 15;
const settings_start_row = 30;

const TFC = {}; //TargetFunctionCell
const configFuctions = [
  "create_new",
  "export_PDF",
  "check_Eng_Math",
  "check_All",
  "update_color",
  "quick_refresh_cache",
  "full_refresh_cache",
  "init",
  "simple_export_PDF",
  "organize"
];

const TSC = {}; //TargetSetting(general)Cell
const configSettings = [
  "tmp_name",
  "date",
  "show_subtasks", // All, Eng, None
  "msg_layout",
  "tmp_msg",
  "csm_msg",
  "log",
  "hide_empty_col",
  "organize_before_pdf",
  "merge_before_pdf",
  "update_background_color_before_pdf",
  "auto_clear_lists",
  "interlock"
];

for(let i = 0; i < configFuctions.length; i++) TFC[configFuctions[i]] = start_column + (functions_start_row + i);
for(let i = 0; i < configSettings.length; i++) TSC[configSettings[i]] = start_column + (settings_start_row + i);

// 設定のキャッシュを取得
let generalConfig = {};
const imported_generalConfig = props.getProperty('Settings(general)');
generalConfig = JSON.parse(imported_generalConfig);
if(!generalConfig || Object.keys(generalConfig).length === 0) {
  activeSpreadsheet.toast('設定(全般)のキャッシュの読み込みに失敗。最小の設定で起動', '[WARN, onEdit]', 5); 
  generalConfig = {
    "date":0,
    "show_subtasks":"All",
    "msg_layout":"Landscape",
    "tmp_msg":"Enabled",
    "csm_msg":"Disabled",
    "tmp_name":"Master",
    "log":"All",
    "hide_empty_col":"Disabled"
  }
}
//-------------------------------------------------------------------------------------------------------------------





function onEdit(e) {
/*
スプレッドシートが編集されたときに実行される。各シートの編集イベントを処理し、対応する処理を実行する

Args:
	e(object-oneditevent): 編集イベントの情報を含むオブジェクト

Returns:
	None
*/
  if (!e || !e.source || !generalConfig) return;
  const targetSheets = [SHEET_NAMES.LIST1, SHEET_NAMES.LIST2, SHEET_NAMES.SETTINGS, SHEET_NAMES.TMP_MSG, SHEET_NAMES.OUTPUT]; // 対象シート名
  const range = e.range;
  const value = e.value;
  const activeCell = range.getA1Notation();
  const activeColumn = range.getColumn();
  const activeRow = range.getRow();
  const sheet = e.source.getActiveSheet();
  const sheetName = sheet.getName();
  const checkBox_value = isCheckboxChecked(value);

  if (!targetSheets.includes(sheetName)) return;
  if (!range) return;
  
/*
-------------------------------------------------------------------------------
リスト1分岐*/

  if(sheetName === SHEET_NAMES.LIST1){
    if(activeCell === "T5" && checkBox_value === true) {
      background(sheet);
      range.setValue(false);
    }
    else if(activeCell === "T3" && checkBox_value === true) {
      reset(sheet);
      range.setValue(false);
    }
    else if(activeCell === "T7" && checkBox_value === true) {
      const list1_data_array = sheet.getRange(RANGES.LIST1_DATA).getValues();
      sheet.getRange(RANGES.LIST1_DATA).setValues(auto_fill(list1_data_array));
      range.setValue(false);
    }
    /*軽量化のため停止
    if(generalConfig.hide_empty_col === "Enabled") {
      const list1_data_array = sheet.getRange("E3:E40").getValues().flat();
      autoHideColumns(list1_data_array);
    }
    */
    return;
  }

/*
-------------------------------------------------------------------------------
リスト2分岐*/

  if(sheetName === SHEET_NAMES.LIST2){
    if(activeCell === "T3" && checkBox_value === true) {
      reset(sheet);
      range.setValue(false);
    }
    const list2_data_array = sheet.getRange(RANGES.LIST2_DATA).getValues().flat();
    autoHideRows(list2_data_array);
    return;
  }

/*
-------------------------------------------------------------------------------
セッティング分岐*/

  if(sheetName === SHEET_NAMES.SETTINGS){
    //writeLog('', `[INFO, onEdit] Functionターゲットセル${JSON.stringify(TFC)}`);
    //writeLog('', `[INFO, onEdit] Settingsターゲットセル${JSON.stringify(TSC)}`);


    // 行・列の表示・非表示---------------------------------------------------------------------------------------------------
    if(check_cell(4,2,13,2).includes(activeCell) && coolDown1(2000)) {
      const setting_value = sheet.getRange(RANGES.SETTINGS_COLUMN_VISIBILITY).getValues()[0];
      hideColumns(setting_value);
      return;
    }
    else if(check_cell(2,4,2,9).includes(activeCell) && coolDown1(2000)) {
      hideRows(activeCell,checkBox_value);
      return;
    }

    // モード---------------------------------------------------------------------------------------------------
    const modeRange = SETTINGS_MODE_ROW_RANGES;
    if(activeCell === 'O3' && checkBox_value === true){
      sheet.getRange('O4').setValue(false);
      for(let modeNum = 0; modeNum < modeRange.length; modeNum++){
        sheet.hideRows(modeRange[modeNum][0], modeRange[modeNum][1]);
      }
    }
    if(activeCell === 'O4' && checkBox_value === true){
      sheet.getRange('O3').setValue(false);
      for(let modeNum = 0; modeNum < modeRange.length; modeNum++){
        sheet.showRows(modeRange[modeNum][0], modeRange[modeNum][1]);
      }
    }
  
    // ファンクション---------------------------------------------------------------------------------------------------
    if(activeCell === TFC.create_new && checkBox_value === true){
      if(generalConfig.auto_clear_lists === 'Enabled'){
        const list1 = getList1();
        const list2 = getList2();
        reset(list1);
        reset(list2);
      }
      const copy_sheet_name = generalConfig.tmp_name;

      sheet.getRange('D4:M9').setValue(false);
      sheet.getRangeList(['E4','G4','I4','K4','M4']).clearContent();

      deleteSheet_by_name('Output');
      copySheet_by_name(copy_sheet_name,'Output');

      //新シートの列の表示を設定にも反映
      const targetCol = OUTPUT_SUBJECT_START_COLUMNS; // G=7, J=10, O=15, R=18, W=23, Z=26, AE=31, AH=34, AM=39, AP=42
      const colValues = targetCol.map(r => !isColumnHidden(r));
      sheet.getRange("D2:M2").setValues([colValues]);

      if(generalConfig.interlock === 'Disabled') range.setValue(false);
      writeToastToCell('新たな学習計画表のシートをOutputとして作成しました', '[INFO, onEdit] ', 10);
      return;
    }

    else if((activeCell === TFC.check_Eng_Math || activeCell === TFC.check_All) && checkBox_value === true){
      let set_col_array = new Array(10).fill(true);
      let st = 0;
      const settings_value = generalConfig.show_subtasks;
      if(settings_value === "None") st = 1;
      else if(settings_value === "Eng") st = 3;
      if(st !== 0) for(st; st <= 9; st+=2) set_col_array[st] = false;
      if(activeCell === TFC.check_Eng_Math && checkBox_value === true) for(let c = 4; c <= 9; c++) set_col_array[c] = false;
      sheet.getRange(RANGES.SETTINGS_COLUMN_VISIBILITY).setValues([set_col_array]);
      hideColumns(set_col_array);
      range.setValue(false);
      return;
    }

    else if(activeCell === TFC.update_color && checkBox_value === true){ 
      background();
      range.setValue(false);
      return;
    }

    else if(activeCell === TFC.quick_refresh_cache && checkBox_value === true){
      quick_update_cache(1);
      range.setValue(false);
      return;
    }
    
    // セッティング(全般)---------------------------------------------------------------------------------------------------
    const TSC_keys = Object.keys(TSC);
    const TSC_values = Object.values(TSC);
    if(TSC_values.includes(activeCell)) {
      // キャッシュに設定を保存
      generalConfig = {};
      const data_array = sheet.getRange(`${TSC_values[0]}:${TSC_values[TSC_values.length-1]}`).getValues().flat();
      for(let tarArrayNum = 0; tarArrayNum < data_array.length; tarArrayNum++) generalConfig[TSC_keys[tarArrayNum]] = data_array[tarArrayNum];
      const json_generalConfig = JSON.stringify(generalConfig);
      props.setProperty('Settings(general)', json_generalConfig);
      writeToastToCell('設定の変更を適用', '[INFO, onEdit] ', 10);
      writeLog("", `[INFO, onEdit] 設定(全般)キャッシュ情報 - ${json_generalConfig}`);

      if(activeCell === TSC.msg_layout || activeCell === TSC.tmp_msg || activeCell === TSC.csm_msg) {
      const ml_value = [generalConfig.msg_layout, generalConfig.tmp_msg, generalConfig.csm_msg]
      msg_layout(ml_value);
      return;
      }

      else if(activeCell === TSC.log){
        if (value === 'All') activeSpreadsheet.toast('今後全てのログが表示されます', 'ログの設定が変更されました', 5); 
        else if (value === 'Settings+Toast') activeSpreadsheet.toast('今後Toast通知とSettingシート内のログのみ表示されます', 'ログの設定が変更されました', 5); 
        else if (value === 'Toast') activeSpreadsheet.toast('今後Toast通知のみ表示されます', 'ログの設定が変更されました', 5); 
        else activeSpreadsheet.toast('今後、全ての通知が非表示となります。', 'ログの設定が変更されました', 5); 
        return;
      }
    }

    // セルの結合---------------------------------------------------------------------------------------------------
    else{
      for(let merge_column = 0; merge_column < 5; merge_column++) {
        for(let merge_row = 0; merge_row < 6; merge_row++) {
          const merge_check_column = 3 + 2 * merge_column;
          const merge_check_row = 4 + merge_row;
          if(activeCell === alphabet[merge_check_column] + merge_check_row && checkBox_value === true){
            merge(merge_column,merge_row);
          }
        }
      }
    }
    return;
  }

/*
-------------------------------------------------------------------------------
テンプレートメッセージ分岐*/

  if(sheetName === SHEET_NAMES.TMP_MSG){
    if(activeColumn === 2 && coolDown1(2000)) {
      const tmp_msg_values = sheet.getRange(3, 2, 30, 2).getValues();
      tmp_msg(tmp_msg_values);
    }
  }
  return;
}



function onEditWithAuth(e) {
/*
認可が必要な編集イベントを処理する。Settings シートの特定のセルの編集に対して処理を実行する

Args:
	e(object-oneditevent): 編集イベントの情報を含むオブジェクト

Returns:
	None
*/
  if (!e || !e.source) return;
  const targetSheets = [SHEET_NAMES.SETTINGS, SHEET_NAMES.VQ, SHEET_NAMES.GF_GEN]; // 対象シート名
  const range = e.range;
  const value = e.value;
  const activeCell = range.getA1Notation();
  const sheet = e.source.getActiveSheet();
  const sheetName = sheet.getName();
  const checkBox_value = isCheckboxChecked(value);
  
  if (!targetSheets.includes(sheetName)) return;
  if (!range) return;

  if(sheetName === SHEET_NAMES.SETTINGS){
    if(activeCell === TFC.simple_export_PDF && checkBox_value === true) {
      export_as_PDF();
      range.setValue(false);
      return;
    }

    else if(activeCell === TFC.export_PDF && checkBox_value === true) {
      const list1 = getList1();
       const list1_data_array = list1.getRange(RANGES.LIST2_DATA).getValues().flat();
      if(generalConfig.organize_before_pdf === 'Enabled'){
        if(generalConfig.hide_empty_col === 'Enabled') autoHideColumns(list1_data_array);
        quick_update_cache();
        tmp_msg();
      }else{
        quick_update_cache();
      }
      if (generalConfig.update_background_color_before_pdf === 'Enabled') background(list1);
      if (generalConfig.merge_before_pdf === 'Enabled') autoMerge(list1_data_array)
      export_as_PDF();
      range.setValue(false);
      sheet.getRange(TFC.create_new).setValue(false);
      return;
    }
    else if(activeCell === TFC.organize && checkBox_value === true) {
      if(generalConfig.hide_empty_col === 'Enabled') {
         const list1_data_array = getList1().getRange(RANGES.LIST2_DATA).getValues().flat();
        autoHideColumns(list1_data_array);
      }
      quick_update_cache(1);
      tmp_msg();
      range.setValue(false);
      return;
    }
    else if(activeCell === TFC.full_refresh_cache && checkBox_value === true){
      updateRangeCacheForOutput();
      range.setValue(false);
      return;
    }
    else if(activeCell === TFC.init && checkBox_value === true){
      clear_all_cache();
      init();
      range.setValue(false);
      return;
    }
    
    // List1/List2バックアップ保存（B25）
    else if(activeCell === BACKUP_CONFIG.LIST_BACKUP.SAVE_TRIGGER_CELL && checkBox_value === true){
      const backupName = getListBackupName();
      saveListDataAsJson(backupName);
      range.setValue(false);
      return;
    }
    
    // List1/List2バックアップ復元 - 自動判定（B26）
    // P26の値がID形式ならID復元、それ以外はName復元
    else if(activeCell === BACKUP_CONFIG.LIST_BACKUP.LOAD_TRIGGER_CELL && checkBox_value === true){
      const nameOrId = String(sheet.getRange(BACKUP_CONFIG.LIST_BACKUP.LOAD_NAME_CELL).getValue()).trim();
      if (nameOrId) {
        loadListDataFromJson(nameOrId);  // 内部で自動判定
      } else {
        writeToastToCell('復元する名前またはIDを入力してください（P26）', '[INFO] onEditWithAuth', 3);
      }
      range.setValue(false);
      return;
    }
  }
  if(sheetName === SHEET_NAMES.VQ){
    handleVQEdit(e);
  }
  if(sheetName === SHEET_NAMES.GF_GEN){
    handleGFGenEdit(e);
  }
}
