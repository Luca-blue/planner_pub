function onOpen() {
    /*
スプレッドシートが開かれたときに実行される。カスタムメニューを作成して UI に追加する

Args:
	None

Returns:
	None
*/
    console.time("onOpen");
    writeLog(
        "",
        "[INFO, onOpen] スプレッドシートが開かれました - カスタムメニューを作成します",
    );
    const ui = SpreadsheetApp.getUi();
    ui.createMenu("🗓️ Planner")
        .addItem(
            "初回起動処理(シート初回起動時または初期化する際に実行してください)",
            "init",
        )
        .addItem(
            "権限取得処理(シート初回起動時に実行してください)",
            "setup",
        )
        .addItem("PDF出力", "export_as_PDF")
        .addToUi();
    ui.createMenu("📚 GF-Generator")
        .addItem("VQ, VQ_Settingシートを初期化", "firstTimeVQSetup")
        .addItem("キャッシュを削除", "clearVQCache")
        .addToUi();
    ui.createMenu("💾 Backup")
        .addItem("バックアップ一覧を表示（全て）", "showAllBackups")
        .addItem("バックアップ一覧を表示（LIST）", "showListBackups")
        .addItem("バックアップ一覧を表示（GF-Gen）", "showGFGenBackups")
        .addToUi();
    writeLog("", "[INFO, onOpen] カスタムメニューの作成が完了しました");
    console.timeEnd("onOpen");
}


// ===== バックアップ管理メニュー項目 =====

function showAllBackups() {
  /*
  全てのバックアップ一覧を表示
  
  Args:
    None
  
  Returns:
    None
  */
  showBackupList(null, 20);  // 全タイプ、最大20件
}


function showListBackups() {
  /*
  LISTタイプのバックアップ一覧を表示
  
  Args:
    None
  
  Returns:
    None
  */
  showBackupList('LIST', 20);  // LISTタイプのみ、最大20件
}


function showGFGenBackups() {
  /*
  GFGENタイプのバックアップ一覧を表示
  
  Args:
    None
  
  Returns:
    None
  */
  showBackupList('GFGEN', 20);  // GFGENタイプのみ、最大20件
}

