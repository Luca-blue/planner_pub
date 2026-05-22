/**
 * セットアップスクリプト
 * このスクリプトを実行して、必要な権限の取得とトリガーの登録を行います
 */

function setup() {
    /**
     * プログラムに必要な全ての権限を取得し、onEditWithAuth関数のトリガーを登録する
     *
     * 実行する処理:
     * 1. 各種サービスへのアクセス権限を取得
     * 2. onEditWithAuth関数用のonEditトリガーを登録
     * 3. 既存の重複トリガーを削除
     *
     * Returns:
     *   None
     */

    try {
        SpreadsheetApp.getActiveSpreadsheet().toast(
            "セットアップを開始します...",
            "セットアップ",
            3,
        );

        // 必要な権限を取得
        requestAllPermissions();

        // トリガーを登録
        setupOnEditTrigger();

        SpreadsheetApp.getActiveSpreadsheet().toast(
            "セットアップが完了しました",
            "セットアップ完了",
            5,
        );
    } catch (error) {
        const errorMsg = `セットアップエラー: ${error.message}`;
        console.error(errorMsg);
        SpreadsheetApp.getActiveSpreadsheet().toast(errorMsg, "エラー", 10);
    }
}

function requestAllPermissions() {
    /**
     * プログラムで使用する全ての権限を一括で取得する
     * 各サービスに対して簡単な操作を実行することで、権限承認ダイアログを表示する
     *
     * 取得する権限:
     * - SpreadsheetApp: スプレッドシートの読み書き (既に暗黙的に取得済み)
     * - DriveApp: Google Driveへのアクセス (PDF出力先フォルダへのアクセス用)
     * - FormApp: Google Formsへのアクセス (Google Form作成用)
     * - UrlFetchApp: 外部URLへのアクセス (PDF生成用)
     * - PropertiesService: スクリプトプロパティへのアクセス (キャッシュ保存用)
     * - LockService: ロック機能 (同時実行制御用)
     * - Utilities: ユーティリティ機能
     * - ScriptApp: トリガー管理
     *
     * Returns:
     *   None
     */

    console.log("権限の取得を開始します...");

    try {
        // SpreadsheetApp - スプレッドシートアクセス (暗黙的に取得済み)
        SpreadsheetApp.getActiveSpreadsheet().getId();
        console.log("✓ SpreadsheetApp権限を確認");

        // DriveApp - Google Driveアクセス (PDF保存用)
        DriveApp.getRootFolder();
        console.log("✓ DriveApp権限を取得");

        // FormApp - Google Formsアクセス (Google Form作成用)
        try {
            // 既存のFormsを取得して権限を確認（新規作成はしない）
            FormApp.openById(FormApp.getActiveForm().getId());
            console.log("✓ FormApp権限を確認");
        } catch (error) {
            // アクティブなFormがない場合は、権限だけ取得
            // この時点でFormApp自体へのアクセス権限は付与される
            console.log("✓ FormApp権限を取得 (アクティブなFormなし)");
        }

        // PropertiesService - プロパティサービスアクセス (設定保存用)
        PropertiesService.getScriptProperties();
        console.log("✓ PropertiesService権限を確認");

        // LockService - ロックサービスアクセス (同時実行制御用)
        LockService.getScriptLock();
        console.log("✓ LockService権限を確認");

        // Utilities - ユーティリティ機能
        Utilities.getUuid();
        console.log("✓ Utilities権限を確認");

        // ScriptApp - トリガー管理用
        ScriptApp.getProjectTriggers();
        console.log("✓ ScriptApp権限を確認");

        // UrlFetchApp - 外部URLアクセス (PDF生成用)
        try {
            // Googleの公開エンドポイントに軽量なリクエストを送信して権限を取得
            UrlFetchApp.fetch("https://www.google.com", {
                method: "head", // HEADメソッドで本文を取得せず、ヘッダーのみ
                muteHttpExceptions: true,
            });
            console.log("✓ UrlFetchApp権限を取得");
        } catch (error) {
            // エラーが出ても権限自体は取得されているので問題なし
            console.log(
                "✓ UrlFetchApp権限を取得 (リクエストエラー: " +
                    error.message +
                    ")",
            );
        }

        console.log("全ての権限の取得/確認が完了しました");
    } catch (error) {
        console.error(`権限取得エラー: ${error.message}`);
        throw new Error(`権限の取得に失敗しました: ${error.message}`);
    }
}

function setupOnEditTrigger() {
    /**
     * onEditWithAuth関数用のインストール可能トリガーを登録する
     * 既存の同名トリガーは削除してから新規登録を行う
     *
     * トリガーの種類:
     * - イベント: onEdit (スプレッドシート編集時)
     * - 関数: onEditWithAuth
     *
     * Returns:
     *   None
     */

    console.log("onEditトリガーの設定を開始します...");

    try {
        const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

        // 既存のonEditWithAuthトリガーを削除
        deleteExistingTriggers("onEditWithAuth");

        // 新しいonEditトリガーを作成
        ScriptApp.newTrigger("onEditWithAuth")
            .forSpreadsheet(spreadsheet)
            .onEdit()
            .create();

        console.log("onEditWithAuthトリガーを登録しました");
    } catch (error) {
        console.error(`トリガー登録エラー: ${error.message}`);
        throw new Error(`トリガーの登録に失敗しました: ${error.message}`);
    }
}

function deleteExistingTriggers(functionName) {
    /**
     * 指定した関数名の既存トリガーを全て削除する
     *
     * Args:
     *   functionName (string): 削除対象のトリガーの関数名
     *
     * Returns:
     *   None
     */

    const triggers = ScriptApp.getProjectTriggers();
    let deletedCount = 0;

    for (let i = 0; i < triggers.length; i++) {
        if (triggers[i].getHandlerFunction() === functionName) {
            ScriptApp.deleteTrigger(triggers[i]);
            deletedCount++;
        }
    }

    if (deletedCount > 0) {
        console.log(
            `既存の${functionName}トリガーを${deletedCount}個削除しました`,
        );
    }
}

function listAllTriggers() {
    /**
     * 現在登録されている全てのトリガーをリスト表示する（デバッグ用）
     *
     * Returns:
     *   None
     */

    const triggers = ScriptApp.getProjectTriggers();

    if (triggers.length === 0) {
        console.log("登録されているトリガーはありません");
        writeToastToCell(
            "登録されているトリガーはありません",
            "トリガー一覧",
            5,
        );
        return;
    }

    console.log(`登録されているトリガー数: ${triggers.length}`);

    let triggerInfo = `登録されているトリガー (${triggers.length}個):\n\n`;

    for (let i = 0; i < triggers.length; i++) {
        const trigger = triggers[i];
        const functionName = trigger.getHandlerFunction();
        const eventType = trigger.getEventType();

        console.log(`${i + 1}. 関数: ${functionName}, イベント: ${eventType}`);
        triggerInfo += `${i + 1}. ${functionName} (${eventType})\n`;
    }

    writeToastToCell(triggerInfo, "トリガー一覧", 10);
}

function deleteAllTriggers() {
    /**
     * 全てのトリガーを削除する（クリーンアップ用）
     *
     * Returns:
     *   None
     */

    const triggers = ScriptApp.getProjectTriggers();
    const count = triggers.length;

    for (let i = 0; i < triggers.length; i++) {
        ScriptApp.deleteTrigger(triggers[i]);
    }

    console.log(`全てのトリガー(${count}個)を削除しました`);
    writeToastToCell(
        `全てのトリガー(${count}個)を削除しました`,
        "トリガー削除完了",
        5,
    );
}
