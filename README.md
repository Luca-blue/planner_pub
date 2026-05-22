# Planner 7.x

Planner 7.x は、Google Sheets と Google Apps Script で動く学習計画表ツールです。

スプレッドシート上で学習計画を管理し、`Output` シートの PDF 出力、単語データ検索、Google Form の単語テスト生成を行えます。

## 機能

- 学習計画表の作成、表示切り替え、背景色更新
- `Output` シートの PDF 出力と Google Drive への保存
- `Settings` シートからの列・行の表示制御
- トースト通知と `Logs` シートへのログ出力
- `List1` / `List2` と GF-Gen 設定のバックアップ・復元
- VQ による単語 JSON / 問題 JSON の検索
- GF-Gen による Google Form の単語テスト生成

## 対象 Branch

この README は `feature/planner_7.x` branch を対象にしています。

7.x branch には通常の Planner 機能に加えて、VQ と Google Form 生成機能が含まれます。

- `voc_main.js`
- `voc_loader.js`
- `voc_setup.js`
- `voc_make_GF.js`
- `voc_push_VQ.js`
- `Backup_json.js`
- `Setup.js`

## 必要なもの

- Google Sheets
- Google Apps Script V8 runtime
- 想定されたシート名・範囲を持つスプレッドシートテンプレート
- 任意: `clasp`

主に想定しているシート名:

- `Settings`
- `List1`
- `List2`
- `Output`
- `Logs`
- `Tmp_msg`
- `VQ`
- `VQ_Settings`
- `GF-Gen 3.0`

## セットアップ

1. 対象の Google Spreadsheet を開く。
2. `拡張機能` > `Apps Script` を開く。
3. このリポジトリ内のファイルを Apps Script プロジェクトへ追加する。
4. スプレッドシートを再読み込みする。
5. `Planner` メニューから `権限取得処理` を実行する。
6. `Planner` メニューから `初回起動処理` を実行する。
7. VQ / GF-Gen を使う場合は、`GF-Generator` メニューから `VQ, VQ_Settingシートを初期化` を実行する。
8. `VQ_Settings` シートに次の値を設定する。

| キー | 内容 |
| --- | --- |
| `words_file_id` | 単語 JSON の Google Drive ファイル ID |
| `questions_file_id` | 問題 JSON の Google Drive ファイル ID |

## 権限

このプロジェクトはユーザー自身のスプレッドシート内で動作し、ユーザー自身の Drive や Form を操作します。そのため、初回実行時に Google の権限承認が必要です。

主な用途:

- Spreadsheet: シート、設定、ログの読み書き
- Drive: PDF 保存、JSON ファイル読み込み、生成した Form の移動
- Forms: GF-Gen からの Google Form 作成
- External requests: Google Sheets の PDF export endpoint 呼び出し
- Script properties / cache: 設定値と JSON キャッシュの保存
- Triggers: 認証付き `onEditWithAuth` トリガーの登録

このリポジトリには API key、password、private token は含めていません。

## プライバシー上の注意

コード内に固定の個人用 Spreadsheet ID、Drive file ID、password、private API key は含めていません。

VQ で使う JSON ファイル ID は、各ユーザーが自分の `VQ_Settings` シートに入力します。個人用テンプレートやローカル設定に入れた ID は公開しないでください。

GF-Gen は現在、生成する Google Form で回答者のメールアドレス収集を有効にします。

```js
form.setCollectEmail(true);
```

メール収集をしたくない場合は、`voc_make_GF.js` の該当行を次のように変更してください。

```js
form.setCollectEmail(false);
```

スプレッドシートテンプレートを公開する場合は、テンプレート本体に個人名、学校名、実予定、ログ、Drive パス、ファイル ID が残っていないか確認してください。

## License

MIT License
