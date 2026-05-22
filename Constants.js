/*
-----------------------------------------------------------------------------------------------------------------------
Shared constants
*/

const SHEET_NAMES = {
    OUTPUT: "Output",
    SETTINGS: "Settings",
    LIST1: "List1",
    LIST2: "List2",
    LOGS: "Logs",
    TMP_MSG: "Tmp_msg",
    VQ: "VQ",
    VQ_SETTINGS: "VQ_Settings",
    GF_GEN: "GF-Gen 3.0"
};

const RANGES = {
    LIST1_CHECK: "D3:D40",
    LIST1_DATA: "H3:O40",
    LIST2_DATA: "E3:E40",
    SETTINGS_COLUMN_VISIBILITY: "D2:M2",
    SETTINGS_FUNCTION_TOGGLES: "D4:M9",
    SETTINGS_MODE_TOGGLES: ["O3", "O4"],
    TMP_MSG_ROWS: [3, 2, 30, 2],
};

const COLUMN_BLOCKS_ALL = {
    Eng_main: [3, 7],
    Eng_sub: [10, 1],
    Math_main: [11, 7],
    Math_sub: [18, 1],
    Jpn_main: [19, 7],
    Jpn_sub: [26, 1],
    Sci_main: [27, 7],
    Sci_sub: [34, 1],
    Soc_main: [35, 7],
    Soc_sub: [42, 1],
};

const COLUMN_BLOCKS_MAIN = {
    Eng_main: [3, 7],
    Math_main: [11, 7],
    Jpn_main: [19, 7],
    Sci_main: [27, 7],
    Soc_main: [35, 7],
};

const SETTINGS_MODE_ROW_RANGES = [
    [17, 10],
    [32, 2],
    [37, 5],
    [55, 4],
    [60, 6],
    [74, 12],
];

const OUTPUT_SUBJECT_START_COLUMNS = [7, 10, 15, 18, 23, 26, 31, 34, 39, 42];

// VQ関連の設定
const VQ_CONFIG = {
  // VQシートの設定
  INPUT_COLUMN: 1,              // A列（入力列）
  OUTPUT_START_COL: 3,          // C列から出力開始
  OUTPUT_ID_COL: 3,             // C列：ID
  OUTPUT_DATA_START_COL: 4,     // D列：データ開始（word, meaning, pos等）
  HEADER_ROW: 1,                // ヘッダー行
  DATA_START_ROW: 2,            // データ開始行
  
  // VQ_Settingsシートの設定
  SETTINGS_HEADER_ROW: 1,       // VQ_Settingsのヘッダー行
  SETTINGS_DATA_START_ROW: 2,   // VQ_Settingsのデータ開始行
  SETTINGS_KEY_COL: 1,          // 設定キーの列（A列）
  SETTINGS_VALUE_COL: 2,        // 設定値の列（B列）
  SETTINGS_DESC_COL: 3,         // 説明の列（C列）
  
  // キャッシュ設定
  CACHE_KEY_WORDS: 'wordData',
  CACHE_KEY_QUESTIONS: 'questionData',
  CHUNK_SIZE: 80000,
  CACHE_DURATION: 21600         // 6時間（秒）
};

// GF-Gen関連の設定
const GF_GEN_CONFIG = {
  // データ取り込みトリガーセル（チェックボックス）
  TRIGGER_CELLS: ['C4', 'C6'],
  
  // Form作成トリガーセル（チェックボックス）
  FORM_CREATE_TRIGGERS: ['C4', 'C7'],
  
  // 番号範囲のセル（開始と終了）
  NUMBER_RANGES: [
    { start: 'E26', end: 'F26', at_end: 'H26'},  // 1行目
    { start: 'E27', end: 'F27', at_end: 'H27' },  // 2行目
    { start: 'E28', end: 'F28', at_end: 'H28' }   // 3行目
  ],
  
  // テキスト・単語の範囲
  TEXT_RANGES: [
    'L17:L32',  // 1列目（16セル）
    'O17:O32',  // 2列目（16セル）
    'R17:R32'   // 3列目（16セル）
  ],
  
  // Google Form生成設定
  FORM_NAME_CELL: 'M2',
  FORM_DIR_PATH_CELL: 'C18',
  QUIZ_TYPE_CELL: 'C19',
  TYPE_A_RATIO_CELL: 'C20',
  SHUFFLE_CELL: 'C21',
  
  // 保存名設定
  SAVE_NAME_MODE_CELL: 'G9',     // "Same as GF"判定
  SAVE_NAME_CELL: 'G9',          // 保存名
  SAVE_NAME_FALLBACK: 'M2',      // M2を使用
  
  // 単語ID・クイズタイプ取得（VQシート）
  WORD_ID_COLUMN: 3,              // VQシートのC列
  QUIZ_TYPE_COLUMN: 2             // VQシートのB列
};

// Backup関連の設定
const BACKUP_CONFIG = {
  SHEET_NAME: 'Backup',
  
  // List1/List2バックアップ
  LIST_BACKUP: {
    SAVE_TRIGGER_CELL: 'B25',          // Settingsシート
    LOAD_TRIGGER_CELL: 'B26',          // Settingsシート（Name指定復元）
    LOAD_NAME_CELL: 'P26',             // Settingsシート
    LOAD_ID_TRIGGER_CELL: 'B27',       // Settingsシート（ID指定復元）
    LOAD_ID_CELL: 'P27',               // Settingsシート
    RANGES: {
      LIST1: ['C3:E40', 'G3:O40'],
      LIST2: ['C3:E40', 'G3:O40']
    }
  },
  
  // GF-Genバックアップ
  GFGEN_BACKUP: {
    SAVE_TRIGGER_CELLS: ['C8', 'C4', 'C7'],  // GF-Genシート
    LOAD_TRIGGER_CELL: 'C10',                // GF-Genシート（Name指定復元）
    LOAD_NAME_CELL: 'G11',                   // GF-Genシート
    LOAD_ID_TRIGGER_CELL: 'C11',             // GF-Genシート（ID指定復元）
    LOAD_ID_CELL: 'G12',                     // GF-Genシート
    SAVE_NAME_MODE_CELL: 'G9',               // "Same as GF"判定
    SAVE_NAME_CELL: 'G9',
    SAVE_NAME_FALLBACK: 'M2',
    RANGES: [
      'C16:C21',
      'E26:F28',
      'D29',
      'H30:H31',
      'L17:T32'
    ]
  }
};

