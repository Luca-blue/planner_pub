/*
-----------------------------------------------------------------------------------------------------------------------
VQ Google Form生成スクリプト
GF-Gen 3.0シートの設定に基づいて自動でGoogle Formを作成する
*/

// ===== メイン処理 =====

function createGoogleForm() {
  /*
  GF-Gen 3.0シートの設定に基づいてGoogle Formを自動生成する
  
  Returns:
    None
  */
  
  writeLog('', '[INFO] createGoogleForm - Google Form生成を開始');
  
  try {
    // GF-Genシートを取得
    const gfGenSheet = getGFGen();
    if (!gfGenSheet) {
      throw new Error(`${SHEET_NAMES.GF_GEN}シートが見つかりません`);
    }
    
    // 設定を取得
    const settings = getGFGenSettings(gfGenSheet);
    writeLog('', `[INFO] createGoogleForm - 設定取得完了: ${settings.formName}`);
    
    // VQシートから単語IDを取得
    const wordIDs = getWordIDs();
    if (wordIDs.length === 0) {
      writeToastToCell('VQシートに単語IDがありません', '[INFO] createGoogleForm', 3);
      return;
    }
    writeLog('', `[INFO] createGoogleForm - 単語ID取得完了: ${wordIDs.length}件`);
    
    // 単語データと問題データを取得
    const wordData = getWordData();
    const questionData = getQuestionData();
    
    // Google Formを作成
    const form = FormApp.create(settings.formName);
    form.setDescription('VQシステムにより自動生成された単語テストです');
    form.setIsQuiz(true);
    form.setCollectEmail(true);
    
    writeLog('', `[INFO] createGoogleForm - Form作成: ${settings.formName}`);
    
    // 各単語について問題を作成
    let typeACount = 0;
    let typeBCount = 0;
    
    for (let i = 0; i < wordIDs.length; i++) {
      const wordId = wordIDs[i].id;
      const vqQuizType = wordIDs[i].quizType;
      
      // 単語データを取得
      const entry = wordData[wordId];
      if (!entry) {
        writeLog('', `[WARN] createGoogleForm - ID ${wordId} のデータが見つかりません。スキップ`);
        continue;
      }
      
      // クイズタイプを決定
      const quizType = determineQuizType(vqQuizType, i, wordIDs.length, settings);
      
      if (quizType === 'A') {
        createQuizA(form, entry, questionData, settings.shuffle, wordId);
        typeACount++;
      } else {
        createQuizB(form, entry, wordId);
        typeBCount++;
      }
    }
    
    writeLog('', `[INFO] createGoogleForm - 問題作成完了: タイプA=${typeACount}, タイプB=${typeBCount}`);
    
    // 保存先フォルダに移動
    saveFormToFolder(form, settings.dirPath);
    
    const formUrl = form.getPublishedUrl();
    writeToastToCell(`Google Form作成完了: ${settings.formName}`, '[INFO] createGoogleForm', 5);
    writeLog('', `[INFO] createGoogleForm - Form URL: ${formUrl}`);
    
  } catch (error) {
    const errorMsg = `Google Form生成エラー: ${error.message}`;
    writeToastToCell(errorMsg, '[ERROR] createGoogleForm', 5);
    writeLog('', `[ERROR] createGoogleForm - ${error.stack}`);
  }
}


// ===== 設定取得 =====

function getGFGenSettings(sheet) {
  /*
  GF-Genシートから設定を取得する
  Export_PDF.jsのgetPdfSettings()パターンを参考
  
  Args:
    sheet(object-sheet): GF-Genシート
  
  Returns:
    object: 設定オブジェクト
  */
  
  const settings = {};
  
  try {
    // M2は離れているため単独取得
    settings.formName = String(sheet.getRange(GF_GEN_CONFIG.FORM_NAME_CELL).getValue()).trim();
    
    // C18:C21を1回で取得（最適化）
    const settingsValues = sheet.getRange('C18:C21').getValues();
    settings.dirPath = String(settingsValues[0][0]).trim();      // C18
    settings.quizType = String(settingsValues[1][0]).trim();     // C19
    settings.typeARatio = Number(settingsValues[2][0]);          // C20
    settings.shuffle = String(settingsValues[3][0]).trim() === 'Enabled';  // C21
    
    // デフォルト値設定
    if (!settings.formName) settings.formName = '単語テスト';
    if (!settings.quizType) settings.quizType = 'A only';
    if (isNaN(settings.typeARatio)) settings.typeARatio = 50;
    
    writeLog('', `[INFO] getGFGenSettings - フォーム名: ${settings.formName}, クイズタイプ: ${settings.quizType}, タイプA割合: ${settings.typeARatio}%, シャッフル: ${settings.shuffle}`);
    
  } catch (error) {
    throw new Error(`設定取得エラー: ${error.message}`);
  }
  
  return settings;
}


function getWordIDs() {
  /*
  VQシートのC列から単語IDを取得する
  B列のクイズタイプ指定も同時に取得
  
  Returns:
    Array<{id: string, quizType: string}>: 単語IDとクイズタイプの配列
  */
  
  const vqSheet = getVQ();
  if (!vqSheet) {
    throw new Error(`${SHEET_NAMES.VQ}シートが見つかりません`);
  }
  
  const lastRow = vqSheet.getLastRow();
  if (lastRow < VQ_CONFIG.DATA_START_ROW) {
    return [];
  }
  
  const numRows = lastRow - VQ_CONFIG.DATA_START_ROW + 1;
  
  // C列（ID）とB列（クイズタイプ）を1回で取得（最適化）
  const idCol = GF_GEN_CONFIG.WORD_ID_COLUMN;
  const typeCol = GF_GEN_CONFIG.QUIZ_TYPE_COLUMN;
  
  // B列とC列を1回で取得
  const combinedValues = vqSheet.getRange(VQ_CONFIG.DATA_START_ROW, 2, numRows, 2).getValues();
  
  const wordIDs = [];
  
  for (let i = 0; i < numRows; i++) {
    const quizType = String(combinedValues[i][0]).trim();  // B列（インデックス0）
    const id = String(combinedValues[i][1]).trim();        // C列（インデックス1）
    
    if (id && id !== '' && id !== 'null' && id !== 'undefined') {
      wordIDs.push({
        id: id,
        quizType: quizType  // 'A', 'B', または ''
      });
    }
  }
  
  return wordIDs;
}


// ===== クイズタイプ決定 =====

function determineQuizType(vqQuizType, rowIndex, totalWords, settings) {
  /*
  クイズタイプを決定する
  優先順位: VQ B列指定 > GF-Gen設定
  
  Args:
    vqQuizType(string): VQシートB列の指定（'A', 'B', または ''）
    rowIndex(number): 現在の単語のインデックス（0始まり）
    totalWords(number): 単語の総数
    settings(object): GF-Gen設定
  
  Returns:
    string: 'A' または 'B'
  */
  
  // VQ B列に指定がある場合は優先
  if (vqQuizType === 'A' || vqQuizType === 'B') {
    return vqQuizType;
  }
  
  // GF-Gen設定に基づく
  const quizType = settings.quizType;
  const ratio = settings.typeARatio / 100;
  
  if (quizType === 'A only') {
    return 'A';
  } else if (quizType === 'B only') {
    return 'B';
  } else if (quizType === 'Random') {
    // ランダムに決定（例: 20% → 20%の確率でA）
    const result = Math.random() < ratio ? 'A' : 'B';
    return result;
  } else if (quizType === 'Patterned') {
    // パターン化（例: 20% → 5問に1つがA）
    // 20% → interval=5 → 0,5,10,15...がA
    // 50% → interval=2 → 0,2,4,6...がA
    const interval = Math.round(100 / settings.typeARatio);
    const result = (rowIndex % interval === 0) ? 'A' : 'B';
    return result;
  }
  
  // デフォルトはタイプA
  return 'A';
}


// ===== クイズ作成 =====

function createQuizA(form, entry, questionData, shuffle, wordId) {
  /*
  タイプAの問題を作成（括弧形式）
  
  Args:
    form(Form): Google Formオブジェクト
    entry(object): 単語データ
    questionData(object): 問題データ
    shuffle(boolean): 選択肢をシャッフルするか
    wordId(string): 単語ID
  
  Returns:
    None
  */
  
  try {
    // 例文を取得（bracketTarget使用）
    const questionText = bracketTarget(entry, 0);
    
    // questionDataから選択肢と正解を取得
    // questionData[wordId]は配列なので[0]で最初の要素を取得
    const qDataArray = questionData[wordId];
    const qData = qDataArray && qDataArray.length > 0 ? qDataArray[0] : null;
    
    if (!qData || !qData.choices || qData.choices.length === 0) {
      writeLog('', `[WARN] createQuizA - ID ${wordId} の問題データが見つかりません。デフォルト選択肢を使用`);
      // デフォルトの選択肢を作成
      const choicesText = shuffle ? shuffleArray([entry.word, 'answer', 'reply', 'respond']) : [entry.word, 'answer', 'reply', 'respond'];
      const correctAnswer = entry.word;
      
      const item = form.addMultipleChoiceItem();
      item.setTitle(questionText);
      item.setPoints(1);
      
      // FormApp.createChoice()を使って選択肢を作成
      const choiceObjs = choicesText.map(choiceText => {
        const isCorrect = (choiceText === correctAnswer);
        return item.createChoice(choiceText, isCorrect);
      });
      
      item.setChoices(choiceObjs);
      
      // 正解設定
      const feedback = FormApp.createFeedback()
        .setText(`正解: ${correctAnswer}`)
        .build();
      item.setFeedbackForCorrect(feedback);
      
      return;
    }
    
    // 選択肢と正解を取得
    let choicesText = qData.choices.slice();  // コピー
    const correctAnswer = qData.correct_answer || entry.word;
    
    // シャッフルが有効な場合
    if (shuffle) {
      choicesText = shuffleArray(choicesText);
    }
    
    // 問題を追加
    const item = form.addMultipleChoiceItem();
    item.setTitle(questionText);
    item.setPoints(1);
    
    // FormApp.createChoice()を使って選択肢を作成
    const choiceObjs = choicesText.map(choiceText => {
      const isCorrect = (choiceText === correctAnswer);
      return item.createChoice(choiceText, isCorrect);
    });
    
    // 選択肢を設定
    item.setChoices(choiceObjs);
    
    // フィードバック
    const feedback = FormApp.createFeedback()
      .setText(`正解: ${correctAnswer} (${entry.meaning})`)
      .build();
    item.setFeedbackForCorrect(feedback);
    
  } catch (error) {
    writeLog('', `[ERROR] createQuizA - ID ${wordId}: ${error.message}`);
  }
}


function createQuizB(form, entry, wordId) {
  /*
  タイプBの問題を作成（空欄形式・記述式）
  
  Args:
    form(Form): Google Formオブジェクト
    entry(object): 単語データ
    wordId(string): 単語ID
  
  Returns:
    None
  */
  
  try {
    // 例文を取得（blankTarget使用）
    const blankSentence = blankTarget(entry, 0);
    const meaning = (entry.translation && entry.translation[0]) || entry.meaning || '';
    
    const questionText = `${blankSentence}\n（${meaning}）`;
    
    // 記述式問題を追加
    const item = form.addTextItem();
    item.setTitle(questionText);
    item.setRequired(true);
    
    // Note: 記述式は自動採点できないため、正解はフィードバックのみ
    writeLog('', `[INFO] createQuizB - ID ${wordId}: 記述式問題を作成`);
    
  } catch (error) {
    writeLog('', `[ERROR] createQuizB - ID ${wordId}: ${error.message}`);
  }
}


// ===== フォーム保存 =====

function saveFormToFolder(form, dirPath) {
  /*
  作成したフォームを指定のフォルダに移動する
  
  Args:
    form(Form): Google Formオブジェクト
    dirPath(string): ディレクトリパス（Sky/Obsi.../...形式）
  
  Returns:
    None
  */
  
  if (!dirPath) {
    writeLog('', '[WARN] saveFormToFolder - 保存先パスが未指定のため、ルートに保存');
    return;
  }
  
  try {
    // p_path()でフォルダを取得
    const folder = p_path(dirPath);
    if (!folder) {
      throw new Error(`フォルダパスの解析に失敗: ${dirPath}`);
    }
    
    // フォームファイルを取得して移動
    const formFile = DriveApp.getFileById(form.getId());
    const parents = formFile.getParents();
    
    // 既存の親フォルダから削除
    while (parents.hasNext()) {
      const parent = parents.next();
      parent.removeFile(formFile);
    }
    
    // 新しいフォルダに追加
    folder.addFile(formFile);
    
    writeLog('', `[INFO] saveFormToFolder - Form保存完了: ${folder.getName()}`);
    
  } catch (error) {
    writeLog('', `[ERROR] saveFormToFolder - ${error.message}`);
    writeToastToCell(`フォーム保存エラー: ${error.message}`, '[ERROR] saveFormToFolder', 5);
  }
}


// ===== ユーティリティ関数 =====

function shuffleArray(array) {
  /*
  配列をシャッフルする（Fisher-Yatesアルゴリズム）
  
  Args:
    array(Array): シャッフルする配列
  
  Returns:
    Array: シャッフルされた配列
  */
  
  const shuffled = array.slice();  // コピー
  
  for (let i = shuffled.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [shuffled[i], shuffled[j]] = [shuffled[j], shuffled[i]];
  }
  
  return shuffled;
}
