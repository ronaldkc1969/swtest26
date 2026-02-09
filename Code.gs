const SPREAD_SHEET_ID = '1Hndhj2LjHxu0PKm7SmFX8ZCPlFslDD4uVyMKI2wiJ1g';

/**
 * 初期表示
 */
function doGet() {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('社会福祉士国家試験対策');
}

/**
 * ログイン認証
 */
function authenticate(studentId, password) {
  const ss = SpreadsheetApp.openById(SPREAD_SHEET_ID);
  const sheet = ss.getSheetByName('users');
  const data = sheet.getDataRange().getValues();
  // 1行目はヘッダーと想定
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(studentId) && String(data[i][1]) === String(password)) {
      return true;
    }
  }
  return false;
}

/**
 * 問題取得（通常モード ＆ 苦手克服モード）
 */
function getQuestions(category, studentId, isWeakMode) {
  const ss = SpreadsheetApp.openById(SPREAD_SHEET_ID);
  const qSheet = ss.getSheetByName('questions');
  const qData = qSheet.getDataRange().getValues().slice(1);
  
  let targetQuestions = [];

  if (isWeakMode) {
    // 苦手問題ロジック: 直近3回のアテンプトで正解率50%以下
    const logSheet = ss.getSheetByName('logs');
    const logs = logSheet.getDataRange().getValues().slice(1);
    const userLogs = logs.filter(row => String(row[0]) === String(studentId)).reverse();

    const stats = {};
    userLogs.forEach(row => {
      const qId = row[1];
      const isCorrect = row[3];
      if (!stats[qId]) stats[qId] = [];
      if (stats[qId].length < 3) stats[qId].push(isCorrect ? 1 : 0);
    });

    const weakIds = Object.keys(stats).filter(qId => {
      const history = stats[qId];
      const accuracy = history.reduce((a, b) => a + b, 0) / history.length;
      return accuracy <= 0.5;
    });

    targetQuestions = qData.filter(q => weakIds.includes(String(q[0])));
  } else {
    // 分野別ランダム抽出
    targetQuestions = qData.filter(q => q[1] === category);
  }

  // アプリ用にオブジェクト形式へ変換してランダムシャッフル
  return targetQuestions.map(q => ({
    id: q[0],
    category: q[1],
    text: q[2],
    options: q[3],
    correct: q[4],
    explanation: q[5]
  })).sort(() => Math.random() - 0.5);
}

/**
 * 解答ログの保存
 */
function saveLog(logData) {
  const ss = SpreadsheetApp.openById(SPREAD_SHEET_ID);
  const sheet = ss.getSheetByName('logs');
  // student_id, question_id, category, is_correct, date
  sheet.appendRow([
    logData.studentId,
    logData.qId,
    logData.category,
    logData.isCorrect,
    new Date()
  ]);
}

/**
 * 管理画面用：統計データの取得
 */
function getPerformanceData(studentId) {
  const ss = SpreadsheetApp.openById(SPREAD_SHEET_ID);
  const logSheet = ss.getSheetByName('logs');
  const logs = logSheet.getDataRange().getValues().slice(1);
  const userLogs = logs.filter(row => String(row[0]) === String(studentId));

  const stats = {};
  userLogs.forEach(row => {
    const cat = row[2];
    const isCorrect = row[3];
    if (!stats[cat]) stats[cat] = { correct: 0, total: 0 };
    stats[cat].total++;
    if (isCorrect === true || isCorrect === "true") stats[cat].correct++;
  });

  return stats;
}
