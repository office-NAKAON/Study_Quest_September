/**
 * Study_Quest_September - server side logic for Google Apps Script.
 */

const SHEET_NAMES = {
  USERS: '生徒名簿',
  QUESTS: '問題リスト',
  LOGS: '学習ログ',
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Study_Quest_September')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function login(userId, password) {
  try {
    const user = findUser(userId);
    if (!user || user.password !== password) {
      return { success: false, error: 'IDまたはパスワードが正しくありません。' };
    }
    return { success: true, user: toClientUser(user), isAdmin: checkIsAdmin(user.id) };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getMyPageData(userId) {
  try {
    const user = findUser(userId);
    if (!user) return { success: false, error: 'ユーザーが見つかりません。' };
    return { success: true, user: toClientUser(user), quests: getQuestSummary(userId), badges: getBadgeStatus(userId) };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function updateUsername(userId, newName) {
  try {
    if (!newName || !newName.trim()) return { success: false, error: '名前を入力してください。' };
    const ss = getOrCreateSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.USERS);
    const row = findUserRow(sheet, userId);
    if (!row) return { success: false, error: 'ユーザーが見つかりません。' };
    sheet.getRange(row, 3).setValue(newName.trim());
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function updatePassword(userId, currentPass, newPass) {
  try {
    if (!newPass) return { success: false, error: '新しいパスワードを入力してください。' };
    const ss = getOrCreateSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.USERS);
    const row = findUserRow(sheet, userId);
    if (!row) return { success: false, error: 'ユーザーが見つかりません。' };
    if (String(sheet.getRange(row, 2).getValue()) !== String(currentPass)) {
      return { success: false, error: '現在のパスワードが違います。' };
    }
    sheet.getRange(row, 2).setValue(newPass);
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function adminResetPassword(studentId, newPass) {
  try {
    if (!newPass) return { success: false, error: '新しいパスワードを入力してください。' };
    const ss = getOrCreateSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.USERS);
    const row = findUserRow(sheet, studentId);
    if (!row) return { success: false, error: '生徒が見つかりません。' };
    sheet.getRange(row, 2).setValue(newPass);
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getStudentList() {
  try {
    const ss = getOrCreateSpreadsheet();
    const rows = ss.getSheetByName(SHEET_NAMES.USERS).getDataRange().getValues().slice(1);
    return {
      success: true,
      students: rows.map(r => ({ id: r[0], name: r[2], level: Number(r[3]) || 1 })),
    };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getRanking() {
  try {
    const ss = getOrCreateSpreadsheet();
    const rows = ss.getSheetByName(SHEET_NAMES.USERS).getDataRange().getValues().slice(1);
    const ranking = rows
      .filter(r => r[0] !== 'admin')
      .map(r => ({ name: r[2], level: Number(r[3]) || 1 }))
      .sort((a, b) => b.level - a.level)
      .slice(0, 20);
    return { success: true, ranking };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getQuestSummary(userId) {
  const ss = getOrCreateSpreadsheet();
  const questRows = ss.getSheetByName(SHEET_NAMES.QUESTS).getDataRange().getValues().slice(1);
  const sets = {};
  questRows.forEach(r => {
    const setId = r[0];
    if (!sets[setId]) sets[setId] = { id: setId, name: r[1], count: 0 };
    sets[setId].count++;
  });

  const logRows = ss.getSheetByName(SHEET_NAMES.LOGS).getDataRange().getValues().slice(1);
  const clearedSets = {};
  logRows.forEach(r => {
    if (r[0] == userId && Number(r[3]) >= 80) clearedSets[r[1]] = true;
  });

  return Object.values(sets).map(s => ({ ...s, cleared: !!clearedSets[s.id] }));
}

function getBadgeStatus(userId) {
  const ss = getOrCreateSpreadsheet();
  const quests = getQuestSummary(userId);
  const logRows = ss.getSheetByName(SHEET_NAMES.LOGS).getDataRange().getValues().slice(1);
  const userLogs = logRows.filter(r => r[0] == userId);

  const perfectScore = userLogs.some(r => Number(r[3]) >= 100);
  const geoQuests = quests.filter(q => String(q.id).startsWith('G'));
  const historyQuests = quests.filter(q => String(q.id).startsWith('H'));
  const geoComplete = geoQuests.length > 0 && geoQuests.every(q => q.cleared);
  const historyComplete = historyQuests.length > 0 && historyQuests.every(q => q.cleared);

  return [
    {
      id: 'perfect-score',
      name: '満点達成',
      description: 'いずれかのクエストで100点を取る',
      earned: perfectScore,
    },
    {
      id: 'geo-complete',
      name: '地理の森 制覇',
      description: '地理の森の全クエストに合格する',
      earned: geoComplete,
    },
    {
      id: 'history-complete',
      name: '歴史の遺跡 制覇',
      description: '歴史の遺跡の全クエストに合格する',
      earned: historyComplete,
    },
  ];
}

function getQuestions(setId) {
  try {
    const ss = getOrCreateSpreadsheet();
    const rows = ss.getSheetByName(SHEET_NAMES.QUESTS).getDataRange().getValues().slice(1);
    const questions = rows
      .filter(r => r[0] == setId)
      .map(r => ({
        type: r[2],
        text: r[3],
        options: r[2] === '4択' ? [r[4], r[5], r[6], r[7]].filter(Boolean) : [],
        answer: r[8],
        explanation: r[9],
      }));
    return { success: true, questions: shuffle(questions) };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function submitResult(userId, setId, score) {
  try {
    const ss = getOrCreateSpreadsheet();
    ss.getSheetByName(SHEET_NAMES.LOGS).appendRow([userId, setId, new Date(), score]);

    const userSheet = ss.getSheetByName(SHEET_NAMES.USERS);
    const row = findUserRow(userSheet, userId);
    if (!row) return { success: false, error: 'ユーザーが見つかりません。' };

    const currentLevel = Number(userSheet.getRange(row, 4).getValue()) || 1;
    let newLevel = currentLevel;
    let leveledUp = false;
    if (Number(score) >= 80 && currentLevel < 8) {
      newLevel = currentLevel + 1;
      leveledUp = true;
      userSheet.getRange(row, 4).setValue(newLevel);
      userSheet.getRange(row, 6).setValue(getThemeForLevel(newLevel));
    }
    return { success: true, leveledUp, newLevel, score };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getOrCreateSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  const DEFAULT_SPREADSHEET_ID = '1vTEvD8lErfkl56GFswulai7n2Red_iAujV-PiGYhFkA';
  let ssId = props.getProperty('SPREADSHEET_ID') || DEFAULT_SPREADSHEET_ID;
  if (ssId) {
    try {
      const ss = SpreadsheetApp.openById(ssId);
      props.setProperty('SPREADSHEET_ID', ssId);
      ensureRequiredSheets(ss);
      return ss;
    } catch (e) {
      props.deleteProperty('SPREADSHEET_ID');
    }
  }

  const ss = SpreadsheetApp.create('Study_Quest_September_データ');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  initializeSheets(ss);
  return ss;
}

function ensureRequiredSheets(ss) {
  const hasRequiredSheets = Object.values(SHEET_NAMES).every(name => ss.getSheetByName(name));
  if (!hasRequiredSheets) initializeSheets(ss);
}

function initializeSheets(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.USERS) || ss.insertSheet(SHEET_NAMES.USERS);
  sheet.clear();
  sheet.appendRow(['生徒ID', 'パスワード', '名前', 'レベル', '累計ポイント', '現在のテーマ']);
  sheet.appendRow(['stu01', '1234', 'サンプル生徒', 1, 0, 'light']);
  sheet.appendRow(['admin', 'admin', '管理者', 99, 0, 'dark']);

  sheet = ss.getSheetByName(SHEET_NAMES.QUESTS) || ss.insertSheet(SHEET_NAMES.QUESTS);
  sheet.clear();
  sheet.appendRow(['セットID', 'セット名', '形式', '問題文', '選択肢1', '選択肢2', '選択肢3', '選択肢4', '正解', '解説']);
  getSampleQuestions().forEach(r => sheet.appendRow(r));

  sheet = ss.getSheetByName(SHEET_NAMES.LOGS) || ss.insertSheet(SHEET_NAMES.LOGS);
  sheet.clear();
  sheet.appendRow(['生徒ID', 'セットID', '日時', 'スコア']);

  const defaultSheet = ss.getSheetByName('シート1');
  if (defaultSheet && ss.getSheets().length > 1) ss.deleteSheet(defaultSheet);
}

function findUser(userId) {
  const ss = getOrCreateSpreadsheet();
  const rows = ss.getSheetByName(SHEET_NAMES.USERS).getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] == userId) {
      return {
        id: rows[i][0],
        password: String(rows[i][1]),
        name: rows[i][2],
        level: Number(rows[i][3]) || 1,
        totalScore: Number(rows[i][4]) || 0,
        theme: rows[i][5] || 'light',
      };
    }
  }
  return null;
}

function findUserRow(sheet, userId) {
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] == userId) return i + 1;
  }
  return 0;
}

function toClientUser(user) {
  return {
    id: user.id,
    name: user.name,
    level: user.level,
    totalScore: user.totalScore,
    theme: user.theme,
  };
}

function checkIsAdmin(userId) {
  return userId === 'admin';
}

function getThemeForLevel(level) {
  if (level >= 8) return 'rainbow';
  if (level >= 6) return 'dark';
  if (level === 5) return 'sakura';
  if (level === 4) return 'sunset';
  if (level === 3) return 'forest';
  if (level === 2) return 'ocean';
  return 'light';
}

function shuffle(array) {
  const copied = array.slice();
  for (let i = copied.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [copied[i], copied[j]] = [copied[j], copied[i]];
  }
  return copied;
}

function getSampleQuestions() {
  return [
    ['G1', '地理: 世界の諸地域', '4択', '世界で一番面積が大きい大陸はどれですか。', 'ユーラシア大陸', 'アフリカ大陸', '北アメリカ大陸', '南極大陸', 'ユーラシア大陸', 'ユーラシア大陸は世界最大の大陸です。'],
    ['G1', '地理: 世界の諸地域', '4択', '日本のほぼ反対側にある国として近いものはどれですか。', 'ブラジル', 'アルゼンチン', 'オーストラリア', 'アメリカ', 'ブラジル', '地球上で日本のほぼ反対側に近い地域は南米です。'],
    ['G1', '地理: 世界の諸地域', '記述', '緯度0度の線を何といいますか。', '', '', '', '', '赤道', '緯度0度の線は赤道です。'],
    ['G1', '地理: 世界の諸地域', '記述', 'イギリスを通る経度0度の線を何といいますか。', '', '', '', '', '本初子午線', 'ロンドン郊外のグリニッジを通る線です。'],
    ['G1', '地理: 世界の諸地域', '4択', '海に面していない国を何といいますか。', '内陸国', '島国', '連邦国', '先進国', '内陸国', '海に面していない国を内陸国といいます。'],
    ['H1', '歴史: 人類の誕生と古代文明', '4択', 'ナイル川流域で栄えた文明はどれですか。', 'メソポタミア文明', 'エジプト文明', 'インダス文明', '中国文明', 'エジプト文明', 'エジプト文明はナイル川流域で栄えました。'],
    ['H1', '歴史: 人類の誕生と古代文明', '4択', 'くさび形文字を使った文明はどれですか。', 'メソポタミア文明', 'エジプト文明', 'ギリシャ文明', 'インダス文明', 'メソポタミア文明', 'チグリス川・ユーフラテス川流域で使われました。'],
    ['H1', '歴史: 人類の誕生と古代文明', '記述', 'エジプト文明で作られた巨大な王の墓を何といいますか。', '', '', '', '', 'ピラミッド', 'ギザのピラミッドが有名です。'],
    ['H1', '歴史: 人類の誕生と古代文明', '記述', '中国で占いなどに使われ、漢字の原形となった文字は何ですか。', '', '', '', '', '甲骨文字', '亀の甲羅や動物の骨に刻まれました。'],
    ['H1', '歴史: 人類の誕生と古代文明', '4択', '釈迦が始めた宗教はどれですか。', '仏教', 'キリスト教', 'イスラム教', 'ヒンドゥー教', '仏教', '仏教はインドで始まりました。'],
    ['H2', '歴史: 日本の成り立ち', '4択', '表面に縄目の文様がある土器はどれですか。', '縄文土器', '弥生土器', '須恵器', '土師器', '縄文土器', '縄文土器には縄目の文様が多く見られます。'],
    ['H2', '歴史: 日本の成り立ち', '4択', '佐賀県にある弥生時代の大規模な環濠集落跡はどれですか。', '吉野ヶ里遺跡', '三内丸山遺跡', '登呂遺跡', '板付遺跡', '吉野ヶ里遺跡', '吉野ヶ里遺跡は弥生時代の代表的な遺跡です。'],
    ['H2', '歴史: 日本の成り立ち', '記述', '邪馬台国の女王で、中国の魏に使いを送った人物は誰ですか。', '', '', '', '', '卑弥呼', '卑弥呼は魏に使いを送り、親魏倭王の称号を受けました。'],
    ['H2', '歴史: 日本の成り立ち', '記述', '5世紀ごろ作られた、前方後円墳などの巨大な墓を何といいますか。', '', '', '', '', '古墳', '大山古墳などが有名です。'],
    ['H2', '歴史: 日本の成り立ち', '4択', '聖徳太子が協力して進めた天皇中心の政治で知られる人物は誰ですか。', '推古天皇', '中大兄皇子', '藤原道長', '北条政子', '推古天皇', '聖徳太子は推古天皇の摂政として政治を行いました。'],
  ];
}
