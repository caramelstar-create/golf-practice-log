// ============================================================
// Code.gs - Golf Improvement App Backend
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi().createMenu('ゴルフアプリ')
    .addItem('初期セットアップ', 'setupSystem')
    .addItem('ウェブアプリを開く', 'openWebApp')
    .addItem('週間メニュー生成', 'generateWeeklyPracticeMenu')
    .addSeparator()
    .addItem('練習を記録する', 'showPracticeLogDialog')
    .addItem('課題別傾向を表示', 'showPracticeVsRoundAnalysis')
    .addToUi();
}

function openWebApp() {
  var url = ScriptApp.getService().getUrl();
  var html = HtmlService.createHtmlOutput('<script>window.open("' + url + '","_blank");google.script.host.close();<\/script>');
  SpreadsheetApp.getUi().showModalDialog(html, '開く...');
}

// ============================================================
// SHEET SETUP
// ============================================================

function setupSystem() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  createSheetIfNeeded_(ss, 'ラウンド記録', [
    'ID','日付','コース名','スコア','フロント','バック','フェアウェイ率%','GIR%','パット数','備考',
    '58度評価','7番アイアン評価','前半安定度'
  ]);
  migrateRoundSheet_(ss);
  createSheetIfNeeded_(ss, 'ホール詳細', [
    'ラウンドID','ホール','パー','スコア','パット','FW','GIR','備考'
  ]);
  createSheetIfNeeded_(ss, 'Toptracer練習', [
    'ID','日付','クラブ','安定性%','キャリー','総距離','球速','打出角','高さ','着地角','曲がり幅','中心からズレ','ショット数','メモ'
  ]);
  createSheetIfNeeded_(ss, '傾向分析', [
    'ID','日付','対象ラウンド数','分析内容','改善ポイント','練習優先度'
  ]);
  createSheetIfNeeded_(ss, 'クセ管理', [
    'ID','作成日','クセ/課題','目標','確認方法','状態','最終更新','スコア'
  ]);
  if (!ss.getSheetByName('練習メニュー')) {
    ss.insertSheet('練習メニュー');
  }
  Logger.log('セットアップ完了！全シートを初期化しました。');
}

function migrateRoundSheet_(ss) {
  var sheet = ss.getSheetByName('ラウンド記録');
  if (!sheet) return;
  var existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  ['58度評価', '7番アイアン評価', '前半安定度'].forEach(function(col) {
    if (existingHeaders.indexOf(col) === -1) {
      var nextCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, nextCol).setValue(col)
        .setBackground('#1B5E20').setFontColor('#FFFFFF').setFontWeight('bold');
    }
  });
}

function createSheetIfNeeded_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1B5E20').setFontColor('#FFFFFF').setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ============================================================
// WEB APP ENTRY POINTS
// ============================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('WebApp')
    .setTitle('ゴルフ改善アプリ')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

function callAction(action, data) {
  data = data || {};
  if (action === 'saveRound')              return saveRound(data);
  else if (action === 'saveTopraceSession') return saveTopraceSession(data);
  else if (action === 'generateMenu')      return generateWeeklyPracticeMenu();
  else if (action === 'parseScreenshot')   return parseScreenshot(data.image, data.type);
  else if (action === 'getStats')          return getStats();
  else if (action === 'getDashboardData')          return getDashboardData();
  else if (action === 'getHabits')                 return getHabits();
  else if (action === 'saveHabit')                 return saveHabit(data);
  else if (action === 'getPracticeVsRoundSummary') return getPracticeVsRoundSummary();
  else throw new Error('Unknown action: ' + action);
}

function doPost(e) {
  try {
    var params = JSON.parse(e.postData.contents);
    var result = callAction(params.action, params.data || {});
    return ContentService.createTextOutput(JSON.stringify({ok: true, result: result}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ok: false, error: err.message}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ============================================================
// ROUND SAVING
// ============================================================

function saveRound(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('ラウンド記録');
  if (!sheet) setupSystem();
  sheet = ss.getSheetByName('ラウンド記録');

  var id = Utilities.getUuid();
  var row = [
    id,
    data.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'),
    data.course || '',
    data.score || '',
    data.front || '',
    data.back || '',
    data.fairway || '',
    data.gir || '',
    data.putts || '',
    data.memo || '',
    data.w58eval || '',
    data.i7eval || '',
    data.frontStability || ''
  ];
  sheet.appendRow(row);

  if (data.holes && data.holes.length > 0) {
    var holeSheet = ss.getSheetByName('ホール詳細');
    if (!holeSheet) setupSystem();
    holeSheet = ss.getSheetByName('ホール詳細');
    data.holes.forEach(function(h) {
      holeSheet.appendRow([id, h.hole, h.par, h.score, h.putts, h.fw ? '○' : '', h.gir ? '○' : '', h.memo || '']);
    });
  }

  var roundCount = sheet.getLastRow() - 1;
  if (roundCount > 0) {
    runAnalysis_(roundCount);
  }

  return {id: id, roundCount: roundCount};
}

// ============================================================
// TOPTRACER SESSION SAVING
// ============================================================

function saveTopraceSession(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Toptracer練習');
  if (!sheet) { setupSystem(); sheet = ss.getSheetByName('Toptracer練習'); }

  var id = Utilities.getUuid();
  var date = data.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  var clubs = data.clubs || [];
  clubs.forEach(function(c) {
    sheet.appendRow([
      id, date, c.club || '', c.stability || '',
      c.carry || '', c.total || '', c.ballSpeed || '',
      c.launchAngle || '', c.height || '', c.landAngle || '',
      c.curvature || '', c.centerDev || '',
      c.shots || '', c.memo || ''
    ]);
  });

  return {id: id, clubCount: clubs.length};
}

// ============================================================
// PRACTICE MENU GENERATION
// ============================================================

function generateWeeklyPracticeMenu() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var menuSheet = ss.getSheetByName('練習メニュー');
  if (!menuSheet) { ss.insertSheet('練習メニュー'); menuSheet = ss.getSheetByName('練習メニュー'); }

  var roundContext = getRecentRoundContext_();
  var topraceContext = getRecentTopraceContext_();
  var habitContext = getHabitContext_();
  var prompt = buildMenuPrompt_(roundContext, topraceContext, habitContext);
  var menuText = callClaude_(prompt, null);

  var today = new Date();
  var weekStart = new Date(today);
  weekStart.setDate(today.getDate() - today.getDay() + 1);
  var dateStr = Utilities.formatDate(weekStart, 'Asia/Tokyo', 'yyyy/MM/dd');
  var title = '【' + dateStr + '週の練習メニュー】';
  var separator = '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━';

  menuSheet.insertRowsBefore(1, 3);
  menuSheet.getRange('A1').setValue(title);
  menuSheet.getRange('A2').setValue(menuText);
  menuSheet.getRange('A3').setValue(separator);
  menuSheet.getRange('A1').setFontWeight('bold').setFontSize(12).setBackground('#E8F5E9');

  return {title: title, menuText: menuText};
}

function buildMenuPrompt_(rounds, toprace, habits) {
  return 'あなたはゴルフコーチです。以下のデータをもとに今週の練習メニューをMarkdown形式で作成してください。\n\n【プレイヤープロフィール】\n- 目標: 80台（89以下）\n- 使用クラブ: Ping I230アイアン、Glide 4.0ウェッジ(52/58)、G430ドライバー\n- 課題: バック9崩れのパターン、7番アイアンの中心からのズレ、58度安定性\n\n【最近のラウンドデータ】\n' + rounds + '\n\n【最近のToptracer練習データ】\n' + toprace + '\n\n【現在のクセ/課題】\n' + habits + '\n\n【出力形式】\n## 今週の練習メニュー\n\n### 優先課題\n（最重要1〜2項目）\n\n### 月・水・金（練習場）\n- ウォームアップ（5分）\n- メイン練習（具体的なドリルと球数）\n- クールダウン\n\n### 火・木（自宅練習）\n- パット練習ドリル\n- スイングイメージ確認\n\n### 週末ラウンド前チェック\n- セルフチェックポイント3つ\n\n### 今週の目標スコア\n（具体的な数値目標）\n\n200文字以内でポジティブな締めの言葉も追加してください。';
}

function getRecentRoundContext_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('ラウンド記録');
  if (!sheet || sheet.getLastRow() < 2) return 'データなし';
  var last = Math.min(sheet.getLastRow(), 6);
  var cols = Math.min(sheet.getLastColumn(), 13);
  var data = sheet.getRange(2, 1, last - 1, cols).getValues();
  return data.map(function(r) {
    var base = r[1] + ' ' + r[2] + ' スコア:' + r[3] + '(前半:' + r[4] + '/後半:' + r[5] + ') パット:' + r[8];
    var evals = [];
    if (r[10]) evals.push('58度:' + r[10]);
    if (r[11]) evals.push('7番I:' + r[11]);
    if (r[12]) evals.push('前半安定:' + r[12]);
    return evals.length ? base + ' [' + evals.join('/') + ']' : base;
  }).join('\n');
}

function getRecentTopraceContext_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Toptracer練習');
  if (!sheet || sheet.getLastRow() < 2) return 'データなし';
  var last = Math.min(sheet.getLastRow(), 11);
  var data = sheet.getRange(2, 1, last - 1, 14).getValues();
  return data.map(function(r) {
    return r[1] + ' ' + r[2] + ' 安定性:' + r[3] + '% キャリー:' + r[4] + 'y 中心ズレ:' + r[11] + 'y';
  }).join('\n');
}

function getHabitContext_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('クセ管理');
  if (!sheet || sheet.getLastRow() < 2) return 'データなし';
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  return data.map(function(r) {
    return r[2] + ' → 状態:' + r[5] + ' スコア:' + r[7];
  }).join('\n');
}

// ============================================================
// TREND ANALYSIS (毎ラウンド実行)
// ============================================================

function runAnalysis_(roundCount) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var analysisSheet = ss.getSheetByName('傾向分析');
  if (!analysisSheet) { setupSystem(); analysisSheet = ss.getSheetByName('傾向分析'); }

  var roundContext = getRecentRoundContext_();
  var topraceContext = getRecentTopraceContext_();
  var habitContext = getHabitContext_();

  var prompt = 'ゴルフ改善コーチとして、今回のラウンドデータを分析し、改善ポイントを特定してください。\n\n【ラウンドデータ（直近' + Math.min(roundCount, 5) + '件）】\n' + roundContext + '\n\n【Toptracer練習データ（直近10件）】\n' + topraceContext + '\n\n【クセ・課題管理】\n' + habitContext + '\n\n【プレイヤー情報】目標80台、G430ドライバー、Ping I230アイアン、バック9崩れパターンあり\n\n以下の形式でJSONを返してください（マークダウンなし、JSONのみ）:\n{"summary":"全体サマリー(200字以内)","improvements":["改善ポイント1","改善ポイント2","改善ポイント3"],"priority":"最優先課題","habitUpdate":[{"habit":"課題名","status":"改善中/維持/悪化","score":0}]}';

  var responseText = callClaude_(prompt, null);
  var analysisData;
  try {
    var jsonMatch = responseText.match(/\{[\s\S]*\}/);
    analysisData = jsonMatch ? JSON.parse(jsonMatch[0]) : {summary: responseText, improvements: [], priority: '', habitUpdate: []};
  } catch(e) {
    analysisData = {summary: responseText, improvements: [], priority: '', habitUpdate: []};
  }

  var id = Utilities.getUuid();
  var date = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  analysisSheet.appendRow([
    id, date, roundCount,
    analysisData.summary || '',
    (analysisData.improvements || []).join(' / '),
    analysisData.priority || ''
  ]);

  if (analysisData.habitUpdate && analysisData.habitUpdate.length > 0) {
    updateHabitScores_(analysisData.habitUpdate);
  }

  return analysisData;
}

function updateHabitScores_(updates) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('クセ管理');
  if (!sheet || sheet.getLastRow() < 2) return;
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  updates.forEach(function(upd) {
    for (var i = 0; i < data.length; i++) {
      if (data[i][2] === upd.habit) {
        var row = i + 2;
        sheet.getRange(row, 6).setValue(upd.status);
        sheet.getRange(row, 7).setValue(Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'));
        sheet.getRange(row, 8).setValue(upd.score);
        break;
      }
    }
  });
}

// ============================================================
// SCREENSHOT PARSING
// ============================================================

function parseScreenshot(base64Image, type) {
  var isRound = type === 'round';
  var prompt = isRound
    ? 'この楽天ゴルフスコアカードの画像を読み取り、以下のJSON形式で返してください（マークダウンなし、JSONのみ）:\n{"course":"コース名","date":"yyyy/MM/dd","score":0,"front":0,"back":0,"putts":0,"fairway":0,"gir":0,"holes":[{"hole":1,"par":4,"score":5,"putts":2,"fw":true,"gir":false}]}'
    : 'このToptracer Range練習画面の画像を読み取り、以下のJSON形式で返してください（マークダウンなし、JSONのみ）:\n{"clubs":[{"club":"DR","stability":25,"carry":230,"total":250,"ballSpeed":145,"launchAngle":12,"height":30,"landAngle":38,"curvature":5,"centerDev":15}],"date":"yyyy/MM/dd","memo":""}';

  var responseText = callClaude_(prompt, base64Image);
  try {
    var jsonMatch = responseText.match(/\{[\s\S]*\}/);
    return jsonMatch ? JSON.parse(jsonMatch[0]) : {error: 'JSON解析失敗', raw: responseText};
  } catch(e) {
    return {error: '解析エラー: ' + e.message, raw: responseText};
  }
}

// ============================================================
// DASHBOARD DATA
// ============================================================

function getDashboardData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  function fmtDate(v) {
    if (!v) return '';
    if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd');
    return String(v);
  }

  var roundSheet = ss.getSheetByName('ラウンド記録');
  var rounds = [];
  if (roundSheet && roundSheet.getLastRow() > 1) {
    var rLast = Math.min(roundSheet.getLastRow(), 11);
    var rCols = Math.min(roundSheet.getLastColumn(), 13);
    var rData = roundSheet.getRange(2, 1, rLast - 1, rCols).getValues();
    rounds = rData.map(function(r) {
      return {
        date: fmtDate(r[1]),
        course: String(r[2] || ''),
        score: Number(r[3]) || 0,
        front: Number(r[4]) || 0,
        back: Number(r[5]) || 0,
        putts: Number(r[8]) || 0,
        w58eval: String(r[10] || ''),
        i7eval: String(r[11] || ''),
        frontStability: String(r[12] || '')
      };
    }).reverse();
  }

  var tpSheet = ss.getSheetByName('Toptracer練習');
  var stabilityByClub = {};
  if (tpSheet && tpSheet.getLastRow() > 1) {
    var tpData = tpSheet.getRange(2, 1, tpSheet.getLastRow() - 1, 14).getValues();
    tpData.forEach(function(r) {
      var club = String(r[2] || '');
      if (!club) return;
      if (!stabilityByClub[club]) stabilityByClub[club] = [];
      stabilityByClub[club].push({
        date: fmtDate(r[1]),
        stability: Number(r[3]) || 0,
        carry: Number(r[4]) || 0,
        centerDev: Number(r[11]) || 0
      });
    });
  }

  var analSheet = ss.getSheetByName('傾向分析');
  var latestAnalysis = null;
  if (analSheet && analSheet.getLastRow() > 1) {
    var aData = analSheet.getRange(analSheet.getLastRow(), 1, 1, 6).getValues()[0];
    latestAnalysis = {
      date: fmtDate(aData[1]),
      summary: String(aData[3] || ''),
      priority: String(aData[5] || '')
    };
  }

  var habits = getHabits();

  var menuSheet = ss.getSheetByName('練習メニュー');
  var latestMenu = null;
  if (menuSheet && menuSheet.getLastRow() > 0) {
    latestMenu = {
      title: String(menuSheet.getRange('A1').getValue() || ''),
      content: String(menuSheet.getRange('A2').getValue() || '')
    };
  }

  return {rounds: rounds, stabilityByClub: stabilityByClub, latestAnalysis: latestAnalysis, habits: habits, latestMenu: latestMenu};
}

function getStats() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var roundSheet = ss.getSheetByName('ラウンド記録');
  if (!roundSheet || roundSheet.getLastRow() < 2) return {count: 0, avg: 0, best: 0, avgFront: 0, avgBack: 0};
  var data = roundSheet.getRange(2, 1, roundSheet.getLastRow() - 1, 10).getValues();
  var scores = data.map(function(r){ return Number(r[3]); }).filter(function(s){ return s > 0; });
  var fronts = data.map(function(r){ return Number(r[4]); }).filter(function(s){ return s > 0; });
  var backs = data.map(function(r){ return Number(r[5]); }).filter(function(s){ return s > 0; });
  var avg = function(arr){ return arr.length ? Math.round(arr.reduce(function(a,b){return a+b;},0)/arr.length*10)/10 : 0; };
  return {count: scores.length, avg: avg(scores), best: scores.length ? Math.min.apply(null,scores) : 0, avgFront: avg(fronts), avgBack: avg(backs)};
}

// ============================================================
// HABIT / ISSUE TRACKING
// ============================================================

function getHabits() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('クセ管理');
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  return data.map(function(r) {
    var created = r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Tokyo', 'yyyy/MM/dd') : String(r[1] || '');
    var updated = r[6] instanceof Date ? Utilities.formatDate(r[6], 'Asia/Tokyo', 'yyyy/MM/dd') : String(r[6] || '');
    return {
      id: String(r[0] || ''),
      created: created,
      habit: String(r[2] || ''),
      goal: String(r[3] || ''),
      method: String(r[4] || ''),
      status: String(r[5] || ''),
      updated: updated,
      score: Number(r[7]) || 0
    };
  });
}

function saveHabit(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('クセ管理');
  if (!sheet) { setupSystem(); sheet = ss.getSheetByName('クセ管理'); }

  var date = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  if (data.id) {
    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][0] === data.id) {
        var r = i + 2;
        sheet.getRange(r, 3).setValue(data.habit || rows[i][2]);
        sheet.getRange(r, 4).setValue(data.goal || rows[i][3]);
        sheet.getRange(r, 5).setValue(data.method || rows[i][4]);
        sheet.getRange(r, 6).setValue(data.status || rows[i][5]);
        sheet.getRange(r, 7).setValue(date);
        sheet.getRange(r, 8).setValue(data.score !== undefined ? data.score : rows[i][7]);
        return {updated: true};
      }
    }
  }
  var id = Utilities.getUuid();
  sheet.appendRow([id, date, data.habit||'', data.goal||'', data.method||'', data.status||'確認中', date, data.score||0]);
  return {id: id};
}

// ============================================================
// PRACTICE VS ROUND ANALYSIS
// ============================================================

function getPracticeVsRoundSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var practiceSheet = ss.getSheetByName('練習ログ');
  var roundSheet    = ss.getSheetByName('ラウンド記録');

  // 直近2週間の練習回数（対象課題別）
  var practiceCounts = {};
  if (practiceSheet && practiceSheet.getLastRow() > 1) {
    var cutoff = new Date();
    cutoff.setDate(cutoff.getDate() - 14);
    var pData = practiceSheet.getRange(2, 1, practiceSheet.getLastRow() - 1, practiceSheet.getLastColumn()).getValues();
    pData.forEach(function(r) {
      var dateVal = r[0];
      var d = dateVal instanceof Date ? dateVal : new Date(dateVal);
      if (isNaN(d.getTime()) || d < cutoff) return;
      // 対象課題は3列目（index 2）
      var target = String(r[2] || 'その他');
      practiceCounts[target] = (practiceCounts[target] || 0) + 1;
    });
  }

  // 最新ラウンドの評価
  var latestRoundEval = {};
  if (roundSheet && roundSheet.getLastRow() > 1) {
    var cols = Math.min(roundSheet.getLastColumn(), 13);
    var lastRow = roundSheet.getRange(roundSheet.getLastRow(), 1, 1, cols).getValues()[0];
    latestRoundEval = {
      date:            String(lastRow[1] || ''),
      score:           Number(lastRow[3]) || 0,
      w58eval:         String(lastRow[10] || ''),
      i7eval:          String(lastRow[11] || ''),
      frontStability:  String(lastRow[12] || '')
    };
  }

  // 課題と評価をマッピング
  var evalMap = {
    '58度ウェッジ安定性': latestRoundEval.w58eval,
    '7番アイアン精度':    latestRoundEval.i7eval,
    '前半安定スタート':   latestRoundEval.frontStability
  };

  var allTargets = Object.keys(practiceCounts);
  Object.keys(evalMap).forEach(function(k) { if (allTargets.indexOf(k) === -1) allTargets.push(k); });

  var rows = allTargets.map(function(t) {
    return {
      target:      t,
      count:       practiceCounts[t] || 0,
      latestEval:  evalMap[t] || '-'
    };
  });

  return { rows: rows, latestRound: latestRoundEval };
}

function showPracticeVsRoundAnalysis() {
  var summary = getPracticeVsRoundSummary();
  var rows = summary.rows;
  var lr   = summary.latestRound;

  var rowsHtml = rows.map(function(r) {
    var evalColor = r.latestEval.indexOf('◎') !== -1 ? '#2e7d32'
                  : r.latestEval.indexOf('○') !== -1 ? '#1565c0'
                  : r.latestEval.indexOf('✕') !== -1 ? '#c62828' : '#555';
    return '<tr><td>' + r.target + '</td>'
         + '<td style="text-align:center">' + r.count + '回</td>'
         + '<td style="text-align:center;color:' + evalColor + ';font-weight:bold">' + r.latestEval + '</td></tr>';
  }).join('');

  var roundInfo = lr.date
    ? '<p style="font-size:12px;color:#666;margin:0 0 12px">最新ラウンド: ' + lr.date + ' スコア ' + lr.score + '</p>'
    : '<p style="font-size:12px;color:#aaa;margin:0 0 12px">ラウンド記録なし</p>';

  var html = HtmlService.createHtmlOutput(`
<!DOCTYPE html>
<html>
<head>
  <base target="_top">
  <style>
    body { font-family: Arial, sans-serif; padding: 18px; font-size: 14px; color: #333; }
    h3 { margin: 0 0 8px; font-size: 15px; color: #4a86e8; }
    table { width: 100%; border-collapse: collapse; }
    th { background: #4a86e8; color: #fff; padding: 7px 10px; font-size: 12px; }
    td { padding: 7px 10px; border-bottom: 1px solid #e0e0e0; font-size: 13px; }
    tr:last-child td { border-bottom: none; }
    .btn-close { margin-top: 16px; width: 100%; padding: 9px; background: #e0e0e0;
      border: none; border-radius: 4px; cursor: pointer; font-size: 14px; font-weight: bold; color: #555; }
  </style>
</head>
<body>
  <h3>課題別傾向サマリー</h3>
  ${roundInfo}
  <table>
    <thead><tr><th>対象課題</th><th>直近2週練習</th><th>最新ラウンド評価</th></tr></thead>
    <tbody>${rowsHtml}</tbody>
  </table>
  <button class="btn-close" onclick="google.script.host.close()">閉じる</button>
</body>
</html>
`).setWidth(420).setHeight(Math.min(120 + rows.length * 40, 480));
  SpreadsheetApp.getUi().showModalDialog(html, '課題別傾向サマリー');
}

// ============================================================
// CLAUDE API WRAPPER
// ============================================================

function callClaude_(prompt, imageBase64) {
  var apiKey = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!apiKey) throw new Error('ANTHROPIC_API_KEYが設定されていません。スクリプトプロパティに設定してください。');

  var messages = [];
  if (imageBase64) {
    messages.push({
      role: 'user',
      content: [
        {type: 'image', source: {type: 'base64', media_type: 'image/jpeg', data: imageBase64}},
        {type: 'text', text: prompt}
      ]
    });
  } else {
    messages.push({role: 'user', content: prompt});
  }

  var payload = {
    model: 'claude-3-5-haiku-20241022',
    max_tokens: 1024,
    messages: messages
  };

  var options = {
    method: 'post',
    headers: {'x-api-key': apiKey, 'anthropic-version': '2023-06-01', 'content-type': 'application/json'},
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', options);
  var code = response.getResponseCode();
  if (code !== 200) throw new Error('Claude API エラー ' + code + ': ' + response.getContentText());

  var result = JSON.parse(response.getContentText());
  return result.content[0].text;
}
