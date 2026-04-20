// ===== 練習ログ機能 =====
// 既存の onOpen() に以下を追記してください：
//
//   .addSeparator()
//   .addItem('練習を記録する', 'showPracticeLogDialog')
//   .addItem('課題別傾向を表示', 'showPracticeVsRoundAnalysis')

function getPracticeLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('練習ログ');
  if (!sheet) {
    sheet = ss.insertSheet('練習ログ');
    const headers = ['日付', '練習内容', '対象課題', '球数', '感触', 'メモ'];
    const header = sheet.getRange(1, 1, 1, headers.length);
    header.setValues([headers]);
    header.setFontWeight('bold');
    header.setBackground('#4a86e8');
    header.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 100);
    sheet.setColumnWidth(2, 180);
    sheet.setColumnWidth(3, 130);
    sheet.setColumnWidth(4, 60);
    sheet.setColumnWidth(5, 80);
    sheet.setColumnWidth(6, 260);
  } else {
    // 旧5列シートに「対象課題」列がなければ3列目に挿入して移行
    const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (existingHeaders.indexOf('対象課題') === -1) {
      sheet.insertColumnAfter(2);
      sheet.getRange(1, 3).setValue('対象課題')
        .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
      sheet.setColumnWidth(3, 130);
    }
  }
  return sheet;
}

function showPracticeLogDialog() {
  const html = HtmlService.createHtmlOutput(`
<!DOCTYPE html>
<html>
<head>
  <base target="_top">
  <style>
    * { box-sizing: border-box; }
    body { font-family: Arial, sans-serif; padding: 18px; font-size: 14px; color: #333; }
    label { display: block; margin-top: 14px; font-weight: bold; font-size: 13px; }
    input, select, textarea {
      width: 100%; padding: 7px 9px; margin-top: 5px;
      border: 1px solid #ccc; border-radius: 4px; font-size: 14px;
    }
    textarea { resize: vertical; }
    .btn-row { display: flex; gap: 8px; margin-top: 18px; }
    button {
      flex: 1; padding: 9px; border: none; border-radius: 4px;
      cursor: pointer; font-size: 14px; font-weight: bold;
    }
    .btn-save { background: #4a86e8; color: white; }
    .btn-save:hover { background: #3a76d8; }
    .btn-close { background: #e0e0e0; color: #555; }
    .btn-close:hover { background: #d0d0d0; }
    #status { margin-top: 12px; font-size: 13px; min-height: 20px; text-align: center; }
  </style>
</head>
<body>
  <label>日付</label>
  <input type="date" id="date" />

  <label>練習内容</label>
  <select id="item">
    <option>ドライバー</option>
    <option>7番アイアン（ヘッドカバードリル）</option>
    <option>6番アイアン</option>
    <option>8番アイアン</option>
    <option>52度ウェッジ（アプローチ）</option>
    <option>58度ウェッジ（アプローチ）</option>
    <option>52度 / 58度 打ち分け</option>
    <option>バンカー</option>
    <option>パター（距離感ドリル）</option>
    <option>ラウンド想定練習</option>
    <option>自宅パター練習</option>
    <option>自宅素振り</option>
    <option>その他</option>
  </select>

  <label>対象課題</label>
  <select id="target">
    <option>58度ウェッジ安定性</option>
    <option>7番アイアン精度</option>
    <option>ドライバー方向性</option>
    <option>パット距離感</option>
    <option>バンカー脱出</option>
    <option>アプローチ(52度)</option>
    <option>前半安定スタート</option>
    <option>その他</option>
  </select>

  <label>球数</label>
  <input type="number" id="balls" min="1" placeholder="例: 25" />

  <label>感触</label>
  <select id="feel">
    <option>◎ 絶好調</option>
    <option>○ 良い</option>
    <option>△ 普通</option>
    <option>✕ 悪い</option>
  </select>

  <label>メモ</label>
  <textarea id="memo" rows="3" placeholder="気づいた点、改善点など"></textarea>

  <div class="btn-row">
    <button class="btn-save" onclick="save()">保存する</button>
    <button class="btn-close" onclick="google.script.host.close()">閉じる</button>
  </div>
  <div id="status"></div>

  <script>
    document.getElementById('date').value = new Date().toLocaleDateString('sv-SE');

    function save() {
      var balls = document.getElementById('balls').value;
      var date  = document.getElementById('date').value;
      if (!date) { showStatus('日付を入力してください', 'red'); return; }
      if (!balls || balls <= 0) { showStatus('球数を入力してください', 'red'); return; }

      var data = {
        date:   date,
        item:   document.getElementById('item').value,
        target: document.getElementById('target').value,
        balls:  parseInt(balls, 10),
        feel:   document.getElementById('feel').value,
        memo:   document.getElementById('memo').value
      };

      document.querySelector('.btn-save').disabled = true;
      google.script.run
        .withSuccessHandler(function() {
          showStatus('✓ 保存しました！', 'green');
          document.getElementById('balls').value = '';
          document.getElementById('memo').value  = '';
          document.querySelector('.btn-save').disabled = false;
        })
        .withFailureHandler(function(e) {
          showStatus('エラー: ' + e.message, 'red');
          document.querySelector('.btn-save').disabled = false;
        })
        .savePracticeLog(data);
    }

    function showStatus(msg, color) {
      var el = document.getElementById('status');
      el.style.color = color;
      el.innerText = msg;
    }
  </script>
</body>
</html>
`).setWidth(380).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, '練習ログを記録');
}

function savePracticeLog(data) {
  const sheet = getPracticeLogSheet_();
  sheet.appendRow([
    data.date,
    data.item,
    data.target || '',
    data.balls,
    data.feel,
    data.memo || ''
  ]);
}
