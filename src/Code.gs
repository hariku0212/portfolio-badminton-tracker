/**
 * バドミントン練習記録＆上達スコアトラッカー
 * Code.gs - メインスクリプト
 *
 * 作成: 開発部門 2026-05-19
 */

function initializeSheet() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }

  const headers = [
    '練習日', '練習場所', '練習時間(分)', '参加人数',
    'サーブ(1-5)', 'フットワーク(1-5)', 'スマッシュ(1-5)',
    'ドロップ(1-5)', '戦術(1-5)', 'メモ',
    '総合スコア', '前回比', '要強化スキル', '推奨練習メニュー',
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#1a73e8');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');

  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(10, 200);
  sheet.setColumnWidth(14, 250);

  SpreadsheetApp.flush();
  Logger.log('初期化完了: ' + CONFIG.SHEET_NAME);
}

function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== CONFIG.SHEET_NAME) return;

  const row = e.range.getRow();
  if (row < 2) return;

  const editedCol = e.range.getColumn();
  const skillCols = CONFIG.SKILL_ITEMS.map(s => s.col + 1);

  if (skillCols.includes(editedCol)) {
    calculateAndFillRow(sheet, row);
  }
}

function calculateAndFillRow(sheet, row) {
  const skillCols = CONFIG.SKILL_ITEMS.map(s => s.col + 1);
  const scores = skillCols.map(col => {
    const val = sheet.getRange(row, col).getValue();
    return (typeof val === 'number' && val >= 1 && val <= 5) ? val : null;
  });

  if (scores.some(s => s === null)) return;

  const totalWeight = CONFIG.SKILL_ITEMS.reduce((sum, s) => sum + s.weight, 0);
  const weightedSum = scores.reduce((sum, score, i) => sum + score * CONFIG.SKILL_ITEMS[i].weight, 0);
  const totalScore = Math.round((weightedSum / totalWeight) * 100) / 100;

  let prevScore = null;
  if (row > 2) {
    const prevVal = sheet.getRange(row - 1, 11).getValue();
    if (typeof prevVal === 'number' && prevVal > 0) {
      prevScore = prevVal;
    }
  }
  const diff = prevScore !== null ? Math.round((totalScore - prevScore) * 100) / 100 : 'N/A';
  const diffStr = prevScore !== null ? (diff >= 0 ? `+${diff}` : `${diff}`) : 'N/A';

  const minScore = Math.min(...scores);
  const weakSkillIndices = scores.reduce((acc, s, i) => {
    if (s === minScore) acc.push(i);
    return acc;
  }, []);
  const weakSkillName = CONFIG.SKILL_ITEMS[weakSkillIndices[0]].name;

  const suggestions = CONFIG.PRACTICE_SUGGESTIONS[weakSkillName] || [];
  const suggestionText = suggestions.join(' / ');

  sheet.getRange(row, 11).setValue(totalScore);
  sheet.getRange(row, 12).setValue(diffStr);
  sheet.getRange(row, 13).setValue(weakSkillName);
  sheet.getRange(row, 14).setValue(suggestionText);

  const scoreCell = sheet.getRange(row, 11);
  if (totalScore >= 4.0) {
    scoreCell.setBackground('#c8e6c9');
  } else if (totalScore >= 2.5) {
    scoreCell.setBackground('#fff9c4');
  } else {
    scoreCell.setBackground('#ffcdd2');
  }
}

function sendWeeklySummary() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log('データなし - サマリーをスキップ');
    return;
  }

  const today = new Date();
  const oneWeekAgo = new Date(today.getTime() - 7 * 24 * 60 * 60 * 1000);

  const allData = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
  const weekData = allData.filter(row => {
    const date = new Date(row[0]);
    return date >= oneWeekAgo && date <= today;
  });

  if (weekData.length === 0) {
    Logger.log('今週の練習データなし - スキップ');
    return;
  }

  const practiceCount = weekData.length;
  const totalMinutes = weekData.reduce((sum, row) => sum + (Number(row[2]) || 0), 0);
  const totalHours = Math.floor(totalMinutes / 60);
  const remainingMin = totalMinutes % 60;

  const skillAverages = CONFIG.SKILL_ITEMS.map((skill, i) => {
    const colIdx = skill.col;
    const scores = weekData.map(row => Number(row[colIdx])).filter(s => s >= 1 && s <= 5);
    const avg = scores.length > 0 ? scores.reduce((a, b) => a + b, 0) / scores.length : 0;
    return { name: skill.name, avg: Math.round(avg * 10) / 10 };
  });

  const sorted = [...skillAverages].sort((a, b) => b.avg - a.avg);
  const bestSkill = sorted[0];
  const weakSkill = sorted[sorted.length - 1];

  const overallScores = weekData.map(row => Number(row[10])).filter(s => s > 0);
  const overallAvg = overallScores.length > 0
    ? Math.round(overallScores.reduce((a, b) => a + b, 0) / overallScores.length * 100) / 100
    : 'N/A';

  const suggestions = CONFIG.PRACTICE_SUGGESTIONS[weakSkill.name] || [];
  const todayStr = Utilities.formatDate(today, 'Asia/Tokyo', 'yyyy年MM月dd日');

  const subject = `[バドミントン週次サマリー] ${todayStr}`;
  const body = `
${CONFIG.PLAYER_NAME} さんの先週のバドミントン練習サマリーです。

━━━━━━━━━━━━━━━━━━━
  先週の練習データ
━━━━━━━━━━━━━━━━━━━

練習回数:    ${practiceCount} 回
総練習時間:  ${totalHours}時間${remainingMin}分
総合スコア:  ${overallAvg} / 5.0

━━━━━━━━━━━━━━━━━━━
  スキル別平均スコア
━━━━━━━━━━━━━━━━━━━

${skillAverages.map(s => `  ${s.name.padEnd(10)}  ${s.avg} / 5.0`).join('\n')}

━━━━━━━━━━━━━━━━━━━
  分析
━━━━━━━━━━━━━━━━━━━

最も良かったスキル:  ${bestSkill.name}（${bestSkill.avg}点）
要強化スキル:        ${weakSkill.name}（${weakSkill.avg}点）

━━━━━━━━━━━━━━━━━━━
  今週の推奨練習メニュー
━━━━━━━━━━━━━━━━━━━

${suggestions.map((s, i) => `  ${i + 1}. ${s}`).join('\n')}

━━━━━━━━━━━━━━━━━━━

記録シート: https://docs.google.com/spreadsheets/d/${CONFIG.SPREADSHEET_ID}

このメールはGASによって自動送信されています。
`.trim();

  GmailApp.sendEmail(CONFIG.NOTIFY_EMAIL, subject, body);
  Logger.log('週次サマリー送信完了: ' + CONFIG.NOTIFY_EMAIL);
}

function recalculateAllRows() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return;

  for (let row = 2; row <= lastRow; row++) {
    calculateAndFillRow(sheet, row);
  }

  Logger.log(`全行再計算完了: ${lastRow - 1}行処理`);
}
