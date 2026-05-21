/**
 * バドミントン練習記録トラッカー - 設定ファイル
 * Config.gs
 */

const CONFIG = {
  SPREADSHEET_ID: PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '',
  NOTIFY_EMAIL: PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL') || '',
  PLAYER_NAME: PropertiesService.getScriptProperties().getProperty('PLAYER_NAME') || 'プレイヤー',
  SHEET_NAME: '練習記録',
  SKILL_ITEMS: [
    { name: 'サーブ',         col: 4, weight: 1.0 },
    { name: 'フットワーク',   col: 5, weight: 1.2 },
    { name: 'スマッシュ',     col: 6, weight: 1.0 },
    { name: 'ドロップ',           col: 7, weight: 0.8 },
    { name: '戦術',           col: 8, weight: 1.5 },
  ],
  PRACTICE_SUGGESTIONS: {
    'サーブ':        ['サービス練習20本×3セット', 'フォーム確認（動画撃影推奖）'],
    'フットワーク':  ['シャドースイン10分', 'フットワークドリル（前後左右）'],
    'スマッシュ':    ['スマッシュ打ち込み30本', 'ジャンプスマッシュ練習'],
    'ドロップ':      ['ネット前ドロップ練習', 'ハイクリアからドロップへの展開練習'],
    '戦術':          ['ゲーム形式練習（ポイント制）', '相手を動かすパターン練習'],
  },
};
