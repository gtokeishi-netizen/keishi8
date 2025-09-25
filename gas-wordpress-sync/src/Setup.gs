/**
 * セットアップと設定用ユーティリティ
 * 初期設定、トリガー設定、プロパティ設定を行う
 */

/**
 * 初回セットアップを実行
 * この関数を最初に1回実行してください
 */
function initialSetup() {
  try {
    // スプレッドシートの初期設定
    setupSpreadsheet();
    
    // トリガーの設定
    setupTriggers();
    
    // メニューの追加
    setupCustomMenu();
    
    Browser.msgBox('セットアップ完了', 
      '初期設定が完了しました。\n' +
      '次に以下の手順でWordPress接続情報を設定してください：\n\n' +
      '1. メニュー「拡張機能」→「Apps Script」\n' +
      '2. 歯車アイコン（プロジェクト設定）をクリック\n' +
      '3. 「スクリプトプロパティ」セクションで以下を追加：\n' +
      '   - WP_SITE_URL: WordPressサイトのURL\n' +
      '   - WP_USERNAME: WordPressユーザー名\n' +
      '   - WP_APP_PASSWORD: WordPressアプリパスワード', 
      Browser.Buttons.OK);
      
  } catch (error) {
    Logger.log(`セットアップエラー: ${error.toString()}`);
    Browser.msgBox('エラー', `セットアップ中にエラーが発生しました：${error.toString()}`, Browser.Buttons.OK);
  }
}

/**
 * トリガーの設定
 */
function setupTriggers() {
  // 既存のトリガーを削除
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'onEdit' || 
        trigger.getHandlerFunction() === 'onOpen') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  // 編集トリガーを設定
  ScriptApp.newTrigger('onEdit')
    .onEdit()
    .create();
  
  // スプレッドシート開始時のトリガーを設定
  ScriptApp.newTrigger('onOpen')
    .onOpen()
    .create();
  
  Logger.log('トリガーの設定が完了しました');
}

/**
 * カスタムメニューの設定
 */
function setupCustomMenu() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('WordPress連携')
    .addItem('🔄 WordPressから投稿をインポート', 'importFromWordPress')
    .addItem('🔄 すべてのデータを同期', 'syncAllData')
    .addSeparator()
    .addItem('⚙️ 接続テスト', 'testConnection')
    .addItem('⚙️ スプレッドシートを初期化', 'resetSpreadsheet')
    .addSeparator()
    .addItem('📋 サンプルデータを追加', 'addSampleData')
    .addToUi();
}

/**
 * スプレッドシート開始時の処理
 */
function onOpen() {
  setupCustomMenu();
}

/**
 * WordPress接続テスト
 */
function testConnection() {
  try {
    // WordPress APIに接続テスト
    const response = callWordPressAPI('posts?per_page=1');
    
    if (response) {
      Browser.msgBox('接続成功', 'WordPressへの接続に成功しました！', Browser.Buttons.OK);
    } else {
      Browser.msgBox('接続エラー', 'WordPressへの接続に失敗しました。設定を確認してください。', Browser.Buttons.OK);
    }
  } catch (error) {
    Browser.msgBox('接続エラー', 
      `WordPressへの接続に失敗しました：\n${error.toString()}\n\n` +
      '以下を確認してください：\n' +
      '1. WordPressサイトのURLが正しいか\n' +
      '2. ユーザー名が正しいか\n' +
      '3. アプリパスワードが正しく設定されているか\n' +
      '4. WordPressでREST APIが有効になっているか', 
      Browser.Buttons.OK);
  }
}

/**
 * スプレッドシートをリセット
 */
function resetSpreadsheet() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.alert('確認', 
    'スプレッドシートの内容をすべて削除して初期状態に戻しますか？\n' +
    'この操作は元に戻せません。',
    ui.ButtonSet.YES_NO);
  
  if (result === ui.Button.YES) {
    const sheet = getOrCreateSheet();
    sheet.clear();
    setupSpreadsheet();
    Browser.msgBox('リセット完了', 'スプレッドシートが初期状態にリセットされました。', Browser.Buttons.OK);
  }
}

/**
 * サンプルデータを追加
 */
function addSampleData() {
  const sheet = getOrCreateSheet();
  
  const sampleData = [
    [
      '', // WP投稿ID（空白）
      '下書き', // ステータス
      '令和6年度 中小企業デジタル化支援事業', // タイトル
      'DX推進による中小企業の競争力向上を支援する助成金です。', // コンテンツ
      'デジタル化による中小企業支援', // 抜粋
      '中小企業支援,DX', // カテゴリ
      '助成金,補助金,デジタル化', // タグ
      '', // アイキャッチ画像
      '中小企業デジタル化支援事業', // 助成金名
      '経済産業省', // 実施機関
      '最大500万円', // 金額
      '2024年12月31日', // 締切日
      'https://example.com/grant1', // URL
      '中小企業', // 対象
      '従業員数100名以下', // 申請条件
      'デジタル化計画書の提出が必要' // 備考
    ],
    [
      '',
      '下書き',
      'スタートアップ企業向け研究開発支援',
      '革新的な技術開発を行うスタートアップ企業を支援します。',
      'スタートアップ向け研究開発助成',
      'スタートアップ,研究開発',
      '助成金,研究開発,イノベーション',
      '',
      'スタートアップ研究開発支援事業',
      '科学技術振興機構',
      '最大1000万円',
      '2024年11月30日',
      'https://example.com/grant2',
      'スタートアップ企業',
      '設立5年以内',
      '事業計画書と技術資料が必要'
    ]
  ];
  
  const startRow = sheet.getLastRow() + 1;
  const range = sheet.getRange(startRow, 1, sampleData.length, sampleData[0].length);
  range.setValues(sampleData);
  
  Browser.msgBox('サンプルデータ追加', `${sampleData.length}件のサンプルデータを追加しました。`, Browser.Buttons.OK);
}

/**
 * プロパティの設定（手動で設定値をセット）
 */
function setProperties() {
  const properties = PropertiesService.getScriptProperties();
  
  // 設定値を入力（実際の値に変更してください）
  properties.setProperties({
    'WP_SITE_URL': 'https://joseikin-insight.com',
    'WP_USERNAME': 'keishiadmin',
    'WP_APP_PASSWORD': 'your-app-password-here' // 実際のアプリパスワードに変更
  });
  
  Logger.log('プロパティの設定が完了しました');
  Browser.msgBox('設定完了', 'WordPress接続情報が設定されました。', Browser.Buttons.OK);
}

/**
 * 現在のプロパティ設定を確認
 */
function checkProperties() {
  const properties = PropertiesService.getScriptProperties();
  const allProperties = properties.getProperties();
  
  const siteUrl = allProperties['WP_SITE_URL'] || '未設定';
  const username = allProperties['WP_USERNAME'] || '未設定';
  const password = allProperties['WP_APP_PASSWORD'] ? '設定済み' : '未設定';
  
  const message = `現在の設定：\n\n` +
    `WordPressサイトURL: ${siteUrl}\n` +
    `ユーザー名: ${username}\n` +
    `アプリパスワード: ${password}`;
  
  Browser.msgBox('設定確認', message, Browser.Buttons.OK);
}

/**
 * WordPressアプリパスワードの作成手順を表示
 */
function showAppPasswordInstructions() {
  const message = `WordPressアプリパスワードの作成手順：\n\n` +
    `1. WordPressの管理画面にログイン\n` +
    `2. 「ユーザー」→「プロフィール」に移動\n` +
    `3. 「アプリケーションパスワード」セクションを見つける\n` +
    `4. 新しいアプリケーション名（例：Google Sheets連携）を入力\n` +
    `5. 「新しいアプリケーションパスワードを追加」をクリック\n` +
    `6. 生成されたパスワードをコピー\n` +
    `7. Apps Scriptの「プロジェクト設定」でWP_APP_PASSWORDに設定\n\n` +
    `注意：生成されたパスワードは再表示されないため、必ず保存してください。`;
  
  Browser.msgBox('アプリパスワード作成手順', message, Browser.Buttons.OK);
}

/**
 * トラブルシューティング用の診断情報を取得
 */
function getDiagnosticInfo() {
  const properties = PropertiesService.getScriptProperties();
  const allProperties = properties.getProperties();
  
  let diagnostics = '=== 診断情報 ===\n\n';
  
  // 設定情報
  diagnostics += '【設定情報】\n';
  diagnostics += `サイトURL: ${allProperties['WP_SITE_URL'] || '未設定'}\n`;
  diagnostics += `ユーザー名: ${allProperties['WP_USERNAME'] || '未設定'}\n`;
  diagnostics += `アプリパスワード: ${allProperties['WP_APP_PASSWORD'] ? '設定済み' : '未設定'}\n\n`;
  
  // スプレッドシート情報
  diagnostics += '【スプレッドシート情報】\n';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  diagnostics += `スプレッドシートID: ${ss.getId()}\n`;
  diagnostics += `スプレッドシート名: ${ss.getName()}\n`;
  
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (sheet) {
    diagnostics += `シート名: ${sheet.getName()}\n`;
    diagnostics += `データ行数: ${sheet.getLastRow()}\n`;
    diagnostics += `データ列数: ${sheet.getLastColumn()}\n`;
  } else {
    diagnostics += `シート「${CONFIG.SHEET_NAME}」が見つかりません\n`;
  }
  
  // トリガー情報
  diagnostics += '\n【トリガー情報】\n';
  const triggers = ScriptApp.getProjectTriggers();
  diagnostics += `設定されているトリガー数: ${triggers.length}\n`;
  triggers.forEach((trigger, index) => {
    diagnostics += `${index + 1}. ${trigger.getHandlerFunction()} (${trigger.getEventType()})\n`;
  });
  
  Logger.log(diagnostics);
  Browser.msgBox('診断情報', 'コンソールログに診断情報を出力しました。\n「表示」→「ログ」で確認できます。', Browser.Buttons.OK);
}