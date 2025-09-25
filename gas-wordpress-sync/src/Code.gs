/**
 * WordPress-Google Sheets 助成金投稿完全連携システム
 * スプレッドシートの変更をリアルタイムでWordPressに反映
 */

// 設定定数
const CONFIG = {
  SHEET_NAME: 'grant_import',
  WP_SITE_URL: PropertiesService.getScriptProperties().getProperty('WP_SITE_URL') || 'https://joseikin-insight.com',
  WP_USERNAME: PropertiesService.getScriptProperties().getProperty('WP_USERNAME') || 'keishiadmin',
  WP_APP_PASSWORD: PropertiesService.getScriptProperties().getProperty('WP_APP_PASSWORD') || '',
  LAST_SYNC_PROPERTY: 'LAST_SYNC_TIMESTAMP',
  POST_ID_COLUMN: 'A',
  STATUS_COLUMN: 'B',
  TITLE_COLUMN: 'C',
  CONTENT_COLUMN: 'D',
  EXCERPT_COLUMN: 'E',
  CATEGORIES_COLUMN: 'F',
  TAGS_COLUMN: 'G',
  FEATURED_IMAGE_COLUMN: 'H',
  CUSTOM_FIELDS_START_COLUMN: 'I'
};

/**
 * スプレッドシートの初期設定とヘッダー作成
 */
function setupSpreadsheet() {
  const sheet = getOrCreateSheet();
  
  // ヘッダー行を設定
  const headers = [
    'WP投稿ID',      // A列
    'ステータス',     // B列
    'タイトル',       // C列
    'コンテンツ',     // D列
    '抜粋',          // E列
    'カテゴリ',       // F列
    'タグ',          // G列
    'アイキャッチ画像', // H列
    '助成金名',       // I列
    '実施機関',       // J列
    '金額',          // K列
    '締切日',        // L列
    'URL',           // M列
    '対象',          // N列
    '申請条件',       // O列
    '備考'           // P列
  ];
  
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);
  
  // ヘッダー行のフォーマット
  headerRange.setBackground('#4285f4')
            .setFontColor('#ffffff')
            .setFontWeight('bold')
            .setHorizontalAlignment('center');
  
  // データ検証の設定
  setupDataValidation(sheet);
  
  Logger.log('スプレッドシートの初期設定が完了しました');
}

/**
 * データ検証ルールの設定
 */
function setupDataValidation(sheet) {
  const statusValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(['公開', '下書き', '削除予定'], true)
    .setAllowInvalid(false)
    .setHelpText('投稿のステータスを選択してください')
    .build();
  
  // ステータス列にデータ検証を適用（2行目以降）
  const statusRange = sheet.getRange(2, 2, 1000, 1);
  statusRange.setDataValidation(statusValidation);
}

/**
 * スプレッドシートを取得または作成
 */
function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }
  
  return sheet;
}

/**
 * スプレッドシートの変更を監視するトリガー
 */
function onEdit(e) {
  if (!e || !e.range) return;
  
  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== CONFIG.SHEET_NAME) return;
  
  const row = e.range.getRow();
  if (row <= 1) return; // ヘッダー行は除外
  
  const col = e.range.getColumn();
  
  // 編集された行のデータを取得
  const rowData = getRowData(sheet, row);
  
  // 変更内容に応じて処理を実行
  try {
    if (col === 2) { // ステータス列の変更
      handleStatusChange(rowData, row);
    } else if (col >= 3) { // コンテンツ関連の変更
      handleContentChange(rowData, row);
    }
  } catch (error) {
    Logger.log(`エラー（行${row}）: ${error.toString()}`);
    Browser.msgBox('エラー', `データの同期中にエラーが発生しました：${error.toString()}`, Browser.Buttons.OK);
  }
}

/**
 * 行データを取得
 */
function getRowData(sheet, row) {
  const range = sheet.getRange(row, 1, 1, 16);
  const values = range.getValues()[0];
  
  return {
    row: row,
    wpId: values[0] || '',
    status: values[1] || '',
    title: values[2] || '',
    content: values[3] || '',
    excerpt: values[4] || '',
    categories: values[5] || '',
    tags: values[6] || '',
    featuredImage: values[7] || '',
    grantName: values[8] || '',
    organization: values[9] || '',
    amount: values[10] || '',
    deadline: values[11] || '',
    url: values[12] || '',
    target: values[13] || '',
    conditions: values[14] || '',
    notes: values[15] || ''
  };
}

/**
 * ステータス変更の処理
 */
function handleStatusChange(rowData, row) {
  const sheet = getOrCreateSheet();
  
  switch (rowData.status) {
    case '公開':
      if (rowData.wpId) {
        // 既存投稿を公開
        publishPost(rowData.wpId);
        updateSheetStatus(sheet, row, '公開済み');
      } else {
        // 新規投稿作成して公開
        const newPostId = createNewPost(rowData, 'publish');
        if (newPostId) {
          sheet.getRange(row, 1).setValue(newPostId);
          updateSheetStatus(sheet, row, '公開済み');
        }
      }
      break;
      
    case '下書き':
      if (rowData.wpId) {
        // 既存投稿を下書きに変更
        updatePostStatus(rowData.wpId, 'draft');
        updateSheetStatus(sheet, row, '下書き保存済み');
      } else {
        // 新規下書き作成
        const newPostId = createNewPost(rowData, 'draft');
        if (newPostId) {
          sheet.getRange(row, 1).setValue(newPostId);
          updateSheetStatus(sheet, row, '下書き保存済み');
        }
      }
      break;
      
    case '削除予定':
      if (rowData.wpId) {
        // WordPress投稿を削除
        deletePost(rowData.wpId);
        // スプレッドシートの行も削除
        sheet.deleteRow(row);
      } else {
        // WP投稿IDがない場合は行のみ削除
        sheet.deleteRow(row);
      }
      break;
  }
}

/**
 * コンテンツ変更の処理
 */
function handleContentChange(rowData, row) {
  if (!rowData.wpId) {
    // 新規投稿の場合は何もしない（ステータス変更時に処理）
    return;
  }
  
  // 既存投稿の更新
  updatePost(rowData);
  
  const sheet = getOrCreateSheet();
  updateSheetStatus(sheet, row, `更新済み (${new Date().toLocaleString()})`);
}

/**
 * WordPressに新規投稿を作成
 */
function createNewPost(rowData, status = 'draft') {
  const postData = {
    title: rowData.title,
    content: generatePostContent(rowData),
    excerpt: rowData.excerpt,
    status: status,
    categories: parseCategories(rowData.categories),
    tags: parseTags(rowData.tags)
  };
  
  // カスタムフィールドを追加
  postData.meta = {
    grant_name: rowData.grantName,
    organization: rowData.organization,
    amount: rowData.amount,
    deadline: rowData.deadline,
    grant_url: rowData.url,
    target: rowData.target,
    conditions: rowData.conditions,
    notes: rowData.notes
  };
  
  const response = callWordPressAPI('posts', 'POST', postData);
  
  if (response && response.id) {
    Logger.log(`新規投稿作成成功: ID ${response.id}`);
    return response.id;
  } else {
    throw new Error('投稿の作成に失敗しました');
  }
}

/**
 * WordPressの投稿を更新
 */
function updatePost(rowData) {
  const postData = {
    title: rowData.title,
    content: generatePostContent(rowData),
    excerpt: rowData.excerpt,
    categories: parseCategories(rowData.categories),
    tags: parseTags(rowData.tags)
  };
  
  // カスタムフィールドを更新
  postData.meta = {
    grant_name: rowData.grantName,
    organization: rowData.organization,
    amount: rowData.amount,
    deadline: rowData.deadline,
    grant_url: rowData.url,
    target: rowData.target,
    conditions: rowData.conditions,
    notes: rowData.notes
  };
  
  const response = callWordPressAPI(`posts/${rowData.wpId}`, 'POST', postData);
  
  if (response && response.id) {
    Logger.log(`投稿更新成功: ID ${response.id}`);
    return true;
  } else {
    throw new Error('投稿の更新に失敗しました');
  }
}

/**
 * 投稿ステータスを変更
 */
function updatePostStatus(postId, status) {
  const postData = { status: status };
  const response = callWordPressAPI(`posts/${postId}`, 'POST', postData);
  
  if (response && response.id) {
    Logger.log(`投稿ステータス更新成功: ID ${postId} -> ${status}`);
    return true;
  } else {
    throw new Error('投稿ステータスの更新に失敗しました');
  }
}

/**
 * 投稿を公開
 */
function publishPost(postId) {
  return updatePostStatus(postId, 'publish');
}

/**
 * 投稿を削除
 */
function deletePost(postId) {
  const response = callWordPressAPI(`posts/${postId}`, 'DELETE');
  
  if (response) {
    Logger.log(`投稿削除成功: ID ${postId}`);
    return true;
  } else {
    throw new Error('投稿の削除に失敗しました');
  }
}

/**
 * 投稿コンテンツを生成
 */
function generatePostContent(rowData) {
  let content = rowData.content || '';
  
  // カスタムフィールドから自動生成される部分を追加
  const autoContent = `
<div class="grant-info">
  <h3>助成金詳細情報</h3>
  <table class="grant-details">
    <tr><th>助成金名</th><td>${rowData.grantName}</td></tr>
    <tr><th>実施機関</th><td>${rowData.organization}</td></tr>
    <tr><th>金額</th><td>${rowData.amount}</td></tr>
    <tr><th>締切日</th><td>${rowData.deadline}</td></tr>
    <tr><th>対象</th><td>${rowData.target}</td></tr>
    <tr><th>申請条件</th><td>${rowData.conditions}</td></tr>
    ${rowData.url ? `<tr><th>詳細URL</th><td><a href="${rowData.url}" target="_blank">${rowData.url}</a></td></tr>` : ''}
    ${rowData.notes ? `<tr><th>備考</th><td>${rowData.notes}</td></tr>` : ''}
  </table>
</div>
  `;
  
  // コンテンツがない場合は自動生成のみ、ある場合は結合
  return content ? content + autoContent : autoContent;
}

/**
 * カテゴリを解析
 */
function parseCategories(categoriesStr) {
  if (!categoriesStr) return [];
  
  // カンマ区切りで分割し、それぞれをトリム
  return categoriesStr.split(',').map(cat => cat.trim()).filter(cat => cat);
}

/**
 * タグを解析
 */
function parseTags(tagsStr) {
  if (!tagsStr) return [];
  
  // カンマ区切りで分割し、それぞれをトリム
  return tagsStr.split(',').map(tag => tag.trim()).filter(tag => tag);
}

/**
 * WordPress REST API呼び出し
 */
function callWordPressAPI(endpoint, method = 'GET', data = null) {
  const url = `${CONFIG.WP_SITE_URL}/wp-json/wp/v2/${endpoint}`;
  
  const headers = {
    'Authorization': 'Basic ' + Utilities.base64Encode(`${CONFIG.WP_USERNAME}:${CONFIG.WP_APP_PASSWORD}`),
    'Content-Type': 'application/json'
  };
  
  const options = {
    method: method,
    headers: headers
  };
  
  if (data && (method === 'POST' || method === 'PUT')) {
    options.payload = JSON.stringify(data);
  }
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseText = response.getContentText();
    
    if (response.getResponseCode() >= 200 && response.getResponseCode() < 300) {
      return responseText ? JSON.parse(responseText) : {};
    } else {
      throw new Error(`API Error: ${response.getResponseCode()} - ${responseText}`);
    }
  } catch (error) {
    Logger.log(`API呼び出しエラー: ${error.toString()}`);
    throw error;
  }
}

/**
 * スプレッドシートのステータスを更新
 */
function updateSheetStatus(sheet, row, status) {
  // ステータス列の隣に処理状況を表示するための列を追加（必要に応じて）
  const statusCell = sheet.getRange(row, 2);
  const currentTime = new Date().toLocaleString();
  statusCell.setNote(`最終更新: ${currentTime}\nステータス: ${status}`);
}

/**
 * WordPressからスプレッドシートに投稿をインポート
 */
function importFromWordPress() {
  const sheet = getOrCreateSheet();
  
  try {
    // WordPress投稿を取得
    const posts = callWordPressAPI('posts?per_page=100&status=any');
    
    if (!posts || posts.length === 0) {
      Browser.msgBox('インポート完了', '投稿が見つかりませんでした。', Browser.Buttons.OK);
      return;
    }
    
    let rowIndex = 2; // ヘッダー行の次から開始
    
    posts.forEach(post => {
      const rowData = [
        post.id,
        post.status === 'publish' ? '公開' : '下書き',
        post.title.rendered,
        post.content.rendered,
        post.excerpt.rendered,
        '', // カテゴリ（必要に応じて取得）
        '', // タグ（必要に応じて取得）
        '', // アイキャッチ画像
        post.meta.grant_name || '',
        post.meta.organization || '',
        post.meta.amount || '',
        post.meta.deadline || '',
        post.meta.grant_url || '',
        post.meta.target || '',
        post.meta.conditions || '',
        post.meta.notes || ''
      ];
      
      const range = sheet.getRange(rowIndex, 1, 1, rowData.length);
      range.setValues([rowData]);
      rowIndex++;
    });
    
    Browser.msgBox('インポート完了', `${posts.length}件の投稿をインポートしました。`, Browser.Buttons.OK);
    
  } catch (error) {
    Logger.log(`インポートエラー: ${error.toString()}`);
    Browser.msgBox('エラー', `インポート中にエラーが発生しました：${error.toString()}`, Browser.Buttons.OK);
  }
}

/**
 * 手動で全データを同期
 */
function syncAllData() {
  const sheet = getOrCreateSheet();
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  
  let syncCount = 0;
  let errorCount = 0;
  
  // ヘッダー行をスキップ
  for (let i = 1; i < values.length; i++) {
    try {
      const rowData = getRowData(sheet, i + 1);
      
      if (rowData.wpId) {
        // 既存投稿を更新
        updatePost(rowData);
      } else if (rowData.title) {
        // 新規投稿を作成
        const status = rowData.status === '公開' ? 'publish' : 'draft';
        const newPostId = createNewPost(rowData, status);
        if (newPostId) {
          sheet.getRange(i + 1, 1).setValue(newPostId);
        }
      }
      
      syncCount++;
      
    } catch (error) {
      Logger.log(`行${i + 1}の同期エラー: ${error.toString()}`);
      errorCount++;
    }
  }
  
  Browser.msgBox('同期完了', `同期完了: ${syncCount}件\nエラー: ${errorCount}件`, Browser.Buttons.OK);
}