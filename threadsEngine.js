
/**
 * 1. 初期設定：settingsシートからトークンを吸い上げて接続テスト
 */
function runInitialSetup() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();

  // settingsシートから平文トークンを吸い上げ→マスク
  secureSensitiveData();

  const token = props.getProperty('THREADS_ACCESS_TOKEN');
  if (!token) {
    ui.alert('エラー', 'settingsシートの THREADS_ACCESS_TOKEN に\nトークンを貼り付けてから実行してください。', ui.ButtonSet.OK);
    return;
  }

  // 長期トークンに交換
  const longToken = exchangeToLongLived(token);
  props.setProperty('THREADS_ACCESS_TOKEN', longToken);
  props.setProperty('TOKEN_OBTAINED_AT', String(Date.now()));

  // 接続テスト
  try {
    const testUrl = 'https://graph.threads.net/v1.0/me?fields=id,username&access_token=' + encodeURIComponent(longToken);
    const res = UrlFetchApp.fetch(testUrl, { muteHttpExceptions: true });
    const json = JSON.parse(res.getContentText());

    if (json.error) {
      ui.alert('接続エラー', 'トークンが無効です：\n' + json.error.message, ui.ButtonSet.OK);
      return;
    }

    ui.alert(
      '✅ 設定完了！',
      `接続成功！\n\nユーザー名：${json.username}\nユーザーID：${json.id}\n\n` +
      'メニューから「2. データ取得」を実行してください。\n' +
      'トークンは60日間有効で、期限前に自動更新されます。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('通信エラー', 'Threads APIへの接続に失敗しました：\n' + e.message, ui.ButtonSet.OK);
  }
}


/**
 * 日次定期実行用ラッパー
 */
function dailySync() {
  const refreshOk = refreshTokenIfNeeded();
  if (!refreshOk) {
    Logger.log('⚠️ トークンリフレッシュに失敗しましたが、同期を試みます。');
  }
  fetchPostsBatch();
  updateTimingAnalysis();

  // ★ 追加：週1回フォロワー属性を更新
  const today = new Date().getDay();
  if (today === 0) { // 日曜日のみ実行
    const token = getSettingValue('THREADS_ACCESS_TOKEN');
    const demographics = fetchAllFollowerDemographics(token);
    if (demographics) {
      updateFollowerDemographicsSheet(demographics);
    }
  }
}

/**
 * 実行環境に合わせてトーストを表示する
 */
function safeToast(message, title) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    ss.toast(message, title);
  } catch (e) {
    Logger.log(`Toast: ${message}`);
  }
}

/**
 * 定期実行トリガー設定
 */
function setupTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  const functionName = 'dailySync';

  const oldTriggerId = props.getProperty('DAILY_TRIGGER_ID');
  if (oldTriggerId) {
    ScriptApp.getProjectTriggers().forEach(t => {
      if (t.getUniqueId() === oldTriggerId) {
        ScriptApp.deleteTrigger(t);
      }
    });
  }

  const newTrigger = ScriptApp.newTrigger(functionName)
    .timeBased()
    .everyHours(4)
    .create();

  props.setProperty('DAILY_TRIGGER_ID', newTrigger.getUniqueId());
  ss.toast('⏰ 4時間おきに自動同期を設定しました', '完了', 5);
}

/**
 * ユーザー向け：バッチ取得の開始
 */
function startBatch() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  const userTimeZone = ss.getSpreadsheetTimeZone();
  const daysFrom = getSettingValue('DAYS_FROM');
  const daysTo = getSettingValue('DAYS_TO');
  
  if (!daysFrom || !daysTo) {
    ui.alert('【設定エラー】', 'settingsシートに DAYS_FROM と DAYS_TO を設定してください。\n\n例：\n  DAYS_FROM: 2024-01-01\n  DAYS_TO: 2026-02-12', ui.ButtonSet.OK);
    return;
  }

  try {
    const result = ui.alert(
      '全履歴を一括取得',
      `以下の期間の全投稿・リプライを取得します。\n\n期間: ${daysFrom} 〜 ${daysTo}\n\n※ 投稿数が多い場合、数回に分けて自動実行されます。\n※ 途中で中断しても続きから再開できます。\n\n開始しますか？`,
      ui.ButtonSet.YES_NO
    );
    if (result !== ui.Button.YES) return;
  } catch (e) {
    console.log('自動実行モードで開始します');
  }
 
  const currentDateStr = Utilities.formatDate(daysFrom, userTimeZone, 'yyyy-MM-dd');
  const endDateStr = Utilities.formatDate(daysTo, userTimeZone, 'yyyy-MM-dd');
  props.setProperty('BATCH_CURRENT_DATE', currentDateStr);
  props.setProperty('BATCH_END_DATE', endDateStr);

  safeToast('全履歴の取得を開始します...', '🚀 バッチ開始');
  fetchPostsBatch();
}

function fetchPostsBatch() {
  const props = PropertiesService.getScriptProperties();
  const token = getSettingValue('THREADS_ACCESS_TOKEN');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userTimeZone = ss.getSpreadsheetTimeZone();
  let message = "";

  if (!token) {
    safeToast("⚠️ トークンがありません。", "❌ エラー");
    return;
  }

  // 状態の復元
  let currentDateStr = props.getProperty('BATCH_CURRENT_DATE');
  let endDateStr = props.getProperty('BATCH_END_DATE');
  let lastPostId = props.getProperty('BATCH_LAST_POST_ID') || ""; // どこまで進んだか
  let totalFetched = parseInt(props.getProperty('BATCH_TOTAL_FETCHED') || '0');

  message = `📡 同期実行中: ${currentDateStr} 分のデータを取得中...`;
  Logger.log(message);
  showMessageOnSheet(message);

  if (!currentDateStr || !endDateStr) {
    // ...（初期日付設定ロジック：変更なし）...
    const now = new Date();
    const threeDaysAgo = new Date();
    threeDaysAgo.setDate(now.getDate() - 3);
    currentDateStr = Utilities.formatDate(threeDaysAgo, userTimeZone, 'yyyy-MM-dd');
    endDateStr = Utilities.formatDate(now, userTimeZone, 'yyyy-MM-dd');
    props.setProperty('BATCH_CURRENT_DATE', currentDateStr);
    props.setProperty('BATCH_END_DATE', endDateStr);
  }

  const startTime = Date.now();
  const TIME_LIMIT = 4.5 * 60 * 1000; // 4分30秒で次へバトンタッチ

  while (new Date(currentDateStr) <= new Date(endDateStr)) {
    const sinceDate = new Date(currentDateStr);
    const untilDate = new Date(currentDateStr);
    untilDate.setDate(untilDate.getDate() + 1);
    
    const sinceTsMs = Math.min(sinceDate.getTime(), Date.now());
    const untilTsMs = Math.min(untilDate.getTime(), Date.now());

    // その日の投稿一覧を取得
    const posts = fetchPostsDirect(token, Math.floor(sinceTsMs/1000), Math.floor(untilTsMs/1000));

    if (posts.length > 0) {
      // ⚠️ その日の初回実行（lastPostIdが空）の時だけ既存データを消す
      if (!lastPostId) {
        deleteExistingData('posts', 2, sinceTsMs, untilTsMs, null);

      }

      // 投稿を1つずつ処理（中断できるように for...of に変更）
      for (const post of posts) {
        // 中断判定：時間を過ぎていたら状態を保存して終了
        if (Date.now() - startTime > TIME_LIMIT) {
          props.setProperty('BATCH_CURRENT_DATE', currentDateStr);
          props.setProperty('BATCH_LAST_POST_ID', lastPostId);
          props.setProperty('BATCH_TOTAL_FETCHED', String(totalFetched));
          message = `⏸ 中断：${currentDateStr}の途中まで完了。1分後に再開します。`;
          showMessageOnSheet(message);
          scheduleBatchRetry(1);
          return; 
        }

        // 💡 再開ロジック：既に処理済みのポストならスキップ
        if (lastPostId && !isPostAfter(post.id, lastPostId, posts)) {
          continue;
        }

        // 1. 投稿本体を保存
        updatePostsSheet([post]);
        
        // 2. リプライを取得して保存（ここが重い！）
        const replies = fetchRepliesDirect(post.id, token);
        if (replies.length > 0) {
          updateRepliesSheet(replies);
        }

        // 進捗を更新
        lastPostId = post.id;
        totalFetched++;
        Logger.log(`✅ 処理完了: PostID ${post.id}`);
        Utilities.sleep(200);
      }
    }

    // アカウントインサイト取得
    const accountInsights = fetchAccountInsightsDirect(token, userTimeZone);
    if (accountInsights) {
      updateAccountInsightsSheet(accountInsights);
    }

    // その日が全部終わったら進捗をリセットして次の日へ
    lastPostId = ""; 
    props.deleteProperty('BATCH_LAST_POST_ID');
    currentDateStr = _nextDateStr(currentDateStr);
    props.setProperty('BATCH_CURRENT_DATE', currentDateStr);
    props.setProperty('BATCH_TOTAL_FETCHED', String(totalFetched));
  }

  // ========== 全期間完了（後処理は変更なし） ==========
  resetBatch();

  props.deleteProperty('BATCH_CURRENT_DATE');
  props.deleteProperty('BATCH_END_DATE');
  props.deleteProperty('BATCH_TOTAL_FETCHED');
  cleanUpBatchTriggers();
  updateTimingAnalysis();

  message = `✅ 全件同期完了！ 合計 ${totalFetched}件`;
  Logger.log(message);
  safeToast(message, '✅ 完了');
  showMessageOnSheet(message);
}

/**
 * ヘルパー：現在のポストが前回処理したポストより後にあるか判定
 */
function isPostAfter(currentId, lastId, allPosts) {
  const lastIndex = allPosts.findIndex(p => p.id === lastId);
  const currentIndex = allPosts.findIndex(p => p.id === currentId);
  return currentIndex > lastIndex;
}

// ============================================================
//  バッチ制御関数
// ============================================================

/**
 * YYYY-MM-DD の日付文字列を1日進める
 */
function _nextDateStr(dateStr) {
  const d = new Date(dateStr + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + 1);
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, '0');
  const day = String(d.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

/**
 * バッチを完全にリセット
 */
function resetBatch() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('BATCH_CURRENT_DATE');
  props.deleteProperty('BATCH_END_DATE');
  props.deleteProperty('BATCH_TOTAL_FETCHED');
  cleanUpBatchTriggers();
  Logger.log('バッチをリセットしました。');
  safeToast('バッチをリセットしました。', '🔄 リセット完了');
}

/**
 * 指定分後にバッチを再実行するトリガーを作成
 */
function scheduleBatchRetry(minutes) {
  cleanUpBatchTriggers();
  ScriptApp.newTrigger('fetchPostsBatch')
    .timeBased()
    .after(minutes * 60 * 1000)
    .create();
}

function cleanUpBatchTriggers() {
  const dailyTriggerId = PropertiesService.getScriptProperties().getProperty('DAILY_TRIGGER_ID');
  
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'fetchPostsBatch') {
      if (dailyTriggerId && trigger.getUniqueId() === dailyTriggerId) {
        return;
      }
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

function removeTrigger() {
  const props = PropertiesService.getScriptProperties();
  const oldTriggerId = props.getProperty('DAILY_TRIGGER_ID');
  if (oldTriggerId) {
    ScriptApp.getProjectTriggers().forEach(t => {
      if (t.getUniqueId() === oldTriggerId) {
        ScriptApp.deleteTrigger(t);
      }
    });
    props.deleteProperty('DAILY_TRIGGER_ID');
  }
  safeToast('自動取得を停止しました。', '⏹ 停止');
}
