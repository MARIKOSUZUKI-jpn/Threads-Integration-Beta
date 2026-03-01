
/**
 * 認証情報取得ラッパー
 */
function getAppCredentials() {
  const clientId = getSettingValue('CLIENT_ID');
  const clientSecret = getSettingValue('CLIENT_SECRET');
  return (clientId && clientSecret) ? { clientId, clientSecret } : null;
}

/**
 * 設定値を取得
 */
function getSettingValue(key) {
  // 1. ScriptPropertiesを見る
  const props = PropertiesService.getScriptProperties();
  const val = props.getProperty(key);
  if (val) return val;

  // 2. シートを見る（マスクされてない場合のみ）
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('settings');
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  for (let row of data) {
    if (row[0] === key) {
      if (row[1] === '******') return null;
      return row[1];
    }
  }
  return null;
}

/**
 * シート上の平文データを吸い上げて隠蔽する
 */
function secureSensitiveData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('settings');
  if (!sheet) return;

  const data = sheet.getDataRange().getValues();
  const props = PropertiesService.getScriptProperties();
  const targetKeys = ['CLIENT_ID', 'CLIENT_SECRET', 'THREADS_ACCESS_TOKEN'];
  let updated = false;

  for (let i = 0; i < data.length; i++) {
    const key = data[i][0].toString().trim();
    const value = data[i][1].toString().trim();

    if (targetKeys.includes(key) && value !== "" && value !== "******") {
      props.setProperty(key, value);
      sheet.getRange(i + 1, 2).setValue("******");
      sheet.getRange(i + 1, 3).setValue("✅ 安全に保存済");
      updated = true;
    }
  }
  return updated;
}

/**
 * トークンをScriptPropertiesに保存
 */
function saveTokenToSheet(token) {
  const props = PropertiesService.getScriptProperties();
  
  props.setProperty('THREADS_ACCESS_TOKEN', token);
  props.setProperty('TOKEN_OBTAINED_AT', String(Date.now()));

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('settings');
  if (!sheet) sheet = ss.insertSheet('settings');

  const data = sheet.getDataRange().getValues();
  let found = false;
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === 'THREADS_ACCESS_TOKEN') {
      sheet.getRange(i + 1, 2).setValue('******');
      sheet.getRange(i + 1, 3).setValue('✅ 更新済み (' + new Date().toLocaleDateString() + ')');
      found = true;
      break;
    }
  }
  if (!found) {
    sheet.appendRow(['THREADS_ACCESS_TOKEN', '******', '✅ 更新済み']);
  }
}

/**
 * トークンの有効期限が近ければリフレッシュする
 */
function refreshTokenIfNeeded() {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('THREADS_ACCESS_TOKEN');
  const obtainedAt = parseInt(props.getProperty('TOKEN_OBTAINED_AT') || '0');

  if (!token) {
    Logger.log('⚠️ トークンがありません。先に認証してください。');
    return false;
  }

  if (!obtainedAt) {
    Logger.log('⚠️ TOKEN_OBTAINED_AT が未設定。リフレッシュを試みます。');
    return executeRefresh(token);
  }

  const age = Date.now() - obtainedAt;
  const SIXTY_DAYS = 60 * 24 * 60 * 60 * 1000;
  const SEVEN_DAYS = 7 * 24 * 60 * 60 * 1000;
  const remaining = SIXTY_DAYS - age;

  if (remaining > SEVEN_DAYS) {
    Logger.log('✅ トークン有効（残り約' + Math.round(remaining / 86400000) + '日）。リフレッシュ不要。');
    return true;
  }

  Logger.log('⚠️ トークンの残り' + Math.round(remaining / 86400000) + '日。リフレッシュ実行...');
  return executeRefresh(token);
}

/**
 * Threads APIでトークンをリフレッシュ
 */
function executeRefresh(token) {
  const url = 'https://graph.threads.net/refresh_access_token'
    + '?grant_type=th_refresh_token'
    + '&access_token=' + encodeURIComponent(token);

  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const result = JSON.parse(res.getContentText());

    if (result.error) {
      Logger.log('❌ リフレッシュエラー: ' + JSON.stringify(result.error));
      return false;
    }

    if (result.access_token) {
      // saveTokenToSheet(result.access_token);

      const props = PropertiesService.getScriptProperties();
      props.setProperty('THREADS_ACCESS_TOKEN', result.access_token);
      props.setProperty('TOKEN_OBTAINED_AT', String(Date.now()));

      Logger.log('✅ トークンリフレッシュ成功');
      return true;
    }

    Logger.log('❌ リフレッシュ: access_tokenが返されませんでした');
    return false;

  } catch (e) {
    Logger.log('❌ リフレッシュ通信エラー: ' + e.message);
    return false;
  }
}

/**
 * 短期トークンを長期トークンに交換（入力が短期の場合）
 */
function exchangeToLongLived(token) {
  // すでに長期トークンの場合はそのまま返す（エラーにならない）
  const url = 'https://graph.threads.net/access_token'
    + '?grant_type=th_exchange_token'
    + '&client_secret='  // クライアントシークレットなしでも長期トークンはそのまま返る
    + '&access_token=' + encodeURIComponent(token);
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const result = JSON.parse(res.getContentText());
    return result.access_token || token;
  } catch (e) {
    Logger.log('Token exchange skipped: ' + e.message);
    return token;
  }
}