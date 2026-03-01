/**
 * データ重複を避けるために、既存データ削除
 */

function deleteExistingData(sheetName, timestampColIndex, sinceTs, untilTs, postId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    
    
    if (!sheet || sheet.getLastRow() <= 1) return;

    const data = sheet.getDataRange().getValues();
    const rowsToDelete = [];

    for (let i = 1; i < data.length; i++) {
      const cellValue = data[i][timestampColIndex - 1]; // 指定された列の値を取得
      if (!cellValue) continue;

      let shouldDelete = false;

      if (postId) {
        // --- ID一致で判定 ---
        if (String(cellValue) === String(postId)) {
          shouldDelete = true;
        }
      } else if (sinceTs && untilTs) {
        // --- 期間で判定 ---
        const ts = new Date(cellValue).getTime();
        if (ts >= sinceTs && ts <= untilTs) {
          shouldDelete = true;
        }
      }

      if (shouldDelete) {
        rowsToDelete.push(i + 1);
      }
    }

    // 下から削除（お約束）
    for (let i = rowsToDelete.length - 1; i >= 0; i--) {
      sheet.deleteRow(rowsToDelete[i]);
    }

    if (rowsToDelete.length > 0) {
      Logger.log(`${sheetName}: ${rowsToDelete.length}行削除しました。ターゲット列:${timestampColIndex}`);
    }
  } catch (e) {
    Logger.log(`❌ deleteExistingData エラー (${sheetName}): ${e.message}`);
    throw e;
  }
}

/**
 * 投稿データをシートに書き込む
 */
function updatePostsSheet(posts) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const header = ['ID', '投稿日時', '投稿内容', '閲覧数', 'いいね数', '返信数', 'リポスト数', '引用数', 'URL', '引用元ID', '引用元内容', 'エンゲージメント率'];


    let sheet = ss.getSheetByName('posts');
    if (!sheet) {
      sheet = ss.insertSheet('posts');
    }
    const lastRow = getActualLastRow(sheet);

    if (lastRow === 0 || sheet.getRange(1, 1).getValue() === "") {
      sheet.getRange(1, 1, 1, header.length).setValues([header]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
    }

    if (!posts || posts.length === 0) return;

    const rows = posts.map(p => {
      const views = p.views || 0;
      const likes = p.likes || 0;
      const replies = p.replies || 0;
      const reposts = p.reposts || 0;
      const quotes = p.quotes || 0;
      const engagementRate = views > 0 
        ? Math.round(((likes + replies + reposts + quotes) / views) * 10000) / 100 
        : 0;

      return [
        p.id, 
        p.timestamp, 
        p.text, 
        views, 
        likes, 
        replies, 
        reposts, 
        quotes, 
        p.permalink,
        p.quoted_id,
        p.quoted_text,
        engagementRate
      ];
    });

    sheet.getRange(lastRow + 1, 1, rows.length, rows[0].length).setValues(rows);
    Logger.log(`✅ posts: ${rows.length}件書き込み完了`);
  } catch (e) {
    Logger.log(`❌ updatePostsSheet エラー: ${e.message}`);
    throw e;
  }
}

/**
 * リプライデータをシートに書き込む
 */
function updateRepliesSheet(replies) {
  try {
    if (!replies || replies.length === 0) return;
    const header = ['ID', '投稿ID', 'オリジナル投稿ID', '返信内容', 'ユーザー名', '投稿日時', 'URL'];

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('replies');
    if (!sheet) {
      sheet = ss.insertSheet('replies');
    }

    if (sheet.getRange(1, 1).getValue() === "") {
      sheet.getRange(1, 1, 1, header.length).setValues([header]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
    }
    
    const rows = replies.map(r => [
      r.id,
      r.postId,
      r.originalPostId,
      r.text,
      r.username,
      r.timestamp,
      r.permalink
    ]);

    const lastRow = getActualLastRow(sheet);
    sheet.getRange(lastRow + 1, 1, rows.length, rows[0].length).setValues(rows);


    Logger.log(`✅ replies: ${rows.length}件書き込み完了`);
  } catch (e) {
    Logger.log(`❌ updateRepliesSheet エラー: ${e.message}`);
    throw e;
  }
}

/**
 * アカウントインサイトをシートに書き込む
 */
function updateAccountInsightsSheet(insightData) {
  try {
    if (!insightData) return;
    const header = ['日時', '閲覧数', 'いいね数', '返信数', 'リポスト数', '引用数', 'リンククリック数', 'フォロワー総数','フォロワー増減'];
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('insights');
    if (!sheet) {
      sheet = ss.insertSheet('insights');
    }

    if (sheet.getRange(1, 1).getValue() === "") {
      sheet.getRange(1, 1, 1, header.length).setValues([header]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
    }

    const lastRow = getActualLastRow(sheet);
    let followerDiff = 0;
    let targetRow = lastRow + 1;
    
    if (lastRow > 1) {
      const dates = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
      const idx = dates.indexOf(insightData.date);
      if (idx !== -1) {
        targetRow = idx + 2;
      }
    }

    if (targetRow > 2) {
      const prevFollowers = sheet.getRange(targetRow - 1, 8).getValue();
      followerDiff = insightData.followers_count - prevFollowers;
    }

    const rowData = [
      insightData.date,
      insightData.views,
      insightData.likes,
      insightData.replies,
      insightData.reposts,
      insightData.quotes,
      insightData.clicks,
      insightData.followers_count,
      followerDiff
    ];

    if (targetRow <= lastRow) {
      sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }
    Logger.log(`✅ insights: ${insightData.date}分を書き込み完了`);
  } catch (e) {
    Logger.log(`❌ updateAccountInsightsSheet エラー: ${e.message}`);
    throw e;
  }
}


/**
 * 時間帯・曜日分析シートを生成・更新
 * postsシートのデータを元に、投稿時間帯と曜日ごとのパフォーマンスを集計
 */
function updateTimingAnalysis() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const postsSheet = ss.getSheetByName('posts');
    
    if (!postsSheet || postsSheet.getLastRow() <= 1) {
      Logger.log('⚠️ postsシートにデータがありません');
      return;
    }

    // ---- TimingRawシート（投稿ごとの時間帯・曜日データ） ----
    const rawHeader = ['投稿ID', '投稿日時', '時間帯', '曜日', '閲覧数', 'エンゲージメント数', 'エンゲージメント率', '投稿内容'];
    let rawSheet = ss.getSheetByName('TimingAnalysis');
    if (!rawSheet) {
      rawSheet = ss.insertSheet('TimingAnalysis');
    }

    // ヘッダー設定
    if (rawSheet.getLastRow() === 0 || rawSheet.getRange(1, 1).getValue() === "") {
      rawSheet.getRange(1, 1, 1, rawHeader.length).setValues([rawHeader]);
      rawSheet.setFrozenRows(1);
      rawSheet.getRange(1, 1, 1, rawHeader.length).setFontWeight('bold');
    }

    // postsシートからデータ取得
    const postsData = postsSheet.getRange(2, 1, postsSheet.getLastRow() - 1, 12).getValues();
    const days = ['日', '月', '火', '水', '木', '金', '土'];

    const rawRows = postsData.map(row => {
      const postDate = new Date(row[1]);
      const hour = postDate.getHours();
      const dayOfWeek = days[postDate.getDay()];
      const timeSlot = getTimeSlot(hour);
      const views = row[3] || 0;
      const likes = row[4] || 0;
      const replies = row[5] || 0;
      const reposts = row[6] || 0;
      const quotes = row[7] || 0;
      const engagement = likes + replies + reposts + quotes;
      const engagementRate = row[11] || 0;
      const content = row[2] ? String(row[2]).substring(0, 50) : '';

      return [row[0], row[1], timeSlot, dayOfWeek, views, engagement, engagementRate, content];
    });

    // 既存データをクリアして書き込み
    const lastRawRow = rawSheet.getLastRow();
    if (lastRawRow > 1) {
      rawSheet.getRange(2, 1, lastRawRow - 1, rawHeader.length).clearContent();
    }
    if (rawRows.length > 0) {
      rawSheet.getRange(2, 1, rawRows.length, rawHeader.length).setValues(rawRows);
    }

    // ---- TimingSummaryシート（時間帯×曜日の集計） ----
    const summaryHeader = ['時間帯', '曜日', '投稿数', '平均閲覧数', '平均エンゲージメント率'];
    let summarySheet = ss.getSheetByName('TimingSummary');
    if (!summarySheet) {
      summarySheet = ss.insertSheet('TimingSummary');
    }

    if (summarySheet.getLastRow() === 0 || summarySheet.getRange(1, 1).getValue() === "") {
      summarySheet.getRange(1, 1, 1, summaryHeader.length).setValues([summaryHeader]);
      summarySheet.setFrozenRows(1);
      summarySheet.getRange(1, 1, 1, summaryHeader.length).setFontWeight('bold');
    }

    // 時間帯×曜日で集計
    const buckets = {};
    rawRows.forEach(row => {
      const key = `${row[2]}|${row[3]}`;
      if (!buckets[key]) {
        buckets[key] = { timeSlot: row[2], day: row[3], count: 0, totalViews: 0, totalRate: 0 };
      }
      buckets[key].count++;
      buckets[key].totalViews += row[4];
      buckets[key].totalRate += row[6];
    });

    const timeSlotOrder = ['朝(6-12時)', '昼(12-18時)', '夕(18-24時)', '夜(0-6時)'];
    const dayOrder = ['月', '火', '水', '木', '金', '土', '日'];

    const summaryRows = Object.values(buckets)
      .map(b => [
        b.timeSlot,
        b.day,
        b.count,
        b.count > 0 ? Math.round(b.totalViews / b.count) : 0,
        b.count > 0 ? Math.round((b.totalRate / b.count) * 100) / 100 : 0
      ])
      .sort((a, b) => {
        const timeDiff = timeSlotOrder.indexOf(a[0]) - timeSlotOrder.indexOf(b[0]);
        return timeDiff !== 0 ? timeDiff : dayOrder.indexOf(a[1]) - dayOrder.indexOf(b[1]);
      });

    const lastSummaryRow = summarySheet.getLastRow();
    if (lastSummaryRow > 1) {
      summarySheet.getRange(2, 1, lastSummaryRow - 1, summaryHeader.length).clearContent();
    }
    if (summaryRows.length > 0) {
      summarySheet.getRange(2, 1, summaryRows.length, summaryHeader.length).setValues(summaryRows);
    }

    Logger.log(`✅ TimingAnalysis: ${rawRows.length}件, TimingSummary: ${summaryRows.length}件`);
  } catch (e) {
    Logger.log(`❌ updateTimingAnalysis エラー: ${e.message}`);
  }
}


/**
 * フォロワー属性データをシートに書き込む
 */
function updateFollowerDemographicsSheet(demographics) {
  try {
    if (!demographics) return;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('follower_demographics');
    if (!sheet) {
      sheet = ss.insertSheet('follower_demographics');
    }

    // シートをクリア
    sheet.clear();

    const allRows = []; // ★ 全データを配列に格納
    const getTotal = (results) => results.reduce((sum, item) => sum + item.value, 0);

    // 国別データ
    if (demographics.country) {

      const results = demographics.country[0].results;
      const total = getTotal(results);

      allRows.push(['【国別分布】', '', '']);
      allRows.push(['国', '人数', '割合(%)']);
      
      demographics.country[0].results.forEach(item => {
        allRows.push([
          item.dimension_values[0],
          item.value,
          (item.value / total * 100).toFixed(2)
        ]);
      });
      
      allRows.push(['', '', '']); // 空行
    }

    // 都市別データ
    if (demographics.city) {
      const results = demographics.city[0].results;
      const total = getTotal(results);

      allRows.push(['【都市別分布】', '', '']);
      allRows.push(['都市', '人数', '割合(%)']);
      
      results.forEach(item => {
        allRows.push([
          item.dimension_values[0], 
          item.value,
          (item.value / total * 100).toFixed(2)
        ]);
      });
      
      allRows.push(['', '', '']);
    }

    // 年齢層データ
    if (demographics.age) {
      allRows.push(['【年齢層分布】', '', '']);
      allRows.push(['年齢層', '人数', '割合(%)']);

      const results = demographics.age[0].results;
      const total = getTotal(results);

      results.forEach(item => {
        allRows.push([
          item.dimension_values[0], 
          item.value,
          (item.value / total * 100).toFixed(2)
        ]);
      });
      
      allRows.push(['', '', '']);
    }

    // 性別データ
    if (demographics.gender) {
      allRows.push(['【性別分布】', '', '']);
      allRows.push(['性別', '人数', '割合(%)']);
      const results = demographics.gender[0].results;
      const total = getTotal(results);
      
      results.forEach(item => {
        const genderLabel = item.dimension_values[0] === 'M' ? '男性' : 
                           item.dimension_values[0] === 'F' ? '女性' : 'その他';
        allRows.push([
          genderLabel, 
          item.value,
          (item.value / total * 100).toFixed(2)
        ]);
      });
    }

    // ★ 一度に全データを書き込む
    if (allRows.length > 0) {
      sheet.getRange(1, 1, allRows.length, 3).setValues(allRows);
      
      // 書式設定
      let currentRow = 1;
      if (demographics.country) {
        sheet.getRange(currentRow, 1, 1, 3).setFontWeight('bold').setFontSize(14);
        currentRow += demographics.country[0].results.length + 3;
      }
      if (demographics.city) {
        sheet.getRange(currentRow, 1, 1, 3).setFontWeight('bold').setFontSize(14);
        currentRow += demographics.city[0].results.length + 3;
      }
      if (demographics.age) {
        sheet.getRange(currentRow, 1, 1, 3).setFontWeight('bold').setFontSize(14);
        currentRow += demographics.age[0].results.length + 3;
      }
      if (demographics.gender) {
        sheet.getRange(currentRow, 1, 1, 3).setFontWeight('bold').setFontSize(14);
      }
    }

    Logger.log('✅ フォロワー属性データを書き込み完了');
  } catch (e) {
    Logger.log(`❌ updateFollowerDemographicsSheet エラー: ${e.message}`);
  }
}

/**
 * 時間帯を返す
 */
function getTimeSlot(hour) {
  if (hour >= 6 && hour < 12) return '朝(6-12時)';
  if (hour >= 12 && hour < 18) return '昼(12-18時)';
  if (hour >= 18 && hour < 24) return '夕(18-24時)';
  return '夜(0-6時)';
}


/**
 * 進捗を書き込む
 */
function showMessageOnSheet(message) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('settings');
  if (!sheet) return;

  const targetCell = sheet.getRange('B10');
  targetCell.setValue(message);
  targetCell.setFontWeight('bold').setFontSize(14).setHorizontalAlignment('center');
}

/**
 * 実際にデータがある最終行を取得
 */
function getActualLastRow(sheet) {
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    // 行に1つでもデータがあれば、それが最終行
    if (data[i].some(cell => cell !== "" && cell !== null)) {
      return i + 1;
    }
  }
  return 0; // 空のシート
}
