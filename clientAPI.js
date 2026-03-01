const THREADS_BASE_URL = "https://graph.threads.net/v1.0/";

/**
 * 投稿一覧を直接取得（ページネーション対応）
 */
function fetchPostsDirect(token, sinceSec, untilSec) {
  const fields = "id,text,timestamp,permalink,media_type,media_url,is_quote_post,quoted_post";
  let nextUrl = `${THREADS_BASE_URL}me/threads?fields=${fields}&limit=50&since=${sinceSec}&until=${untilSec}&access_token=${token}`;
  const rawPosts = [];

  while (nextUrl) {
    try {
      const response = UrlFetchApp.fetch(nextUrl, { muteHttpExceptions: true });
      const json = JSON.parse(response.getContentText());
      
      if (json.error) throw new Error(json.error.message);
      if (json.data && json.data.length > 0) {
        rawPosts.push(...json.data);
      }

      nextUrl = (json.paging && json.paging.next) ? json.paging.next : null;
      if (nextUrl) Utilities.sleep(200);
    } catch (e) {
      throw new Error("Threads API接続エラー: " + e.message);
    }
  }

  // 各投稿のインサイトと引用元を取得
  const posts = rawPosts.map(post => {
    const metrics = fetchPostInsightsDirect(post.id, token);
    let quotedText = null;

    if (post.is_quote_post && post.quoted_post) {
      try {
        const qRes = UrlFetchApp.fetch(
          `${THREADS_BASE_URL}${post.quoted_post}?fields=text&access_token=${token}`,
          { muteHttpExceptions: true }
        );
        const qJson = JSON.parse(qRes.getContentText());
        quotedText = qJson.text || null;
      } catch (e) {
        quotedText = "(引用元取得エラー)";
      }
    }

    const views = metrics.views || 0;
    const likes = metrics.likes || 0;
    const replies = metrics.replies || 0;
    const reposts = metrics.reposts || 0;
    const quotes = metrics.quotes || 0;
    const engagementRate = views > 0 
      ? Math.round(((likes + replies + reposts + quotes) / views) * 10000) / 100 
      : 0;

    return {
      id: post.id,
      text: post.text || '(画像/動画のみ)',
      timestamp: post.timestamp,
      permalink: post.permalink,
      likes: likes,
      views: views,
      replies: replies,
      reposts: reposts,
      quotes: quotes,
      quoted_id: post.quoted_post,
      quoted_text: quotedText,
      engagementRate: engagementRate
    };
  });

  posts.sort((a, b) => new Date(a.timestamp) - new Date(b.timestamp));
  return posts;
}

/**
 * 投稿ごとのインサイト取得
 */
function fetchPostInsightsDirect(postId, token) {
  const metric = 'views,likes,replies,reposts,quotes';
  const url = `${THREADS_BASE_URL}${postId}/insights?metric=${metric}&access_token=${token}`;
  
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const json = JSON.parse(res.getContentText());
    
    if (json.error || !json.data) {
      return { views: 0, likes: 0, replies: 0, reposts: 0, quotes: 0 };
    }
    
    const result = {};
    json.data.forEach(m => {
      result[m.name] = (m.values && m.values[0]) ? m.values[0].value : 0;
    });
    return result;
  } catch (e) {
    Logger.log("fetchPostInsightsDirect: " + e.message);
    return { views: 0, likes: 0, replies: 0, reposts: 0, quotes: 0 };
  }
}

/**
 * リプライを再帰的に取得（最大10階層）
 */
function fetchRepliesDirect(postId, token, originalPostId, depth) {
  const MAX_DEPTH = 10;
  
  if (!originalPostId) originalPostId = postId;
  if (!depth) depth = 0;
  if (depth > MAX_DEPTH) {
    Logger.log(`最大深度${MAX_DEPTH}に到達: PostID ${postId}`);
    return [];
  }

  if (depth === 0) {
    // 日付ではなく「オリジナル投稿ID」をキーに全削除する関数を呼ぶ
    deleteExistingData('replies', 3, null, null, originalPostId); 
  }

  const allReplies = [];
  let nextUrl = `${THREADS_BASE_URL}${postId}/replies?fields=id,text,username,timestamp,permalink&access_token=${token}`;
  let previousCursor = null;
  let loopCount = 0;
  const MAX_LOOPS = 50;
  
  while (nextUrl && loopCount < MAX_LOOPS) {
    loopCount++;
    try {
      const res = UrlFetchApp.fetch(nextUrl, { muteHttpExceptions: true });
      const json = JSON.parse(res.getContentText());
      
      if (json.error) {
        Logger.log(`fetchRepliesDirect Error (PostID: ${postId}): ${json.error.message}`);
        break;
      }
      if (!json.data || json.data.length === 0) break;

      json.data.forEach(r => {
        
        allReplies.push({
          id: r.id,
          postId: postId,
          originalPostId: originalPostId,
          text: r.text || '',
          username: r.username || '',
          timestamp: r.timestamp,
          permalink: r.permalink
        });
        // ネストされたリプライも取得
        const nestedReplies = fetchRepliesDirect(r.id, token, originalPostId, depth + 1);
        allReplies.push(...nestedReplies);
        Utilities.sleep(100);
      });

      if (json.paging && json.paging.cursors && json.paging.cursors.after) {
        const currentCursor = json.paging.cursors.after;
        if (currentCursor === previousCursor || currentCursor === json.paging.cursors.before) break;
        previousCursor = currentCursor;
        nextUrl = `${THREADS_BASE_URL}${postId}/replies?fields=id,text,username,timestamp,permalink&after=${currentCursor}&access_token=${token}`;
        Utilities.sleep(200);
      } else {
        nextUrl = null;
      }


    } catch (e) {
      Logger.log(`fetchRepliesDirect (PostID: ${postId}, depth: ${depth}): ${e.message}`);
      break;
    }
  }

  allReplies.sort((a, b) => new Date(a.timestamp) - new Date(b.timestamp));
  return allReplies;
}

/**
 * アカウントインサイト取得
 */
function fetchAccountInsightsDirect(token, timeZone) {
  const todayStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd");
  const insightsUrl = `${THREADS_BASE_URL}me/threads_insights?access_token=${token}&metric=views,likes,replies,reposts,quotes,clicks,followers_count`;

  try {
    const res = UrlFetchApp.fetch(insightsUrl, { muteHttpExceptions: true });
    const json = JSON.parse(res.getContentText());
    
    if (json.error || !json.data) {
      Logger.log("Account Insights Error: " + (json.error ? json.error.message : "No data"));
      return null;
    }

    const data = json.data;
    const viewsMetric = data.find(m => m.name === 'views');
    const todayViewData = viewsMetric && viewsMetric.values 
      ? viewsMetric.values.find(v => v.end_time.includes(todayStr)) 
      : null;
    const viewsValue = todayViewData ? todayViewData.value : 0;

    const getVal = (name) => data.find(m => m.name === name)?.total_value?.value || 0;
    const followersCount = data.find(m => m.name === 'followers_count')?.total_value?.value || 0;

    return {
      date: todayStr,
      views: viewsValue,
      likes: getVal('likes'),
      replies: getVal('replies'),
      reposts: getVal('reposts'),
      quotes: getVal('quotes'),
      clicks: getVal('clicks'),
      followers_count: followersCount
    };
  } catch (e) {
    Logger.log("fetchAccountInsightsDirect: " + e.message);
    return null;
  }
}

/**
 * 全フォロワー属性を取得
 */
function fetchAllFollowerDemographics(token) {
  const breakdowns = ['country', 'city', 'age', 'gender'];
  const result = {};

  breakdowns.forEach(breakdown => {
    Logger.log(`📊 ${breakdown}データを取得中...`);
    const data = fetchFollowerDemographics(token, breakdown);
    if (data) {
      result[breakdown] = data;
    }
    Utilities.sleep(500); // APIレート制限対策
  });

  return result;
}