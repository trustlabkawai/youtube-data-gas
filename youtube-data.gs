/***** YouTube動画一覧をスプレッドシートに出力 *****
 * - 対応入力：@ハンドル / channel URL（.../channel/UCxxxx）/ custom URL
 * - 出力列：Title, URL, VideoID, PublishedAt, ViewCount, Description
 ********************************************************/

const CONFIG = {
  // ここに対象チャンネル（@ハンドル or URL）を入れる
  channelInput: '@trustlab_itc',
  sheetName: '動画一覧',
  fetchDescription: true,     // 説明文も取得
  maxPages: 50,               // 安全のための上限（1ページ=最大50件）
};

function run() {
  const channelId = resolveChannelId(CONFIG.channelInput);
  if (!channelId) throw new Error('チャンネルIDが取得できませんでした。入力を確認してください。');

  const videos = fetchAllVideos(channelId);
  writeToSheet(videos);
  SpreadsheetApp.getActive().toast(`完了：${videos.length}本を出力しました`, 'YouTube取得', 5);
}

/** 入力（@ハンドル/URL）から channelId を解決 */
function resolveChannelId(input) {
  if (!input) return null;

  // 1) /channel/UC... を含むURLならそのまま抜き出し
  const m = input.match(/\/channel\/(UC[0-9A-Za-z_\-]+)/);
  if (m) return m[1];

  // 2) @ハンドル or キーワード検索でチャネルを探索
  const q = input.trim();
  const res = YouTube.Search.list('snippet', {
    q,
    type: 'channel',
    maxResults: 1
  });
  if (res && res.items && res.items.length > 0) {
    return res.items[0].snippet.channelId;
  }

  // 3) URLがカスタムURL（/c/ や /@）のときも検索で拾える想定
  return null;
}

/** チャンネル内の全動画IDを日付順で取得し、詳細（統計/説明）を付与 */
function fetchAllVideos(channelId) {
  const allVideoIds = [];
  let pageToken = null;
  let pages = 0;

  do {
    const searchRes = YouTube.Search.list('snippet', {
      channelId,
      type: 'video',
      order: 'date',
      maxResults: 50,
      pageToken
    });
    if (!searchRes || !searchRes.items) break;

    searchRes.items.forEach(it => allVideoIds.push({
      id: it.id.videoId,
      title: it.snippet.title,
      publishedAt: it.snippet.publishedAt
    }));

    pageToken = searchRes.nextPageToken || null;
    pages++;
  } while (pageToken && pages < CONFIG.maxPages);

  // 50件ずつ detail を取得（統計・説明）
  const enriched = [];
  for (let i = 0; i < allVideoIds.length; i += 50) {
    const chunk = allVideoIds.slice(i, i + 50);
    const ids = chunk.map(v => v.id).join(',');

    const part = CONFIG.fetchDescription ? 'snippet,statistics' : 'statistics';
    const videosRes = YouTube.Videos.list(part, { id: ids });

    const detailsById = {};
    if (videosRes && videosRes.items) {
      videosRes.items.forEach(v => {
        detailsById[v.id] = {
          viewCount: v.statistics ? Number(v.statistics.viewCount || 0) : 0,
          description: (v.snippet && CONFIG.fetchDescription) ? (v.snippet.description || '') : ''
        };
      });
    }

    chunk.forEach(v => {
      const d = detailsById[v.id] || { viewCount: 0, description: '' };
      enriched.push({
        id: v.id,
        title: v.title,
        url: `https://www.youtube.com/watch?v=${v.id}`,
        publishedAt: v.publishedAt,
        viewCount: d.viewCount,
        description: d.description
      });
    });
  }

  // 新しい順（公開日降順）に整列
  enriched.sort((a, b) => new Date(b.publishedAt) - new Date(a.publishedAt));
  return enriched;
}

/** シートに書き出し */
function writeToSheet(rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.sheetName);
  if (!sh) sh = ss.insertSheet(CONFIG.sheetName);
  sh.clear();

  const headers = ['Title', 'URL', 'VideoID', 'PublishedAt', 'ViewCount', 'Description'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);

  if (rows.length === 0) return;

  const values = rows.map(r => [
    r.title,
    r.url,
    r.id,
    r.publishedAt,
    r.viewCount,
    r.description
  ]);

  sh.getRange(2, 1, values.length, headers.length).setValues(values);
  // 見やすさ
  sh.autoResizeColumns(1, headers.length);
  sh.getRange('A1:F1').setFontWeight('bold');
}
