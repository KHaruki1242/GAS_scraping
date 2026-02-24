function ParserScraping() {
  const url = "https://sakurazaka46.com/s/s46/diary/blog/list?ima=0000&ct=64";
  const response = UrlFetchApp.fetch(url);
  const content = response.getContentText();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("シート1");

  const lastRow = sheet.getLastRow();
  const existingUrls = lastRow >= 3 ? sheet.getRange(3, 3, lastRow - 2).getValues().flat() : [];

  // 1. 記事リスト全体を抽出
  const topic_block = Parser.data(content).from('<ul class="com-blog-mainlist">').to('</ul>').build();
  // 2. 記事1つ分（liタグ）ごとに分割
  const content_block = Parser.data(topic_block).from('<li class="sep-hr">').to('</li>').iterate();

  let newArticles = [];

  for (let i = 0; i < content_block.length; i++) {
    const articleHtml = content_block[i];

    // 日付を抽出
    const date = Parser.data(articleHtml).from('<p class="date wf-a">').to('</p>').build().trim();
    
    // 【最重要】タイトルとURLがセットになっている <h3 class="title"> の中身だけをまず切り出す
    const titlePartHtml = Parser.data(articleHtml).from('<h3 class="title">').to('</h3>').build();
    
    // その「タイトル専用の塊」の中から href を探せば、他のリンクと混ざることは絶対にありません
    const urlPath = Parser.data(titlePartHtml).from('<a href="').to('">').build();
    
    // 題名を抽出（HTMLタグを除去して純粋な文字に）
    const title = titlePartHtml.replace(/<[^>]+>/g, "").trim();

    // 異常なURLや空データを無視
    if (!urlPath || urlPath.includes("itemtype") || !urlPath.includes("/detail/")) continue;

    const fullUrl = "https://sakurazaka46.com" + urlPath;

    if (!existingUrls.includes(fullUrl)) {
      newArticles.push([date, title, fullUrl]);
    }
    if (newArticles.length >= 10) break;
  }

  if (newArticles.length > 0) {
    // トリガー運用とのことなので、新しい順に1枚ずつ一番上（3行目）へ差し込みます
    newArticles.reverse().forEach(article => {
      sheet.insertRowBefore(3);
      sheet.getRange(3, 1, 1, 3).setValues([article]);
    });
  }
}