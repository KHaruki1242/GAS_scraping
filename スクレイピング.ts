function ParserScraping() {
  const url = "https://sakurazaka46.com/s/s46/diary/blog/list?ima=0000&ct=64";
  const response = UrlFetchApp.fetch(url);
  const content = response.getContentText();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("シート1");

  // すでに記録されているURL一覧を取得（3列目）
  const existingUrls = sheet.getRange(3, 3, sheet.getLastRow()).getValues().flat();

  // スクレイピング対象ブロックを抽出
  const topic_block = Parser.data(content).from('<div class="col2-wrap-in2 wid1200">').to('<div class="com-pager wid1200">').build();
  const content_block = Parser.data(topic_block).from('<p class="name">').to('<p class="com-coverbox">').iterate();

  let newArticles = [];

  // 各記事のデータ抽出（最大10件）
  for (let i = 0; i < Math.min(content_block.length, 10); i++) {
    const article = content_block[i];

    const date = Parser.data(article).from('<p class="date wf-a">').to('</p>').build();
    const title = Parser.data(article).from('<h3 class="title">').to('</h3>').build();
    const urlPath = Parser.data(article).from('<a href="').to('">').build();
    const fullUrl = "https://sakurazaka46.com" + urlPath;

    // 未登録URLのみリストに追加（新しい順に）
    if (!existingUrls.includes(fullUrl)) {
      newArticles.push([date, title, fullUrl]);
    }
  }

  // 新しい記事を一番上に追加（上から順に挿入）
  if (newArticles.length > 0) {
    // 既存のデータを下にずらす
    const currentLastRow = sheet.getLastRow();
    sheet.insertRows(3, newArticles.length); // データ開始位置が3行目ならそこから挿入

    // 新しい記事を先頭にセット
    sheet.getRange(3, 1, newArticles.length, 3).setValues(newArticles);
  }
}
