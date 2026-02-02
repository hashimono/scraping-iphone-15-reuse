function fetchCurrentProducts() {
  const url = 'https://www.apple.com/jp/shop/refurbished/iphone/iphone-15-pro';

  const html = UrlFetchApp.fetch(url, {
    headers: { 'User-Agent': 'Mozilla/5.0' }
  }).getContentText('UTF-8');

  /**
   * REFURB_GRID_BOOTSTRAP を抽出
   */
  const match = html.match(
    /window\.REFURB_GRID_BOOTSTRAP\s*=\s*({[\s\S]*?});/
  );

  if (!match) {
    throw new Error('REFURB_GRID_BOOTSTRAP が見つからん');
  }

  const data = JSON.parse(match[1]);

  /**
   * 商品配列（ここは実データに合わせて微調整）
   */
  const items =
    data.tiles;

  let results = items.map(item => ({
    title: item.title,
    url: item.productDetailsUrl
      ? item.productDetailsUrl.split('?')[0]
      : null,
    price: item.price.currentPrice.amount
  })).filter(v => v.url);

  results = results.filter(r =>
    /a\/Iphone-15(?:-pro(?:-max)?)?-\d+(GB|TB)/i.test(r.url)
  );

  return results;
}

function getTargetSheet() {
  // スプレッドシートの情報を取得
  const fileId = PropertiesService.getScriptProperties().getProperty('DB_FILE_NAME');
  const sheetName = PropertiesService.getScriptProperties().getProperty('DB_SHEET_NAME');
  const spreadSheet = SpreadsheetApp.openById(fileId);
  const sheet = spreadSheet.getSheetByName(sheetName);
  return sheet;
}

function fetchSavedProducts(sheet) {
  let lastRow = sheet.getLastRow();

  // 最後の行から遡る形で、スプレッドシートに保存済みの商品情報を取得
  let savedRows = [];
  for(let i = 0; i <= lastRow; i++) {
    let targetRow = lastRow - i;
    if (targetRow < 1) {
      break;
    }
    const savedRow = { 
      title: sheet.getRange('A' + targetRow).getValue(),
      url: sheet.getRange('B' + targetRow).getValue(),
      price: sheet.getRange('C' + targetRow).getValue()
    }
    savedRows.push(savedRow);
  }
  return savedRows;
}

function findInsertNewProducts(savedItems, currentItems, sheet) {
  // 現在の最新ページから取得した商品情報をループ
  let newItems = [];
  let insertTargetRow = savedItems.length;
  const now = new Date();
  const formatDate = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd/ HH:mm:ss');

  for (let i = 0; i < currentItems.length; i++) {
    const url = currentItems[i].url;

    // 保存済みでない(=新規)の商品情報を取得する
    if (savedItems.every((x) => x.url !== url)) {
      newItems.push(currentItems[i]);

      // スプレッドシートに新規物件データをインサートする
      insertTargetRow ++;
      const insertValue = [[currentItems[i].title, url, currentItems[i].price, formatDate]];
      sheet.getRange(insertTargetRow, 1, 1, 4).setValues(insertValue);

      Logger.log("新着:" + currentItems[i].title)
      continue;
    }
  }
  return newItems;
}

function sendGmail(newProducts) {
  const title = "★★★★★iPhone入荷★★★★★";
  let mailDescription = "■ NEW " + newProducts.length + "件\n"
  newProducts.forEach((product) => {
    mailDescription = mailDescription + product.title + "\n" + "https://www.apple.com" + product.url + "\n\n";
  })
  mailDescription = mailDescription + "\n\n\n"

  const toAddress = PropertiesService.getScriptProperties().getProperty('SEND_MAIL_TO_ADDRESSES');

  GmailApp.sendEmail(toAddress, title, mailDescription);

  Logger.log("メール送信完了.")
}


function main() {
  const sheet = getTargetSheet();
  const savedProducts = fetchSavedProducts(sheet)
  const currentProducts = fetchCurrentProducts()
  const newProducts = findInsertNewProducts(savedProducts, currentProducts, sheet)
  if (newProducts.length === 0) {
    Logger.log("新着商品なし.")
    return
  }
  sendGmail(newProducts);
}
