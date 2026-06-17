/**
 * 小代購網站 — Google Apps Script 後端
 * ------------------------------------------------------------
 * 功能：
 *   1) doGet  ：讀取「商品」工作表，回傳上架中的商品給網頁
 *   2) doPost ：把買家結帳的訂單寫進「訂單」工作表，並扣庫存
 *
 * 使用方式請見「部署說明.md」
 * ------------------------------------------------------------
 */

// ====== 可調整設定 ======
var PRODUCT_SHEET = '商品';   // 商品工作表名稱
var ORDER_SHEET   = '訂單';   // 訂單工作表名稱

// 商品工作表的欄位標題（請與試算表第一列完全一致）
var P = {
  group:  '團體名稱',
  item:   '商品品項',
  price:  '價格',
  image:  '圖片網址',
  stock:  '庫存',
  active: '上架',     // 填 TRUE / 是 / 1 代表上架
  note:   '備註'
};

// ====== 讀取商品 ======
function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(PRODUCT_SHEET);
    if (!sheet) return jsonOut({ ok: false, error: '找不到工作表：' + PRODUCT_SHEET });

    var values = sheet.getDataRange().getValues();
    if (values.length < 2) return jsonOut({ ok: true, products: [] });

    var header = values[0];
    var col = {};
    header.forEach(function (h, i) { col[String(h).trim()] = i; });

    var products = [];
    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      var item = pick(row, col, P.item);
      if (!item) continue; // 跳過空白列

      // 上架判斷
      var activeRaw = String(pick(row, col, P.active)).trim().toLowerCase();
      var isActive = (activeRaw === 'true' || activeRaw === '是' || activeRaw === '1' || activeRaw === 'y' || activeRaw === 'yes');
      if (col[P.active] === undefined) isActive = true; // 沒有「上架」欄就預設全部上架
      if (!isActive) continue;

      var stockRaw = pick(row, col, P.stock);
      var stock = (stockRaw === '' || stockRaw === null) ? null : Number(stockRaw);

      products.push({
        id:    r,                                  // 用列號當識別
        group: pick(row, col, P.group) || '其他',
        item:  item,
        price: Number(pick(row, col, P.price)) || 0,
        image: pick(row, col, P.image) || '',
        stock: stock,                              // null = 不限量
        note:  pick(row, col, P.note) || ''
      });
    }
    return jsonOut({ ok: true, products: products });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

// ====== 寫入訂單 ======
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000); // 避免兩筆訂單同時寫入互相覆蓋
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(ORDER_SHEET);
    if (!sheet) {
      sheet = ss.insertSheet(ORDER_SHEET);
      sheet.appendRow([
        '訂單時間', '訂單編號', '商品明細', '總金額',
        '購買渠道', '社群暱稱/帳號', '付款方式',
        '帳號末五碼', '匯款時間',
        '取貨人姓名', '取貨手機', '取貨門市'
      ]);
    }

    var now = new Date();
    var orderNo = Utilities.formatDate(now, 'GMT+8', 'yyyyMMdd-HHmmss');

    // 組商品明細文字
    var items = data.items || [];
    var detail = items.map(function (it) {
      return '【' + it.group + '】' + it.item + ' x' + it.qty + ' = $' + (it.price * it.qty);
    }).join('\n');

    sheet.appendRow([
      Utilities.formatDate(now, 'GMT+8', 'yyyy/MM/dd HH:mm:ss'),
      orderNo,
      detail,
      data.total || 0,
      data.channel || '',
      data.contact || '',
      data.payment || '',
      data.lastFive || '',
      data.transferTime || '',
      data.receiverName || '',
      data.receiverPhone || '',
      data.receiverStore || ''
    ]);

    // 扣庫存（若商品表有「庫存」欄）
    try { deductStock(ss, items); } catch (e2) {}

    return jsonOut({ ok: true, orderNo: orderNo });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function deductStock(ss, items) {
  var sheet = ss.getSheetByName(PRODUCT_SHEET);
  if (!sheet) return;
  var values = sheet.getDataRange().getValues();
  var header = values[0];
  var stockCol = header.indexOf(P.stock);
  if (stockCol === -1) return;

  items.forEach(function (it) {
    var rowIdx = Number(it.id); // 0-based 的 r（即列號）
    if (!rowIdx) return;
    var cell = sheet.getRange(rowIdx + 1, stockCol + 1); // +1 轉成 1-based
    var cur = Number(cell.getValue());
    if (!isNaN(cur) && cell.getValue() !== '') {
      cell.setValue(Math.max(0, cur - Number(it.qty)));
    }
  });
}

// ====== 工具 ======
function pick(row, col, name) {
  return (col[name] === undefined) ? '' : row[col[name]];
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
