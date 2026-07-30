// ==========================================
// 團購管理系統（安全修補版 2026-07）
//
// 安全設計：
//  1. 網頁端（google.script.run）只允許呼叫 4 個函式：
//     doGet / getGroupBuyName / getOpenItems / submitOrder
//  2. 其餘所有函式一律「名稱結尾加底線」或「第一行檢查 UI 環境」，
//     網頁端呼叫會在動到任何資料之前就被擋下。
//  3. getOpenItems 不回傳成本；沒有任何「用名字查客資」的對外函式。
//  4. submitOrder 只接受「品項管理」中當月開團的品項，價格一律後端重算。
// ==========================================

const SHEET_ITEMS     = '品項管理';
const SHEET_CUSTOMERS = '客戶資料';
const SHEET_REPORT    = '整體報表';

// 「更新表單品項」會依這個順序建立 Google 表單分頁。
// ⚠️ 不在這個清單裡的分類會被靜默略過——新增分類時記得補進來
//    （訂購網頁不受影響，它會顯示所有當月開團的品項）。
const CATEGORY_ORDER = ['當月新品','當月特惠','熱門膠囊','眼睛專區','感冒咳嗽(呼吸系統)','面部保養','外用專區','零零嘴嘴','婦科專區','關節骨骼','健腦益智'];

const COL_CAT    = 0;
const COL_NAME   = 1;
const COL_COST   = 2;
const COL_PRICE  = 3;
const COL_UNIT   = 4;
const COL_DESC   = 5;
const COL_NOTE   = 6;
const COL_ACTIVE = 7;

// ===== 匯款資訊（請改成你自己的！只出現在試算表選單的訊息面板，網頁端拿不到）=====
const PAYMENT_BANK    = '你的銀行與代碼（例：某某銀行822）';
const PAYMENT_ACCOUNT = '你的匯款帳號';

// 下單防濫用上限
const MAX_ITEMS_PER_ORDER = 60;
const MAX_QTY_PER_ITEM    = 999;

// ===== 安全工具 =====

// 只有在試算表選單／指令碼編輯器中執行時才有 UI。
// 網頁訪客呼叫任何帶這行的函式，會在這裡就中止——破壞性動作（清空資料、
// 重建表單、覆寫報表）與敏感資料（匯款帳號、客戶清單）全部碰不到。
function assertUiContext_() {
  var ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    throw new Error('此功能僅限試算表選單使用');
  }
  if (!ui) throw new Error('此功能僅限試算表選單使用');
  return ui;
}

// 安全：查表一律用「自有屬性」判斷。
// 普通 {} 會繼承 Object.prototype，catalog['constructor'] 之類是 truthy——
// 白名單會被繞過。查表物件全部用 Object.create(null) 建立，並用這個函式判斷存在。
function hasOwn_(obj, key) {
  return Object.prototype.hasOwnProperty.call(obj, key);
}

// 網頁畫面用的跳脫（客人姓名可能含 < > " 等字元）
function escapeHtml_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

// 要塞進 <script> 裡的 JSON：把可能提前關閉標籤的字元轉義掉
function safeJson_(value) {
  return JSON.stringify(value)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
}

// 清掉控制字元、去頭尾空白、限制長度
function sanitizeText_(value, maxLength) {
  return String(value == null ? '' : value)
    .replace(/[\u0000-\u001F\u007F]/g, ' ')
    .trim()
    .slice(0, maxLength);
}

// 開團名稱的唯一來源：品項管理 H1
function getOrderSheetName_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ITEMS);
  return sheet ? String(sheet.getRange('H1').getValue()).trim() : '';
}

// 取得（必要時建立）本期訂單分頁。底線結尾＝網頁端不可呼叫。
function getMonthlySheet_() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const name = getOrderSheetName_();
  if (!name) {
    throw new Error('請先在「品項管理」H1 填入開團名稱，例如：7月開團 6/22-7/6');
  }
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1,1,1,8).setValues([['時間','姓名','電話','收件地址','總金額(元)','總成本(元)','利潤(元)','訂單狀態']])
      .setFontWeight('bold').setBackground('#34a853').setFontColor('white');
  }
  return sheet;
}

// ===== 選單 =====

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🛒 團購管理')
    .addItem('📋 更新表單品項', 'syncFormItems')
    .addSeparator()
    .addItem('💬 產生LINE訊息', 'showMessagePanel')
    .addItem('🏷️ 匯出標籤', 'exportLabels')
    .addSeparator()
    .addItem('🔢 重新計算此行', 'recalculateRow')
    .addItem('📊 從訂單統計更新報表', 'updateReportFromOrders')
    .addSeparator()
    .addItem('🗑️ 清空本月資料', 'clearMonthlyData')
    .addItem('⚙️ 初始化系統', 'initializeSheets')
    .addToUi();
}

function initializeSheets() {
  const ui = assertUiContext_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const itemsSheet = ss.getSheetByName(SHEET_ITEMS) || ss.insertSheet(SHEET_ITEMS);
  if (!itemsSheet.getRange('A1').getValue()) {
    itemsSheet.getRange('A1:H1').setValues([['分類','品項名稱','成本(元)','售價(元)','單位','說明','特別提醒','當月開團']])
      .setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }
  const custSheet = ss.getSheetByName(SHEET_CUSTOMERS) || ss.insertSheet(SHEET_CUSTOMERS);
  if (!custSheet.getRange('A1').getValue()) {
    custSheet.getRange('A1:D1').setValues([['姓名','電話','收件地址','備註']])
      .setFontWeight('bold').setBackground('#0f9d58').setFontColor('white');
  }
  ui.alert('初始化完成！');
}

function clearMonthlyData() {
  const ui = assertUiContext_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = getOrderSheetName_();
  if (!name) { ui.alert('「品項管理」H1 還沒填開團名稱，無法判斷要清哪個分頁。'); return; }
  const result = ui.alert('確認清空', '這將清空「' + name + '」分頁的所有訂單資料。\n品項管理和客戶資料不受影響。\n\n確定要清空嗎？', ui.ButtonSet.YES_NO);
  if (result !== ui.Button.YES) return;
  const sheet = ss.getSheetByName(name);
  if (sheet) {
    sheet.clearContents();
    sheet.getRange(1,1,1,8).setValues([['時間','姓名','電話','收件地址','總金額(元)','總成本(元)','利潤(元)','訂單狀態']])
      .setFontWeight('bold').setBackground('#34a853').setFontColor('white');
  }
  ['整體報表','銷售排行'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s) s.clearContents();
  });
  ui.alert('清空完成！可以開始新的一個月了 🎉');
}

function syncFormItems() {
  const ui = assertUiContext_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const itemsSheet = ss.getSheetByName(SHEET_ITEMS);
  if (!itemsSheet) { ui.alert('找不到「品項管理」Sheet！'); return; }
  const itemsData = itemsSheet.getDataRange().getValues();
  if (itemsData.length < 2) { ui.alert('品項管理 Sheet 沒有資料！'); return; }
  const formUrl = ss.getFormUrl();
  if (!formUrl) { ui.alert('請先建立 Google Form 並連結到此 Sheet！'); return; }
  const form = FormApp.openByUrl(formUrl);
  const activeItems = itemsData.slice(1).filter(r => {
    if (!r[COL_NAME] || String(r[COL_NAME]).trim() === '') return false;
    if (String(r[COL_ACTIVE]).trim() !== '是') return false;
    return CATEGORY_ORDER.includes(String(r[COL_CAT]).trim());
  });
  if (activeItems.length === 0) { ui.alert('沒有找到「當月開團」為「是」的品項！'); return; }
  const grouped = {};
  CATEGORY_ORDER.forEach(cat => grouped[cat] = []);
  activeItems.forEach(row => grouped[String(row[COL_CAT]).trim()].push(row));
  const activeCats = CATEGORY_ORDER.filter(cat => grouped[cat].length > 0);
  const allItems = form.getItems();
  for (let i = allItems.length - 1; i >= 1; i--) {
    try { form.deleteItem(allItems[i]); } catch(e) { Utilities.sleep(500); try { form.deleteItem(allItems[i]); } catch(e2) {} }
  }
  Utilities.sleep(1000);
  const sectionRefs = {}, navRefs = {};
  activeCats.forEach(cat => {
    const pb = form.addPageBreakItem();
    pb.setTitle(cat);
    sectionRefs[cat] = pb;
    grouped[cat].forEach(row => {
      const name     = String(row[COL_NAME]).trim();
      const price    = row[COL_PRICE] || '';
      const unit     = row[COL_UNIT]  ? String(row[COL_UNIT]).trim()  : '';
      const desc     = row[COL_DESC]  ? String(row[COL_DESC]).trim()  : '';
      const note     = row[COL_NOTE]  ? '⚠️ ' + String(row[COL_NOTE]).trim() : '';
      const priceStr = price ? ('售價：$' + price + (unit ? '/' + unit : '')) : '';
      const helpStr  = [priceStr, desc, note].filter(Boolean).join('　｜　') || '請輸入數量，不購買請填 0 或留空';
      form.addTextItem().setTitle(name).setHelpText(helpStr);
    });
    const nav = form.addMultipleChoiceItem();
    nav.setTitle('品項任意門');
    nav.setRequired(false);
    nav.setChoiceValues(['載入中...']);
    navRefs[cat] = nav;
  });
  activeCats.forEach(cat => {
    const nav = navRefs[cat];
    const choices = activeCats
      .filter(other => other !== cat)
      .map(other => nav.createChoice(other, sectionRefs[other]));
    choices.push(nav.createChoice('提交表單', FormApp.PageNavigationType.SUBMIT));
    nav.setChoices(choices);
  });
  ui.alert('同步完成！當月品項：' + activeItems.length + ' 個 🎉');
}

function recalculateRow() {
  const ui = assertUiContext_();
  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const ordersSheet = getMonthlySheet_();
  const itemsSheet  = ss.getSheetByName(SHEET_ITEMS);
  if (!itemsSheet) { ui.alert('找不到品項管理 Sheet！'); return; }
  const activeRow = ordersSheet.getActiveCell().getRow();
  if (activeRow <= 1) { ui.alert('請先點選要重新計算的客人那一行！'); return; }
  const headers   = ordersSheet.getRange(1, 1, 1, ordersSheet.getLastColumn()).getValues()[0];
  const row       = ordersSheet.getRange(activeRow, 1, 1, ordersSheet.getLastColumn()).getValues()[0];
  const totalCol  = headers.indexOf('總金額(元)');
  const costCol   = headers.indexOf('總成本(元)');
  const profitCol = headers.indexOf('利潤(元)');
  if (totalCol < 0) { ui.alert('找不到總金額欄位！'); return; }
  const priceMap = Object.create(null), costMap = Object.create(null);
  itemsSheet.getDataRange().getValues().slice(1).forEach(r => {
    if (r[COL_NAME]) {
      const key = String(r[COL_NAME]).trim();
      priceMap[key] = Number(r[COL_PRICE]) || 0;
      costMap[key]  = Number(r[COL_COST])  || 0;
    }
  });
  let rev = 0, cost = 0;
  for (let i = 4; i < totalCol; i++) {
    const qty = parseInt(row[i]) || 0;
    rev  += qty * (priceMap[headers[i]] || 0);
    cost += qty * (costMap[headers[i]]  || 0);
  }
  ordersSheet.getRange(activeRow, totalCol  + 1).setValue(rev);
  ordersSheet.getRange(activeRow, costCol   + 1).setValue(cost);
  ordersSheet.getRange(activeRow, profitCol + 1).setValue(rev - cost);
  ui.alert('計算完成！\n總金額：$' + rev + '\n總成本：$' + cost + '\n利潤：$' + (rev - cost));
}

function updateReportFromOrders() {
  const ui = assertUiContext_();
  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const ordersSheet = getMonthlySheet_();
  const itemsSheet  = ss.getSheetByName(SHEET_ITEMS);
  if (!itemsSheet) { ui.alert('找不到品項管理 Sheet！'); return; }
  const oData = ordersSheet.getDataRange().getValues();
  const iData = itemsSheet.getDataRange().getValues();
  if (oData.length < 2) { ui.alert('本團訂單沒有資料！'); return; }
  const headers   = oData[0].map(h => String(h).trim());
  const totalCol  = headers.indexOf('總金額(元)');
  const statusCol = headers.indexOf('訂單狀態');
  if (totalCol < 0)  { ui.alert('訂單分頁找不到「總金額(元)」欄位。\n請確認第一列標題沒有被改名或多打空白。'); return; }
  if (statusCol < 0) { ui.alert('訂單分頁找不到「訂單狀態」欄位。\n請確認該欄標題正是「訂單狀態」（沒有被改名或刪除）。'); return; }
  const rows = oData.slice(1).filter(row => String(row[statusCol]).trim() === '已查收');
  if (rows.length === 0) { ui.alert('沒有「已查收」的訂單！\n請先把已收款的訂單狀態改為「已查收」。'); return; }
  const priceMap = Object.create(null), costMap = Object.create(null);
  iData.slice(1).forEach(r => {
    if (r[COL_NAME]) {
      const key = String(r[COL_NAME]).trim();
      priceMap[key] = Number(r[COL_PRICE]) || 0;
      costMap[key]  = Number(r[COL_COST])  || 0;
    }
  });
  const itemNames = headers.slice(4, totalCol);
  const itemStats = itemNames.map((name, k) => {
    const colIdx = k + 4;                 // 用位置，不要用 indexOf——同名欄會全部指到第一欄
    let totalQty = 0;
    rows.forEach(row => { totalQty += parseInt(row[colIdx]) || 0; });
    const key = String(name).trim();
    const p = priceMap[key] || 0, c = costMap[key] || 0;
    return [key, totalQty, c, p, totalQty*c, totalQty*p, totalQty*(p-c)];
  }).filter(r => r[1] > 0);

  const reportSheet = ss.getSheetByName(SHEET_REPORT) || ss.insertSheet(SHEET_REPORT);
  reportSheet.clearContents();
  reportSheet.getRange(1,1,1,7).setValues([['品項名稱','總銷售量','成本/件','售價/件','總成本','總營業額','利潤']])
    .setFontWeight('bold').setBackground('#ea4335').setFontColor('white');
  if (itemStats.length > 0) reportSheet.getRange(2,1,itemStats.length,7).setValues(itemStats);
  const totalRev  = itemStats.reduce((s,r) => s+r[5], 0);
  const totalCost = itemStats.reduce((s,r) => s+r[4], 0);
  reportSheet.getRange(itemStats.length+2,1,1,7)
    .setValues([['合計','','','',totalCost,totalRev,totalRev-totalCost]])
    .setFontWeight('bold').setBackground('#fbbc04');
  reportSheet.autoResizeColumns(1,7);

  const rankSheet = ss.getSheetByName('銷售排行') || ss.insertSheet('銷售排行');
  rankSheet.clearContents();
  rankSheet.getRange(1,1,1,5).setValues([['排名','品項名稱','銷售數量','營業額(元)','佔總銷售%']])
    .setFontWeight('bold').setBackground('#673ab7').setFontColor('white');
  const totalQtyAll = itemStats.reduce((s,r) => s+r[1], 0);
  const top5 = itemStats.slice().sort((a,b) => b[1]-a[1]).slice(0,5);
  const rankRows = top5.map((r,i) => [['🥇','🥈','🥉','4️⃣','5️⃣'][i], r[0], r[1], r[5], totalQtyAll > 0 ? Math.round(r[1]/totalQtyAll*100)+'%' : '0%']);
  if (rankRows.length > 0) rankSheet.getRange(2,1,rankRows.length,5).setValues(rankRows);
  ['#FFD700','#C0C0C0','#CD7F32','#E8EAF6','#E8EAF6'].forEach((c,i) => {
    if (i >= rankRows.length) return;
    rankSheet.getRange(i+2,1,1,5).setBackground(c);
    if (i < 3) rankSheet.getRange(i+2,1,1,5).setFontWeight('bold');
  });
  rankSheet.autoResizeColumns(1,5);
  ui.alert('報表更新完成！\n已查收訂單：' + rows.length + ' 筆\n有銷售品項：' + itemStats.length + ' 個');
}

// 底線結尾＝網頁端不可呼叫。這是全團客人姓名／電話／地址／訂購內容的來源，
// 絕對不能對外開放。
function getOrdersForPanel_() {
  try {
    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getMonthlySheet_();
    const data  = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    const headers  = data[0].map(h => String(h).trim());
    const totalCol = headers.indexOf('總金額(元)');
    if (totalCol < 0) return [];
    const priceMap = Object.create(null);
    const iSheet = ss.getSheetByName(SHEET_ITEMS);
    if (iSheet) iSheet.getDataRange().getValues().slice(1).forEach(r => { if (r[COL_NAME]) priceMap[String(r[COL_NAME]).trim()] = Number(r[COL_PRICE])||0; });
    return data.slice(1).map((row, i) => {
      const details = [];
      for (let j = 4; j < totalCol; j++) {
        const qty = parseInt(row[j]) || 0;
        if (qty > 0) details.push({ name: headers[j], qty, price: (hasOwn_(priceMap, headers[j]) ? priceMap[headers[j]] : 0) });
      }
      return { index: i+2, name: String(row[1]||''), phone: String(row[2]||''), address: String(row[3]||''), total: Number(row[totalCol])||0, details };
    });
  } catch(e) { return []; }
}

function showMessagePanel() {
  var ui = assertUiContext_();
  var orders = getOrdersForPanel_();
  // 安全：客人姓名／電話是外部輸入，串進 HTML 前必須跳脫，
  // 否則暱稱裡的 </script> 或引號會弄壞整個面板（甚至執行任意程式碼）。
  var options = orders.map(function(o) {
    return '<option value="' + escapeHtml_(o.index) + '">' + escapeHtml_(o.name)
      + '（' + escapeHtml_(o.phone || '無電話') + '）$' + escapeHtml_(o.total) + '</option>';
  }).join('');
  var ordersJson = safeJson_(orders);
  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"><\/script><style>body{font-family:"Microsoft JhengHei",Arial,sans-serif;font-size:20px;padding:16px;color:#222}h3{font-size:16px;margin-bottom:10px}select,input{width:100%;padding:7px;border:1px solid #ddd;border-radius:5px;font-size:14px;margin-bottom:8px}.row{display:flex;gap:8px;margin-bottom:8px;flex-wrap:wrap}.btn{flex:1;padding:8px;border-radius:5px;border:none;cursor:pointer;font-size:13px;min-width:80px}.btn-blue{background:#4285f4;color:#fff}.btn-green{background:#34a853;color:#fff}.btn-red{background:#ea4335;color:#fff}.hint{font-size:11px;color:#999;margin-top:4px}.ok{color:#34a853;font-size:12px;margin:4px 0;display:none;font-weight:bold}textarea{width:100%;height:140px;border:1px solid #ddd;border-radius:5px;padding:8px;font-size:12px;line-height:1.7;margin-top:6px}#receipt{display:none;background:#fff;border:1px solid #ddd;border-radius:8px;padding:20px;margin-top:10px;font-size:20px}.receipt-title{background:#000;color:#fff;font-size:18px;font-weight:bold;padding:8px 14px;letter-spacing:3px;display:inline-block;margin-bottom:14px}.info-row{font-size:20px;margin-bottom:5px}.info-date{text-align:right;font-size:20px;margin-bottom:8px}table{width:100%;border-collapse:collapse;margin:10px 0;font-size:18px}th{border-top:2px solid #000;border-bottom:2px solid #000;padding:6px 4px;text-align:left}th:last-child,td:last-child{text-align:right}th:nth-child(3),td:nth-child(3){text-align:center}th:nth-child(4),td:nth-child(4){text-align:right}td{padding:6px 4px;border-bottom:1px solid #eee}.sub-area{margin-top:8px;width:100%;font-size:18px}.sub-row{display:flex;justify-content:flex-end;padding:3px 0}.sub-row span:first-child{width:80px;text-align:left}.sub-row span:last-child{width:100px;text-align:right}.sub-row.total{border-top:2px solid #000;border-bottom:2px solid #000;font-weight:bold;padding:5px 0;font-size:20px}.pay-area{margin-top:14px;font-size:18px;line-height:2;border-top:1px solid #eee;padding-top:12px}.bold{font-weight:bold}.red{color:#cc0000}.fee-row{display:flex;align-items:center;gap:6px;margin-bottom:8px;font-size:13px}.fee-row input{width:70px;padding:4px;font-size:13px;margin:0}<\/style><\/head><body><h3>選擇客人<\/h3><select id="sel"><option value="">-- 請選擇客人 --<\/option>' + options + '<\/select><div class="fee-row"><span>運費：$<\/span><input type="number" id="fee" value="100" min="0"><span style="color:#999">（免運填0）<\/span><\/div><div class="row"><button class="btn btn-blue" id="btnMsg">💬 LINE訊息<\/button><button class="btn btn-green" id="btnReceipt">🧾 訂單明細<\/button><button class="btn btn-red" id="btnImg">📷 下載圖片<\/button><\/div><div class="ok" id="ok">已複製！可直接貼到 LINE<\/div><textarea id="msg" placeholder="選客人後按LINE訊息"><\/textarea><div class="hint">複製後直接貼到 LINE 對話框<\/div><div id="receipt"><div class="receipt-title">訂 單 明 細<\/div><div class="info-date" id="r-date"><\/div><div class="info-row" id="r-name"><\/div><div class="info-row" id="r-phone"><\/div><div class="info-row" id="r-addr"><\/div><table><thead><tr><th>No.<\/th><th>品項<\/th><th>數量<\/th><th>單價<\/th><th>金額<\/th><\/tr><\/thead><tbody id="r-items"><\/tbody><\/table><div class="sub-area"><div class="sub-row"><span>小計<\/span><span id="r-sub"><\/span><\/div><div class="sub-row"><span>運費<\/span><span id="r-fee"><\/span><\/div><div class="sub-row total"><span>總計<\/span><span id="r-total"><\/span><\/div><\/div><div class="pay-area">匯款資訊：<br>沒有問題的話，麻煩轉到<br><span class="bold">' + PAYMENT_BANK + '<\/span><br><span class="bold">' + PAYMENT_ACCOUNT + '<\/span><br>轉後請告知<span class="red bold">小幫手<\/span>後五碼，謝謝~<br><br><span class="red bold">【請勿在備註欄寫任何字~】<\/span><\/div><\/div><script>var data=' + ordersJson + ';function getO(){var i=document.getElementById("sel").value;if(!i){alert("請先選擇客人");return null;}return data.find(function(r){return String(r.index)===String(i);});}function getFee(){return parseInt(document.getElementById("fee").value)||0;}function today(){var t=new Date();return t.getFullYear()+"/"+(t.getMonth()+1)+"/"+t.getDate();}document.addEventListener("DOMContentLoaded",function(){document.getElementById("btnMsg").addEventListener("click",function(){var o=getO();if(!o)return;var fee=getFee();var lines="";o.details.forEach(function(x){if(x.qty>0)lines+="  "+x.name+" x"+x.qty+" = $"+(x.qty*x.price)+"\\n";});var feeStr=fee>0?"\\n運費：$"+fee:"\\n運費：免運";var total=o.total+fee;document.getElementById("msg").value="親愛的 "+o.name+" 您好！\\n\\n感謝您的訂購\\n以下是您的訂購明細：\\n\\n"+lines+feeStr+"\\n應付金額：$"+total+"\\n\\n匯款資訊:\\n沒有問題的話,麻煩轉到\\n' + PAYMENT_BANK + '\\n' + PAYMENT_ACCOUNT + '\\n轉後請告知小幫手後五碼,謝謝~\\n--------------------------------------\\n收件資訊：\\n姓名："+o.name+"\\n電話："+o.phone+"\\n地址："+o.address+"\\n\\n以上收件資訊是否正確？如需修改請告知，謝謝！\\n（"+today()+"）";document.getElementById("msg").select();document.execCommand("copy");var ok=document.getElementById("ok");ok.style.display="block";setTimeout(function(){ok.style.display="none";},3000);document.getElementById("receipt").style.display="none";});document.getElementById("btnReceipt").addEventListener("click",function(){var o=getO();if(!o)return;var fee=getFee();document.getElementById("r-date").textContent="訂單日期　"+today();document.getElementById("r-name").textContent="姓名  "+o.name;document.getElementById("r-phone").textContent="電話  "+o.phone;document.getElementById("r-addr").textContent="地址  "+o.address;var tbody=document.getElementById("r-items");tbody.innerHTML="";var sub=0;var n=1;o.details.forEach(function(x){if(x.qty>0){var amt=x.qty*x.price;sub+=amt;tbody.innerHTML+="<tr><td>"+n+"<\/td><td>"+x.name+"<\/td><td>"+x.qty+"<\/td><td>"+x.price+"<\/td><td>"+amt+"<\/td><\/tr>";n++;}});document.getElementById("r-sub").textContent=sub;document.getElementById("r-fee").textContent=fee>0?fee:"免運";document.getElementById("r-total").textContent=sub+fee;document.getElementById("receipt").style.display="block";document.getElementById("msg").value="";});document.getElementById("btnImg").addEventListener("click",function(){var receipt=document.getElementById("receipt");if(receipt.style.display==="none"||receipt.style.display===""){alert("請先點「訂單明細」產生訂單");return;}var name=document.getElementById("r-name").textContent.replace("姓名  ","");html2canvas(receipt,{scale:3,backgroundColor:"#ffffff",useCORS:true}).then(function(canvas){var link=document.createElement("a");link.download="訂單_"+name+".jpg";link.href=canvas.toDataURL("image/jpeg",0.95);link.click();});});});<\/script><\/body><\/html>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(1000).setHeight(950), '訂單管理');
}

// ===== 訂購 Web App（以下 4 個是唯一對外開放的函式）=====

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('團購品項訂購')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getGroupBuyName() {
  return getOrderSheetName_() || '目前尚未開團';
}

// 安全：只回傳客人下單需要的欄位。cost（成本）永遠不離開試算表。
function getOpenItems() {
  // 沒開團就不上架任何品項——避免客人選了一堆、送出才被拒
  if (!getOrderSheetName_()) return [];
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ITEMS);
  if (!sheet) return [];
  const data  = sheet.getDataRange().getValues();
  const items = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[COL_NAME]) continue;
    if (String(row[COL_ACTIVE]).trim() === '是') {
      items.push({
        category: String(row[COL_CAT]).trim(),
        name:     String(row[COL_NAME]).trim(),
        price:    Number(row[COL_PRICE]) || 0,
        unit:     String(row[COL_UNIT]).trim(),
        desc:     String(row[COL_DESC]).trim(),
        note:     String(row[COL_NOTE]).trim()
      });
    }
  }
  return items;
}

// 安全：舊版的 getCustomerInfo(name) 已完全移除——它允許任何網頁訪客
// 用暱稱查出客戶的電話與地址。客資補齊只在 submitOrder 內部進行。

function submitOrder(payload) {
  // 防止多人同時下單時插欄/寫入互相打架
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    return { success: false, error: '系統忙碌中，請稍後再送出一次' };
  }

  try {
    if (!payload || typeof payload !== 'object') {
      return { success: false, error: '資料格式錯誤' };
    }
    const customerName = sanitizeText_(payload.name, 40);
    if (!customerName) {
      return { success: false, error: '請填寫姓名' };
    }
    const rawItems = Array.isArray(payload.items) ? payload.items : [];
    if (rawItems.length === 0) {
      return { success: false, error: '請至少選購一項商品' };
    }
    if (rawItems.length > MAX_ITEMS_PER_ORDER) {
      return { success: false, error: '品項數量過多，請分次下單' };
    }
    // 尚未開團（品項管理 H1 空白）時，給客人看得懂的訊息，
    // 而不是把後台維運訊息（「請先在品項管理 H1 填入…」）丟到客人臉上。
    if (!getOrderSheetName_()) {
      return { success: false, error: '目前尚未開團，請等小幫手公告下一團再送出，謝謝！' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 安全：只信任「品項管理」中當月開團的品項。
    // 未開團或不存在的品名一律拒收——避免有人送假品名進來，
    // 在訂單表插出一堆垃圾欄位。價格與成本也一律以這裡為準。
    const catalog = Object.create(null);
    const itemsSheet = ss.getSheetByName(SHEET_ITEMS);
    if (itemsSheet) {
      itemsSheet.getDataRange().getValues().slice(1).forEach(r => {
        if (!r[COL_NAME]) return;
        if (String(r[COL_ACTIVE]).trim() !== '是') return;
        catalog[String(r[COL_NAME]).trim()] = {
          price: Number(r[COL_PRICE]) || 0,
          cost:  Number(r[COL_COST])  || 0
        };
      });
    }

    const qtyByName = Object.create(null);
    for (const it of rawItems) {
      if (!it) continue;
      const asked = sanitizeText_(it.name, 120);
      const qty   = Math.floor(Number(it.qty));
      if (!asked || !(qty > 0)) continue;
      if (qty > MAX_QTY_PER_ITEM) {
        return { success: false, error: '數量超出可訂購範圍：' + asked };
      }
      let name = null;
      if (hasOwn_(catalog, asked)) name = asked;
      else if (hasOwn_(catalog, '【' + asked + '】')) name = '【' + asked + '】';
      if (!name) {
        return { success: false, error: '品項未開團或不存在：' + asked };
      }
      qtyByName[name] = (qtyByName[name] || 0) + qty;
    }
    const orderItems = Object.keys(qtyByName).map(name => ({ name, qty: qtyByName[name] }));
    if (orderItems.length === 0) {
      return { success: false, error: '請至少選購一項商品' };
    }

    const sheet = getMonthlySheet_();

    // 自動從客戶資料補上電話和地址（用姓名或備註暱稱比對）——
    // 這是後端內部行為，不對外提供任何查詢介面。
    let phone = '', address = '';
    const custSheet = ss.getSheetByName(SHEET_CUSTOMERS);
    if (custSheet) {
      const custData = custSheet.getDataRange().getValues();
      for (let i = 1; i < custData.length; i++) {
        const row = custData[i];
        if (String(row[0]).trim() === customerName || String(row[3]).trim() === customerName) {
          phone   = String(row[1]).trim();
          address = String(row[2]).trim();
          break;
        }
      }
    }

    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());

    const SUMMARY = ['總金額(元)', '總成本(元)', '利潤(元)', '訂單狀態'];
    let summaryStart = headers.findIndex(h => SUMMARY.includes(h));
    if (summaryStart === -1) summaryStart = headers.length;

    const newRow = new Array(headers.length).fill('');
    newRow[0] = new Date();
    newRow[1] = customerName;
    newRow[2] = phone;
    newRow[3] = address;

    let totalAmount = 0, totalCost = 0;

    for (const item of orderItems) {
      const itemName = item.name;   // 已對照品項管理，是正規品名
      const qty = item.qty;
      let colIdx = headers.findIndex(h => h === itemName);
      if (colIdx === -1) {
        sheet.insertColumnBefore(summaryStart + 1);
        sheet.getRange(1, summaryStart + 1).setValue(itemName).setFontWeight('bold').setBackground('#b7d7a8');
        colIdx = summaryStart;
        summaryStart++;
        headers.splice(colIdx, 0, itemName);
        newRow.splice(colIdx, 0, '');
      }
      newRow[colIdx] = qty;
      totalAmount += catalog[itemName].price * qty;   // 以後端價格為準
      totalCost   += catalog[itemName].cost  * qty;
    }

    for (let i = 0; i < newRow.length; i++) {
      const h = String(headers[i] || '').trim();
      if      (h === '總金額(元)') newRow[i] = totalAmount;
      else if (h === '總成本(元)') newRow[i] = totalCost;
      else if (h === '利潤(元)')   newRow[i] = totalAmount - totalCost;
      else if (h === '訂單狀態')   newRow[i] = '待確認';
    }

    // 最後一道不變式：金額必須是有限數字才准寫入。
    // 就算未來還有別的路徑漏進來，也擋在寫入之前，不會在試算表留下 NaN。
    if (!isFinite(totalAmount) || !isFinite(totalCost)) {
      return { success: false, error: '金額計算異常，請聯絡小幫手' };
    }

    sheet.appendRow(newRow);
    return { success: true, totalAmount };
  } catch (e) {
    return { success: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}
