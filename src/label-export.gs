// ==========================================
// 🏷️ 標籤匯出（給 Epson Label Editor 的 CSV）
//
// 安裝：在 Apps Script 左側「檔案」旁按「＋」→「指令碼」，
//       取名「標籤匯出」，把本檔全部內容貼進去，Ctrl+S 存檔。
//       再到 Code.gs 的 onOpen 選單裡加一行（見聊天說明）。
//
// 標籤規則（看「品項管理」的單位欄自動判斷）：
//   份、組            → 組合品項：不進標籤檔，對話框裡提醒手動做
//   罐、瓶、條、支、盒 → 一件貼一張，標籤上不印數量
//   其他（顆、包、粒…）→ 夾鏈袋標籤：一位客人一張，印數量（例：50顆）
// ==========================================

const LABEL_MANUAL_UNITS   = ['份', '組'];
const LABEL_PER_UNIT_UNITS = ['罐', '瓶', '條', '支', '盒'];

// 單位欄常會寫成「1瓶」「盒(30包)」「瓶裝」這類寫法。
// 用「包含其中一個單位字」判斷，而不是完全相等——否則會被誤判成夾鏈袋標籤，瓶罐標籤就印不夠。
function matchUnit_(unit, list) {
  const u = String(unit || '').trim();
  if (!u) return false;
  for (let i = 0; i < list.length; i++) {
    if (u.indexOf(list[i]) >= 0) return true;
  }
  return false;
}

function exportLabels() {
  const ui = assertUiContext_();
  let all, recv;
  try {
    all  = buildLabelData_(false);
    recv = buildLabelData_(true);
  } catch (e) {
    ui.alert('無法產生標籤：' + e.message);
    return;
  }
  if (all.used === 0) { ui.alert('「' + getOrderSheetName_() + '」還沒有任何訂單！'); return; }
  const payload = JSON.stringify({ all: all, recv: recv, sheetName: getOrderSheetName_() });
  ui.showModalDialog(
    HtmlService.createHtmlOutput(buildLabelDialogHtml_(payload)).setWidth(560).setHeight(660),
    '🏷️ 匯出標籤'
  );
}

function buildLabelData_(onlyReceived) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getMonthlySheet_();
  const data  = sheet.getDataRange().getValues();
  const result = { labels: [], stats: [], manual: [], used: 0, capsuleCount: 0, bottleCount: 0 };
  if (data.length < 2) return result;

  const headers   = data[0].map(function(h) { return String(h).trim(); });
  const totalCol  = headers.indexOf('總金額(元)');
  const statusCol = headers.indexOf('訂單狀態');
  if (totalCol < 0) throw new Error('訂單分頁找不到「總金額(元)」欄位');

  // 品項資料：說明/注意事項裡的換行改成空格，避免標籤軟體吃壞
  // 用 Object.create(null)：普通 {} 遇到品名叫 constructor／toString 會拿到原型屬性
  const info = Object.create(null);
  const iSheet = ss.getSheetByName(SHEET_ITEMS);
  if (iSheet) {
    iSheet.getDataRange().getValues().slice(1).forEach(function(r) {
      if (r[COL_NAME]) {
        info[String(r[COL_NAME]).trim()] = {
          unit: String(r[COL_UNIT] || '').trim(),
          desc: String(r[COL_DESC] || '').trim().replace(/\s*[\r\n]+\s*/g, ' '),
          note: String(r[COL_NOTE] || '').trim().replace(/\s*[\r\n]+\s*/g, ' ')
        };
      }
    });
  }

  let rows = data.slice(1).filter(function(r) { return String(r[1] || '').trim(); });
  if (onlyReceived) {
    rows = statusCol >= 0
      ? rows.filter(function(r) { return String(r[statusCol]).trim() === '已查收'; })
      : [];
  }
  result.used = rows.length;

  const capsule = [], bottle = [], manualMap = Object.create(null), statMap = Object.create(null);
  rows.forEach(function(row) {
    for (let j = 4; j < totalCol; j++) {
      const qty = parseInt(row[j]) || 0;
      if (qty <= 0) continue;
      const name = headers[j];
      const meta = (Object.prototype.hasOwnProperty.call(info, name) && info[name])
        || (Object.prototype.hasOwnProperty.call(info, '【' + name + '】') && info['【' + name + '】'])
        || { unit: '', desc: '', note: '' };
      if (matchUnit_(meta.unit, LABEL_MANUAL_UNITS)) {
        manualMap[name] = (manualMap[name] || 0) + qty;
      } else if (matchUnit_(meta.unit, LABEL_PER_UNIT_UNITS)) {
        for (let k = 0; k < qty; k++) bottle.push([name, '', meta.desc, meta.note]);
        bumpStat_(statMap, name, qty, qty);
      } else {
        capsule.push([name, qty + (meta.unit || '顆'), meta.desc, meta.note]);
        bumpStat_(statMap, name, 1, qty);
      }
    }
  });

  const byNameQty = function(a, b) {
    if (a[0] !== b[0]) return a[0] < b[0] ? -1 : 1;
    return String(a[1]) < String(b[1]) ? -1 : (String(a[1]) > String(b[1]) ? 1 : 0);
  };
  capsule.sort(byNameQty);
  bottle.sort(byNameQty);

  result.labels = capsule.concat(bottle);
  result.capsuleCount = capsule.length;
  result.bottleCount  = bottle.length;
  result.stats = Object.keys(statMap).map(function(n) {
    return [n, statMap[n].labels, statMap[n].qty];
  }).sort(function(a, b) { return b[1] - a[1]; });
  result.manual = Object.keys(manualMap).map(function(n) { return [n, manualMap[n]]; });
  return result;
}

function bumpStat_(map, name, labels, qty) {
  const s = map[name] = map[name] || { labels: 0, qty: 0 };
  s.labels += labels;
  s.qty    += qty;
}

function buildLabelDialogHtml_(payloadJson) {
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
    + 'body{font-family:"Microsoft JhengHei",Arial,sans-serif;font-size:14px;color:#222;padding:14px}'
    + '.sum{background:#eaf5ee;border-radius:8px;padding:10px 12px;margin-bottom:10px;line-height:1.7}'
    + '.manual{background:#fff8e1;color:#9a6700;border-radius:8px;padding:10px 12px;margin-bottom:10px;line-height:1.7}'
    + 'label{display:flex;align-items:center;gap:6px;margin-bottom:10px;cursor:pointer}'
    + 'table{width:100%;border-collapse:collapse;font-size:13px}'
    + 'th{background:#3d6b4a;color:#fff;padding:6px 8px;text-align:left;position:sticky;top:0}'
    + 'td{padding:5px 8px;border-bottom:1px solid #eee}'
    + 'td:nth-child(2),td:nth-child(3),th:nth-child(2),th:nth-child(3){text-align:right}'
    + '.btn{width:100%;padding:12px;background:#3d6b4a;color:#fff;border:none;border-radius:8px;font-size:15px;font-weight:bold;cursor:pointer;margin-top:12px}'
    + '.wrap{max-height:280px;overflow-y:auto;border:1px solid #eee;border-radius:6px}'
    + '<\/style><\/head><body>'
    + '<label><input type="checkbox" id="recvOnly">只匯出「已查收」的訂單<\/label>'
    + '<div class="sum" id="sum"><\/div>'
    + '<div class="manual" id="manual" style="display:none"><\/div>'
    + '<div class="wrap"><table><thead><tr><th>品項<\/th><th>張數<\/th><th>總數量<\/th><\/tr><\/thead><tbody id="tb"><\/tbody><\/table><\/div>'
    + '<button class="btn" onclick="dl()">⬇️ 下載標籤 CSV<\/button>'
    + '<script>var D=' + payloadJson + ';'
    + 'function cur(){return document.getElementById("recvOnly").checked?D.recv:D.all;}'
    + 'function esc(s){return String(s==null?"":s).replace(/&/g,"&amp;").replace(/</g,"&lt;");}'
    + 'function render(){var d=cur();'
    + 'document.getElementById("sum").innerHTML="訂單 <b>"+d.used+"<\/b> 筆｜標籤共 <b>"+d.labels.length+"<\/b> 張（夾鏈袋 "+d.capsuleCount+" 張、瓶罐 "+d.bottleCount+" 張）";'
    + 'var m=document.getElementById("manual");'
    + 'if(d.manual.length){m.style.display="block";m.innerHTML="⚠️ 組合品項請手動做標籤：<br>"+d.manual.map(function(x){return esc(x[0])+" × "+x[1]+" 組";}).join("<br>");}else{m.style.display="none";}'
    + 'document.getElementById("tb").innerHTML=d.stats.map(function(r){return "<tr><td>"+esc(r[0])+"<\/td><td>"+r[1]+"<\/td><td>"+r[2]+"<\/td><\/tr>";}).join("")||"<tr><td colspan=3>沒有資料<\/td><\/tr>";}'
    + 'function dl(){var d=cur();if(!d.labels.length){alert("沒有可匯出的標籤");return;}'
    + 'var lines=[["品項","數量","說明","注意事項"]].concat(d.labels).map(function(r){'
    + 'return r.map(function(f){return String(f==null?"":f).replace(/"/g,String.fromCharCode(34,34));})'
    + '.map(function(f){return String.fromCharCode(34)+f+String.fromCharCode(34);}).join(",");});'
    + 'var csv="\\ufeff"+lines.join("\\r\\n");'
    + 'var a=document.createElement("a");'
    + 'a.href="data:text/csv;charset=utf-8,"+encodeURIComponent(csv);'
    + 'a.download="標籤_"+D.sheetName.replace(/[\\\\\\/:*?"<>|]/g,"-")+(document.getElementById("recvOnly").checked?"_已查收":"")+".csv";'
    + 'document.body.appendChild(a);a.click();document.body.removeChild(a);}'
    + 'document.getElementById("recvOnly").addEventListener("change",render);render();'
    + '<\/script><\/body><\/html>';
}
