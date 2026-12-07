/**
 * ==============================================================================
 * 115四上社會 4-1《生活的作息》心智圖作業 — Google Sheets + Apps Script API
 * ==============================================================================
 *
 * 📋 快速部署教學（3 分鐘完成）：
 * 1. 開啟 Google 雲端硬碟 ➔ 新增「Google 試算表」，命名為《115四上社會4-1_心智圖批閱庫》。
 * 2. 點選上方功能表「擴充功能」➔「Apps Script」。
 * 3. 刪除編輯器內預設程式碼，貼上本檔案全部內容並存檔。
 * 4. 點擊右上角「部署」➔「新增部署」➔ 類型選「網頁應用程式 (Web App)」：
 *    - 執行身分：我（您的 Google 帳號）
 *    - 存取權限：任何人 (Anyone)
 * 5. 複製產生的 Web App URL（https://script.google.com/macros/s/.../exec），
 *    貼入 index.html 與 teacher.html 內的 DEFAULT_GAS_URL（或於網頁設定鈕貼上）即可！
 */

var SHEET_NAME = "社會4-1心智圖作答總表";
var ROSTER_SHEET_NAME = "學生名冊對照";

// 4年3班 28 人帳號 ↔ 班級座號對照表（沿用海底探險 GAS，僅記錄班級座號，不儲存真實姓名與密碼）
var ACCOUNT_SEAT_MAP = {
  "359991": "4年3班 01號 (40301)", "112-112003": "4年3班 01號 (40301)", "40301": "4年3班 01號 (40301)", "1": "4年3班 01號 (40301)", "01": "4年3班 01號 (40301)",
  "344351": "4年3班 02號 (40302)", "112-112029": "4年3班 02號 (40302)", "40302": "4年3班 02號 (40302)", "2": "4年3班 02號 (40302)", "02": "4年3班 02號 (40302)",
  "976225": "4年3班 03號 (40303)", "112-112111": "4年3班 03號 (40303)", "40303": "4年3班 03號 (40303)", "3": "4年3班 03號 (40303)", "03": "4年3班 03號 (40303)",
  "548271": "4年3班 04號 (40304)", "112-112191": "4年3班 04號 (40304)", "40304": "4年3班 04號 (40304)", "4": "4年3班 04號 (40304)", "04": "4年3班 04號 (40304)",
  "735831": "4年3班 05號 (40305)", "112-112084": "4年3班 05號 (40305)", "40305": "4年3班 05號 (40305)", "5": "4年3班 05號 (40305)", "05": "4年3班 05號 (40305)",
  "588430": "4年3班 06號 (40306)", "112-112085": "4年3班 06號 (40306)", "40306": "4年3班 06號 (40306)", "6": "4年3班 06號 (40306)", "06": "4年3班 06號 (40306)",
  "854580": "4年3班 07號 (40307)", "112-112224": "4年3班 07號 (40307)", "40307": "4年3班 07號 (40307)", "7": "4年3班 07號 (40307)", "07": "4年3班 07號 (40307)",
  "533272": "4年3班 08號 (40308)", "112-112033": "4年3班 08號 (40308)", "40308": "4年3班 08號 (40308)", "8": "4年3班 08號 (40308)", "08": "4年3班 08號 (40308)",
  "086025": "4年3班 09號 (40309)", "112-112088": "4年3班 09號 (40309)", "40309": "4年3班 09號 (40309)", "9": "4年3班 09號 (40309)", "09": "4年3班 09號 (40309)",
  "553023": "4年3班 10號 (40310)", "112-112060": "4年3班 10號 (40310)", "40310": "4年3班 10號 (40310)", "10": "4年3班 10號 (40310)",
  "972137": "4年3班 11號 (40311)", "112-112115": "4年3班 11號 (40311)", "40311": "4年3班 11號 (40311)", "11": "4年3班 11號 (40311)",
  "585099": "4年3班 12號 (40312)", "112-112169": "4年3班 12號 (40312)", "40312": "4年3班 12號 (40312)", "12": "4年3班 12號 (40312)",
  "189573": "4年3班 13號 (40313)", "112-112037": "4年3班 13號 (40313)", "40313": "4年3班 13號 (40313)", "13": "4年3班 13號 (40313)",
  "786339": "4年3班 14號 (40314)", "112-112146": "4年3班 14號 (40314)", "40314": "4年3班 14號 (40314)", "14": "4年3班 14號 (40314)",
  "799530": "4年3班 15號 (40315)", "112-112015": "4年3班 15號 (40315)", "40315": "4年3班 15號 (40315)", "15": "4年3班 15號 (40315)",
  "593180": "4年3班 16號 (40316)", "112-112016": "4年3班 16號 (40316)", "40316": "4年3班 16號 (40316)", "16": "4年3班 16號 (40316)",
  "356249": "4年3班 17號 (40317)", "112-112097": "4年3班 17號 (40317)", "40317": "4年3班 17號 (40317)", "17": "4年3班 17號 (40317)",
  "577547": "4年3班 18號 (40318)", "112-112204": "4年3班 18號 (40318)", "40318": "4年3班 18號 (40318)", "18": "4年3班 18號 (40318)",
  "561382": "4年3班 19號 (40319)", "112-112125": "4年3班 19號 (40319)", "40319": "4年3班 19號 (40319)", "19": "4年3班 19號 (40319)",
  "890861": "4年3班 20號 (40320)", "112-112205": "4年3班 20號 (40320)", "40320": "4年3班 20號 (40320)", "20": "4年3班 20號 (40320)",
  "365962": "4年3班 21號 (40321)", "112-112070": "4年3班 21號 (40321)", "40321": "4年3班 21號 (40321)", "21": "4年3班 21號 (40321)",
  "372424": "4年3班 22號 (40322)", "112-112050": "4年3班 22號 (40322)", "40322": "4年3班 22號 (40322)", "22": "4年3班 22號 (40322)",
  "194665": "4年3班 23號 (40323)", "112-112078": "4年3班 23號 (40323)", "40323": "4年3班 23號 (40323)", "23": "4年3班 23號 (40323)",
  "098586": "4年3班 24號 (40324)", "112-112025": "4年3班 24號 (40324)", "40324": "4年3班 24號 (40324)", "24": "4年3班 24號 (40324)",
  "394375": "4年3班 25號 (40325)", "112-112185": "4年3班 25號 (40325)", "40325": "4年3班 25號 (40325)", "25": "4年3班 25號 (40325)",
  "532259": "4年3班 26號 (40326)", "112-112187": "4年3班 26號 (40326)", "40326": "4年3班 26號 (40326)", "26": "4年3班 26號 (40326)",
  "339489": "4年3班 27號 (40327)", "112-112214": "4年3班 27號 (40327)", "40327": "4年3班 27號 (40327)", "27": "4年3班 27號 (40327)",
  "276252": "4年3班 28號 (40328)", "112-112237": "4年3班 28號 (40328)", "40328": "4年3班 28號 (40328)", "28": "4年3班 28號 (40328)"
};

var HEADERS = [
  "帳號/座號ID", "班級座號", "最後更新時間", "完成格數", "錯誤重寫次數",
  "心智圖JSON", "教師等第", "教師評語", "批閱時間"
];

function resolveStudentSeatLabel(ss, userId) {
  var raw = String(userId || "").trim().toLowerCase();
  var prefix = raw.replace(/@st\.tc\.edu\.tw$/i, "");

  // 1. 若試算表內有自訂「學生名冊對照」分頁則優先讀取
  if (ss) {
    var rs = ss.getSheetByName(ROSTER_SHEET_NAME);
    if (rs) {
      var rData = rs.getDataRange().getValues();
      if (rData.length > 1) {
        var hdr = rData[0].map(function(h) { return String(h || "").trim(); });
        var iSeat = hdr.indexOf("座號"), iCls = hdr.indexOf("班級"), iAcct = hdr.indexOf("帳號");
        for (var i = 1; i < rData.length; i++) {
          var acct = iAcct >= 0 ? String(rData[i][iAcct] || "").trim().toLowerCase() : "";
          if (acct && (acct === raw || acct === prefix)) {
            var sNum = iSeat >= 0 ? Number(rData[i][iSeat]) : 0;
            var cNum = iCls >= 0 ? Number(rData[i][iCls]) : 3;
            if (sNum > 0) {
              var pad = sNum < 10 ? "0" + sNum : String(sNum);
              return "4年" + cNum + "班 " + pad + "號 (40" + cNum + pad + ")";
            }
          }
        }
      }
    }
  }

  // 2. 內建 4-3 對照表（支援前導零補齊 6 碼）
  if (ACCOUNT_SEAT_MAP[raw]) return ACCOUNT_SEAT_MAP[raw];
  if (ACCOUNT_SEAT_MAP[prefix]) return ACCOUNT_SEAT_MAP[prefix];
  if (/^\d{1,5}$/.test(prefix)) {
    var padded6 = ("000000" + prefix).slice(-6);
    if (ACCOUNT_SEAT_MAP[padded6]) return ACCOUNT_SEAT_MAP[padded6];
  }
  return "未配對帳號 (" + (prefix || raw || "匿名") + ")";
}

function getOrCreateSheet(ss) {
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e8f0fe");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || "check";
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(ss);

  if (action === "list") {
    var data = sheet.getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      var r = data[i];
      if (!r[0]) continue;
      var parsed = {};
      try { parsed = JSON.parse(r[5] || "{}"); } catch (err) {}
      rows.push({
        rowIndex: i + 1,
        userId: String(r[0]),
        seatLabel: String(r[1]),
        updatedAt: String(r[2]),
        completedCount: Number(r[3] || 0),
        wrongCount: Number(r[4] || 0),
        answers: parsed,
        grade: String(r[6] || ""),
        comment: String(r[7] || ""),
        gradedAt: String(r[8] || "")
      });
    }
    return jsonResponse({ status: "ok", count: rows.length, records: rows });
  }

  return jsonResponse({
    status: "ok",
    appName: "115四上社會 4-1《生活的作息》心智圖批閱 API",
    time: new Date().toISOString()
  });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    var action = body.action || "submit";
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = getOrCreateSheet(ss);
    var nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd HH:mm:ss");

    if (action === "grade") {
      // 教師批閱回寫評語與等第
      var targetId = String(body.userId || "").trim();
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === targetId) {
          sheet.getRange(i + 1, 7, 1, 3).setValues([[
            String(body.grade || ""),
            String(body.comment || ""),
            nowStr
          ]]);
          return jsonResponse({ status: "ok", action: "grade", userId: targetId, gradedAt: nowStr });
        }
      }
      return jsonResponse({ status: "error", message: "找不到該學生作答紀錄：" + targetId });
    }

    // 學生提交心智圖（同帳號覆寫更新，不重複堆疊）
    var userId = String(body.userId || "").trim();
    if (!userId) return jsonResponse({ status: "error", message: "缺少學生帳號或座號" });
    var seatLabel = resolveStudentSeatLabel(ss, userId);
    var answersJson = JSON.stringify(body.answers || {});
    var completedCount = Number(body.completedCount || 0);
    var wrongCount = Number(body.wrongCount || 0);

    var all = sheet.getDataRange().getValues();
    var foundRow = -1;
    for (var r = 1; r < all.length; r++) {
      if (String(all[r][0]).trim().toLowerCase() === userId.toLowerCase()) {
        foundRow = r + 1;
        break;
      }
    }

    if (foundRow > 0) {
      sheet.getRange(foundRow, 2, 1, 5).setValues([[seatLabel, nowStr, completedCount, wrongCount, answersJson]]);
    } else {
      sheet.appendRow([userId, seatLabel, nowStr, completedCount, wrongCount, answersJson, "", "", ""]);
    }

    return jsonResponse({
      status: "ok",
      action: "submit",
      userId: userId,
      seatLabel: seatLabel,
      updatedAt: nowStr
    });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}
