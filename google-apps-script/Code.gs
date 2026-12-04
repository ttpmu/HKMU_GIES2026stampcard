/**
 * CITY GO COLLECT — Google Drive CSV 自動寫入後端（Google Apps Script）
 *
 * 【部署步驟（約 1 分鐘）】
 * 1. 前往 https://script.google.com/ 登入您的 Google 帳號，點選「新專案」。
 * 2. 將本檔案全部程式碼貼上覆蓋預設內容並按 Ctrl+S 儲存（專案可命名為 CITY GO COLLECT Backend）。
 * 3. （選填）若想設定密鑰，修改下方 SYNC_SECRET；若與 Netlify 搭配，請在 Netlify 填入相同的 SYNC_SECRET。
 * 4. 點選右上角「部署」→「新增部署作業」→ 齒輪選擇「網頁應用程式」：
 *    - 執行身分：「我（您的帳號）」
 *    - 誰可以存取：「所有人」
 * 5. 按「部署」並完成 Google Drive 存取權限授權後，複製產生的「網頁應用程式網址」（結尾為 /exec）。
 *
 * 【自動建立的檔案位置】
 * 首次收到核銷紀錄時，會在您的 Google Drive 根目錄自動建立資料夾 `CITY_GO_COLLECT`
 * 以及內含 UTF-8 BOM 的 `CITY_GO_COLLECT_Records.csv`（Excel 直接開啟繁體中文不亂碼）。
 */

var FOLDER_NAME = "ERC_gies2026";
var CSV_FILE_NAME = "ERC_gies2026_Records.csv";
var SYNC_SECRET = ""; // 選填：若留空則不檢查密鑰；填入後需與 Netlify 環境變數 SYNC_SECRET 一致

var CSV_HEADERS = [
  "用戶編號",
  "名稱",
  "性別",
  "年齡",
  "印花進度",
  "印花1(太極)時間",
  "印花2(問卷一)時間",
  "問卷一回覆",
  "印花3(問卷二)時間",
  "問卷二回覆",
  "人員認證時間",
  "備註"
];

/**
 * 測試端點：在瀏覽器直接打開 Web App URL 可確認服務正常運作
 */
function doGet() {
  return jsonOutput({
    ok: true,
    service: "ERC_gies2026 Google Drive CSV Backend",
    folder: FOLDER_NAME,
    file: CSV_FILE_NAME
  });
}

/**
 * 接收前端 / Netlify Function 送來的核銷 JSON，使用 LockService 避免多人同時寫入衝突
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonOutput({ ok: false, error: "Server busy, please retry" });
  }

  try {
    var rawBody = e && e.postData && e.postData.contents ? e.postData.contents : "";
    if (!rawBody) {
      return jsonOutput({ ok: false, error: "Empty request body" });
    }

    var payload = JSON.parse(rawBody);
    if (SYNC_SECRET && payload.secret !== SYNC_SECRET) {
      return jsonOutput({ ok: false, error: "Invalid sync secret" });
    }

    var rec = payload.record || payload;
    if (!rec.userId || !rec.name) {
      return jsonOutput({ ok: false, error: "Missing required fields (userId, name)" });
    }

    var folder = getOrCreateFolder(FOLDER_NAME);
    var file = getOrCreateCsvFile(folder, CSV_FILE_NAME);

    var rowValues = [
      rec.userId || "",
      rec.name || "",
      rec.gender || "",
      rec.age || "未填寫",
      rec.progress || "",
      rec.stamp1_taichi_time || "尚未蓋章",
      rec.stamp2_survey1_time || "尚未蓋章",
      rec.survey1_answer || "-",
      rec.stamp3_survey2_time || "尚未蓋章",
      rec.survey2_answer || "-",
      rec.verifiedAt || formatNow(),
      rec.note || "感謝參與本次活動！"
    ];

    var newLine = rowValues.map(csvEscape).join(",") + "\r\n";
    var currentContent = file.getBlob().getDataAsString("UTF-8");

    // 確保檔案開頭具備 UTF-8 BOM 與標題列
    if (!currentContent || currentContent.trim() === "") {
      currentContent = "\uFEFF" + CSV_HEADERS.map(csvEscape).join(",") + "\r\n";
    } else if (currentContent.charCodeAt(0) !== 0xFEFF) {
      currentContent = "\uFEFF" + currentContent;
    }
    if (currentContent.slice(-1) !== "\n") {
      currentContent += "\r\n";
    }

    file.setContent(currentContent + newLine);

    return jsonOutput({
      ok: true,
      fileName: file.getName(),
      fileId: file.getId(),
      fileUrl: file.getUrl()
    });
  } catch (err) {
    return jsonOutput({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateFolder(name) {
  var folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(name);
}

function getOrCreateCsvFile(folder, fileName) {
  var files = folder.getFilesByName(fileName);
  if (files.hasNext()) {
    return files.next();
  }
  var initialCsv = "\uFEFF" + CSV_HEADERS.map(csvEscape).join(",") + "\r\n";
  return folder.createFile(fileName, initialCsv, MimeType.CSV);
}

function csvEscape(val) {
  var str = String(val === null || val === undefined ? "" : val);
  return '"' + str.replace(/"/g, '""') + '"';
}

function formatNow() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm:ss");
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
