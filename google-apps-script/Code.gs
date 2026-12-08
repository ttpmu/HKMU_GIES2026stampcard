/**
 * 樂齡科技博覽 2026 電子印花卡 — Google Sheets 動態問卷管理 + 順排流水號後端（Google Apps Script）
 *
 * 自動管理 3 個工作表分頁：
 * 1. 「參加者紀錄」：按註冊時間順排 3 位數流水號（001, 002, 003...），每位參加者固定同一列。
 * 2. 「問卷題目」：工作人員直接在此分頁新增／修改／貼上題目（支援 單選、多選、量表、簡答），
 *                  改完免改程式碼、免重部署，手機重整網頁自動載入最新問卷！
 * 3. 「問卷回覆明細」：逐題記錄每位參加者（依流水號）的每一題答案，方便直接匯入 Excel 樞紐分析或 SPSS。
 */

var SHEET_RECORDS = "參加者紀錄";
var SHEET_QUESTIONS = "問卷題目";
var SHEET_DETAILS = "問卷回覆明細";
var TIMEZONE = "Asia/Hong_Kong";
var SYNC_SECRET = "";

var RECORD_HEADERS = [
  "流水號",
  "註冊時間",
  "名稱",
  "性別",
  "年齡",
  "印花進度",
  "印花1(太極)時間",
  "印花2(太極電玩調查)時間",
  "太極電玩調查回覆",
  "印花3(問卷二)時間",
  "問卷二回覆",
  "人員認證時間",
  "備註"
];

var QUESTION_HEADERS = [
  "站別",
  "題號",
  "題型",
  "必填",
  "中文題目",
  "中文選項(用|分隔)",
  "英文題目",
  "英文選項(用|分隔)"
];

var DEFAULT_QUESTIONS = [
  [
    "survey1",
    1,
    "單選",
    "是",
    "請問您目前對本次太極電玩體驗的滿意度？",
    "非常滿意|滿意|普通|還可更好",
    "How satisfied are you with the Tai Chi exergame experience?",
    "Very Satisfied|Satisfied|Neutral|Could Improve"
  ],
  [
    "survey1",
    2,
    "量表",
    "是",
    "請問您覺得太極電玩介面與動作指引是否容易跟隨？（1=非常困難，5=非常容易）",
    "非常困難|非常容易",
    "How easy was it to follow the Tai Chi game instructions? (1=Very hard, 5=Very easy)",
    "Very hard|Very easy"
  ],
  [
    "survey2",
    1,
    "單選",
    "是",
    "您今天最喜歡活動中的哪個環節？",
    "太極互動|場地氛圍|工作人員服務|整體流程",
    "Which part of today's event did you enjoy the most?",
    "Tai Chi Session|Atmosphere|Staff Service|Overall Flow"
  ]
];

var DETAIL_HEADERS = [
  "送出時間",
  "流水號",
  "參加者名稱",
  "站別",
  "題號",
  "題目",
  "回覆內容"
];

/**
 * GET 接口：
 * - ?action=questions：讀取「問卷題目」分頁並回傳最新題目 JSON（若分頁未建會自動建立示範題目）
 * - 無參數：服務健康檢查
 */
function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = String(params.action || "").trim().toLowerCase();

    var recordSheet = getOrCreateRecordSheet();
    var questionSheet = getOrCreateQuestionSheet();

    if (action === "questions") {
      var surveys = readQuestionsFromSheet(questionSheet);
      return jsonOutput({
        ok: true,
        sheetName: SHEET_QUESTIONS,
        updatedAt: formatNow(),
        surveys: surveys
      });
    }

    return jsonOutput({
      ok: true,
      service: "ERC_gies2026 Google Sheets Sequential Serial & Dynamic Survey Backend",
      sheetName: SHEET_RECORDS,
      questionSheetName: SHEET_QUESTIONS,
      totalRows: Math.max(0, recordSheet.getLastRow() - 1)
    });
  } catch (err) {
    return jsonOutput({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

/**
 * POST 接口：
 * - action === "register"      ：順排配發 3 位數流水號（001, 002...）並寫入「參加者紀錄」新列
 * - action === "submit_survey" ：即時更新「參加者紀錄」同一列＋將各題答案寫入「問卷回覆明細」
 * - action === "verify"（預設）：工作人員核銷完成，更新「參加者紀錄」同一列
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

    var action = String(payload.action || "verify").trim().toLowerCase();
    var rec = payload.record || payload;
    var sheet = getOrCreateRecordSheet();
    getOrCreateQuestionSheet();

    // 1. 新用戶註冊：按時間順排配發 3 位數純數字流水號
    if (action === "register") {
      if (!rec.name) {
        return jsonOutput({ ok: false, error: "Missing required field (name)" });
      }

      var nextSerial = getNextSequentialSerial(sheet);
      var regTime = rec.registeredAt || formatNow();
      var newRowIndex = sheet.getLastRow() + 1;

      var newRow = [
        nextSerial,
        regTime,
        String(rec.name || ""),
        String(rec.gender || ""),
        rec.age ? String(rec.age) : "未填寫",
        "0/3",
        "",
        "",
        "",
        "",
        "",
        "",
        ""
      ];

      sheet.getRange(newRowIndex, 1).setNumberFormat("@");
      sheet.getRange(newRowIndex, 1, 1, RECORD_HEADERS.length).setValues([newRow]);

      return jsonOutput({
        ok: true,
        action: "register",
        serial: nextSerial,
        row: newRowIndex,
        registeredAt: regTime
      });
    }

    // 2. 送出問卷（第2站 太極電玩調查 / 第3站 問卷二）：更新參加者同一列 + 寫入逐題明細分頁
    if (action === "submit_survey") {
      var stationKey = normalizeStationKey(rec.station || "");
      if (!stationKey) {
        return jsonOutput({ ok: false, error: "Invalid station key" });
      }

      var serial = normalizeSerial(rec.serial || rec.userId || "");
      var rowIndex = serial ? findRowBySerial(sheet, serial) : -1;

      if (rowIndex <= 1) {
        serial = getNextSequentialSerial(sheet);
        rowIndex = sheet.getLastRow() + 1;
        var baseRow = [
          serial,
          rec.registeredAt || formatNow(),
          String(rec.name || ""),
          String(rec.gender || ""),
          rec.age ? String(rec.age) : "未填寫",
          rec.progress || "1/3",
          rec.stamp1_taichi_time || "",
          rec.stamp2_survey1_time || "",
          rec.survey1_answer || "",
          rec.stamp3_survey2_time || "",
          rec.survey2_answer || "",
          "",
          ""
        ];
        sheet.getRange(rowIndex, 1).setNumberFormat("@");
        sheet.getRange(rowIndex, 1, 1, RECORD_HEADERS.length).setValues([baseRow]);
      } else {
        var existingRow = sheet.getRange(rowIndex, 1, 1, RECORD_HEADERS.length).getDisplayValues()[0];
        if (stationKey === "survey1") {
          existingRow[7] = rec.stampedAt || formatNow();
          existingRow[8] = rec.summary || rec.survey1_answer || "";
        } else if (stationKey === "survey2") {
          existingRow[9] = rec.stampedAt || formatNow();
          existingRow[10] = rec.summary || rec.survey2_answer || "";
        }
        if (rec.progress) existingRow[5] = String(rec.progress);
        sheet.getRange(rowIndex, 1).setNumberFormat("@");
        sheet.getRange(rowIndex, 1, 1, RECORD_HEADERS.length).setValues([existingRow]);
      }

      // 寫入「問卷回覆明細」分頁（方便研究統計與 SPSS 匯入）
      if (Array.isArray(rec.answers) && rec.answers.length > 0) {
        var detailSheet = getOrCreateDetailSheet();
        var stationLabel = stationKey === "survey1" ? "太極電玩調查" : "問卷二";
        var submittedAt = rec.stampedAt || formatNow();
        var detailRows = [];
        for (var i = 0; i < rec.answers.length; i++) {
          var ans = rec.answers[i] || {};
          detailRows.push([
            submittedAt,
            serial,
            String(rec.name || ""),
            stationLabel,
            String(ans.qNo || (i + 1)),
            String(ans.question || ""),
            String(ans.answer || "")
          ]);
        }
        var startRow = detailSheet.getLastRow() + 1;
        detailSheet.getRange(startRow, 2, detailRows.length, 1).setNumberFormat("@");
        detailSheet.getRange(startRow, 1, detailRows.length, DETAIL_HEADERS.length).setValues(detailRows);
      }

      return jsonOutput({
        ok: true,
        action: "submit_survey",
        serial: serial,
        row: rowIndex
      });
    }

    // 3. 工作人員核銷完成：依流水號更新同一列
    var incomingSerial = normalizeSerial(rec.serial || rec.userId || "");
    var existingRowIndex = incomingSerial ? findRowBySerial(sheet, incomingSerial) : -1;

    if (existingRowIndex > 1) {
      var prev = sheet.getRange(existingRowIndex, 1, 1, RECORD_HEADERS.length).getDisplayValues()[0];
      var updatedRow = [
        incomingSerial,
        prev[1] || rec.registeredAt || formatNow(),
        rec.name || prev[2] || "",
        rec.gender || prev[3] || "",
        rec.age ? String(rec.age) : (prev[4] || "未填寫"),
        rec.progress || prev[5] || "",
        rec.stamp1_taichi_time || prev[6] || "尚未蓋章",
        rec.stamp2_survey1_time || prev[7] || "尚未蓋章",
        rec.survey1_answer || prev[8] || "-",
        rec.stamp3_survey2_time || prev[9] || "尚未蓋章",
        rec.survey2_answer || prev[10] || "-",
        rec.verifiedAt || formatNow(),
        rec.note || prev[12] || "感謝參與本次活動！"
      ];

      sheet.getRange(existingRowIndex, 1).setNumberFormat("@");
      sheet.getRange(existingRowIndex, 1, 1, RECORD_HEADERS.length).setValues([updatedRow]);

      return jsonOutput({
        ok: true,
        action: "verify",
        serial: incomingSerial,
        row: existingRowIndex
      });
    }

    var assignedSerial = getNextSequentialSerial(sheet);
    var appendRowIndex = sheet.getLastRow() + 1;
    var fullRow = [
      assignedSerial,
      rec.registeredAt || formatNow(),
      String(rec.name || ""),
      String(rec.gender || ""),
      rec.age ? String(rec.age) : "未填寫",
      rec.progress || "",
      rec.stamp1_taichi_time || "尚未蓋章",
      rec.stamp2_survey1_time || "尚未蓋章",
      rec.survey1_answer || "-",
      rec.stamp3_survey2_time || "尚未蓋章",
      rec.survey2_answer || "-",
      rec.verifiedAt || formatNow(),
      rec.note || "感謝參與本次活動！"
    ];

    sheet.getRange(appendRowIndex, 1).setNumberFormat("@");
    sheet.getRange(appendRowIndex, 1, 1, RECORD_HEADERS.length).setValues([fullRow]);

    return jsonOutput({
      ok: true,
      action: "verify",
      serial: assignedSerial,
      row: appendRowIndex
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

function getOrCreateRecordSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_RECORDS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_RECORDS);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(RECORD_HEADERS);
    styleHeaderRow(sheet, RECORD_HEADERS.length, "#0E505B");
    sheet.getRange("A:A").setNumberFormat("@");
  }
  return sheet;
}

function getOrCreateQuestionSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_QUESTIONS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_QUESTIONS);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(QUESTION_HEADERS);
    styleHeaderRow(sheet, QUESTION_HEADERS.length, "#166D79");
    sheet.getRange(2, 1, DEFAULT_QUESTIONS.length, QUESTION_HEADERS.length).setValues(DEFAULT_QUESTIONS);
  }
  return sheet;
}

function getOrCreateDetailSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_DETAILS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DETAILS);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(DETAIL_HEADERS);
    styleHeaderRow(sheet, DETAIL_HEADERS.length, "#1B7A6E");
    sheet.getRange("B:B").setNumberFormat("@");
  }
  return sheet;
}

function styleHeaderRow(sheet, colCount, bgHex) {
  var headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange.setFontWeight("bold");
  headerRange.setBackground(bgHex);
  headerRange.setFontColor("#FFFFFF");
  headerRange.setHorizontalAlignment("center");
  sheet.setFrozenRows(1);
}

function readQuestionsFromSheet(sheet) {
  var result = { survey1: [], survey2: [] };
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return result;

  var rows = sheet.getRange(2, 1, lastRow - 1, QUESTION_HEADERS.length).getDisplayValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var station = normalizeStationKey(r[0]);
    var qZh = String(r[4] || "").trim();
    var qEn = String(r[6] || "").trim() || qZh;
    if (!station || !qZh) continue;

    var qNo = parseInt(String(r[1] || "").trim(), 10);
    if (isNaN(qNo)) qNo = result[station].length + 1;

    var typeKey = normalizeQuestionType(r[2]);
    var scaleRange = typeKey === "scale" ? parseScaleRangeFromType(r[2]) : null;
    var reqRaw = String(r[3] || "是").trim().toLowerCase();
    var required = !(reqRaw === "否" || reqRaw === "no" || reqRaw === "false" || reqRaw === "0" || reqRaw === "選填");

    var optsZh = splitOptions(r[5]);
    var optsEn = splitOptions(r[7]);
    if (optsEn.length === 0) optsEn = optsZh;

    var qObj = {
      qNo: qNo,
      type: typeKey,
      required: required,
      questionZh: qZh,
      optionsZh: optsZh,
      questionEn: qEn,
      optionsEn: optsEn
    };
    if (scaleRange) {
      qObj.scaleMin = scaleRange.min;
      qObj.scaleMax = scaleRange.max;
    }
    result[station].push(qObj);
  }

  result.survey1.sort(function (a, b) { return a.qNo - b.qNo; });
  result.survey2.sort(function (a, b) { return a.qNo - b.qNo; });
  return result;
}

function normalizeStationKey(raw) {
  var s = String(raw || "").trim().toLowerCase();
  if (s === "survey1" || s === "1" || s === "第2站" || s.indexOf("太極電玩") !== -1 || s.indexOf("問卷一") !== -1) {
    return "survey1";
  }
  if (s === "survey2" || s === "2" || s === "第3站" || s.indexOf("問卷二") !== -1) {
    return "survey2";
  }
  return "";
}

function normalizeQuestionType(raw) {
  var s = String(raw || "").trim().toLowerCase();
  if (s === "multi" || s === "checkbox" || s.indexOf("多選") !== -1 || s.indexOf("複選") !== -1) return "multi";
  if (s === "scale" || s === "likert" || s.indexOf("量表") !== -1 || s.indexOf("評分") !== -1) return "scale";
  if (s === "text" || s === "open" || s.indexOf("簡答") !== -1 || s.indexOf("文字") !== -1 || s.indexOf("填空") !== -1) return "text";
  return "single";
}

function parseScaleRangeFromType(raw) {
  var s = String(raw || "").trim();
  var m = s.match(/(\d{1,2})\s*[-–—~～至到]\s*(\d{1,2})/);
  if (!m) return null;
  var min = parseInt(m[1], 10);
  var max = parseInt(m[2], 10);
  if (isNaN(min) || isNaN(max) || max <= min || (max - min) > 20) return null;
  return { min: min, max: max };
}

function splitOptions(raw) {
  var str = String(raw || "").trim();
  if (!str) return [];
  return str.split(/[|｜]/).map(function (item) {
    return item.trim();
  }).filter(function (item) {
    return item.length > 0;
  });
}

function getNextSequentialSerial(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return "001";

  var serialCells = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  var maxNum = 0;
  for (var i = 0; i < serialCells.length; i++) {
    var val = String(serialCells[i][0] || "").trim();
    if (/^\d+$/.test(val)) {
      var n = parseInt(val, 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return padSerial3(maxNum + 1);
}

function normalizeSerial(raw) {
  var s = String(raw === null || raw === undefined ? "" : raw).trim();
  if (!/^\d{1,5}$/.test(s)) return "";
  var n = parseInt(s, 10);
  if (isNaN(n) || n <= 0) return "";
  return padSerial3(n);
}

function padSerial3(num) {
  var str = String(num);
  while (str.length < 3) {
    str = "0" + str;
  }
  return str;
}

function findRowBySerial(sheet, targetSerial) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  var serialCells = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  for (var i = 0; i < serialCells.length; i++) {
    if (normalizeSerial(serialCells[i][0]) === targetSerial) {
      return i + 2;
    }
  }
  return -1;
}

function formatNow() {
  return Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
