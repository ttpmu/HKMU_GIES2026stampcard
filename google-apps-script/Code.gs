// ============================================================
// ERC_gies2026 Backend (Hardened & Full-Feature Edition)
//
// 安全與功能說明：
// 1. 強制驗證指令碼屬性 SYNC_SECRET（PropertiesService），使用常數時間比對，密鑰不寫死在程式碼中。
// 2. 防範試算表公式注入（Formula Injection）、控制字元與超長欄位。
// 3. 核銷防篡改：已記錄之姓名／性別／年齡與首次人員認證時間不可被覆蓋。
// 4. 自動管理 4 個工作表分頁：
//    - 「參加者紀錄」：順排 3 位數流水號（001, 002...），每位參加者固定同一列。
//    - 「問卷題目」：支援 單選／多選／量表（含 1-10、0-10 自訂範圍）／簡答，免重部署即時生效。
//    - 「問卷回覆明細」：逐題記錄答案，方便匯入 Excel / SPSS。
//    - 「_audit」：自動寫入稽核與錯誤紀錄。
//
// 設定步驟：
// Apps Script 編輯器左側「專案設定（齒輪）」→「指令碼屬性」→ 新增屬性：
//   屬性名稱：SYNC_SECRET
//   屬性值：  (貼上與 Cloudflare Pages 環境變數完全相同的密鑰)
// ============================================================

var SHEET_RECORDS       = "參加者紀錄";
var SHEET_QUESTIONS     = "問卷題目";
var SHEET_DETAILS       = "問卷回覆明細";
var SHEET_AUDIT         = "_audit";
var SHEET_BACKUP        = "_backup_log";
var DRIVE_BACKUP_FOLDER = "ERC_gies2026_自動備份";
var MAX_DRIVE_BACKUPS   = 48;
var TIMEZONE            = "Asia/Hong_Kong";

var RECORD_HEADERS = [
  "用戶編號",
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
  "狀態"
];

var STATUS_IN_PROGRESS  = "進行中";
var STATUS_COMPLETED    = "已完成";
var STATUS_PARTIAL_GIFT = "未完成但已取紀念品";
var STATUS_LOGGED_OUT   = "未完成(用戶已登出)";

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
    "survey1", 1, "單選", "是",
    "請問您目前對本次太極電玩體驗的滿意度？",
    "非常滿意|滿意|普通|還可更好",
    "How satisfied are you with the Tai Chi exergame experience?",
    "Very Satisfied|Satisfied|Neutral|Could Improve"
  ],
  [
    "survey1", 2, "量表", "是",
    "請問您覺得太極電玩介面與動作指引是否容易跟隨？（1=非常困難，5=非常容易）",
    "非常困難|非常容易",
    "How easy was it to follow the Tai Chi game instructions? (1=Very hard, 5=Very easy)",
    "Very hard|Very easy"
  ],
  [
    "survey2", 1, "單選", "是",
    "您今天最喜歡活動中的哪個環節？",
    "太極互動|場地氛圍|工作人員服務|整體流程",
    "Which part of today's event did you enjoy the most?",
    "Tai Chi Session|Atmosphere|Staff Service|Overall Flow"
  ]
];

var DETAIL_HEADERS = ["送出時間", "用戶編號", "參加者名稱", "站別", "題號", "題目", "回覆內容"];
var AUDIT_HEADERS  = ["時間", "Action", "用戶編號", "結果", "錯誤訊息"];
var BACKUP_HEADERS = ["備份時間", "Action", "用戶編號", "參加者名稱", "完整資料快照(JSON)"];

var VALID_GENDERS  = ["男", "女", "不透露", "其他", "Male", "Female", "Other", "未填寫"];
var VALID_STATIONS = ["survey1", "survey2"];
var MAX_NAME_LEN   = 50;
var MAX_NOTE_LEN   = 200;
var MAX_Q_LEN      = 300;
var MAX_ANS_LEN    = 500;
var MAX_SUM_LEN    = 1000;
var MAX_ANSWERS    = 50;

// ============================================================
// Entry points
// ============================================================

function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = String(params.action || "").trim().toLowerCase();

    assertSecret(params.secret);

    getOrCreateRecordSheet();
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

    // 健康檢查不洩漏工作表名稱與筆數
    return jsonOutput({
      ok: true,
      service: "ERC_gies2026 Backend",
      updatedAt: formatNow()
    });
  } catch (err) {
    writeAudit("GET", "", "error", err && err.message ? err.message : String(err));
    return jsonOutput({ ok: false, error: safeErrorMessage(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonOutput({ ok: false, error: "Server busy, please retry", retryable: true });
  }

  var action = "";
  var serialForLog = "";
  try {
    var payload = parsePayload(e);
    assertSecret(payload.secret);

    action = String(payload.action || "verify").trim().toLowerCase();
    var rec = (payload.record && typeof payload.record === "object" && !Array.isArray(payload.record))
      ? payload.record
      : payload;

    serialForLog = String(rec.serial || rec.userId || "");

    var sheet = getOrCreateRecordSheet();
    assertHeaders(sheet, RECORD_HEADERS);
    getOrCreateQuestionSheet();

    if (action === "list_records") {
      return handleListRecords(sheet);
    }
    if (action === "register") {
      return handleRegister(sheet, rec);
    }
    if (action === "submit_survey") {
      return handleSubmitSurvey(sheet, rec);
    }
    if (action === "logout") {
      return handleLogout(sheet, rec);
    }
    if (action === "verify") {
      return handleVerify(sheet, rec);
    }
    throw new Error("Unsupported action");
  } catch (err) {
    writeAudit(action || "POST", serialForLog, "error", err && err.message ? err.message : String(err));
    return jsonOutput({ ok: false, error: safeErrorMessage(err) });
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// Action handlers
// ============================================================

function handleListRecords(sheet) {
  var lastRow = sheet.getLastRow();
  var rows = [];
  var stats = {
    total: 0,
    completed: 0,
    partialGift: 0,
    loggedOut: 0,
    inProgress: 0
  };

  if (lastRow > 1) {
    var raw = sheet.getRange(2, 1, lastRow - 1, RECORD_HEADERS.length).getDisplayValues();
    for (var i = 0; i < raw.length; i++) {
      var r = raw[i];
      var serial = String(r[0] || "").trim();
      var name   = String(r[2] || "").trim();
      if (!serial && !name) continue;

      var status = String(r[12] || "").trim() || STATUS_IN_PROGRESS;
      stats.total++;
      if (status === STATUS_COMPLETED) stats.completed++;
      else if (status === STATUS_PARTIAL_GIFT) stats.partialGift++;
      else if (status === STATUS_LOGGED_OUT) stats.loggedOut++;
      else stats.inProgress++;

      rows.push({
        serial: serial,
        registeredAt: String(r[1] || ""),
        name: name,
        gender: String(r[3] || ""),
        age: String(r[4] || ""),
        progress: String(r[5] || ""),
        stamp1: String(r[6] || ""),
        stamp2: String(r[7] || ""),
        stamp3: String(r[9] || ""),
        verifiedAt: String(r[11] || ""),
        status: status
      });
    }
  }

  writeAudit("list_records", "", "ok", "count=" + rows.length);

  return jsonOutput({
    ok: true,
    action: "list_records",
    updatedAt: formatNow(),
    stats: stats,
    rows: rows
  });
}

function handleRegister(sheet, rec) {
  var name    = sanitizeName(rec.name);
  var gender  = sanitizeGender(rec.gender);
  var age     = sanitizeAge(rec.age);
  var regTime = sanitizeTime(rec.registeredAt) || formatNow();

  var nextSerial  = getNextSequentialSerial(sheet);
  var newRowIndex = sheet.getLastRow() + 1;

  var row = buildRecordRow({
    serial: nextSerial,
    registeredAt: regTime,
    name: name,
    gender: gender,
    age: age,
    progress: "0/3",
    stamp1_taichi_time: "",
    stamp2_survey1_time: "",
    survey1_answer: "",
    stamp3_survey2_time: "",
    survey2_answer: "",
    verifiedAt: "",
    status: STATUS_IN_PROGRESS
  });

  sheet.getRange(newRowIndex, 1).setNumberFormat("@");
  sheet.getRange(newRowIndex, 1, 1, RECORD_HEADERS.length).setValues([row]);

  appendBackupLog("register", nextSerial, name, { row: row });
  writeAudit("register", nextSerial, "ok", "");

  return jsonOutput({
    ok: true,
    action: "register",
    serial: nextSerial,
    row: newRowIndex,
    registeredAt: regTime
  });
}

function handleSubmitSurvey(sheet, rec) {
  var stationKey = normalizeStationKey(rec.station || "");
  if (VALID_STATIONS.indexOf(stationKey) === -1) {
    throw new Error("Invalid station key");
  }

  var serial = normalizeSerial(rec.serial || rec.userId || "");
  var rowIndex = serial ? findRowBySerial(sheet, serial) : -1;
  var stampedAt = sanitizeTime(rec.stampedAt) || formatNow();
  var summary = sanitizeText(rec.summary || rec[stationKey + "_answer"] || "", MAX_SUM_LEN);
  var participantName = "";

  if (rowIndex > 1) {
    var existingRow = sheet.getRange(rowIndex, 1, 1, RECORD_HEADERS.length).getDisplayValues()[0];
    if (stationKey === "survey1") {
      existingRow[7] = stampedAt;
      existingRow[8] = summary;
    } else {
      existingRow[9] = stampedAt;
      existingRow[10] = summary;
    }
    var p = sanitizeProgress(rec.progress);
    if (p) existingRow[5] = p;

    sheet.getRange(rowIndex, 1).setNumberFormat("@");
    sheet.getRange(rowIndex, 1, 1, RECORD_HEADERS.length).setValues([existingRow]);
    participantName = sanitizeText(rec.name || existingRow[2] || "", MAX_NAME_LEN);
  } else {
    // 現場網路短暫中斷時若註冊尚未入表，只要帶有合法姓名仍補建一筆，避免遺失問卷
    var fallbackName = sanitizeName(rec.name);
    serial = getNextSequentialSerial(sheet);
    rowIndex = sheet.getLastRow() + 1;
    var baseRow = buildRecordRow({
      serial: serial,
      registeredAt: sanitizeTime(rec.registeredAt) || formatNow(),
      name: fallbackName,
      gender: sanitizeGender(rec.gender),
      age: sanitizeAge(rec.age),
      progress: sanitizeProgress(rec.progress) || "1/3",
      stamp1_taichi_time: sanitizeTime(rec.stamp1_taichi_time),
      stamp2_survey1_time: stationKey === "survey1" ? stampedAt : sanitizeTime(rec.stamp2_survey1_time),
      survey1_answer: stationKey === "survey1" ? summary : sanitizeText(rec.survey1_answer || "", MAX_SUM_LEN),
      stamp3_survey2_time: stationKey === "survey2" ? stampedAt : sanitizeTime(rec.stamp3_survey2_time),
      survey2_answer: stationKey === "survey2" ? summary : sanitizeText(rec.survey2_answer || "", MAX_SUM_LEN),
      verifiedAt: "",
      status: STATUS_IN_PROGRESS
    });
    sheet.getRange(rowIndex, 1).setNumberFormat("@");
    sheet.getRange(rowIndex, 1, 1, RECORD_HEADERS.length).setValues([baseRow]);
    participantName = fallbackName;
    writeAudit("submit_survey:auto-register", serial, "ok", "");
  }

  // 寫入「問卷回覆明細」分頁（方便 Excel / SPSS 分析）
  if (Array.isArray(rec.answers) && rec.answers.length > 0) {
    if (rec.answers.length > MAX_ANSWERS) throw new Error("Too many answers");

    var detailSheet = getOrCreateDetailSheet();
    assertHeaders(detailSheet, DETAIL_HEADERS);
    var stationLabel = stationKey === "survey1" ? "太極電玩調查" : "問卷二";
    var detailRows = [];

    for (var i = 0; i < rec.answers.length; i++) {
      var ans = (rec.answers[i] && typeof rec.answers[i] === "object") ? rec.answers[i] : {};
      var qNo = ans.qNo !== undefined ? parseInt(ans.qNo, 10) : (i + 1);
      if (!isFinite(qNo) || qNo < 0) qNo = i + 1;
      detailRows.push([
        stampedAt,
        serial,
        participantName,
        stationLabel,
        String(qNo),
        sanitizeText(ans.question || "", MAX_Q_LEN),
        sanitizeText(ans.answer || "", MAX_ANS_LEN)
      ]);
    }

    var startRow = detailSheet.getLastRow() + 1;
    detailSheet.getRange(startRow, 2, detailRows.length, 1).setNumberFormat("@");
    detailSheet.getRange(startRow, 1, detailRows.length, DETAIL_HEADERS.length).setValues(detailRows);
  }

  appendBackupLog("submit_survey:" + stationKey, serial, participantName, {
    station: stationKey,
    stampedAt: stampedAt,
    summary: summary,
    answers: Array.isArray(rec.answers) ? rec.answers : []
  });
  writeAudit("submit_survey:" + stationKey, serial, "ok", "");

  return jsonOutput({ ok: true, action: "submit_survey", serial: serial, row: rowIndex });
}

function resolveVerifyStatus(progress, rec) {
  var p = sanitizeProgress(progress);
  if (p === "3/3") return STATUS_COMPLETED;
  return STATUS_PARTIAL_GIFT;
}

function handleLogout(sheet, rec) {
  var incomingSerial   = normalizeSerial(rec.serial || rec.userId || "");
  var existingRowIndex = incomingSerial ? findRowBySerial(sheet, incomingSerial) : -1;

  if (existingRowIndex > 1) {
    var prev = sheet.getRange(existingRowIndex, 1, 1, RECORD_HEADERS.length).getDisplayValues()[0];
    // 若已由人員核銷完成，則不覆蓋「已完成」或「未完成但已取紀念品」狀態
    if (prev[11] && prev[11].trim()) {
      writeAudit("logout(skip_verified)", incomingSerial, "ok", "");
      return jsonOutput({ ok: true, action: "logout", serial: incomingSerial, row: existingRowIndex });
    }

    var updatedRow = buildRecordRow({
      serial: incomingSerial,
      registeredAt: prev[1] || sanitizeTime(rec.registeredAt) || formatNow(),
      name: (prev[2] && prev[2].trim()) ? prev[2] : sanitizeText(rec.name || "", MAX_NAME_LEN),
      gender: (prev[3] && prev[3].trim() && prev[3] !== "未填寫") ? prev[3] : sanitizeGender(rec.gender),
      age: (prev[4] && prev[4].trim() && prev[4] !== "未填寫") ? prev[4] : sanitizeAge(rec.age),
      progress: sanitizeProgress(rec.progress) || prev[5] || "0/3",
      stamp1_taichi_time: sanitizeTime(rec.stamp1_taichi_time) || prev[6] || "",
      stamp2_survey1_time: sanitizeTime(rec.stamp2_survey1_time) || prev[7] || "",
      survey1_answer: sanitizeText(rec.survey1_answer || "", MAX_SUM_LEN) || prev[8] || "",
      stamp3_survey2_time: sanitizeTime(rec.stamp3_survey2_time) || prev[9] || "",
      survey2_answer: sanitizeText(rec.survey2_answer || "", MAX_SUM_LEN) || prev[10] || "",
      verifiedAt: "",
      status: STATUS_LOGGED_OUT
    });

    sheet.getRange(existingRowIndex, 1).setNumberFormat("@");
    sheet.getRange(existingRowIndex, 1, 1, RECORD_HEADERS.length).setValues([updatedRow]);

    appendBackupLog("logout", incomingSerial, updatedRow[2], { row: updatedRow });
    writeAudit("logout", incomingSerial, "ok", "");

    return jsonOutput({ ok: true, action: "logout", serial: incomingSerial, row: existingRowIndex });
  }

  // 若離線註冊尚未寫入但有姓名，登出時仍記錄為「未完成(用戶已登出)」
  if (rec.name && String(rec.name).trim()) {
    var assignedSerial = getNextSequentialSerial(sheet);
    var appendRowIndex = sheet.getLastRow() + 1;
    var row = buildRecordRow({
      serial: assignedSerial,
      registeredAt: sanitizeTime(rec.registeredAt) || formatNow(),
      name: sanitizeName(rec.name),
      gender: sanitizeGender(rec.gender),
      age: sanitizeAge(rec.age),
      progress: sanitizeProgress(rec.progress) || "0/3",
      stamp1_taichi_time: sanitizeTime(rec.stamp1_taichi_time) || "",
      stamp2_survey1_time: sanitizeTime(rec.stamp2_survey1_time) || "",
      survey1_answer: sanitizeText(rec.survey1_answer || "", MAX_SUM_LEN) || "",
      stamp3_survey2_time: sanitizeTime(rec.stamp3_survey2_time) || "",
      survey2_answer: sanitizeText(rec.survey2_answer || "", MAX_SUM_LEN) || "",
      verifiedAt: "",
      status: STATUS_LOGGED_OUT
    });
    sheet.getRange(appendRowIndex, 1).setNumberFormat("@");
    sheet.getRange(appendRowIndex, 1, 1, RECORD_HEADERS.length).setValues([row]);
    appendBackupLog("logout(append)", assignedSerial, row[2], { row: row });
    writeAudit("logout(append)", assignedSerial, "ok", "");
    return jsonOutput({ ok: true, action: "logout", serial: assignedSerial, row: appendRowIndex });
  }

  return jsonOutput({ ok: true, action: "logout", serial: incomingSerial, row: -1 });
}

function handleVerify(sheet, rec) {
  var incomingSerial   = normalizeSerial(rec.serial || rec.userId || "");
  var existingRowIndex = incomingSerial ? findRowBySerial(sheet, incomingSerial) : -1;

  if (existingRowIndex > 1) {
    var prev = sheet.getRange(existingRowIndex, 1, 1, RECORD_HEADERS.length).getDisplayValues()[0];

    // 核心基本資料與首次核銷時間不覆蓋，防篡改
    var name   = (prev[2] && prev[2].trim()) ? prev[2] : sanitizeName(rec.name || "");
    var gender = (prev[3] && prev[3].trim() && prev[3] !== "未填寫") ? prev[3] : sanitizeGender(rec.gender);
    var age    = (prev[4] && prev[4].trim() && prev[4] !== "未填寫") ? prev[4] : sanitizeAge(rec.age);

    var progress = sanitizeProgress(rec.progress) || prev[5] || "";
    var stamp1   = sanitizeTime(rec.stamp1_taichi_time)  || prev[6] || "尚未蓋章";
    var stamp2   = sanitizeTime(rec.stamp2_survey1_time) || prev[7] || "尚未蓋章";
    var ans1     = sanitizeText(rec.survey1_answer || "", MAX_SUM_LEN) || prev[8] || "-";
    var stamp3   = sanitizeTime(rec.stamp3_survey2_time) || prev[9] || "尚未蓋章";
    var ans2     = sanitizeText(rec.survey2_answer || "", MAX_SUM_LEN) || prev[10] || "-";

    // 首次認證時間鎖定，防止重複領獎覆蓋
    var verifiedAt = (prev[11] && prev[11].trim()) ? prev[11] : (sanitizeTime(rec.verifiedAt) || formatNow());
    var statusText = resolveVerifyStatus(progress, rec);

    var updatedRow = buildRecordRow({
      serial: incomingSerial,
      registeredAt: prev[1] || sanitizeTime(rec.registeredAt) || formatNow(),
      name: name,
      gender: gender,
      age: age,
      progress: progress,
      stamp1_taichi_time: stamp1,
      stamp2_survey1_time: stamp2,
      survey1_answer: ans1,
      stamp3_survey2_time: stamp3,
      survey2_answer: ans2,
      verifiedAt: verifiedAt,
      status: statusText
    });

    sheet.getRange(existingRowIndex, 1).setNumberFormat("@");
    sheet.getRange(existingRowIndex, 1, 1, RECORD_HEADERS.length).setValues([updatedRow]);

    appendBackupLog("verify(update)", incomingSerial, name, { row: updatedRow });
    writeAudit("verify(update)", incomingSerial, "ok", "");

    return jsonOutput({ ok: true, action: "verify", serial: incomingSerial, row: existingRowIndex });
  }

  // 若先前離線註冊未寫入，於核銷時補建新列
  var assignedSerial = getNextSequentialSerial(sheet);
  var appendRowIndex = sheet.getLastRow() + 1;
  var appendProgress = sanitizeProgress(rec.progress) || "";
  var fullRow = buildRecordRow({
    serial: assignedSerial,
    registeredAt: sanitizeTime(rec.registeredAt) || formatNow(),
    name: sanitizeName(rec.name || ""),
    gender: sanitizeGender(rec.gender),
    age: sanitizeAge(rec.age),
    progress: appendProgress,
    stamp1_taichi_time: sanitizeTime(rec.stamp1_taichi_time) || "尚未蓋章",
    stamp2_survey1_time: sanitizeTime(rec.stamp2_survey1_time) || "尚未蓋章",
    survey1_answer: sanitizeText(rec.survey1_answer || "", MAX_SUM_LEN) || "-",
    stamp3_survey2_time: sanitizeTime(rec.stamp3_survey2_time) || "尚未蓋章",
    survey2_answer: sanitizeText(rec.survey2_answer || "", MAX_SUM_LEN) || "-",
    verifiedAt: sanitizeTime(rec.verifiedAt) || formatNow(),
    status: resolveVerifyStatus(appendProgress, rec)
  });

  sheet.getRange(appendRowIndex, 1).setNumberFormat("@");
  sheet.getRange(appendRowIndex, 1, 1, RECORD_HEADERS.length).setValues([fullRow]);

  appendBackupLog("verify(append)", assignedSerial, fullRow[2], { row: fullRow });
  writeAudit("verify(append)", assignedSerial, "ok", "");

  return jsonOutput({ ok: true, action: "verify", serial: assignedSerial, row: appendRowIndex });
}

// ============================================================
// Security / validation
// ============================================================

function getSyncSecret() {
  var s = PropertiesService.getScriptProperties().getProperty("SYNC_SECRET");
  if (!s) throw new Error("Server misconfigured: SYNC_SECRET not set");
  return s;
}

function assertSecret(provided) {
  var expected = getSyncSecret();
  var got = String(provided === null || provided === undefined ? "" : provided);
  if (!timingSafeEqual(got, expected)) {
    throw new Error("Unauthorized");
  }
}

function timingSafeEqual(a, b) {
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

function parsePayload(e) {
  if (!e || !e.postData || !e.postData.contents) throw new Error("Empty request body");
  var p;
  try {
    p = JSON.parse(e.postData.contents);
  } catch (_) {
    throw new Error("Malformed JSON");
  }
  if (p === null || typeof p !== "object" || Array.isArray(p)) {
    throw new Error("Payload must be a JSON object");
  }
  return p;
}

function safeErrorMessage(err) {
  var msg = err && err.message ? String(err.message) : String(err);
  return msg.length > 200 ? msg.slice(0, 200) : msg;
}

// 防範試算表公式注入（=、+、-、@ 開頭觸發公式）
function guardFormula(s) {
  if (!s) return "";
  if (/^[=+@\t\r]/.test(s)) return "'" + s;
  if (/^-/.test(s) && s.length > 1 && !/^-\d+(\.\d+)?$/.test(s)) return "'" + s;
  return s;
}

function sanitizeName(v) {
  var s = String(v === null || v === undefined ? "" : v).trim();
  if (!s) throw new Error("Missing required field (name)");
  if (s.length > MAX_NAME_LEN) throw new Error("name too long (max " + MAX_NAME_LEN + ")");
  if (/[\u0000-\u001F\u007F]/.test(s)) throw new Error("name contains control chars");
  return guardFormula(s);
}

function sanitizeGender(v) {
  var s = String(v === null || v === undefined ? "" : v).trim();
  return VALID_GENDERS.indexOf(s) >= 0 ? s : "未填寫";
}

function sanitizeAge(v) {
  if (v === undefined || v === null || v === "") return "未填寫";
  var n = Number(v);
  return (isFinite(n) && Math.floor(n) === n && n >= 1 && n <= 120) ? String(n) : "未填寫";
}

function sanitizeTime(v) {
  if (v === undefined || v === null || v === "") return "";
  var s = String(v).trim();
  if (!s || s === "尚未蓋章" || s === "Not stamped" || s === "-") return "";
  if (s.length > 32) throw new Error("timestamp too long");
  if (!/^\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}(:\d{2})?$/.test(s)) {
    throw new Error("Invalid timestamp format");
  }
  return s;
}

function sanitizeText(v, maxLen) {
  var s = String(v === null || v === undefined ? "" : v);
  if (s.length > maxLen) s = s.slice(0, maxLen);
  s = s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "");
  return guardFormula(s);
}

function sanitizeNote(v, fallback) {
  if (v === undefined) return fallback;
  var s = String(v === null ? "" : v).trim();
  if (s.length > MAX_NOTE_LEN) throw new Error("note too long (max " + MAX_NOTE_LEN + ")");
  s = s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "");
  return guardFormula(s);
}

function sanitizeProgress(v) {
  var s = String(v === null || v === undefined ? "" : v).trim();
  if (/^[0-3]\/3$/.test(s)) return s;
  return "";
}

// ============================================================
// Sheet helpers
// ============================================================

function getOrCreateRecordSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_RECORDS);
  if (!sheet) sheet = ss.insertSheet(SHEET_RECORDS);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(RECORD_HEADERS);
    styleHeaderRow(sheet, RECORD_HEADERS.length, "#0E505B");
    sheet.getRange("A:A").setNumberFormat("@");
  } else {
    // 自動無痛升級舊版標題（流水號 → 用戶編號、備註 → 狀態），避免既有試算表報錯
    var hRange = sheet.getRange(1, 1, 1, RECORD_HEADERS.length);
    var cur = hRange.getDisplayValues()[0];
    var changed = false;
    if (String(cur[0]).trim() === "流水號") { cur[0] = "用戶編號"; changed = true; }
    if (String(cur[12]).trim() === "備註") { cur[12] = "狀態"; changed = true; }
    if (changed) {
      hRange.setValues([cur]);
    }
  }
  return sheet;
}

function getOrCreateQuestionSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_QUESTIONS);
  if (!sheet) sheet = ss.insertSheet(SHEET_QUESTIONS);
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
  if (!sheet) sheet = ss.insertSheet(SHEET_DETAILS);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(DETAIL_HEADERS);
    styleHeaderRow(sheet, DETAIL_HEADERS.length, "#1B7A6E");
    sheet.getRange("B:B").setNumberFormat("@");
  } else {
    var hRange = sheet.getRange(1, 1, 1, DETAIL_HEADERS.length);
    var cur = hRange.getDisplayValues()[0];
    if (String(cur[1]).trim() === "流水號") {
      cur[1] = "用戶編號";
      hRange.setValues([cur]);
    }
  }
  return sheet;
}

function getOrCreateAuditSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_AUDIT);
  if (!sheet) sheet = ss.insertSheet(SHEET_AUDIT);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(AUDIT_HEADERS);
    styleHeaderRow(sheet, AUDIT_HEADERS.length, "#6B4E9B");
  }
  return sheet;
}

// 唯增隱藏備份工作表（即使主表被誤刪，每筆紀錄仍完整保存在此分頁）
function getOrCreateBackupSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_BACKUP);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_BACKUP);
    sheet.appendRow(BACKUP_HEADERS);
    styleHeaderRow(sheet, BACKUP_HEADERS.length, "#37474F");
    sheet.getRange("C:C").setNumberFormat("@");
    try {
      sheet.hideSheet();
    } catch (_) {}
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(BACKUP_HEADERS);
    styleHeaderRow(sheet, BACKUP_HEADERS.length, "#37474F");
    sheet.getRange("C:C").setNumberFormat("@");
  }
  return sheet;
}

function appendBackupLog(action, serial, name, snapshotObj) {
  try {
    var sheet = getOrCreateBackupSheet();
    var json = "";
    try {
      json = JSON.stringify(snapshotObj || {});
    } catch (_) {
      json = "{}";
    }
    if (json.length > 45000) {
      json = json.slice(0, 45000);
    }
    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 3).setNumberFormat("@");
    sheet.getRange(nextRow, 1, 1, BACKUP_HEADERS.length).setValues([[
      formatNow(),
      String(action || ""),
      String(serial || ""),
      guardFormula(String(name || "").slice(0, MAX_NAME_LEN)),
      guardFormula(json)
    ]]);
  } catch (_) {
    // 備份寫入異常不阻斷主流程
  }
}

function styleHeaderRow(sheet, colCount, bgHex) {
  var headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange.setFontWeight("bold");
  headerRange.setBackground(bgHex);
  headerRange.setFontColor("#FFFFFF");
  headerRange.setHorizontalAlignment("center");
  sheet.setFrozenRows(1);
}

function assertHeaders(sheet, expected) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < expected.length) {
    throw new Error("Sheet '" + sheet.getName() + "' has fewer columns than expected");
  }
  var actual = sheet.getRange(1, 1, 1, expected.length).getDisplayValues()[0];
  for (var i = 0; i < expected.length; i++) {
    if (String(actual[i]).trim() !== expected[i]) {
      throw new Error(
        "Sheet '" + sheet.getName() + "' header mismatch at column " + (i + 1) +
        ": expected '" + expected[i] + "', got '" + actual[i] + "'"
      );
    }
  }
}

function buildRecordRow(o) {
  return [
    String(o.serial || ""),
    String(o.registeredAt || ""),
    String(o.name || ""),
    String(o.gender || ""),
    String(o.age || "未填寫"),
    String(o.progress || ""),
    String(o.stamp1_taichi_time || ""),
    String(o.stamp2_survey1_time || ""),
    String(o.survey1_answer || ""),
    String(o.stamp3_survey2_time || ""),
    String(o.survey2_answer || ""),
    String(o.verifiedAt || ""),
    String(o.status !== undefined ? o.status : (o.note || ""))
  ];
}

function writeAudit(action, serial, result, errMsg) {
  try {
    var sheet = getOrCreateAuditSheet();
    sheet.appendRow([
      formatNow(),
      String(action || ""),
      String(serial || ""),
      String(result || ""),
      guardFormula(String(errMsg || "").slice(0, 200))
    ]);
  } catch (_) {
    // 稽核寫入失敗不阻斷主流程
  }
}

// ============================================================
// Question reading / normalization
// ============================================================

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

// ============================================================
// Serial helpers
// ============================================================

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
  if (!/^\d{1,9}$/.test(s)) return "";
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

// ============================================================
// Google Drive Automatic Snapshot Backup (Anti-Deletion Recovery)
// 使用方式：在 Apps Script 編輯器上方函式選單選擇 installAutoBackupTrigger → 按「執行」一次，
// 即會每小時自動將整份 Google Sheets 複製備份至雲端硬碟「ERC_gies2026_自動備份」資料夾。
// ============================================================

function backupToGoogleDrive() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sourceFile = DriveApp.getFileById(ss.getId());

  var folders = DriveApp.getFoldersByName(DRIVE_BACKUP_FOLDER);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(DRIVE_BACKUP_FOLDER);

  var stamp = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd_HH-mm");
  var copyName = "ERC_gies2026_備份_" + stamp;
  sourceFile.makeCopy(copyName, folder);

  // 自動保留最新 MAX_DRIVE_BACKUPS 份快照，避免雲端空間爆滿
  var files = [];
  var iter = folder.getFiles();
  while (iter.hasNext()) {
    var f = iter.next();
    files.push({ file: f, created: f.getDateCreated().getTime() });
  }
  files.sort(function (a, b) { return b.created - a.created; });
  for (var i = MAX_DRIVE_BACKUPS; i < files.length; i++) {
    try {
      files[i].file.setTrashed(true);
    } catch (_) {}
  }

  writeAudit("drive_backup", "", "ok", copyName);
  return copyName;
}

function installAutoBackupTrigger() {
  removeAutoBackupTrigger();
  ScriptApp.newTrigger("backupToGoogleDrive")
    .timeBased()
    .everyHours(1)
    .create();
  backupToGoogleDrive();
}

function removeAutoBackupTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "backupToGoogleDrive") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

// ============================================================
// Misc
// ============================================================

function formatNow() {
  return Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
