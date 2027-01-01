// ==========================================
// 1. 自動建立試算表上方快捷選單
// ==========================================
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('📅 智慧排課系統')
    .addItem('🌐 開啟選課系統網頁 (Web App)', 'openWebAppUrl')
    .addItem('🔗 設定/更新選課網址 (Web App URL)', 'setCustomWebAppUrl')
    .addSeparator()
    .addItem('🔐 系統：完整重新授權 (Permissions)', 'triggerFullAuthorizationFromMenu')
    .addSeparator()
    .addItem('📅 行事曆：強制全部重新同步', 'forceResyncCalendarFromMenu')
    .addItem('🗑️ 行事曆：一鍵全刪所有排課活動', 'clearAllTutoringCalendarEventsFromMenu')
    .addItem('🔄 嚴格時序：執行排課衝突過濾與同步統計', 'fullSyncFromMenu')
    .addSeparator()
    .addItem('💾 備份：備份MasterTimetable與試算表資料', 'manualBackupMasterTimetable')
    .addItem('📧 寄送：發送全體學生學費繳費單', 'sendTuitionBillsToAll')
    .addItem('📥 Gmail：爬取學生信件至 GmailInboxAI', 'syncStudentEmailsFromGmailFromMenu')
    .addItem('🤖 Gmail AI：解析待處理學生信件', 'analyzeGmailInboxWithAIFromMenu')
    .addItem('⚡ Gmail AI：執行同意("true")項目並刷新試算表', 'processApprovedGmailActionsFromMenu')
    .addItem('🕒 Gmail AI：以目前帳號啟動每小時自動讀取', 'setupHourlyGmailAiTriggerFromMenu')
    .addItem('✨ AI 習慣：統計選課習慣並寫入預選 (需 B33=true)', 'analyzeStudentHabitsWithAIFromMenu')
    .addItem('🔄 下一季：結轉學費餘額並初始化新學期', 'initNextQuarter')
    .addSeparator()
    .addItem('📋 審核：處理請假申請 (Leaves)', 'createLeavesSheetAndAlert')
    .addItem('🗑️ 危險：清空所有報名資料 (Signups)', 'clearWeeklySignups')
    .addItem('👤 審核：將選取的資料加入「Registration Successful」', 'approveSelectedRegistration')
    .addToUi();

  try {
    setupSixHourSyncTrigger(); // 每 6 小時自動強制同步
    var cfgOnOpen = getYearAndMonth();
    if (cfgOnOpen && cfgOnOpen.reminderEmailEnabled) {
      setupHourlyReminderTrigger(); // 僅於 Config 設定開啟時建立每小時提醒排程
    }
    if (cfgOnOpen && cfgOnOpen.gmailAiHourlyEnabled) {
      var gmailOpenCtx = getGmailExecutionContext_(SpreadsheetApp.getActiveSpreadsheet());
      if (gmailOpenCtx.isDirectMatch) {
        setupHourlyGmailAiTrigger(true); // 僅在目前帳號等於 Config!B12 老師 Gmail 時自動建立排程
      }
    }
  } catch(e) {
    Logger.log("觸發器設置略過: " + e.toString());
  }
}

function normalizeRegistrationName(name) {
  return String(name || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "")
    .replace(/[\-－‐‑‒–—_]/g, "");
}

var SYSTEM_SHEET_ALIASES_ = {
  "Config": ["config", "設定"],
  "PaymentRecords": ["paymentrecords", "paymentrecord", "繳費紀錄", "付款紀錄"],
  "Pending Review": ["pendingreview", "審核中"],
  "Signups": ["signups", "signup", "報名紀錄", "報名"],
  "Registration Successful": ["registrationsuccessful", "成功", "註冊成功"],
  "MasterTimetable": ["mastertimetable", "主課表", "總課表"],
  "ClassStudents": ["classstudents", "classstudent"],
  "ClassStatus": ["classstatus"],
  "StudentBilling": ["studentbilling"],
  "CoursePricing": ["coursepricing", "課程價目"],
  "Leaves": ["leaves", "leave", "請假", "假單"],
  "Reports": ["reports", "report", "問題回報"],
  "GmailInboxAI": ["gmailinboxai", "gmailinbox", "學生信箱", "ai信箱"]
};

function normalizeSheetKey_(name) {
  return String(name || "")
    .replace(/[\u200B-\u200D\uFEFF]/g, "")
    .replace(/[\u00A0\u3000]/g, " ")
    .toLowerCase()
    .replace(/[^a-z0-9\u4e00-\u9fff]/g, "");
}

function hasSheetTabColor_(sh) {
  if (!sh) return false;
  try {
    if (sh.getTabColor()) return true;
  } catch (e) {}
  try {
    if (typeof sh.getTabColorObject === "function") {
      var colorObj = sh.getTabColorObject();
      if (colorObj && typeof colorObj.getColorType === "function") {
        var cType = String(colorObj.getColorType() || "");
        if (cType && cType !== "UNSUPPORTED" && cType !== "NONE") return true;
      }
    }
  } catch (e2) {}
  return false;
}

// 同一次執行內，Config 與課程價目只讀一次。每次執行都是全新的記憶體，不會跨請求留舊資料；
// 寫入這兩張表之後要呼叫 clearSheetSnapshots_()，否則同一次執行會讀到舊值。
var CONFIG_SNAPSHOTS_ = {};
var PRICING_SNAPSHOTS_ = {};

function clearSheetSnapshots_() {
  CONFIG_SNAPSHOTS_ = {};
  PRICING_SNAPSHOTS_ = {};
  GLOBAL_TRANS_CACHE_ = null;
}

function readConfigValues_(ss, configSheet) {
  var id = ss.getId();
  if (!CONFIG_SNAPSHOTS_[id]) {
    ensureConfigRows_(configSheet);
    CONFIG_SNAPSHOTS_[id] = configSheet.getRange(1, 1, 33, Math.max(configSheet.getLastColumn(), 2)).getValues();
  }
  return CONFIG_SNAPSHOTS_[id];
}

function readPricingValues_(ss) {
  var id = ss.getId();
  if (!PRICING_SNAPSHOTS_[id]) {
    var sheet = getSystemSheet_(ss, "CoursePricing");
    PRICING_SNAPSHOTS_[id] = (sheet && sheet.getLastRow() >= 1) ? sheet.getDataRange().getValues() : [];
  }
  return PRICING_SNAPSHOTS_[id];
}

function getConfigForRules_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) { getYearAndMonth(ss); configSheet = getSystemSheet_(ss, "Config"); }
  return readConfigValues_(ss, configSheet);
}

// Config 的規則是橫向成對的兩列：上列課程名稱、下列數值
function readConfigRulePairs_(targetSs, nameRow) {
  var values = getConfigForRules_(targetSs);
  var pairs = [];
  for (var c = 1; c < values[nameRow - 1].length; c++) {
    var name = String(values[nameRow - 1][c]).trim();
    if (name) pairs.push({ name: name, value: values[nameRow][c] });
  }
  return pairs;
}

function ensureConfigRows_(configSheet) {
  if (!configSheet) return;
  var maxRows = configSheet.getMaxRows();
  if (maxRows < 33) {
    configSheet.insertRowsAfter(maxRows, 33 - maxRows);
  }
}

function rpcSafe_(val, tz) {
  if (val === undefined || val === null) return val === undefined ? null : null;
  var t = typeof val;
  if (t === "boolean" || t === "string") return val;
  if (t === "number") return isFinite(val) ? val : 0;
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return "";
    var useTz = tz || Session.getScriptTimeZone() || "Asia/Taipei";
    try {
      return Utilities.formatDate(val, useTz, "yyyy/MM/dd HH:mm:ss");
    } catch (e) {
      return val.toISOString();
    }
  }
  if (Array.isArray(val)) {
    var outArr = [];
    for (var i = 0; i < val.length; i++) {
      outArr.push(rpcSafe_(val[i], tz));
    }
    return outArr;
  }
  if (t === "object") {
    var outObj = {};
    for (var key in val) {
      if (Object.prototype.hasOwnProperty.call(val, key)) {
        outObj[key] = rpcSafe_(val[key], tz);
      }
    }
    return outObj;
  }
  return String(val);
}

function getSystemSheet_(ss, targetName) {
  if (!ss || !targetName) return null;
  var exact = ss.getSheetByName(targetName);
  if (exact && (exact.getLastRow() > 1 || hasSheetTabColor_(exact))) {
    return exact;
  }

  var targetKey = normalizeSheetKey_(targetName);
  var aliases = SYSTEM_SHEET_ALIASES_[targetName] || [targetKey];
  var allSheets = ss.getSheets();
  var bestMatch = null;
  var bestScore = -1;

  for (var i = 0; i < allSheets.length; i++) {
    var sh = allSheets[i];
    var shKey = normalizeSheetKey_(sh.getName());
    if (shKey !== targetKey && aliases.indexOf(shKey) === -1) continue;

    var score = 0;
    if (shKey === targetKey) score += 10;
    if (hasSheetTabColor_(sh)) score += 50;
    if (sh.getLastRow() > 1) score += 100;
    if (sh.getName() === targetName) score += 5;

    if (score > bestScore) {
      bestScore = score;
      bestMatch = sh;
    }
  }

  return bestMatch || exact || null;
}

function getOrCreateSystemSheet_(ss, targetName) {
  var existing = getSystemSheet_(ss, targetName);
  return existing || ss.insertSheet(targetName);
}

function fullSyncFromMenu() {
  try {
    PropertiesService.getScriptProperties().deleteProperty("CALENDAR_LAST_SCHEDULE_HASH");
  } catch(e){}
  syncWeeklyStatus(true);
}

// 輔助函式：取得當前試算表網址供前端直接呼叫
function getSpreadsheetUrl() {
  return SpreadsheetApp.getActiveSpreadsheet().getUrl();
}

// 輔助函式：優先取得自訂網址，若無則抓取系統網址
function getWebAppTargetUrl_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  var savedUrl = "";
  
  if (configSheet) {
    savedUrl = configSheet.getRange("B26").getValue();
    savedUrl = savedUrl ? String(savedUrl).trim() : "";
  }
  
  if (!savedUrl || savedUrl.indexOf("http") !== 0) {
    try {
      savedUrl = ScriptApp.getService().getUrl() || "";
    } catch(e) {
      savedUrl = "";
    }
  }
  return savedUrl;
}

// 手動設定正確的 Web App 網址
function setCustomWebAppUrl() {
  var ui = SpreadsheetApp.getUi();
  var currentUrl = getWebAppTargetUrl_();
  var res = ui.prompt(
    "🔗 設定選課系統網址 (Web App URL)",
    "請貼上您在「部署」>「管理部署作業」中複製的正確網址 (結尾為 /exec)：\n\n目前網址：" + (currentUrl || "無"),
    ui.ButtonSet.OK_CANCEL
  );

  if (res.getSelectedButton() === ui.Button.OK) {
    var newUrl = res.getResponseText().trim();
    if (newUrl.indexOf("https://script.google.com") === 0) {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var configSheet = getSystemSheet_(ss, "Config");
      if (!configSheet) {
        getYearAndMonth();
        configSheet = getSystemSheet_(ss, "Config");
      }
      configSheet.getRange("A26").setValue("Web App 發布網址");
      configSheet.getRange("B26").setValue(newUrl);
      configSheet.getRange("A26").setFontWeight("bold");
      ui.alert("✅ 網址已成功儲存！以後點選開啟網頁將直接導向此正確網址。");
    } else {
      ui.alert("⚠️ 格式不符！請確認貼上的網址是以 https://script.google.com 開頭。");
    }
  }
}

// 開啟選課網頁對話框
function openWebAppUrl() {
  var url = getWebAppTargetUrl_();

  if (!url) {
    setCustomWebAppUrl();
    return;
  }

  var htmlContent = 
    '<!DOCTYPE html><html><head><base target="_blank">' +
    '<style>' +
    '  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; text-align: center; padding: 20px 15px; color: #2d3748; margin: 0; }' +
    '  .title { font-size: 16px; font-weight: bold; color: #1a365d; margin-bottom: 6px; }' +
    '  .desc { font-size: 12px; color: #718096; margin-bottom: 15px; word-break: break-all; }' +
    '  .btn-open { display: inline-block; padding: 11px 26px; background-color: #2b6cb0; color: #ffffff !important; border-radius: 6px; text-decoration: none; font-weight: bold; font-size: 14px; box-shadow: 0 2px 5px rgba(0,0,0,0.15); }' +
    '  .btn-open:hover { background-color: #2c5282; }' +
    '  .btn-group { margin-top: 15px; display: flex; justify-content: center; gap: 15px; font-size: 12px; }' +
    '  .link-btn { color: #4a5568; text-decoration: underline; cursor: pointer; }' +
    '  .link-btn:hover { color: #2b6cb0; }' +
    '</style></head><body>' +
    '  <div class="title">🌐 開啟選課系統網頁</div>' +
    '  <div class="desc">點擊下方按鈕將於新分頁開啟：</div>' +
    '  <a href="' + url + '" target="_blank" class="btn-open" onclick="setTimeout(function(){ google.script.host.close(); }, 800);">🚀 立即開啟網頁</a>' +
    '  <div class="btn-group">' +
    '    <span class="link-btn" onclick="google.script.run.withSuccessHandler(function(){ google.script.host.close(); }).setCustomWebAppUrl();">⚙️ 修改此網址</span>' +
    '    <span class="link-btn" onclick="google.script.close();">關閉</span>' +
    '  </div>' +
    '</body></html>';

  var htmlOutput = HtmlService.createHtmlOutput(htmlContent)
    .setWidth(380)
    .setHeight(190);

  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '智慧排課系統');
}

// ==========================================
// 每 6 小時定時「強制全部重新同步」排程觸發器
// ==========================================
function setupSixHourSyncTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  
  for (var i = 0; i < triggers.length; i++) {
    var fn = triggers[i].getHandlerFunction();
    if (fn === 'fullSyncFromMenu' || fn === 'setupHourlySyncTrigger' || 
        fn === 'dailyCalendarForceResyncTrigger' || fn === 'setupDailySyncTrigger') {
      try { ScriptApp.deleteTrigger(triggers[i]); } catch(e){}
    }
  }

  var exists = false;
  for (var j = 0; j < triggers.length; j++) {
    if (triggers[j].getHandlerFunction() === 'scheduledCalendarForceResyncTrigger') {
      exists = true;
      break;
    }
  }

  if (!exists) {
    ScriptApp.newTrigger('scheduledCalendarForceResyncTrigger')
      .timeBased()
      .everyHours(6)
      .create();
    Logger.log("已成功建立每 6 小時自動強制同步行事曆觸發器！");
  }
}

function scheduledCalendarForceResyncTrigger() {
  Logger.log("⏰ 觸發每 6 小時定時排程：開始執行行事曆強制全部重新同步...");
  var res = executeForceResyncCalendarCore_();
  Logger.log("✅ 每 6 小時行事曆強制同步完成：" + JSON.stringify(res));
}

function dailyCalendarForceResyncTrigger() {
  Logger.log("⏰ 觸發每日定時排程：開始執行行事曆強制全部重新同步...");
  var res = executeForceResyncCalendarCore_();
  Logger.log("✅ 每日行事曆強制同步完成：" + JSON.stringify(res));
}

// ==========================================
// P2: 每小時自動檢查並寄發「上課前 N 小時提醒信」排程觸發器
// ==========================================
function setupHourlyReminderTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  var exists = false;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendScheduledClassReminders') {
      exists = true;
      break;
    }
  }
  if (!exists) {
    ScriptApp.newTrigger('sendScheduledClassReminders')
      .timeBased()
      .everyHours(1)
      .create();
    Logger.log("已建立每小時自動課前提醒信觸發器！");
  }
}

function sendScheduledClassReminders() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, sentCount: 0, message: "Busy" };

  var sentCount = 0;
  try {
    var yearConfig = getYearAndMonth();
    if (!yearConfig || !yearConfig.reminderEmailEnabled) {
      return { success: true, sentCount: 0, disabledByConfig: true };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var regSheet = getSystemSheet_(ss, "Registration Successful");
    var csSheet = getSystemSheet_(ss, "ClassStudents");
    if (!regSheet || regSheet.getLastRow() < 2 || !csSheet || csSheet.getLastRow() < 2 || csSheet.getLastColumn() < 2) {
      return { success: true, sentCount: 0 };
    }

    var regData = regSheet.getDataRange().getValues();
    var reminderStudents = {};

    for (var i = 1; i < regData.length; i++) {
      var rawName = regData[i][0] ? regData[i][0].toString().trim() : "";
      var email = regData[i][1] ? regData[i][1].toString().trim() : "";
      var isRemind = (regData[i][3] === true || String(regData[i][3]).toLowerCase() === "true");
      var remHours = parseFloat(regData[i][4]);
      if (isNaN(remHours) || remHours <= 0) remHours = 24;
      var emailLang = regData[i][8] ? regData[i][8].toString().trim() : "中英文";

      if (rawName && email && email.indexOf("@") !== -1 && isRemind) {
        reminderStudents[normalizeRegistrationName(rawName)] = {
          name: rawName,
          email: email,
          reminderHours: remHours,
          emailLang: emailLang
        };
      }
    }

    if (Object.keys(reminderStudents).length === 0) {
      return { success: true, sentCount: 0 };
    }

    var csData = csSheet.getDataRange().getValues();
    var headers = csData[0].map(function(h) { return normalizeSlotName(h); });
    var transMap = getDynamicCourseTranslationMap_();
    var props = PropertiesService.getScriptProperties();
    var allProps = props.getProperties();
    var nowMs = new Date().getTime();

    // 清理超過 30 天的舊提醒紀錄
    var thirtyDaysMs = 30 * 24 * 60 * 60 * 1000;
    for (var propKey in allProps) {
      if (propKey.indexOf("REMINDER_SENT_") === 0) {
        var sentTs = parseFloat(allProps[propKey]);
        if (!isNaN(sentTs) && (nowMs - sentTs > thirtyDaysMs)) {
          props.deleteProperty(propKey);
        }
      }
    }

    for (var r = 1; r < csData.length; r++) {
      var timeText = csData[r][0] ? csData[r][0].toString().trim() : "";
      var timeMatch = timeText.match(/(\d{1,2}):(\d{2})/);
      if (!timeMatch) continue;
      var startH = parseInt(timeMatch[1], 10);
      var startMin = parseInt(timeMatch[2], 10);

      for (var c = 1; c < csData[r].length; c++) {
        var cellVal = csData[r][c] ? csData[r][c].toString().trim() : "";
        if (!cellVal || cellVal === "有空" || cellVal === "不開放" || cellVal === "客滿") continue;

        var dayHeader = headers[c] || "";
        var dateMatch = dayHeader.match(/\((\d{1,2})\/(\d{1,2})\)/);
        if (!dateMatch) continue;

        var m = parseInt(dateMatch[1], 10);
        var d = parseInt(dateMatch[2], 10);
        var classYear = yearConfig.year;
        if (yearConfig.startDate && yearConfig.endDate) {
          var startY = yearConfig.startDate.getFullYear();
          var startM = yearConfig.startDate.getMonth() + 1;
          var endY = yearConfig.endDate.getFullYear();
          classYear = (endY > startY && m < startM) ? endY : startY;
        }

        var classStart = new Date(classYear, m - 1, d, startH, startMin, 0);
        var diffHours = (classStart.getTime() - nowMs) / (1000 * 60 * 60);
        if (diffHours <= 0 || diffHours > 168) continue;

        var cMatch = cellVal.match(/^(.*?)\s*\((.*)\)$/);
        if (!cMatch) continue;
        var courseRaw = cMatch[1].trim();
        var courseEn = (transMap && transMap.zhToEn && transMap.zhToEn[courseRaw]) ? transMap.zhToEn[courseRaw] : courseRaw;
        var studentsInCell = cMatch[2].split(",").map(function(s) { return s.trim(); }).filter(Boolean);
        var slotKey = dayHeader + " " + timeText;

        studentsInCell.forEach(function(stuName) {
          var normKey = normalizeRegistrationName(stuName);
          var stuInfo = reminderStudents[normKey];
          if (!stuInfo) return;
          if (diffHours > stuInfo.reminderHours) return;

          var sentPropKey = "REMINDER_SENT_" + normKey + "_" + normalizeSlotName(slotKey);
          if (allProps[sentPropKey]) return;

          var subj = "";
          var body = "";
          if (stuInfo.emailLang === "英文") {
            subj = "⏰ Class Reminder: " + courseEn + " (" + slotKey + ")";
            body = "Hi " + stuInfo.name + ",\n\nThis is a friendly reminder for your upcoming class:\n• Course: " + courseEn + "\n• Time: " + slotKey + "\n\nSee you soon!\nBest regards,\n" + (yearConfig.pageTitle || "Course Scheduling System");
          } else if (stuInfo.emailLang === "中文") {
            subj = "⏰ 上課提醒通知：" + courseRaw + " (" + slotKey + ")";
            body = stuInfo.name + " 同學您好：\n\n提醒您即將有一堂排定課程：\n• 課程名稱：" + courseRaw + "\n• 上課時段：" + slotKey + "\n\n請準時上線／出席上課，祝學習愉快！\n" + (yearConfig.pageTitle || "智慧排課系統");
          } else {
            subj = "⏰ 上課提醒 Class Reminder: " + courseRaw + " (" + slotKey + ")";
            body = stuInfo.name + " 同學您好 / Hi " + stuInfo.name + ",\n\n提醒您即將有一堂排定課程 / Reminder for your upcoming class:\n• 課程 Course：" + courseRaw + " / " + courseEn + "\n• 時段 Time：" + slotKey + "\n\n請準時出席 / See you in class!\n" + (yearConfig.pageTitle || "智慧排課系統");
          }

          try {
            sendMailFromTeacher_(stuInfo.email, subj, body);
            props.setProperty(sentPropKey, String(nowMs));
            allProps[sentPropKey] = String(nowMs);
            sentCount++;
          } catch (mailErr) {
            Logger.log("提醒信寄送失敗 (" + stuInfo.email + "): " + mailErr.toString());
          }
        });
      }
    }
    return { success: true, sentCount: sentCount };
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 直向 CoursePricing 雙向中英對照與課程標準化字典
// ==========================================
var GLOBAL_TRANS_CACHE_ = null;

function getDynamicCourseTranslationMap_(targetSs, optPricingValues) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var data = optPricingValues || readPricingValues_(ss);
  var map = {
    zhToEn: {},
    enToZh: {},
    normToZh: {},
    normToEn: {}
  };
  if (!data || data.length < 2) return map;

  for (var i = 1; i < data.length; i++) {
    if (!data[i]) continue;
    var enName = data[i][0] ? data[i][0].toString().trim() : "";
    var zhName = data[i][1] ? data[i][1].toString().trim() : "";

    if (!enName && !zhName) continue;

    var normZh = zhName.toLowerCase().replace(/\s+/g, "").replace(/[\-－‐‑‒–—_]/g, "").trim();
    var normEn = enName.toLowerCase().replace(/\s+/g, "").replace(/[\-－‐‑‒–—_]/g, "").trim();

    if (zhName && enName) {
      map.enToZh[enName] = zhName;
      map.zhToEn[zhName] = enName;
    }

    if (zhName) {
      map.normToZh[normZh] = zhName;
      if (normEn) map.normToZh[normEn] = zhName;
    }
    if (enName) {
      map.normToEn[normEn] = enName;
      if (normZh) map.normToEn[normZh] = enName;
    }
  }
  return map;
}

function normalizeCourseNameForRule(name, customTransMap) {
  if (!name) return "";
  var s = name.toString().trim();
  var transMap = customTransMap || GLOBAL_TRANS_CACHE_;
  if (!transMap) {
    GLOBAL_TRANS_CACHE_ = getDynamicCourseTranslationMap_();
    transMap = GLOBAL_TRANS_CACHE_;
  }

  if (transMap && transMap.enToZh && transMap.enToZh[s]) {
    s = transMap.enToZh[s];
  } else if (transMap && transMap.enToZh) {
    var cleanInput = s.toLowerCase().replace(/\s+/g, "");
    for (var enKey in transMap.enToZh) {
      if (enKey.toLowerCase().replace(/\s+/g, "") === cleanInput) {
        s = transMap.enToZh[enKey];
        break;
      }
    }
  }

  return s.toLowerCase().replace(/\s+/g, "").replace(/[\-－‐‑‒–—_]/g, "").trim();
}

// ==========================================
// 1.1 手動編輯與表單提交自動監聽觸發器
// ==========================================
function onEdit(e) {
  if (!e) return;
  var range = e.range;
  var sheetKey = normalizeSheetKey_(range.getSheet().getName());
  
  if (sheetKey === "gmailinboxai" || sheetKey === "gmailinbox" || sheetKey === "學生信箱" || sheetKey === "ai信箱") {
    try {
      if (range.getColumn() === 13 && range.getRow() >= 2 && isCellApprovedTrue_(e.value)) {
        var editedSs = range.getSheet().getParent();
        processApprovedGmailActionsCore_(editedSs, range.getRow(), false);
      }
    } catch (gmailEditErr) {
      Logger.log("onEdit GmailInboxAI 自動執行略過: " + gmailEditErr.toString());
    }
    return;
  }

  if (sheetKey === "signups" || sheetKey === "signup" || sheetKey === "coursepricing" || sheetKey === "mastertimetable" || 
      sheetKey === "config" || sheetKey === "leaves" || sheetKey === "leave" || sheetKey === "paymentrecords" || sheetKey === "paymentrecord" || 
      sheetKey === "registrationsuccessful" || sheetKey === "成功" || sheetKey === "reports" || sheetKey === "report") {
    try {
      GLOBAL_TRANS_CACHE_ = null;
      syncWeeklyStatus(false);
    } catch (err) {
      Logger.log("onEdit 執行同步失敗: " + err.toString());
    }
  }
}

function onFormSubmit(e) {
  GLOBAL_TRANS_CACHE_ = null;
  syncWeeklyStatus(false);
}

// ==========================================
// 1.2 獲取起始日、結束日與 Config 各項設定
// ==========================================
var DEFAULT_USAGE_NOTE = 
  "【系統使用說明】\n" +
  "1. 請先於第一步填寫「學生ID(姓名-電話)」，若首次使用請先點選右上角註冊。\n" +
  "2. 審核通過後進入第二步，點選欲修讀的課程種類。\n" +
  "3. 於第三步課表勾選期望時段，送出後即時完成登記並生成收據。\n" +
  "4. 如需請假，請點選「查詢我已排定的課表與學費」進入個人頁面提出請假申請。";

var DEFAULT_DISCOUNT_NOTE =
  "【課程折扣說明】\n" +
  "1. 連續兩堂課(含以上)每堂課折多少錢：同一天內相鄰且為同一門課程才會套用折扣。\n" +
  "2. 買幾送一堂課：以該學期修讀同一門課的總累積堂數計算，系統自動贈送免費堂數。\n" +
  "3. 若同時符合送課與連續折扣，系統將優先計算免費堂數，保護計費不重複折抵。\n" +
  "4. 所有優惠均會即時彙整顯示於學費帳單明細中。";

var DEFAULT_WEEKLY_BATCH_NOTE =
  "【⚡ 一週課表快速套用說明】\n" +
  "1. 您可以在彈出視窗中勾選您每週預計上課的常態時段。\n" +
  "2. 點選套用後，系統會將勾選的時間一鍵複製到整個月對應的星期中。\n" +
  "3. 若某時段已額滿、不開放或課程不符，系統將會自動略過，確保排課正確。\n" +
  "4. 亦可點選「帶入前三週選課習慣」自動辨識經常選修的時段。";

function syncSpreadsheetTimezone_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  var actualSsTz = ss.getSpreadsheetTimeZone() || "Asia/Taipei";

  if (!configSheet) return actualSsTz;

  var configValues = readConfigValues_(ss, configSheet);
  var cellVal = configValues[21][1];
  var configTz = cellVal ? String(cellVal).trim() : "";

  if (configTz && configTz !== actualSsTz) {
    try {
      ss.setSpreadsheetTimeZone(configTz);
      actualSsTz = configTz;
    } catch(e) {
      configSheet.getRange("B22").setValue(actualSsTz);
      configValues[21][1] = actualSsTz;
    }
  } else if (!configTz) {
    configSheet.getRange("B22").setValue(actualSsTz);
    configValues[21][1] = actualSsTz;
  }

  if (configValues[21][0] !== "試算表時區(自動連動)") {
    configSheet.getRange("A22").setValue("試算表時區(自動連動)").setFontWeight("bold");
    configValues[21][0] = "試算表時區(自動連動)";
  }

  return actualSsTz;
}

function parseDateValue_(val, defaultDate) {
  if (!val) return defaultDate;
  if (val instanceof Date && !isNaN(val.getTime())) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate(), 0, 0, 0);
  }
  var s = String(val).trim();
  var m = s.match(/(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})/);
  if (m) {
    var d = new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10), 0, 0, 0);
    if (!isNaN(d.getTime())) return d;
  }
  return defaultDate;
}

function formatDateToYMD_(d) {
  if (!d || !(d instanceof Date) || isNaN(d.getTime())) return "";
  var year = d.getFullYear();
  var month = ('0' + (d.getMonth() + 1)).slice(-2);
  var day = ('0' + d.getDate()).slice(-2);
  return year + '/' + month + '/' + day;
}

var IN_MEMORY_TRANSLATE_CACHE_ = {};

function translateCached_(text, sourceLang, targetLang) {
  var s = text === undefined || text === null ? "" : String(text);
  if (!s || sourceLang === targetLang) return s;
  var hash = 0;
  for (var i = 0; i < s.length; i++) {
    hash = ((hash << 5) - hash + s.charCodeAt(i)) | 0;
  }
  var cacheKey = "tr_" + sourceLang + "_" + targetLang + "_" + s.length + "_" + (hash >>> 0);
  if (IN_MEMORY_TRANSLATE_CACHE_[cacheKey]) return IN_MEMORY_TRANSLATE_CACHE_[cacheKey];
  try {
    var scriptCache = CacheService.getScriptCache();
    var cached = scriptCache.get(cacheKey);
    if (cached) {
      IN_MEMORY_TRANSLATE_CACHE_[cacheKey] = cached;
      return cached;
    }
  } catch (e) {}

  var translated = s;
  try {
    translated = LanguageApp.translate(s, sourceLang, targetLang) || s;
  } catch (e2) {
    translated = s;
  }
  IN_MEMORY_TRANSLATE_CACHE_[cacheKey] = translated;
  try {
    if (translated && translated.length < 90000) {
      CacheService.getScriptCache().put(cacheKey, translated, 21600);
    }
  } catch (e3) {}
  return translated;
}

function getPageTitles_(rawTitle) {
  var titleZh = rawTitle ? rawTitle.toString().trim() : "學期選課與排課意願登記";
  if (!titleZh) titleZh = "學期選課與排課意願登記";
  var titleEn = "Semester Registration & Schedule Preference";

  if (titleZh === "學期選課與排課意願登記") {
    titleEn = "Semester Registration & Schedule Preference";
  } else {
    var isMostlyAscii = /^[\x00-\x7F\s\d\-_]+$/.test(titleZh);
    if (isMostlyAscii) {
      titleEn = titleZh;
      titleZh = translateCached_(titleZh, "en", "zh-TW");
    } else {
      titleEn = translateCached_(titleZh, "zh-TW", "en");
    }
  }

  return { zh: titleZh, en: titleEn };
}

function getYearAndMonth(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var isPrimarySs = (ss.getId() === SpreadsheetApp.getActiveSpreadsheet().getId());
  var configSheet = getSystemSheet_(ss, "Config");
  var ssTz = syncSpreadsheetTimezone_(ss);

  var checkRows = [
    [1, "起始日(含)yyyy/mm/dd", ""],
    [2, "結束日(含)yyyy/mm/dd", ""],
    [3, "請假時間(幾小時前)", 24],
    [4, "選課限制(幾小時前)", 24],
    [5, "連續兩堂課(含以上)每堂課折多少錢（同一門課程）(課程名稱)", ""],
    [6, "連續兩堂課(含以上)每堂課折多少錢（同一門課程）$", ""],
    [7, "買幾送一堂課（同一門課程）(課程名稱)", ""],
    [8, "買幾送一堂課（同一門課程）課程數", ""],
    [9, "課程限制人數(課程名稱)", ""],
    [10, "課程限制人數(人數)", ""],
    [11, "學生請假是否寄信通知老師(true/false)", isPrimarySs ? true : false],
    [12, "老師gmail", ""],
    [13, "是否要記錄到行事曆(true/false)", false],
    [14, "網頁標題", "學期選課與排課意願登記"],
    [15, "自動清除Signups幾天前的資料", 365],
    [16, "自動備份(天(如果是0不備份))", 0],
    [17, "停止選課日(含)yyyy/mm/dd", ""],
    [18, "", ""],
    [19, "👑老師管理控制台密碼", isPrimarySs ? "admin123" : ""],
    [20, "跑馬燈公告", "📢 歡迎選課！請務必確認上課時段與個人資料，送出後將即時同步至排課系統。"],
    [21, "Gemini API Key", ""],
    [22, "試算表時區(自動連動)", ssTz],
    [23, "系統使用說明", DEFAULT_USAGE_NOTE],
    [24, "課程折扣說明", DEFAULT_DISCOUNT_NOTE],
    [25, "一週快速套用說明", DEFAULT_WEEKLY_BATCH_NOTE],
    [26, "Web App 發布網址", ""],
    [27, "是否寄提醒信(true/false)", false],
    [28, "上一季同步試算表ID", ""],
    [29, "上一季起始日(yyyy/mm/dd)", ""],
    [30, "上一季結束日(yyyy/mm/dd)", ""],
    [31, "AI每小時自動讀取並解析Gmail(true/false)", false],
    [32, "GmailInboxAI自動同意執行(true/false)", false],
    [33, "老師是否已開好課(true/false)", false]
  ];

  if (!configSheet) {
    configSheet = ss.insertSheet("Config");
    ensureConfigRows_(configSheet);
    var initValues = [];
    for (var ir = 0; ir < checkRows.length; ir++) {
      var item = checkRows[ir];
      initValues.push([item[1] || "", (item[0] !== 1 && item[0] !== 2 && item[2] !== "") ? item[2] : ""]);
    }
    configSheet.getRange(1, 1, 33, 2).setValues(initValues);
    configSheet.getRange("A1:A33").setFontWeight("bold");
    configSheet.autoResizeColumns(1, 2);
    clearSheetSnapshots_();
  } else {
    ensureConfigRows_(configSheet);
    var existingVals = readConfigValues_(ss, configSheet);
    var hasChanges = false;
    for (var ci = 0; ci < checkRows.length; ci++) {
      var cItem = checkRows[ci];
      var cLabel = cItem[1];
      var cDef = cItem[2];
      var curA = existingVals[ci][0] !== undefined && existingVals[ci][0] !== null ? String(existingVals[ci][0]).trim() : "";
      var curB = existingVals[ci][1];

      if (cItem[0] === 18 && curA.indexOf("上季") !== -1) {
        existingVals[ci][0] = "";
        existingVals[ci][1] = "";
        hasChanges = true;
        continue;
      }

      if (cLabel) {
        if (curA !== cLabel) {
          existingVals[ci][0] = cLabel;
          hasChanges = true;
        }
        if (cItem[0] !== 1 && cItem[0] !== 2 && cItem[0] !== 19 && (curB === "" || curB === null || curB === undefined) && cDef !== "") {
          existingVals[ci][1] = cDef;
          hasChanges = true;
        } else if (cItem[0] === 19 && isPrimarySs && (curB === "" || curB === null || curB === undefined) && cDef !== "") {
          existingVals[ci][1] = cDef;
          hasChanges = true;
        }
      }
    }
    if (String(existingVals[21][1] || "") !== String(ssTz || "")) {
      existingVals[21][1] = ssTz;
      hasChanges = true;
    }
    if (hasChanges) {
      configSheet.getRange(1, 1, 33, 2).setValues(existingVals.map(function(row) { return row.slice(0, 2); }));
      configSheet.getRange("A1:A33").setFontWeight("bold");
      clearSheetSnapshots_();
    }
  }

  var finalCfg = readConfigValues_(ss, configSheet).map(function(row) { return [row[1]]; });
  var rawStart = finalCfg[0][0];
  var rawEnd = finalCfg[1][0];

  var now = new Date();
  var firstDayOfThisMonth = new Date(now.getFullYear(), now.getMonth(), 1, 0, 0, 0);
  var startDate = parseDateValue_(rawStart, firstDayOfThisMonth);

  var endDate = parseDateValue_(rawEnd, null);
  if (!endDate) {
    endDate = new Date(startDate.getFullYear(), startDate.getMonth() + 1, 0, 23, 59, 59);
  }

  if (startDate > endDate) {
    endDate = new Date(startDate.getTime());
  }

  var pageTitle = finalCfg[13][0];
  pageTitle = pageTitle ? pageTitle.toString().trim() : "學期選課與排課意願登記";

  var rawStop = finalCfg[16][0];
  var stopDate = rawStop ? parseDateValue_(rawStop, null) : null;
  var stopDateStr = stopDate ? formatDateToYMD_(stopDate) : "";

  var marqueeTextZh = finalCfg[19][0];
  marqueeTextZh = marqueeTextZh ? marqueeTextZh.toString().trim() : "";
  var marqueeTextEn = "";

  if (marqueeTextZh && isPrimarySs) {
    var isAscii = /^[\x00-\x7F\s\d\-_]+$/.test(marqueeTextZh);
    if (isAscii) {
      marqueeTextEn = marqueeTextZh;
      marqueeTextZh = translateCached_(marqueeTextZh, "en", "zh-TW");
    } else {
      marqueeTextEn = translateCached_(marqueeTextZh, "zh-TW", "en");
    }
  }

  var selectionLimitHours = parseFloat(finalCfg[3][0]) || 24;
  var teacherGmail = finalCfg[11][0] ? String(finalCfg[11][0]).trim().toLowerCase() : "";
  var rawCalEnabled = finalCfg[12][0];
  var calendarEnabled = rawCalEnabled === true || String(rawCalEnabled).trim().toLowerCase() === "true";
  var usageNoteZh = finalCfg[22][0] ? String(finalCfg[22][0]).trim() : DEFAULT_USAGE_NOTE;
  var discountNoteZh = finalCfg[23][0] ? String(finalCfg[23][0]).trim() : DEFAULT_DISCOUNT_NOTE;
  var weeklyBatchNoteZh = finalCfg[24][0] ? String(finalCfg[24][0]).trim() : DEFAULT_WEEKLY_BATCH_NOTE;

  var rawLeaveNotify = finalCfg[10][0];
  var leaveNotifyTeacherEmail = (rawLeaveNotify === true || String(rawLeaveNotify).trim().toLowerCase() === "true");

  var rawReminder = finalCfg[26][0];
  var reminderEmailEnabled = (rawReminder === true || String(rawReminder).trim().toLowerCase() === "true");

  var prevSsId = extractSpreadsheetIdFromRaw_(finalCfg[27][0] ? String(finalCfg[27][0]).trim() : "");
  var prevStartDate = parseDateValue_(finalCfg[28][0], null);
  var prevEndDate = parseDateValue_(finalCfg[29][0], null);

  var rawGmailHourly = finalCfg[30][0];
  var gmailAiHourlyEnabled = (rawGmailHourly === true || String(rawGmailHourly).trim().toLowerCase() === "true");

  var rawGmailAutoApprove = finalCfg[31][0];
  var gmailAiAutoApprove = (rawGmailAutoApprove === true || String(rawGmailAutoApprove).trim().toLowerCase() === "true");

  var rawCourseOpened = finalCfg[32] ? finalCfg[32][0] : false;
  var courseOpened = (rawCourseOpened === true || String(rawCourseOpened).trim().toLowerCase() === "true");

  return {
    year: startDate.getFullYear(),
    month: startDate.getMonth() + 1,
    startDate: startDate,
    endDate: endDate,
    pageTitle: pageTitle,
    stopDate: stopDate,
    stopDateStr: stopDateStr,
    marqueeZh: marqueeTextZh,
    marqueeEn: marqueeTextEn,
    selectionLimitHours: selectionLimitHours,
    calendarConfig: {
      teacherGmail: teacherGmail,
      enabled: calendarEnabled,
      timeZone: ssTz
    },
    notesZh: {
      usageNote: usageNoteZh,
      discountNote: discountNoteZh,
      weeklyBatchNote: weeklyBatchNoteZh
    },
    leaveNotifyTeacherEmail: leaveNotifyTeacherEmail,
    reminderEmailEnabled: reminderEmailEnabled,
    gmailAiHourlyEnabled: gmailAiHourlyEnabled,
    gmailAiAutoApprove: gmailAiAutoApprove,
    courseOpened: courseOpened,
    prevSpreadsheetId: prevSsId,
    prevStartDate: prevStartDate,
    prevEndDate: prevEndDate,
    prevStartDateStr: prevStartDate ? formatDateToYMD_(prevStartDate) : "",
    prevEndDateStr: prevEndDate ? formatDateToYMD_(prevEndDate) : ""
  };
}

function extractSpreadsheetIdFromRaw_(rawVal) {
  var s = String(rawVal || "").trim();
  if (!s) return "";
  var m = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (m && m[1]) return m[1];
  return s;
}

function discoverPrevSeasonFromFolder_(ss) {
  try {
    var targetSs = ss || SpreadsheetApp.getActiveSpreadsheet();
    var currentFile = DriveApp.getFileById(targetSs.getId());
    var parents = currentFile.getParents();
    if (!parents.hasNext()) return null;
    var originalFolder = parents.next();
    var subFolders = originalFolder.getFoldersByName("上一季資料夾");
    if (!subFolders.hasNext()) return null;
    var prevFolder = subFolders.next();
    var files = prevFolder.getFilesByType(MimeType.GOOGLE_SHEETS);
    var bestFile = null;
    var bestScore = -1;
    while (files.hasNext()) {
      var f = files.next();
      if (f.isTrashed && f.isTrashed()) continue;
      if (f.getId() === targetSs.getId()) continue;
      var fname = String(f.getName() || "");
      var updatedMs = f.getLastUpdated ? f.getLastUpdated().getTime() : 0;
      var priorityBonus = (fname.indexOf("【上一季】") === 0) ? 1e15 : 0;
      var score = priorityBonus + updatedMs;
      if (score > bestScore) {
        bestScore = score;
        bestFile = f;
      }
    }
    if (!bestFile) return null;
    var foundId = bestFile.getId();
    var foundSs = SpreadsheetApp.openById(foundId);
    var foundCfg = getYearAndMonth(foundSs);
    var startYmd = foundCfg && foundCfg.startDate ? formatDateToYMD_(foundCfg.startDate) : "";
    var endYmd = foundCfg && foundCfg.endDate ? formatDateToYMD_(foundCfg.endDate) : "";
    setPrevSeasonMeta_(targetSs, foundId, startYmd, endYmd);
    return {
      spreadsheetId: foundId,
      startDate: foundCfg ? foundCfg.startDate : null,
      endDate: foundCfg ? foundCfg.endDate : null,
      startDateStr: startYmd,
      endDateStr: endYmd
    };
  } catch (err) {
    Logger.log("discoverPrevSeasonFromFolder_ skipped: " + err.toString());
    return null;
  }
}

function getPrevSeasonMeta_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var isPrimarySs = (ss.getId() === SpreadsheetApp.getActiveSpreadsheet().getId());
  var configSheet = getSystemSheet_(ss, "Config");
  var prevId = "";
  var startRaw = "";
  var endRaw = "";

  if (configSheet) {
    var configValues = readConfigValues_(ss, configSheet);
    prevId = extractSpreadsheetIdFromRaw_(configValues[27][1]);
    startRaw = configValues[28][1];
    endRaw = configValues[29][1];
  }

  if (isPrimarySs && (!prevId || !startRaw || !endRaw)) {
    try {
      var props = PropertiesService.getScriptProperties();
      if (!prevId) prevId = extractSpreadsheetIdFromRaw_(props.getProperty("PREV_SEASON_SS_ID"));
      if (!startRaw) startRaw = props.getProperty("PREV_SEASON_START_YMD") || "";
      if (!endRaw) endRaw = props.getProperty("PREV_SEASON_END_YMD") || "";
    } catch (e) {}
  }

  var startDate = parseDateValue_(startRaw, null);
  var endDate = parseDateValue_(endRaw, null);
  if (startDate && !endDate) {
    endDate = new Date(startDate.getFullYear(), startDate.getMonth() + 1, 0, 23, 59, 59);
  }

  return {
    spreadsheetId: prevId,
    startDate: startDate,
    endDate: endDate,
    startDateStr: startDate ? formatDateToYMD_(startDate) : "",
    endDateStr: endDate ? formatDateToYMD_(endDate) : ""
  };
}

function setPrevSeasonMeta_(ss, prevSsId, startYmd, endYmd) {
  var targetSs = ss || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(targetSs, "Config");
  if (configSheet) {
    ensureConfigRows_(configSheet);
    configSheet.getRange("A28:B30").setValues([
      ["上一季同步試算表ID", String(prevSsId || "").trim()],
      ["上一季起始日(yyyy/mm/dd)", String(startYmd || "").trim()],
      ["上一季結束日(yyyy/mm/dd)", String(endYmd || "").trim()]
    ]);
    configSheet.getRange("A28:A30").setFontWeight("bold");
    clearSheetSnapshots_();
  }
  try {
    var props = PropertiesService.getScriptProperties();
    props.setProperty("PREV_SEASON_SS_ID", String(prevSsId || "").trim());
    props.setProperty("PREV_SEASON_START_YMD", String(startYmd || "").trim());
    props.setProperty("PREV_SEASON_END_YMD", String(endYmd || "").trim());
  } catch (e) {}
}

function clearPrevSeasonMeta_(ss) {
  var targetSs = ss || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(targetSs, "Config");
  if (configSheet) {
    ensureConfigRows_(configSheet);
    configSheet.getRange("B28:B30").clearContent();
    clearSheetSnapshots_();
  }
  try {
    var props = PropertiesService.getScriptProperties();
    props.deleteProperty("PREV_SEASON_SS_ID");
    props.deleteProperty("PREV_SEASON_START_YMD");
    props.deleteProperty("PREV_SEASON_END_YMD");
  } catch (e) {}
}

function parseSlotDateInfo_(slotStr, startDate, endDate) {
  var str = String(slotStr || "");
  var dateMatch = str.match(/[（(](\d{1,2})\/(\d{1,2})[)）]/);
  if (!dateMatch || !startDate || !endDate) {
    return { valid: false, inRange: false };
  }
  var m = parseInt(dateMatch[1], 10);
  var d = parseInt(dateMatch[2], 10);
  var timeMatch = str.match(/(\d{1,2}):(\d{2})/);
  var h = timeMatch ? parseInt(timeMatch[1], 10) : 0;
  var min = timeMatch ? parseInt(timeMatch[2], 10) : 0;

  var startY = startDate.getFullYear();
  var startM = startDate.getMonth() + 1;
  var endY = endDate.getFullYear();
  var targetYear = (endY > startY && m < startM) ? endY : startY;

  var startLimit = new Date(startDate.getFullYear(), startDate.getMonth(), startDate.getDate(), 0, 0, 0);
  var endLimit = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate(), 23, 59, 59);
  var classDateOnly = new Date(targetYear, m - 1, d, 0, 0, 0);
  var classStartMs = new Date(targetYear, m - 1, d, h, min, 0).getTime();

  return {
    valid: true,
    inRange: (classDateOnly >= startLimit && classDateOnly <= endLimit),
    year: targetYear,
    month: m,
    day: d,
    hour: h,
    minute: min,
    classDateOnly: classDateOnly,
    classStartMs: classStartMs,
    startLimit: startLimit,
    endLimit: endLimit
  };
}

function getOrCreateSiblingSubfolder_(ss, folderName) {
  var targetSs = ss || SpreadsheetApp.getActiveSpreadsheet();
  var currentFile = DriveApp.getFileById(targetSs.getId());
  var parents = currentFile.getParents();
  var originalFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  var subFolders = originalFolder.getFoldersByName(folderName);
  return subFolders.hasNext() ? subFolders.next() : originalFolder.createFolder(folderName);
}

function scrubSensitiveDataInArchiveSs_(targetSs) {
  if (!targetSs) return;
  try {
    var cfgSh = getSystemSheet_(targetSs, "Config");
    if (cfgSh) {
      ensureConfigRows_(cfgSh);
      cfgSh.getRange("B11").setValue(false);
      cfgSh.getRange("B13").setValue(false);
      cfgSh.getRange("B16").setValue(0);
      cfgSh.getRange("B19").setValue("");
      cfgSh.getRange("B21").setValue("");
      cfgSh.getRange("B27").setValue(false);
      cfgSh.getRange("B28:B30").clearContent();
      cfgSh.getRange("B31:B33").setValues([[false], [false], [false]]);
    }
  } catch (e) {
    Logger.log("scrubSensitiveDataInArchiveSs_ warning: " + e.toString());
  }
}

function archiveAndScrubPreviousSeasonSpreadsheet_(prevSsId, archiveFolder) {
  if (!prevSsId) return false;
  try {
    var prevSs = SpreadsheetApp.openById(prevSsId);
    scrubSensitiveDataInArchiveSs_(prevSs);

    var oldTitle = prevSs.getName() || "智慧排課歷史封存";
    var archiveTitle = oldTitle.indexOf("【封存】") === 0
      ? oldTitle
      : oldTitle.replace(/^【上一季】/, "【封存】");
    if (archiveTitle.indexOf("【封存】") !== 0) {
      archiveTitle = "【封存】" + archiveTitle;
    }
    prevSs.rename(archiveTitle);

    var file = DriveApp.getFileById(prevSsId);
    file.moveTo(archiveFolder);

    try {
      var props = PropertiesService.getScriptProperties();
      var allProps = props.getProperties();
      var prevPrefix = "PREV_TEACHER_CALENDAR_EVENT_" + prevSsId + "__";
      var prevHashKey = "PREV_CALENDAR_LAST_SCHEDULE_HASH_" + prevSsId;
      for (var pk in allProps) {
        if (pk.indexOf(prevPrefix) === 0 || pk === prevHashKey) {
          props.deleteProperty(pk);
        }
      }
    } catch (propErr) {}

    return true;
  } catch (err) {
    Logger.log("archiveAndScrubPreviousSeasonSpreadsheet_ skipped (" + prevSsId + "): " + err.toString());
    return false;
  }
}

function createPreviousSeasonSyncSpreadsheet_(sourceSs, prevFolder, startDateFileStr, endDateFileStr) {
  var title = "【上一季】智慧排課_" + startDateFileStr + "至" + endDateFileStr;
  var prevSs = SpreadsheetApp.create(title);
  prevSs.setSpreadsheetTimeZone(sourceSs.getSpreadsheetTimeZone() || "Asia/Taipei");

  sourceSs.getSheets().forEach(function(sheet) {
    var cp = sheet.copyTo(prevSs);
    cp.setName(sheet.getName());
    try { if (sheet.getTabColor()) cp.setTabColor(sheet.getTabColor()); } catch (e) {}
  });

  var defSheet = prevSs.getSheetByName("工作表1") || prevSs.getSheetByName("Sheet1");
  if (defSheet && prevSs.getSheets().length > 1) {
    prevSs.deleteSheet(defSheet);
  }

  // 安全清理：獨立副本不夾帶 Apps Script 程式碼，同時清空密碼、API Key、自動備份與上一季鏈結欄位
  try {
    var prevCfgSheet = getSystemSheet_(prevSs, "Config");
    if (prevCfgSheet) {
      ensureConfigRows_(prevCfgSheet);
      prevCfgSheet.getRange("B11").setValue(false);
      prevCfgSheet.getRange("B16").setValue(0);
      prevCfgSheet.getRange("B19").setValue("");
      prevCfgSheet.getRange("B21").setValue("");
      prevCfgSheet.getRange("B27").setValue(false);
      prevCfgSheet.getRange("B28:B30").clearContent();
      prevCfgSheet.getRange("B31:B33").setValues([[false], [false], [false]]);
    }
  } catch (cfgErr) {}

  SpreadsheetApp.flush();
  DriveApp.getFileById(prevSs.getId()).moveTo(prevFolder);
  return prevSs;
}

function getTeacherAdminPassword_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) { getYearAndMonth(); configSheet = getSystemSheet_(ss, "Config"); }
  ensureConfigRows_(configSheet);
  var pwd = configSheet.getRange("B19").getValue();
  return pwd ? pwd.toString().trim() : "admin123";
}

function verifyAdminAuth_(tokenOrPwd) {
  var input = String(tokenOrPwd || "").trim();
  if (!input) return { success: false, message: "請先登入老師管理控制台。" };

  try {
    var cache = CacheService.getScriptCache();
    if (cache && cache.get("ADMIN_TOKEN_" + input) === "1") {
      cache.put("ADMIN_TOKEN_" + input, "1", 21600);
      return { success: true, token: input };
    }
  } catch (e) {}

  var correctPwd = getTeacherAdminPassword_();
  if (input === correctPwd) {
    var newToken = Utilities.getUuid();
    try {
      CacheService.getScriptCache().put("ADMIN_TOKEN_" + newToken, "1", 21600);
    } catch (e) {}
    return { success: true, token: newToken };
  }
  return { success: false, message: "驗證逾時或密碼錯誤，請重新登入。" };
}

function validateAdminSessionToken(token) {
  try {
    var auth = verifyAdminAuth_(token);
    return { valid: !!(auth && auth.success) };
  } catch (err) {
    return { valid: false, message: err && err.message ? err.message : String(err) };
  }
}

function logoutAdminSessionToken(token) {
  try {
    var cleanToken = String(token || "").trim();
    if (cleanToken) {
      var cache = CacheService.getScriptCache();
      if (cache) cache.remove("ADMIN_TOKEN_" + cleanToken);
    }
    return { success: true };
  } catch (err) {
    return { success: false };
  }
}

function sanitizeSheetCellText_(val) {
  var str = String(val === undefined || val === null ? "" : val).trim();
  if (!str) return "";
  if (/^[=+@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

function verifyTeacherPassword(pwd) {
  try {
    var correctPwd = getTeacherAdminPassword_();
    if (String(pwd || "").trim() === correctPwd) {
      var token = Utilities.getUuid();
      try {
        CacheService.getScriptCache().put("ADMIN_TOKEN_" + token, "1", 21600);
      } catch (e) {}
      return { success: true, token: token };
    }
    return { success: false, message: "密碼錯誤！請重新輸入。" };
  } catch (err) {
    return { success: false, message: "驗證失敗: " + (err && err.message ? err.message : String(err)) };
  }
}

function getLeaveRuleHours(targetSs) {
  return parseFloat(getConfigForRules_(targetSs)[2][1]) || 24;
}

function getSelectionRuleHours(targetSs) {
  return parseFloat(getConfigForRules_(targetSs)[3][1]) || 24;
}

function getConsecutiveDiscountRules(targetSs, customTransMap) {
  var rules = [];
  readConfigRulePairs_(targetSs, 5).forEach(function(pair) {
    var rate = parseFloat(pair.value);
    if (rate > 0) rules.push({ courseName: normalizeCourseNameForRule(pair.name, customTransMap), displayCourseName: pair.name, rate: rate });
  });
  return rpcSafe_(rules);
}

function getBuyFreeRules(targetSs, customTransMap) {
  var rules = [];
  readConfigRulePairs_(targetSs, 7).forEach(function(pair) {
    var buyCount = parseInt(pair.value, 10);
    if (buyCount > 0) rules.push({ courseName: normalizeCourseNameForRule(pair.name, customTransMap), displayCourseName: pair.name, buyCount: buyCount });
  });
  return rpcSafe_(rules);
}

function getCourseCapacityRules(targetSs, customTransMap) {
  var rules = [];
  readConfigRulePairs_(targetSs, 9).forEach(function(pair) {
    var capacity = parseInt(pair.value, 10);
    if (capacity > 0) rules.push({ courseName: normalizeCourseNameForRule(pair.name, customTransMap), displayCourseName: pair.name, capacity: capacity });
  });
  return rpcSafe_(rules);
}

function getCourseCapacityStatusForJson() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var capacityRules = getCourseCapacityRules();
  if (capacityRules.length === 0) return [];
  var studentsSheet = getSystemSheet_(ss, "ClassStudents");
  var courseStudents = {};
  var slotCourseStudents = {};

  if (studentsSheet) {
    var lastRow = studentsSheet.getLastRow();
    var lastColumn = studentsSheet.getLastColumn();

    if (lastRow >= 2 && lastColumn >= 2) {
      var cellValues = studentsSheet.getRange(1, 1, lastRow, lastColumn).getDisplayValues();
      var headers = cellValues.shift();

      for (var r = 0; r < cellValues.length; r++) {
        if (!cellValues[r]) continue;
        var slotTime = cellValues[r][0] ? cellValues[r][0].toString().trim() : "";
        for (var c = 1; c < cellValues[r].length; c++) {
          var cellText = cellValues[r][c] ? cellValues[r][c].toString().trim() : "";
          if (!cellText || cellText === "有空" || cellText === "客滿" || cellText === "不開放") continue;

          var dayHeader = headers[c] ? headers[c].toString().trim() : "";
          var slotKey = normalizeSlotName(dayHeader + " " + slotTime);
          if (!slotCourseStudents[slotKey]) slotCourseStudents[slotKey] = {};

          cellText.split(" / ").forEach(function(part) {
            part = part.trim();
            var openParenIdx = part.indexOf("(");
            var closeParenIdx = part.lastIndexOf(")");
            if (openParenIdx === -1 || closeParenIdx <= openParenIdx) return;

            var rawCourseName = part.substring(0, openParenIdx).trim();
            var courseName = normalizeCourseNameForRule(rawCourseName);
            if (!courseName) return;

            var studentNames = part.substring(openParenIdx + 1, closeParenIdx).split(",").map(function(x) { return x.trim(); }).filter(Boolean);

            if (!courseStudents[courseName]) courseStudents[courseName] = {};
            if (!slotCourseStudents[slotKey][courseName]) slotCourseStudents[slotKey][courseName] = {};

            studentNames.forEach(function(name) {
              var key = name.toLowerCase();
              courseStudents[courseName][key] = name;
              slotCourseStudents[slotKey][courseName][key] = name;
            });
          });
        }
      }
    }
  }

  return rpcSafe_(capacityRules.map(function(rule) {
    var allStudents = courseStudents[rule.courseName] || {};
    var slotCounts = {};

    Object.keys(slotCourseStudents).forEach(function(slotKey) {
      var slotStudents = (slotCourseStudents[slotKey] && slotCourseStudents[slotKey][rule.courseName]) || {};
      slotCounts[slotKey] = Object.keys(slotStudents).length;
    });

    return {
      courseName: rule.courseName,
      configCourseName: rule.displayCourseName || rule.courseName,
      capacity: rule.capacity,
      count: Object.keys(allStudents).length,
      slotCounts: slotCounts
    };
  }));
}

function normalizeTimezoneString_(tzStr) {
  if (!tzStr) return "GMT";
  var s = String(tzStr).trim();
  if (/^UTC$/i.test(s) || /^GMT$/i.test(s) || /^UTC\+0+$/i.test(s) || /^GMT\+0+$/i.test(s) || /^UTC\-0+$/i.test(s)) {
    return "GMT";
  }
  var m = s.match(/^(?:UTC|GMT)\s*([+-])\s*(\d{1,2})(?::?(\d{2}))?$/i);
  if (m) {
    var sign = m[1];
    var hr = ('0' + parseInt(m[2], 10)).slice(-2);
    var min = m[3] ? ('0' + parseInt(m[3], 10)).slice(-2) : '00';
    return "GMT" + sign + hr + ":" + min;
  }
  return s;
}

function getCalendarConfig_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) { getYearAndMonth(ss); configSheet = getSystemSheet_(ss, "Config"); }

  var configValues = readConfigValues_(ss, configSheet);
  var teacherGmail = configValues[11][1];
  teacherGmail = teacherGmail ? teacherGmail.toString().trim().toLowerCase() : "";

  var rawEnabled = configValues[12][1];
  var enabled = rawEnabled === true || String(rawEnabled).trim().toLowerCase() === "true";

  var timeZone = syncSpreadsheetTimezone_(ss);

  return { teacherGmail: teacherGmail, enabled: enabled, timeZone: timeZone };
}

function getCalendarConfigForJson() {
  return rpcSafe_(getCalendarConfig_());
}

function parseCalendarSlot_(dayText, timeText, yearConfig, timeZone) {
  var dayMatch = String(dayText || "").match(/\((\d{1,2})\/(\d{1,2})\)/);
  var timeMatch = String(timeText || "").match(/(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})/);
  if (!dayMatch || !timeMatch) return null;

  var monthNum = parseInt(dayMatch[1], 10);
  var dayNum = parseInt(dayMatch[2], 10);

  var baseYear = yearConfig.year || 2026;
  if (yearConfig.startDate && yearConfig.endDate) {
    var startY = yearConfig.startDate.getFullYear();
    var startM = yearConfig.startDate.getMonth() + 1;
    var endY = yearConfig.endDate.getFullYear();

    if (endY > startY && monthNum < startM) {
      baseYear = endY;
    } else {
      baseYear = startY;
    }
  }

  var month = ('0' + monthNum).slice(-2);
  var day = ('0' + dayNum).slice(-2);
  var sh = ('0' + parseInt(timeMatch[1], 10)).slice(-2);
  var sm = ('0' + parseInt(timeMatch[2], 10)).slice(-2);
  var eh = ('0' + parseInt(timeMatch[3], 10)).slice(-2);
  var em = ('0' + parseInt(timeMatch[4], 10)).slice(-2);

  var tz = normalizeTimezoneString_(timeZone || "Asia/Taipei");
  var startStr = baseYear + "/" + month + "/" + day + " " + sh + ":" + sm + ":00";
  var endStr = baseYear + "/" + month + "/" + day + " " + eh + ":" + em + ":00";

  var start = Utilities.parseDate(startStr, tz, "yyyy/MM/dd HH:mm:ss");
  var end = Utilities.parseDate(endStr, tz, "yyyy/MM/dd HH:mm:ss");

  if (!start || !end || isNaN(start.getTime()) || isNaN(end.getTime())) return null;

  return { start: start, end: end };
}

// ==========================================
// 輔助函式：透過 Calendar 進階服務安全列出與刪除活動（保證 sendUpdates: "none"）
// ==========================================
function isTutoringCalendarEvent_(ev) {
  if (!ev || ev.status === "cancelled") return false;
  var desc = ev.description || "";
  var title = ev.summary || "";
  return (
    desc.indexOf("【智慧排課系統】") !== -1 ||
    desc.indexOf("【學生名單 / Student List】") !== -1 ||
    title.indexOf("人)") !== -1
  );
}

function listCalendarEventsNoCache_(calendarId, startTime, endTime) {
  var results = [];
  var pageToken = null;
  var timeMin = Utilities.formatDate(startTime, "UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");
  var timeMax = Utilities.formatDate(endTime, "UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");

  do {
    var params = {
      timeMin: timeMin,
      timeMax: timeMax,
      singleEvents: true,
      maxResults: 2500
    };
    if (pageToken) params.pageToken = pageToken;

    var resp = Calendar.Events.list(calendarId, params);
    if (resp && resp.items && resp.items.length > 0) {
      results = results.concat(resp.items);
    }
    pageToken = resp ? resp.nextPageToken : null;
  } while (pageToken);

  return results;
}

function deleteCalendarEventNoMail_(calendarId, eventId) {
  if (!eventId) return;
  var cleanId = String(eventId).replace(/@google\.com$/i, "");
  if (typeof Calendar.Events.remove === "function") {
    return Calendar.Events.remove(calendarId, cleanId, { sendUpdates: "none" });
  } else if (typeof Calendar.Events["delete"] === "function") {
    return Calendar.Events["delete"](calendarId, cleanId, { sendUpdates: "none" });
  }
}

// ==========================================
// 老師行事曆同步核心（進階服務版：全程 sendUpdates: "none" 不寄任何信）
// ==========================================
function syncTeacherCalendar_(forceSync, targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var primarySs = SpreadsheetApp.getActiveSpreadsheet();
  var isPrimarySs = (ss.getId() === primarySs.getId());
  var config = getCalendarConfig_(ss);
  if (!isPrimarySs) {
    var primaryConfig = getCalendarConfig_(primarySs);
    config = {
      enabled: primaryConfig.enabled,
      teacherGmail: primaryConfig.teacherGmail || config.teacherGmail,
      timeZone: config.timeZone || primaryConfig.timeZone
    };
  }
  if (!config.enabled || !config.teacherGmail) {
    return { success: true, skipped: true, created: 0, updated: 0, deleted: 0, count: 0 };
  }

  if (typeof Calendar === "undefined" || !Calendar.Events) {
    return { success: false, message: "尚未在 Apps Script 左側「服務(+)」新增 Google Calendar API (Calendar)！" };
  }

  var statusSheet = getSystemSheet_(ss, "ClassStatus");
  var studentsSheet = getSystemSheet_(ss, "ClassStudents");
  var regSheet = getSystemSheet_(ss, "Registration Successful");
  if (!regSheet || regSheet.getLastRow() <= 1) {
    regSheet = getSystemSheet_(primarySs, "Registration Successful");
  }
  if (!statusSheet || !studentsSheet) return { success: false, message: "缺少狀態或學生分頁" };

  var statusLastRow = statusSheet.getLastRow();
  var statusLastCol = statusSheet.getLastColumn();
  if (statusLastRow < 2 || statusLastCol < 2) return { success: true, created: 0, updated: 0, deleted: 0, count: 0 };

  var masterSheet = getSystemSheet_(ss, "MasterTimetable");
  if (!masterSheet) return { success: false, message: "缺少 MasterTimetable" };
  var masterLastCol = masterSheet.getLastColumn();
  var classColCount = Math.min(masterLastCol, statusLastCol);

  var statusValues = statusSheet.getRange(1, 1, statusLastRow, classColCount).getValues();
  var studLastRow = Math.min(studentsSheet.getLastRow(), statusLastRow);
  var studentsValues = studLastRow >= 1 ? studentsSheet.getRange(1, 1, studLastRow, classColCount).getValues() : [];

  var studentShareEmailMap = {};
  if (regSheet && regSheet.getLastRow() > 1) {
    var regData = regSheet.getDataRange().getValues();
    for (var ri = 1; ri < regData.length; ri++) {
      var rName = regData[ri][0] ? regData[ri][0].toString().trim() : "";
      var rEmail = regData[ri][1] ? regData[ri][1].toString().trim().toLowerCase() : "";
      var isAutoShare = regData[ri][2] === true || String(regData[ri][2]).toLowerCase() === "true";
      if (rName && rEmail && isAutoShare) {
        studentShareEmailMap[normalizeRegistrationName(rName)] = rEmail;
      }
    }
  }

  var yearConfig = getYearAndMonth(ss);
  var transMap = getDynamicCourseTranslationMap_(ss);
  var desired = {};
  var scheduleFingerprintStr = (config.teacherGmail || "") + "|";
  var minDesiredMs = null;
  var maxDesiredMs = null;

  for (var r = 1; r < statusValues.length; r++) {
    if (!statusValues[r]) continue;
    var timeText = statusValues[r][0] ? statusValues[r][0].toString().trim() : "";
    if (!timeText) continue;

    for (var c = 1; c < classColCount; c++) {
      var dayText = statusValues[0][c] ? statusValues[0][c].toString().trim() : "";
      var statusText = statusValues[r][c] ? statusValues[r][c].toString().trim() : "";
      var studentText = (studentsValues[r] && studentsValues[r][c]) ? studentsValues[r][c].toString().trim() : "";

      if (!statusText || statusText === "有空" || statusText === "客滿" || statusText === "不開放") continue;

      var parsed = parseCalendarSlot_(dayText, timeText, yearConfig, config.timeZone);
      if (!parsed) continue;

      var courseName = statusText.replace(/\s*\(\d+人\)$/, "").trim();
      if (!courseName) continue;

      var studentNames = [];
      var studentMatch = studentText.match(/^(.*?)(?:\s*\((.*)\))$/);
      if (studentMatch) {
        studentNames = studentMatch[2].split(",").map(function(x) { return x.trim(); }).filter(Boolean);
      }

      if (studentNames.length === 0) continue;

      var guestsToAdd = [];
      studentNames.forEach(function(sName) {
        var key = normalizeRegistrationName(sName);
        if (studentShareEmailMap[key] && guestsToAdd.indexOf(studentShareEmailMap[key]) === -1) {
          guestsToAdd.push(studentShareEmailMap[key]);
        }
      });

      scheduleFingerprintStr += (dayText + timeText + courseName + studentNames.join(",") + "[" + guestsToAdd.join(",") + "];");

      var tzNormalized = normalizeTimezoneString_(config.timeZone);
      var key = Utilities.formatDate(parsed.start, tzNormalized, "yyyyMMdd_HHmm") + "__" + normalizeCourseNameForRule(courseName, transMap);
      var enTitle = transMap.zhToEn[courseName] || courseName;
      var zhTitle = transMap.enToZh[courseName] || courseName;
      var displayTitle = (enTitle !== zhTitle) ? (enTitle + " (" + studentNames.length + ") " + zhTitle + " (" + studentNames.length + "人)") : (zhTitle + " (" + studentNames.length + "人)");

      var cleanNamesList = studentNames.map(function(raw) {
        var cleanName = String(raw || "").replace(/\d+/g, "").replace(/[\-－‐‑‒–—_#]/g, "").trim();
        return "● " + cleanName;
      }).join("\n");

      var sMs = parsed.start.getTime();
      var eMs = parsed.end.getTime();
      if (minDesiredMs === null || sMs < minDesiredMs) minDesiredMs = sMs;
      if (maxDesiredMs === null || eMs > maxDesiredMs) maxDesiredMs = eMs;

      desired[key] = {
        key: key,
        start: parsed.start,
        end: parsed.end,
        title: displayTitle,
        guests: guestsToAdd,
        studentNames: cleanNamesList
      };
    }
  }

  var currentFingerprint = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, scheduleFingerprintStr));
  var props = PropertiesService.getScriptProperties();
  var hashPropKey = isPrimarySs ? "CALENDAR_LAST_SCHEDULE_HASH" : ("PREV_CALENDAR_LAST_SCHEDULE_HASH_" + ss.getId());
  var lastFingerprint = props.getProperty(hashPropKey);

  if (!forceSync && lastFingerprint && lastFingerprint === currentFingerprint) {
    Logger.log("課表人員與時段無變動，略過日曆同步以節省 API 額度。");
    return { success: true, skipped: true, created: 0, updated: 0, deleted: 0, count: Object.keys(desired).length };
  }

  var calendarId = config.teacherGmail;
  var tz = normalizeTimezoneString_(config.timeZone || "Asia/Taipei");
  var scanStart = null;
  var scanEnd = null;
  var strictStartMs = null;
  var strictEndMs = null;

  if (yearConfig.startDate && yearConfig.endDate) {
    var startStr = formatDateToYMD_(yearConfig.startDate) + " 00:00:00";
    var endExactStr = formatDateToYMD_(yearConfig.endDate) + " 23:59:59";
    var strictStart = Utilities.parseDate(startStr, tz, "yyyy/MM/dd HH:mm:ss");
    var strictEnd = Utilities.parseDate(endExactStr, tz, "yyyy/MM/dd HH:mm:ss");
    strictStartMs = strictStart.getTime();
    strictEndMs = strictEnd.getTime();

    scanStart = strictStart;
    if (isPrimarySs) {
      var nextDayOfEnd = new Date(yearConfig.endDate.getTime() + 24 * 60 * 60 * 1000);
      scanEnd = Utilities.parseDate(formatDateToYMD_(nextDayOfEnd) + " 23:59:59", tz, "yyyy/MM/dd HH:mm:ss");
    } else {
      scanEnd = strictEnd;
    }
  }

  if (minDesiredMs !== null && (!scanStart || minDesiredMs < scanStart.getTime())) {
    scanStart = new Date(minDesiredMs - 60 * 60 * 1000);
  }
  if (maxDesiredMs !== null && (!scanEnd || maxDesiredMs > scanEnd.getTime())) {
    scanEnd = new Date(maxDesiredMs + 60 * 60 * 1000);
  }

  var existingEvents = [];
  var existingById = {};
  try {
    if (scanStart && scanEnd) {
      existingEvents = listCalendarEventsNoCache_(calendarId, scanStart, scanEnd);
      existingEvents.forEach(function(ev) {
        if (ev && ev.id && ev.status !== "cancelled") {
          existingById[ev.id] = ev;
        }
      });
    } else {
      Calendar.Calendars.get(calendarId);
    }
  } catch (e) {
    return { success: false, message: "找不到或無法存取老師行事曆 (" + calendarId + "): " + e.toString() };
  }

  var allProps = props.getProperties();
  var prefix = isPrimarySs ? "TEACHER_CALENDAR_EVENT__" : ("PREV_TEACHER_CALENDAR_EVENT_" + ss.getId() + "__");
  var protectedOtherSeasonIds = {};
  Object.keys(allProps).forEach(function(pk) {
    if (pk.indexOf(prefix) === 0) return;
    if (pk.indexOf("TEACHER_CALENDAR_EVENT__") === 0 || pk.indexOf("PREV_TEACHER_CALENDAR_EVENT_") === 0) {
      var pVal = allProps[pk];
      if (pVal) {
        protectedOtherSeasonIds[String(pVal).replace(/@google\.com$/i, "")] = true;
      }
    }
  });

  var validEventIds = {};
  var deletedIds = {};

  var createdCount = 0;
  var updatedCount = 0;
  var deletedCount = 0;

  Object.keys(desired).forEach(function(key) {
    var item = desired[key];
    var propKey = prefix + key;
    var rawEventId = allProps[propKey] || "";
    var cleanEventId = rawEventId ? String(rawEventId).replace(/@google\.com$/i, "") : "";
    var eventObj = null;

    try {
      if (cleanEventId) {
        if (existingById[cleanEventId]) {
          eventObj = existingById[cleanEventId];
        } else {
          try {
            var fetched = Calendar.Events.get(calendarId, cleanEventId);
            if (fetched && fetched.status !== "cancelled") {
              eventObj = fetched;
            }
          } catch (getErr) {
            eventObj = null;
          }
        }
      }

      var itemStartMs = item.start.getTime();
      var itemEndMs = item.end.getTime();
      var tutoringEventsAtSlot = [];

      existingEvents.forEach(function(ev) {
        if (!isTutoringCalendarEvent_(ev) || deletedIds[ev.id]) return;
        var cleanEvId = String(ev.id || "").replace(/@google\.com$/i, "");
        if (protectedOtherSeasonIds[cleanEvId]) return;
        if (!ev.start || !ev.start.dateTime || !ev.end || !ev.end.dateTime) return;
        var evStartMs = new Date(ev.start.dateTime).getTime();
        var evEndMs = new Date(ev.end.dateTime).getTime();
        if (evStartMs < itemEndMs && evEndMs > itemStartMs) {
          tutoringEventsAtSlot.push(ev);
        }
      });

      if (!eventObj && tutoringEventsAtSlot.length > 0) {
        eventObj = tutoringEventsAtSlot[0];
        props.setProperty(propKey, eventObj.id);
      }

      if (tutoringEventsAtSlot.length > 1) {
        for (var dupIdx = 0; dupIdx < tutoringEventsAtSlot.length; dupIdx++) {
          var dupEv = tutoringEventsAtSlot[dupIdx];
          if (eventObj && dupEv.id === eventObj.id) continue;
          try {
            deleteCalendarEventNoMail_(calendarId, dupEv.id);
            deletedIds[dupEv.id] = true;
            deletedCount++;
          } catch (delDupErr) {}
        }
      }

      var description = "【智慧排課系統】\n【學生名單 / Student List】\n" + item.studentNames;
      var startRfc = Utilities.formatDate(item.start, "UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");
      var endRfc = Utilities.formatDate(item.end, "UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");

      var existingAttMap = {};
      if (eventObj && eventObj.attendees) {
        eventObj.attendees.forEach(function(att) {
          if (att && att.email) existingAttMap[att.email.toLowerCase()] = att;
        });
      }

      var desiredAttendees = (item.guests || []).map(function(gEmail) {
        var lower = gEmail.toLowerCase();
        return existingAttMap[lower] ? existingAttMap[lower] : { email: lower };
      });

      var eventResource = {
        summary: item.title,
        description: description,
        start: { dateTime: startRfc },
        end: { dateTime: endRfc },
        attendees: desiredAttendees
      };

      if (!eventObj) {
        var created = Calendar.Events.insert(eventResource, calendarId, { sendUpdates: "none" });
        if (created && created.id) {
          props.setProperty(propKey, created.id);
          validEventIds[created.id] = true;
        }
        createdCount++;
      } else {
        var patched = Calendar.Events.patch(eventResource, calendarId, eventObj.id, { sendUpdates: "none" });
        var finalId = (patched && patched.id) ? patched.id : eventObj.id;
        props.setProperty(propKey, finalId);
        validEventIds[finalId] = true;
        updatedCount++;
      }
    } catch (err) {
      Logger.log("更新行事曆活動異常: " + err.toString());
    }
  });

  // 第一重：清理不存在的舊屬性快取
  Object.keys(allProps).forEach(function(propKey) {
    if (propKey.indexOf(prefix) === 0) {
      var eventKey = propKey.substring(prefix.length);
      if (!desired[eventKey]) {
        var oldEventId = allProps[propKey];
        if (oldEventId) {
          var oldCleanId = String(oldEventId).replace(/@google\.com$/i, "");
          if (!validEventIds[oldCleanId] && !deletedIds[oldCleanId] && !protectedOtherSeasonIds[oldCleanId]) {
            try {
              deleteCalendarEventNoMail_(calendarId, oldCleanId);
              deletedIds[oldCleanId] = true;
              deletedCount++;
            } catch (delErr) {
              Logger.log("刪除舊活動失敗: " + delErr.toString());
            }
          }
        }
        props.deleteProperty(propKey);
      }
    }
  });

  // 第二重：深度掃描清除該季區間內多餘/已被取消的排課活動（嚴格保護跨季活動）
  if ((forceSync || !isPrimarySs) && existingEvents.length > 0) {
    try {
      existingEvents.forEach(function(ev) {
        if (isTutoringCalendarEvent_(ev)) {
          var cleanEvId = String(ev.id || "").replace(/@google\.com$/i, "");
          if (protectedOtherSeasonIds[cleanEvId]) return;
          if (!isPrimarySs && strictStartMs !== null && strictEndMs !== null && ev.start && ev.start.dateTime) {
            var evMs = new Date(ev.start.dateTime).getTime();
            if (evMs < strictStartMs || evMs > strictEndMs) return;
          }
          if (!validEventIds[ev.id] && !validEventIds[cleanEvId] && !deletedIds[ev.id]) {
            try {
              deleteCalendarEventNoMail_(calendarId, ev.id);
              deletedIds[ev.id] = true;
              deletedCount++;
            } catch (e) {
              Logger.log("清除幽靈活動失敗: " + e.toString());
            }
          }
        }
      });
    } catch (sweepErr) {
      Logger.log("日曆深度掃描清除異常: " + sweepErr.toString());
    }
  }

  props.setProperty(hashPropKey, currentFingerprint);

  return {
    success: true,
    created: createdCount,
    updated: updatedCount,
    deleted: deletedCount,
    count: Object.keys(desired).length
  };
}

function migrateCalendarPropsToPrevSeason_(oldPrevId, newPrevId) {
  try {
    var props = PropertiesService.getScriptProperties();
    var allProps = props.getProperties();
    var oldPrevPrefix = oldPrevId ? ("PREV_TEACHER_CALENDAR_EVENT_" + oldPrevId + "__") : "";
    var newPrevPrefix = newPrevId ? ("PREV_TEACHER_CALENDAR_EVENT_" + newPrevId + "__") : "";
    var curPrefix = "TEACHER_CALENDAR_EVENT__";

    Object.keys(allProps).forEach(function(k) {
      if (oldPrevPrefix && k.indexOf(oldPrevPrefix) === 0) {
        props.deleteProperty(k);
      } else if (k.indexOf(curPrefix) === 0) {
        if (newPrevPrefix) {
          var suffix = k.substring(curPrefix.length);
          props.setProperty(newPrevPrefix + suffix, allProps[k]);
        }
        props.deleteProperty(k);
      }
    });

    if (oldPrevId) {
      props.deleteProperty("PREV_CALENDAR_LAST_SCHEDULE_HASH_" + oldPrevId);
    }
    var curHash = props.getProperty("CALENDAR_LAST_SCHEDULE_HASH");
    if (curHash && newPrevId) {
      props.setProperty("PREV_CALENDAR_LAST_SCHEDULE_HASH_" + newPrevId, curHash);
    }
    props.deleteProperty("CALENDAR_LAST_SCHEDULE_HASH");
  } catch (e) {
    Logger.log("migrateCalendarPropsToPrevSeason_ 略過: " + (e && e.message ? e.message : String(e)));
  }
}

// ==========================================
// 行事曆背景同步：課表變動時只排隊，由一次性觸發器執行，選課不必等 Google 日曆
// ==========================================
function queueCalendarSync_(ss) {
  var config = getCalendarConfig_(ss);
  if (!config.enabled || !config.teacherGmail) return;
  try {
    scheduleOnce_("processCalendarSync", 5000);
  } catch (e) {
    // 直接改試算表觸發的 onEdit 沒有權限建立觸發器，改由每 6 小時的排程補上
    Logger.log("行事曆背景同步未能排入: " + e.toString());
  }
}

// 日曆同步可能很久，用 UserLock 互斥，不佔用選課的 ScriptLock
function withCalendarLock_(waitMs, fn) {
  var lock = LockService.getUserLock();
  lock.waitLock(waitMs);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function processCalendarSync() {
  // 先刪觸發器再讀課表：同步期間若又有變動，會重新排一次，不會漏掉
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    deleteTriggersFor_("processCalendarSync");
  } finally {
    lock.releaseLock();
  }
  var res = withCalendarLock_(60000, function() { return syncTeacherCalendar_(false); });
  if (res && !res.success) Logger.log("行事曆背景同步失敗: " + res.message);
}

function executeForceResyncCalendarCore_() {
  return withCalendarLock_(30000, forceResyncCalendar_);
}

function forceResyncCalendar_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var activeTz = syncSpreadsheetTimezone_(ss);
  var config = getCalendarConfig_(ss);
  if (!config.enabled || !config.teacherGmail) {
    return { success: false, message: "行事曆功能未開啟或未填寫老師 Gmail" };
  }

  var props = PropertiesService.getScriptProperties();
  var allProps = props.getProperties();
  var prefix = "TEACHER_CALENDAR_EVENT__";
  for (var k in allProps) {
    if (k.indexOf(prefix) === 0) {
      props.deleteProperty(k);
    }
  }
  props.deleteProperty("CALENDAR_LAST_SCHEDULE_HASH");

  var res = syncTeacherCalendar_(true, ss);
  if (res) res.timezone = activeTz;

  if (res && res.success) {
    try {
      var prevMeta = getPrevSeasonMeta_(ss);
      if (!prevMeta.spreadsheetId) {
        var discoveredPrev = discoverPrevSeasonFromFolder_(ss);
        if (discoveredPrev && discoveredPrev.spreadsheetId) prevMeta = discoveredPrev;
      }
      if (prevMeta.spreadsheetId) {
        var prevPrefix = "PREV_TEACHER_CALENDAR_EVENT_" + prevMeta.spreadsheetId + "__";
        var allPropsPrev = props.getProperties();
        for (var pk in allPropsPrev) {
          if (pk.indexOf(prevPrefix) === 0) {
            props.deleteProperty(pk);
          }
        }
        props.deleteProperty("PREV_CALENDAR_LAST_SCHEDULE_HASH_" + prevMeta.spreadsheetId);
        var prevSs = SpreadsheetApp.openById(prevMeta.spreadsheetId);
        var prevRes = syncTeacherCalendar_(true, prevSs);
        if (prevRes && prevRes.success && !prevRes.skipped) {
          res.count = (res.count || 0) + (prevRes.count || 0);
          res.created = (res.created || 0) + (prevRes.created || 0);
          res.updated = (res.updated || 0) + (prevRes.updated || 0);
          res.deleted = (res.deleted || 0) + (prevRes.deleted || 0);
          res.prevCount = prevRes.count || 0;
        }
      }
    } catch (prevCalErr) {
      Logger.log("強制重新同步上一季行事曆略過: " + (prevCalErr && prevCalErr.message ? prevCalErr.message : String(prevCalErr)));
    }
  }

  return res;
}

function forceResyncCalendarFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var config = getCalendarConfig_();
  if (!config.enabled) {
    ui.alert("⚠️ 目前行事曆功能尚未開啟，請先至 Config!B13 設為 true。");
    return;
  }
  if (!config.teacherGmail) {
    ui.alert("⚠️ 請先至 Config!B12 填寫老師 Gmail 信箱。");
    return;
  }

  var res = executeForceResyncCalendarCore_();

  if (res && res.success) {
    var msg = "✅ 老師 Google 行事曆已全部強制重新同步完成！\n\n" +
              "🌐 連動時區：" + (res.timezone || "") + "\n" +
              "📊 目前排定課程：" + (res.count || 0) + " 堂\n" +
              "➕ 新增活動：" + (res.created || 0) + " 個\n" +
              "✏️ 更新活動：" + (res.updated || 0) + " 個\n" +
              "🗑️ 刪除多餘/舊活動：" + (res.deleted || 0) + " 個\n\n" +
              "（所有不在課表上的多餘活動已徹底清理乾淨，且全程未寄發任何日曆通知信！）";
    ui.alert(msg);
  } else {
    ui.alert("❌ 行事曆同步失敗：" + (res ? res.message : "未知錯誤"));
  }
}

// ==========================================
// 學生手動共用行事曆（進階服務版：sendUpdates: "none" 不寄任何信）
// ==========================================
function shareStudentCalendar(studentName, studentEmail) {
  studentName = studentName ? studentName.toString().trim() : "";
  studentEmail = studentEmail ? studentEmail.toString().trim().toLowerCase() : "";

  if (!studentName || !studentEmail) return { success: false, message: "缺少學生姓名或 Email。" };

  var config = getCalendarConfig_();
  if (!config.enabled) return { success: false, message: "目前未啟用行事曆功能，請在 Config!B13 設為 true。" };
  if (!config.teacherGmail) return { success: false, message: "Config!B12 尚未設定老師gmail。" };

  if (typeof Calendar === "undefined" || !Calendar.Events) {
    return { success: false, message: "尚未在 Apps Script 左側「服務(+)」新增 Google Calendar API (Calendar)！" };
  }

  var calendarId = config.teacherGmail;
  try {
    Calendar.Calendars.get(calendarId);
  } catch (e) {
    return { success: false, message: "存取行事曆失敗: " + e.toString() };
  }

  var result = searchStudentData(studentName);
  if (!result || !result.success) return { success: false, message: "找不到學生的排課資料。" };

  var schedule = (result.schedule || []).filter(function(item) { return item && !item.isLeave; });
  if (schedule.length === 0) return { success: false, message: "目前沒有可共用的已排定課程。" };

  var yearConfig = getYearAndMonth();
  var added = 0, alreadyShared = 0, notFound = 0, errors = [];

  schedule.forEach(function(item) {
    try {
      var parsed = parseCalendarSlot_(item.day, item.time, yearConfig, config.timeZone);
      if (!parsed) { notFound++; return; }

      var events = listCalendarEventsNoCache_(calendarId, parsed.start, parsed.end)
        .filter(function(ev) { return ev && ev.status !== "cancelled"; });
      if (events.length === 0) { notFound++; return; }

      events.forEach(function(ev) {
        var attendees = ev.attendees ? ev.attendees.slice() : [];
        var exists = attendees.some(function(att) {
          return att && att.email && att.email.toLowerCase() === studentEmail;
        });

        if (exists) {
          alreadyShared++;
        } else {
          attendees.push({ email: studentEmail });
          Calendar.Events.patch({ attendees: attendees }, calendarId, ev.id, { sendUpdates: "none" });
          added++;
        }
      });
    } catch (err) {
      errors.push(String(item.day || "") + " " + String(item.time || "") + ": " + err.toString());
    }
  });

  return { success: true, teacherGmail: config.teacherGmail, added: added, alreadyShared: alreadyShared, notFound: notFound, errors: errors };
}

function getSystemNotesForJson(lang) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) { getYearAndMonth(); configSheet = getSystemSheet_(ss, "Config"); }
  ensureConfigRows_(configSheet);

  var notesVals = configSheet.getRange("B23:B25").getValues();
  var usageNote = notesVals[0] && notesVals[0][0] ? notesVals[0][0].toString().trim() : DEFAULT_USAGE_NOTE;
  var discountNote = notesVals[1] && notesVals[1][0] ? notesVals[1][0].toString().trim() : DEFAULT_DISCOUNT_NOTE;
  var weeklyBatchNote = notesVals[2] && notesVals[2][0] ? notesVals[2][0].toString().trim() : DEFAULT_WEEKLY_BATCH_NOTE;

  if (lang === "en") {
    usageNote = translateCached_(usageNote, "zh-TW", "en");
    discountNote = translateCached_(discountNote, "zh-TW", "en");
    weeklyBatchNote = translateCached_(weeklyBatchNote, "zh-TW", "en");
  }

  return rpcSafe_({
    usageNote: usageNote,
    discountNote: discountNote,
    weeklyBatchNote: weeklyBatchNote
  });
}

function normalizeSlotName(rawSlot) {
  if (!rawSlot) return "";
  var s = rawSlot.toString().trim();
  s = s.replace(/星期/g, "週");
  s = s.replace(/\s+/g, " ");
  return s;
}

// ==========================================
// ★ 防呆初始化：確保 MasterTimetable 與 CoursePricing 存在且具有初始時段與價目
// ==========================================
function ensureMasterTimetableAndPricingSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var yearConfig = getYearAndMonth(ss);

  var pricingSheet = getSystemSheet_(ss, "CoursePricing");
  if (!pricingSheet || pricingSheet.getLastRow() < 2) {
    if (!pricingSheet) pricingSheet = ss.insertSheet("CoursePricing");
    var defaultPricing = [
      ["Course Name (EN)", "課程名稱 (ZH)", "Price ($/hr)"],
      ["Elementary 1-on-1", "國小一對一", 600],
      ["Middle School 1-on-1", "國中一對一", 800],
      ["High School 1-on-1", "高中一對一", 1000],
      ["Elementary Small Group", "國小團體班", 450],
      ["Middle School Small Group", "國中團體班", 600],
      ["English Conversation", "英語口說", 700],
      ["Math Olympiad", "奧林匹克數學", 900]
    ];
    pricingSheet.getRange(1, 1, defaultPricing.length, 3).setValues(defaultPricing);
    pricingSheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#ebf8ff");
    pricingSheet.autoResizeColumns(1, 3);
  }

  var masterSheet = getOrCreateSystemSheet_(ss, "MasterTimetable");

  var defaultSlots = [
    "09:00 - 10:00", "10:00 - 11:00", "11:00 - 12:00",
    "13:00 - 14:00", "14:00 - 15:00", "15:00 - 16:00", "16:00 - 17:00",
    "18:00 - 19:00", "19:00 - 20:00", "20:00 - 21:00"
  ];

  if (masterSheet.getLastRow() < 2) {
    masterSheet.getRange(1, 1).setValue("時間 / 星期(有空/客滿/不開放)");
    var slotRows = defaultSlots.map(function(s) { return [s]; });
    masterSheet.getRange(2, 1, slotRows.length, 1).setValues(slotRows);
  }

  updateMasterTimetableHeaders(ss, yearConfig);

  var curLastRow = masterSheet.getLastRow();
  var curLastCol = masterSheet.getLastColumn();
  if (curLastRow >= 2 && curLastCol >= 2) {
    var checkRange = masterSheet.getRange(2, 2, curLastRow - 1, curLastCol - 1);
    var checkVals = checkRange.getValues();
    var hasAnyVal = false;
    for (var cr = 0; cr < checkVals.length; cr++) {
      for (var cc = 0; cc < checkVals[cr].length; cc++) {
        if (checkVals[cr][cc] !== "") { hasAnyVal = true; break; }
      }
      if (hasAnyVal) break;
    }
    if (!hasAnyVal) {
      for (var ir = 0; ir < checkVals.length; ir++) {
        for (var ic = 0; ic < checkVals[ir].length; ic++) {
          checkVals[ir][ic] = "有空";
        }
      }
      checkRange.setValues(checkVals);
    }
  }

  var statusSheet = getSystemSheet_(ss, "ClassStatus");
  if (!statusSheet || statusSheet.getLastRow() < 2) {
    syncWeeklyStatus(false);
  }
  return yearConfig;
}

// ==========================================
// 1.3 依據 起始日～結束日 自動重設 MasterTimetable 標題與欄位數
// ==========================================
function updateMasterTimetableHeaders(targetSs, optYearConfig) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = getOrCreateSystemSheet_(ss, "MasterTimetable");
  
  var config = optYearConfig || getYearAndMonth(ss);
  var startDate = config.startDate;
  var endDate = config.endDate;
  
  var headers = ["時間 / 星期(有空/客滿/不開放)"];
  var weekdays = ["星期日", "星期一", "星期二", "星期三", "星期四", "星期五", "星期六"];
  
  var curDate = new Date(startDate.getFullYear(), startDate.getMonth(), startDate.getDate(), 0, 0, 0);
  var endLimit = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate(), 23, 59, 59);
  var totalDays = 0;
  
  while (curDate <= endLimit) {
    var m = curDate.getMonth() + 1;
    var d = curDate.getDate();
    var dayName = weekdays[curDate.getDay()];
    headers.push(dayName + " (" + m + "/" + d + ")");
    curDate.setDate(curDate.getDate() + 1);
    totalDays++;
  }
  
  var neededCols = headers.length;
  var maxCols = masterSheet.getMaxColumns();
  
  if (maxCols < neededCols) {
    masterSheet.insertColumnsAfter(maxCols, neededCols - maxCols);
  }
  
  var lastCol = masterSheet.getLastColumn();
  if (lastCol > neededCols) {
    masterSheet.getRange(1, neededCols + 1, masterSheet.getMaxRows(), lastCol - neededCols).clearContent();
  }

  var headerRange = masterSheet.getRange(1, 1, 1, neededCols);
  var existingHeaderRow = headerRange.getDisplayValues()[0] || [];
  var headersDiffer = (existingHeaderRow.length !== headers.length);
  if (!headersDiffer) {
    for (var hi = 0; hi < headers.length; hi++) {
      if (String(existingHeaderRow[hi] || "").trim() !== String(headers[hi] || "").trim()) {
        headersDiffer = true;
        break;
      }
    }
  }
  if (headersDiffer) {
    headerRange.setValues([headers]);
  }
  return totalDays;
}

// ==========================================
// 2. 核心功能：重設並執行嚴格時序排課衝突過濾器
// ==========================================
function cleanOldSignups_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  var days = 365;
  if (configSheet) {
    var val = parseFloat(configSheet.getRange("B15").getValue());
    if (!isNaN(val) && val > 0) days = val;
  }

  var sheet = getSystemSheet_(ss, "Signups");
  if (!sheet || sheet.getLastRow() < 2) return;

  var cutoffMs = new Date().getTime() - (days * 24 * 60 * 60 * 1000);
  var data = sheet.getDataRange().getValues();
  var retainedRows = [data[0]];
  var deletedCount = 0;

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var timestamp = row[0] instanceof Date ? row[0].getTime() : new Date(row[0]).getTime();
    if (!isNaN(timestamp) && timestamp < cutoffMs) {
      deletedCount++;
    } else {
      retainedRows.push(row);
    }
  }

  if (deletedCount > 0) {
    sheet.clearContents();
    sheet.getRange(1, 1, retainedRows.length, retainedRows[0].length).setValues(retainedRows);
  }
}

function syncPrevSeasonBalancesToCurrent_(currentSs, prevSs, targetNormStudentName) {
  var ss = currentSs || SpreadsheetApp.getActiveSpreadsheet();
  if (!prevSs) return { updatedCount: 0 };

  var prevBillingSheet = getSystemSheet_(prevSs, "StudentBilling");
  var prevBalanceMap = {};
  if (prevBillingSheet && prevBillingSheet.getLastRow() > 1) {
    var pbData = prevBillingSheet.getDataRange().getValues();
    for (var bi = 1; bi < pbData.length; bi++) {
      var sName = pbData[bi][0] ? pbData[bi][0].toString().trim() : "";
      var due = parseFloat(pbData[bi][4]);
      if (sName && !isNaN(due)) {
        prevBalanceMap[normalizeRegistrationName(sName)] = due;
      }
    }
  }

  var regSheet = getSystemSheet_(ss, "Registration Successful");
  if (!regSheet || regSheet.getLastRow() < 2) return { updatedCount: 0 };

  var rData = regSheet.getDataRange().getValues();
  var updatedCount = 0;
  for (var ri = 1; ri < rData.length; ri++) {
    var rName = rData[ri][0] ? rData[ri][0].toString().trim() : "";
    if (!rName) continue;
    var normKey = normalizeRegistrationName(rName);
    if (targetNormStudentName && normKey !== targetNormStudentName) continue;

    var newBal = (normKey in prevBalanceMap) ? prevBalanceMap[normKey] : 0;
    var oldBal = parseFloat(rData[ri][5]);
    if (isNaN(oldBal) || oldBal !== newBal) {
      regSheet.getRange(ri + 1, 6).setValue(newBal);
      updatedCount++;
    }
  }
  if (updatedCount > 0) SpreadsheetApp.flush();
  return { updatedCount: updatedCount };
}

function syncPreviousSeasonBalancesFromAdmin(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var prevMeta = getPrevSeasonMeta_(ss);
  if (!prevMeta.spreadsheetId) {
    var discoveredPrev = discoverPrevSeasonFromFolder_(ss);
    if (discoveredPrev && discoveredPrev.spreadsheetId) prevMeta = discoveredPrev;
  }
  if (!prevMeta.spreadsheetId) {
    return { success: false, message: "目前未連結上一季同步試算表。" };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var prevSs = SpreadsheetApp.openById(prevMeta.spreadsheetId);
    syncWeeklyStatusCore_(false, prevSs);
    var syncRes = syncPrevSeasonBalancesToCurrent_(ss, prevSs, null);
    calculateStudentBilling(ss);

    // 強制重新比對並更新上一季 Google 行事曆（確保退課／請假與名單變動同步反映至日曆）
    var calRes = syncTeacherCalendar_(true, prevSs);
    return {
      success: true,
      updatedCount: syncRes.updatedCount || 0,
      calendarSynced: !!(calRes && calRes.success && !calRes.skipped),
      calendarCount: calRes && typeof calRes.count === "number" ? calRes.count : 0,
      calendarCreated: calRes && typeof calRes.created === "number" ? calRes.created : 0,
      calendarUpdated: calRes && typeof calRes.updated === "number" ? calRes.updated : 0,
      calendarDeleted: calRes && typeof calRes.deleted === "number" ? calRes.deleted : 0,
      calendarMessage: calRes && !calRes.success ? (calRes.message || "") : ""
    };
  } catch (err) {
    return { success: false, message: "同步上一季結餘失敗：" + (err && err.message ? err.message : String(err)) };
  } finally {
    lock.releaseLock();
  }
}

function syncPreviousSeasonBalance_() {
  return;
}

function formatStudentNameToStandard_(raw) {
  if (!raw) return "";
  var s = String(raw).trim();
  
  var isTeacher = false;
  if (/teacher$/i.test(s)) {
    isTeacher = true;
    s = s.replace(/teacher$/i, "").trim().replace(/[\s\-－‐‑‒–—_·．.、]+$/, "").trim();
  }

  var match = s.match(/^(.*?)[ \-_－‐‑‒–—]*(\d{8,12})$/);
  var result = s;
  if (match) {
    var namePart = match[1].trim().replace(/[\-－‐‑‒–—_]/g, "").trim();
    var phonePart = match[2].trim();
    result = namePart + " " + phonePart;
  }

  return isTeacher ? (result + "-teacher") : result;
}

function syncWeeklyStatus(isFullSync) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    syncWeeklyStatusCore_(isFullSync);
  } finally {
    lock.releaseLock();
  }
}

function syncWeeklyStatusCore_(isFullSync, targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var isPrimarySs = (ss.getId() === SpreadsheetApp.getActiveSpreadsheet().getId());
  clearSheetSnapshots_();
  if (isPrimarySs) clearTimetableCache_();
  var transMap = getDynamicCourseTranslationMap_(ss);
  
  if (isFullSync && isPrimarySs) {
    cleanOldSignups_();
    checkAutoBackup_();
    syncPreviousSeasonBalance_();
  }

  if (isPrimarySs) {
    ensureRegistrationSheets();
    ensurePaymentRecordsSheet();
    ensureReportsSheet();
    ensureGmailInboxSheet_(ss);
  }

  var masterSheet = getSystemSheet_(ss, "MasterTimetable");
  if (!masterSheet) return;
  
  var totalDays = updateMasterTimetableHeaders(ss);
  if (totalDays === 0) return;
  
  var lastRow = masterSheet.getLastRow();
  if (lastRow < 2) return;
  var lastColumn = totalDays + 1;
  
  var masterValues = masterSheet.getRange(1, 1, lastRow, lastColumn).getValues();
  var headers = masterValues[0].map(function(h) { return normalizeSlotName(h); });
  var timeSlots = [];
  var blockedSlots = {};
  var designatedCourseSlots = {};

  for (var r = 1; r < lastRow; r++) {
    var slotTime = masterValues[r][0].toString().trim();
    timeSlots.push(slotTime);

    for (var c = 1; c < lastColumn; c++) {
      var cellValue = masterValues[r][c].toString().trim();
      var slotKey = headers[c] + " " + slotTime;

      if (cellValue === "") cellValue = "不開放";
      
      if (cellValue !== "有空" && cellValue !== "不開放" && cellValue !== "客滿") {
        designatedCourseSlots[slotKey] = normalizeCourseNameForRule(cellValue, transMap);
      } else if (cellValue !== "有空") {
        blockedSlots[slotKey] = cellValue;
      }
    }
  }

  var currentSemesterDaysSet = {};
  for (var c = 1; c < lastColumn; c++) {
    currentSemesterDaysSet[headers[c]] = true;
  }

  var signups = [];
  var signupData = null;
  var signupSheet = getSystemSheet_(ss, "Signups");
  if (signupSheet && signupSheet.getLastRow() > 1) {
    signupData = signupSheet.getDataRange().getValues();
    var needUpdateSignups = false;

    for (var i = 1; i < signupData.length; i++) {
      var row = signupData[i];
      var rawName = row[1] ? row[1].toString().trim() : "";
      var email = row[2] ? row[2].toString().trim() : "";
      var classType = row[3] ? row[3].toString().trim() : "";
      var slotsStr = row[4] ? row[4].toString().trim() : "";
      
      if (!rawName || !classType || !slotsStr) continue;

      var allSlots = slotsStr.split("|").map(function(s) { return normalizeSlotName(s); }).filter(Boolean);
      
      var validCurrentSlots = allSlots.filter(function(slotKey) {
        var dayPart = slotKey.replace(/\s+\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2}.*$/, "").trim();
        return currentSemesterDaysSet[dayPart] === true;
      });

      if (validCurrentSlots.length === 0) continue;

      var name = formatStudentNameToStandard_(rawName);
      if (name !== rawName) {
        row[1] = name;
        needUpdateSignups = true;
      }
      
      var timestamp = row[0] instanceof Date ? row[0].getTime() : new Date(row[0]).getTime();
      var rawCourseName = classType.split(" ($")[0].split(" (")[0].trim();
      var cleanCourseName = normalizeCourseNameForRule(rawCourseName, transMap);
      
      signups.push({
        timestamp: isNaN(timestamp) ? new Date().getTime() : timestamp,
        type: "signup",
        name: name,
        email: email,
        courseName: cleanCourseName,
        displayCourseName: rawCourseName,
        slots: validCurrentSlots,
        rowIndex: i
      });
    }

    if (needUpdateSignups) {
      signupSheet.getDataRange().setValues(signupData);
    }
  }
  
  var leaves = [];
  var leavesSheet = getSystemSheet_(ss, "Leaves");
  if (leavesSheet && leavesSheet.getLastRow() > 1) {
    var leaveData = leavesSheet.getDataRange().getValues();
    for (var i = 1; i < leaveData.length; i++) {
      var row = leaveData[i];
      var name = row[1] ? row[1].toString().trim() : "";
      var email = row[2] ? row[2].toString().trim() : "";
      var dateTimeSlot = row[3] ? normalizeSlotName(row[3]) : "";
      var rawLeaveCourse = row[4] ? row[4].toString().trim() : "";
      var status = row[6] ? row[6].toString().trim() : "";
      
      if (!name || status !== "已核准" || !dateTimeSlot) continue;
      
      var leaveDayPart = dateTimeSlot.replace(/\s+\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2}.*$/, "").trim();
      if (!currentSemesterDaysSet[leaveDayPart]) continue;

      var timestamp = row[0] instanceof Date ? row[0].getTime() : new Date(row[0]).getTime();
      var courseName = normalizeCourseNameForRule(rawLeaveCourse, transMap);
      
      leaves.push({
        timestamp: isNaN(timestamp) ? new Date().getTime() : timestamp,
        type: "leave",
        name: name,
        email: email,
        courseName: courseName,
        displayCourseName: rawLeaveCourse,
        dateTimeSlot: dateTimeSlot,
        rowIndex: i
      });
    }
  }

  var allEvents = signups.concat(leaves);
  allEvents.sort(function(a, b) {
    if (a.timestamp !== b.timestamp) return a.timestamp - b.timestamp;
    return a.rowIndex - b.rowIndex;
  });
  
  var cellStates = {};       
  var studentSchedules = {}; 
  
  allEvents.forEach(function(evt) {
    var name = evt.name;
    var normName = normalizeRegistrationName(name);
    if (!studentSchedules[normName]) studentSchedules[normName] = {};
    
    if (evt.type === "signup") {
      evt.slots.forEach(function(slotKey) {
        if (blockedSlots[slotKey] && blockedSlots[slotKey] !== "有空") return;
        if (studentSchedules[normName][slotKey]) return;

        if (designatedCourseSlots[slotKey] && designatedCourseSlots[slotKey] !== evt.courseName) {
          return;
        }

        if (!cellStates[slotKey]) {
          cellStates[slotKey] = { 
            courseName: evt.courseName, 
            displayCourseName: evt.displayCourseName || evt.courseName,
            students: [name], 
            emails: [evt.email] 
          };
          studentSchedules[normName][slotKey] = true;
        } else {
          var state = cellStates[slotKey];
          if (state.courseName === evt.courseName) {
            var alreadyIn = state.students.some(function(s) {
              return normalizeRegistrationName(s) === normName;
            });
            if (!alreadyIn) {
              state.students.push(name);
              state.emails.push(evt.email);
            }
            studentSchedules[normName][slotKey] = true;
          }
        }
      });
    } else if (evt.type === "leave") {
      var slotKey = evt.dateTimeSlot;
      if (cellStates[slotKey] && cellStates[slotKey].courseName === evt.courseName) {
        var state = cellStates[slotKey];
        var sIdx = -1;
        for (var si = 0; si < state.students.length; si++) {
          if (normalizeRegistrationName(state.students[si]) === normName) {
            sIdx = si;
            break;
          }
        }

        if (sIdx !== -1) {
          state.students.splice(sIdx, 1);
          state.emails.splice(sIdx, 1);
        }

        if (studentSchedules[normName] && studentSchedules[normName][slotKey]) {
          delete studentSchedules[normName][slotKey];
        }

        if (state.students.length === 0) delete cellStates[slotKey];
      }
    }
  });
  
  var statusSheet = getOrCreateSystemSheet_(ss, "ClassStatus");
  
  var studentsSheet = getOrCreateSystemSheet_(ss, "ClassStudents");
  
  [statusSheet, studentsSheet].forEach(function(sh) {
    if (sh.getMaxColumns() < lastColumn) {
      sh.insertColumnsAfter(sh.getMaxColumns(), lastColumn - sh.getMaxColumns());
    }
  });

  var statusValues = [];
  var studentsValues = [];
  
  for (var r = 1; r < lastRow; r++) {
    var slotTime = masterValues[r][0].toString().trim();
    var statusRow = [slotTime];
    var studentsRow = [slotTime];
    
    for (var c = 1; c < lastColumn; c++) {
      var slotKey = headers[c] + " " + slotTime;
      if (blockedSlots[slotKey] && blockedSlots[slotKey] !== "有空") {
        statusRow.push(blockedSlots[slotKey]);
        studentsRow.push(blockedSlots[slotKey]);
      } else if (cellStates[slotKey]) {
        var state = cellStates[slotKey];
        var dCourseName = state.displayCourseName || state.courseName;
        statusRow.push(dCourseName + " (" + state.students.length + "人)");
        studentsRow.push(dCourseName + " (" + state.students.join(", ") + ")");
      } else if (designatedCourseSlots[slotKey]) {
        var rawDesigName = masterValues[r][c].toString().trim();
        statusRow.push(rawDesigName);
        studentsRow.push(rawDesigName);
      } else {
        statusRow.push("有空");
        studentsRow.push("有空");
      }
    }
    statusValues.push(statusRow);
    studentsValues.push(studentsRow);
  }
  
  statusSheet.getRange(1, 1, 1, lastColumn).setValues([masterValues[0]]);
  studentsSheet.getRange(1, 1, 1, lastColumn).setValues([masterValues[0]]);
  statusSheet.getRange(2, 1, lastRow - 1, lastColumn).setValues(statusValues);
  studentsSheet.getRange(2, 1, lastRow - 1, lastColumn).setValues(studentsValues);

  // === 強制立刻寫入試算表並移除無謂延遲 ===
  SpreadsheetApp.flush();
  if (isPrimarySs) clearTimetableCache_();

  if (isPrimarySs) queueCalendarSync_(ss);
  else syncTeacherCalendar_(false, ss);
  calculateStudentBilling(ss, signupData);
}

// ==========================================
// 3. 智慧計費引擎
// ==========================================
// optSignupData：呼叫端剛讀過的 Signups 內容，有給就不重讀
function calculateStudentBilling(targetSs, optSignupData) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var transMap = getDynamicCourseTranslationMap_(ss);

  if (ss.getId() === SpreadsheetApp.getActiveSpreadsheet().getId()) {
    syncPreviousSeasonBalance_();
  }

  var signupSheet = getSystemSheet_(ss, "Signups");
  var classStudentsSheet = getSystemSheet_(ss, "ClassStudents");
  var billingSheet = getSystemSheet_(ss, "StudentBilling");
  var regSheet = getSystemSheet_(ss, "Registration Successful");
  var paymentSheet = getSystemSheet_(ss, "PaymentRecords");
  
  if (!billingSheet) billingSheet = ss.insertSheet("StudentBilling");
  else billingSheet.clear();
  
  var headers = ["學生姓名", "Gmail 信箱", "選修課程與堂數 (每小時單價)", "總堂數 (小時)", "應繳總學費 (元)"];
  billingSheet.appendRow(headers);
  billingSheet.getRange(1, 1, 1, 5).setBackground("#ebf8ff").setFontColor("#2b6cb0").setFontWeight("bold").setHorizontalAlignment("center");
  
  var courseRateMap = buildCourseRateMapFromPricing(ss, transMap);
  var studentEmailMap = {};       
  var officialStudentNameMap = {}; 
  
  var regData = (regSheet && regSheet.getLastRow() > 1) ? regSheet.getDataRange().getValues() : [];
  if (regData.length > 1) {
    for (var ri = 1; ri < regData.length; ri++) {
      var rName = regData[ri][0] ? regData[ri][0].toString().trim() : "";
      var rEmail = regData[ri][1] ? regData[ri][1].toString().trim() : "";
      if (rName) {
        var rNorm = normalizeRegistrationName(rName);
        officialStudentNameMap[rNorm] = rName;
        if (rEmail) studentEmailMap[rNorm] = rEmail;
      }
    }
  }

  if (signupSheet && signupSheet.getLastRow() >= 1) {
    var signupData = optSignupData || signupSheet.getRange(1, 1, signupSheet.getLastRow(), 5).getValues();
    for (var i = 1; i < signupData.length; i++) {
      var name = signupData[i][1] ? signupData[i][1].toString().trim() : "";
      var email = signupData[i][2] ? signupData[i][2].toString().trim() : "";
      var classType = signupData[i][3] ? signupData[i][3].toString().trim() : "";
      if (!name || name === "名字") continue;
      
      var sNorm = normalizeRegistrationName(name);
      if (email && !studentEmailMap[sNorm]) studentEmailMap[sNorm] = email;
      if (!officialStudentNameMap[sNorm]) officialStudentNameMap[sNorm] = name;
      
      var cleanCourse = classType.split(" ($")[0].split(" (")[0].trim();
      var match = classType.match(/\$(\d+)/);
      if (match) {
        courseRateMap[normalizeCourseNameForRule(cleanCourse, transMap)] = parseFloat(match[1]);
        courseRateMap[cleanCourse] = parseFloat(match[1]);
      }
    }
  }
  
  var studentMap = {};
  var studentDayRows = {};
  
  if (classStudentsSheet && classStudentsSheet.getLastRow() >= 2 && classStudentsSheet.getLastColumn() >= 2) {
    var cellValues = classStudentsSheet.getRange(2, 2, classStudentsSheet.getLastRow() - 1, classStudentsSheet.getLastColumn() - 1).getValues();
    for (var r = 0; r < cellValues.length; r++) {
      for (var c = 0; c < cellValues[r].length; c++) {
        var cellText = cellValues[r][c] ? cellValues[r][c].toString().trim() : "";
        if (!cellText || cellText === "有空" || cellText === "客滿") continue;
        
        var parts = cellText.split(" / ");
        (function(rowIdx, colIdx) {
          parts.forEach(function(part) {
            var openParenIdx = part.indexOf("(");
            var closeParenIdx = part.lastIndexOf(")");
            if (openParenIdx !== -1 && closeParenIdx > openParenIdx) {
              var courseName = normalizeCourseNameForRule(part.substring(0, openParenIdx).trim(), transMap);
              var studentNames = part.substring(openParenIdx + 1, closeParenIdx).split(",").map(function(s) { return s.trim(); }).filter(Boolean);
              
              studentNames.forEach(function(studentName) {
                var norm = normalizeRegistrationName(studentName);
                var standardName = officialStudentNameMap[norm] || studentName;
                
                if (!studentMap[standardName]) {
                  studentMap[standardName] = { 
                    name: standardName, 
                    email: studentEmailMap[norm] || "", 
                    courses: {}, 
                    totalHours: 0, 
                    totalPrice: 0 
                  };
                }
                if (!studentMap[standardName].courses[courseName]) {
                  studentMap[standardName].courses[courseName] = { hours: 0, rate: courseRateMap[courseName] || 0 };
                }
                studentMap[standardName].courses[courseName].hours += 1;
                if (!studentDayRows[standardName]) studentDayRows[standardName] = {};
                if (!studentDayRows[standardName][colIdx]) studentDayRows[standardName][colIdx] = [];
                studentDayRows[standardName][colIdx].push({ rowIdx: rowIdx, courseName: courseName });
              });
            }
          });
        })(r, c);
      }
    }
  }
  
  var consecutiveDiscountRules = getConsecutiveDiscountRules(ss, transMap);
  var buyFreeRules = getBuyFreeRules(ss, transMap);
  var consecutiveDiscountMap = {};
  consecutiveDiscountRules.forEach(function(rule) { consecutiveDiscountMap[rule.courseName] = rule.rate; });
  var buyFreeMap = {};
  buyFreeRules.forEach(function(rule) { buyFreeMap[rule.courseName] = rule.buyCount; });

  var discountSlotsMap = {};
  for (var studentName in studentDayRows) {
    discountSlotsMap[studentName] = {};
    var dayRows = studentDayRows[studentName];
    for (var colIdx in dayRows) {
      var rows = dayRows[colIdx].slice().sort(function(a, b) { return a.rowIdx - b.rowIdx; });
      if (rows.length === 0) continue;
      var runLength = 1;
      var runCourseName = rows[0].courseName;
      for (var k = 1; k <= rows.length; k++) {
        var isSameRun = k < rows.length && rows[k].rowIdx === rows[k - 1].rowIdx + 1 && rows[k].courseName === rows[k - 1].courseName;
        if (isSameRun) runLength++;
        else {
          if (runLength >= 2 && consecutiveDiscountMap[runCourseName]) {
            if (!discountSlotsMap[studentName][runCourseName]) discountSlotsMap[studentName][runCourseName] = 0;
            discountSlotsMap[studentName][runCourseName] += runLength;
          }
          if (k < rows.length) { runLength = 1; runCourseName = rows[k].courseName; }
        }
      }
    }
  }

  var rolloverMap = {};
  if (regData.length > 1) {
    for (var ri = 1; ri < regData.length; ri++) {
      var rName = regData[ri][0] ? regData[ri][0].toString().trim() : "";
      var rBal = parseFloat(regData[ri][5]);
      if (rName && !isNaN(rBal) && rBal !== 0) {
        var k = normalizeRegistrationName(rName);
        rolloverMap[k] = rBal;
      }
    }
  }

  var verifiedPaymentMap = {};
  var paymentNameOriginalMap = {};
  if (paymentSheet && paymentSheet.getLastRow() > 1) {
    var payData = paymentSheet.getDataRange().getValues();
    for (var pi = 1; pi < payData.length; pi++) {
      var pName = payData[pi][1] ? payData[pi][1].toString().trim() : "";
      var pAmount = parseFloat(payData[pi][3]);
      if (pName && !isNaN(pAmount) && pAmount !== 0) {
        var pk = normalizeRegistrationName(pName);
        if (!verifiedPaymentMap[pk]) verifiedPaymentMap[pk] = 0;
        verifiedPaymentMap[pk] += pAmount;
        paymentNameOriginalMap[pk] = pName;
      }
    }
  }

  if (regData.length > 1) {
    for (var fri = 1; fri < regData.length; fri++) {
      var rawRegName = regData[fri][0] ? regData[fri][0].toString().trim() : "";
      if (rawRegName) {
        var normRegKey = normalizeRegistrationName(rawRegName);
        var stdName = officialStudentNameMap[normRegKey] || rawRegName;
        if (!studentMap[stdName]) {
          studentMap[stdName] = {
            name: stdName,
            email: studentEmailMap[normRegKey] || "",
            courses: {},
            totalHours: 0,
            totalPrice: 0
          };
        }
      }
    }
  }

  for (var kRoll in rolloverMap) {
    var origName = officialStudentNameMap[kRoll] || kRoll;
    if (!studentMap[origName]) {
      studentMap[origName] = {
        name: origName,
        email: studentEmailMap[kRoll] || "",
        courses: {},
        totalHours: 0,
        totalPrice: 0
      };
    }
  }

  for (var kPay in verifiedPaymentMap) {
    var origNamePay = officialStudentNameMap[kPay] || paymentNameOriginalMap[kPay] || kPay;
    if (!studentMap[origNamePay]) {
      studentMap[origNamePay] = {
        name: origNamePay,
        email: studentEmailMap[kPay] || "",
        courses: {},
        totalHours: 0,
        totalPrice: 0
      };
    }
  }

  var outputData = [];
  for (var sName in studentMap) {
    var student = studentMap[sName];
    var courseDetails = [];
    var totalHours = 0;
    var totalPrice = 0;
    
    for (var cName in student.courses) {
      var cInfo = student.courses[cName];
      totalHours += cInfo.hours;
      totalPrice += (cInfo.hours * cInfo.rate);
      courseDetails.push(cInfo.hours + " 小時 | " + cName + " ($" + cInfo.rate + "/hr)");
    }
    
    for (var freeCourseName in buyFreeMap) {
      if (!student.courses[freeCourseName]) continue;
      var buyCount = buyFreeMap[freeCourseName];
      var courseHours = student.courses[freeCourseName].hours;
      var freeCount = Math.floor(courseHours / (buyCount + 1));
      if (freeCount > 0) {
        var freeRate = student.courses[freeCourseName].rate || 0;
        var freeAmount = freeCount * freeRate;
        totalPrice -= freeAmount;
        courseDetails.push("買" + buyCount + "送1：" + freeCount + " 堂免費 | " + freeCourseName + " = -$" + freeAmount);
      }
    }

    for (var discountCourseName in consecutiveDiscountMap) {
      var discountSlots = (discountSlotsMap[sName] && discountSlotsMap[sName][discountCourseName]) || 0;
      if (discountSlots <= 0 || !student.courses[discountCourseName]) continue;
      var discountRate = consecutiveDiscountMap[discountCourseName];
      var courseTotalHours = student.courses[discountCourseName].hours;
      var protectedFreeCount = buyFreeMap[discountCourseName] ? Math.floor(courseTotalHours / (buyFreeMap[discountCourseName] + 1)) : 0;
      var discountableSlots = Math.max(0, Math.min(discountSlots, courseTotalHours - protectedFreeCount));
      if (discountableSlots > 0) {
        var discountAmount = discountableSlots * discountRate;
        totalPrice -= discountAmount;
        courseDetails.push("連續堂數折扣：" + discountableSlots + " 堂 | " + discountCourseName + " x $" + discountRate + " = -$" + discountAmount);
      }
    }

    if (courseDetails.length === 0) {
      courseDetails.push("無本季選修課程 (0小時)");
    }

    var normKey = normalizeRegistrationName(student.name);
    var rolloverAmt = rolloverMap[normKey] || 0;
    if (rolloverAmt !== 0) {
      totalPrice += rolloverAmt;
      courseDetails.push("上一季結總金額(欠款): " + (rolloverAmt >= 0 ? "+$" : "-$") + Math.abs(rolloverAmt));
    }

    var verifiedAmt = verifiedPaymentMap[normKey] || 0;
    if (verifiedAmt !== 0) {
      totalPrice -= verifiedAmt;
      courseDetails.push("已核銷扣抵: -$" + verifiedAmt);
    }

    outputData.push([
      student.name,
      student.email,
      courseDetails.join(" / "),
      totalHours,
      totalPrice
    ]);
  }
  
  if (outputData.length > 0) {
    billingSheet.getRange(2, 1, outputData.length, 5).setValues(outputData);
    billingSheet.getRange(2, 1, outputData.length, 2).setHorizontalAlignment("left");
    billingSheet.getRange(2, 3, outputData.length, 1).setHorizontalAlignment("left");
    billingSheet.getRange(2, 4, outputData.length, 2).setHorizontalAlignment("center");
  }
  billingSheet.autoResizeColumns(1, 5);
}

function buildCourseRateMapFromPricing(ss, customTransMap) {
  var rateMap = {};
  var data = readPricingValues_(ss);

  for (var i = 1; i < data.length; i++) {
    if (!data[i]) continue;
    var enName = data[i][0] ? data[i][0].toString().trim() : "";
    var zhName = data[i][1] ? data[i][1].toString().trim() : "";
    var price = parseFloat(data[i][2]);

    if ((!zhName && !enName) || isNaN(price) || price === 0) continue;

    if (zhName) rateMap[normalizeCourseNameForRule(zhName, customTransMap)] = price;
    if (enName) rateMap[normalizeCourseNameForRule(enName, customTransMap)] = price;
  }
  return rateMap;
}

// ==========================================
// 4. 提供前端學生查詢與繳費紀錄
// ==========================================
function cleanSearchCellVal_(v) {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return "";
    return Utilities.formatDate(v, Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd");
  }
  var s = String(v).trim();
  if (s.indexOf("#") === 0) return "";
  return s;
}

function loadStudentPrevSeasonPayload_(ss, targetKey, studentName, prevMetaOverride, currentSignupsData) {
  var prevMeta = prevMetaOverride || getPrevSeasonMeta_(ss);
  if (!prevMeta.spreadsheetId) {
    var discoveredPrev = discoverPrevSeasonFromFolder_(ss);
    if (discoveredPrev && discoveredPrev.spreadsheetId) {
      prevMeta = discoveredPrev;
    }
  }

  var prevSignupMap = {};
  var prevLeavesList = [];
  var prevScheduleList = [];
  var prevHeadersList = [];

  if (!prevMeta.spreadsheetId) {
    return {
      success: true,
      hasPrevSeasonLink: false,
      prevStartDateStr: "",
      prevEndDateStr: "",
      prevSignups: [],
      prevLeaves: [],
      prevSchedule: [],
      prevHeaders: []
    };
  }

  try {
    var prevSs = SpreadsheetApp.openById(prevMeta.spreadsheetId);
    if (!prevMeta.startDate || !prevMeta.endDate) {
      var prevSsCfg = getYearAndMonth(prevSs);
      if (prevSsCfg && prevSsCfg.startDate && prevSsCfg.endDate) {
        prevMeta.startDate = prevSsCfg.startDate;
        prevMeta.endDate = prevSsCfg.endDate;
        prevMeta.startDateStr = formatDateToYMD_(prevSsCfg.startDate);
        prevMeta.endDateStr = formatDateToYMD_(prevSsCfg.endDate);
      }
    }

    // 合併本季 Signups 內仍落於上一季區間之時段
    var sData = currentSignupsData;
    if (!sData) {
      var curSignupSheet = getSystemSheet_(ss, "Signups");
      if (curSignupSheet && curSignupSheet.getLastRow() > 1) {
        sData = curSignupSheet.getDataRange().getValues();
      }
    }
    if (sData && sData.length > 1 && prevMeta.startDate && prevMeta.endDate) {
      for (var k = 1; k < sData.length; k++) {
        var sName = cleanSearchCellVal_(sData[k][1]);
        if (sName && normalizeRegistrationName(sName) === targetKey) {
          var sEmail = cleanSearchCellVal_(sData[k][2]);
          var courseType = cleanSearchCellVal_(sData[k][3]);
          var slotsStr = cleanSearchCellVal_(sData[k][4]);
          if (!slotsStr) continue;
          slotsStr.split("|").map(function(s) { return cleanSearchCellVal_(s); }).filter(Boolean).forEach(function(slot) {
            var prevInfo = parseSlotDateInfo_(slot, prevMeta.startDate, prevMeta.endDate);
            if (prevInfo.valid && prevInfo.inRange) {
              if (!prevSignupMap[courseType]) {
                prevSignupMap[courseType] = { name: sName, email: sEmail, courseType: courseType, uniqueSlots: [], season: "previous" };
              }
              if (prevSignupMap[courseType].uniqueSlots.indexOf(slot) === -1) {
                prevSignupMap[courseType].uniqueSlots.push(slot);
              }
            }
          });
        }
      }
    }

    var prevHeaderSet = {};
    var prevMasterSheet = getSystemSheet_(prevSs, "MasterTimetable");
    if (prevMasterSheet && prevMasterSheet.getLastColumn() > 1) {
      var pmHeaders = prevMasterSheet.getRange(1, 2, 1, prevMasterSheet.getLastColumn() - 1).getDisplayValues()[0];
      pmHeaders.forEach(function(h) {
        var cleanH = cleanSearchCellVal_(h);
        if (cleanH) prevHeadersList.push(cleanH);
        var nh = normalizeSlotName(h);
        if (nh) prevHeaderSet[nh] = true;
      });
    }

    var prevSignupSheet = getSystemSheet_(prevSs, "Signups");
    if (prevSignupSheet && prevSignupSheet.getLastRow() > 1) {
      var psData = prevSignupSheet.getDataRange().getValues();
      for (var pk = 1; pk < psData.length; pk++) {
        var psName = cleanSearchCellVal_(psData[pk][1]);
        if (psName && normalizeRegistrationName(psName) === targetKey) {
          var psEmail = cleanSearchCellVal_(psData[pk][2]);
          var psCourseType = cleanSearchCellVal_(psData[pk][3]);
          var psSlotsStr = cleanSearchCellVal_(psData[pk][4]);
          if (!psSlotsStr) continue;

          psSlotsStr.split("|").map(function(s) { return cleanSearchCellVal_(s); }).filter(Boolean).forEach(function(slot) {
            var dayPart = normalizeSlotName(slot.replace(/\s+\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2}.*$/, "").trim());
            var inPrevSeason = true;
            if (prevMeta.startDate && prevMeta.endDate) {
              var pSlotInfo = parseSlotDateInfo_(slot, prevMeta.startDate, prevMeta.endDate);
              inPrevSeason = !!(pSlotInfo.valid && pSlotInfo.inRange) || (prevHeaderSet[dayPart] === true);
            } else if (Object.keys(prevHeaderSet).length > 0) {
              inPrevSeason = (prevHeaderSet[dayPart] === true);
            }
            if (inPrevSeason) {
              if (!prevSignupMap[psCourseType]) {
                prevSignupMap[psCourseType] = { name: psName, email: psEmail, courseType: psCourseType, uniqueSlots: [], season: "previous" };
              }
              if (prevSignupMap[psCourseType].uniqueSlots.indexOf(slot) === -1) {
                prevSignupMap[psCourseType].uniqueSlots.push(slot);
              }
            }
          });
        }
      }
    }

    var prevCsSheet = getSystemSheet_(prevSs, "ClassStudents");
    if (prevCsSheet && prevCsSheet.getLastRow() > 1 && prevCsSheet.getLastColumn() > 1) {
      var pcsData = prevCsSheet.getDataRange().getValues();
      var pcsHeaders = pcsData[0];
      if (prevHeadersList.length === 0) {
        for (var phc = 1; phc < pcsHeaders.length; phc++) {
          var cleanPh = cleanSearchCellVal_(pcsHeaders[phc]);
          if (cleanPh) prevHeadersList.push(cleanPh);
        }
      }
      for (var pr = 1; pr < pcsData.length; pr++) {
        var pTimeSlot = cleanSearchCellVal_(pcsData[pr][0]);
        if (!pTimeSlot) continue;
        for (var pc = 1; pc < pcsData[pr].length; pc++) {
          var pCellText = cleanSearchCellVal_(pcsData[pr][pc]);
          if (!pCellText || pCellText === "有空" || pCellText === "客滿" || pCellText === "不開放") continue;
          var pDayHeader = cleanSearchCellVal_(pcsHeaders[pc]);
          if (!pDayHeader) continue;
          var pSlotKey = pDayHeader + " " + pTimeSlot;

          pCellText.split(" / ").forEach(function(part) {
            var m = part.trim().match(/^(.*?)(?:\s*\(([^()]+)\))$/);
            if (!m) return;
            var pCourseName = m[1].replace(/\s*\(\$\d+\/hr\)/g, "").trim();
            var pStudentList = m[2].split(",").map(function(s) { return cleanSearchCellVal_(s); }).filter(Boolean);
            var isMatch = pStudentList.some(function(nm) { return normalizeRegistrationName(nm) === targetKey; });
            if (!isMatch || !pCourseName) return;

            prevScheduleList.push({
              day: pDayHeader,
              time: pTimeSlot,
              course: pCourseName,
              isLeave: false,
              season: "previous"
            });

            var normTargetC = normalizeCourseNameForRule(pCourseName);
            var existingKey = null;
            for (var ek in prevSignupMap) {
              if (normalizeCourseNameForRule(ek.split(" ($")[0].trim()) === normTargetC) {
                existingKey = ek;
                break;
              }
            }
            var mapKey = existingKey || pCourseName;
            if (!prevSignupMap[mapKey]) {
              prevSignupMap[mapKey] = { name: studentName, email: "", courseType: mapKey, uniqueSlots: [], season: "previous" };
            }
            var normSlotKey = normalizeSlotName(pSlotKey);
            var alreadyHasSlot = prevSignupMap[mapKey].uniqueSlots.some(function(exSl) {
              return normalizeSlotName(exSl) === normSlotKey;
            });
            if (!alreadyHasSlot) {
              prevSignupMap[mapKey].uniqueSlots.push(pSlotKey);
            }
          });
        }
      }
    }

    var prevLeavesSheet = getSystemSheet_(prevSs, "Leaves");
    if (prevLeavesSheet && prevLeavesSheet.getLastRow() > 1) {
      var plData = prevLeavesSheet.getDataRange().getValues();
      for (var pj = 1; pj < plData.length; pj++) {
        var plName = cleanSearchCellVal_(plData[pj][1]);
        if (plName && normalizeRegistrationName(plName) === targetKey) {
          var pApplyTimeStr = "";
          try {
            if (plData[pj][0] instanceof Date && !isNaN(plData[pj][0].getTime())) {
              pApplyTimeStr = Utilities.formatDate(plData[pj][0], prevSs.getSpreadsheetTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm");
            } else {
              pApplyTimeStr = cleanSearchCellVal_(plData[pj][0]);
            }
          } catch (pe) {
            pApplyTimeStr = cleanSearchCellVal_(plData[pj][0]);
          }
          var pLeaveSlot = cleanSearchCellVal_(plData[pj][3]);
          var pLeaveCourse = cleanSearchCellVal_(plData[pj][4]);
          var pLeaveStatus = cleanSearchCellVal_(plData[pj][6]) || "待審核";
          prevLeavesList.push({
            applyTime: pApplyTimeStr,
            dateTimeSlot: pLeaveSlot,
            courseName: pLeaveCourse,
            reason: cleanSearchCellVal_(plData[pj][5]),
            status: pLeaveStatus,
            rowIndex: pj + 1,
            season: "previous"
          });
          if (pLeaveStatus === "已核准" && pLeaveSlot) {
            var pDateMatch = pLeaveSlot.match(/^(\S+\s+\S+)\s+(.+)$/);
            if (pDateMatch) {
              prevScheduleList.push({
                day: pDateMatch[1].replace("週", "星期"),
                time: pDateMatch[2].trim(),
                course: pLeaveCourse,
                isLeave: true,
                season: "previous"
              });
            }
          }
        }
      }
    }
  } catch (prevErr) {
    Logger.log("loadStudentPrevSeasonPayload_ prevSs 讀取略過: " + prevErr.toString());
  }

  var prevSignupsArr = [];
  for (var pkey in prevSignupMap) {
    prevSignupsArr.push({
      name: prevSignupMap[pkey].name,
      email: prevSignupMap[pkey].email,
      courseType: prevSignupMap[pkey].courseType,
      slotsStr: prevSignupMap[pkey].uniqueSlots.join(" | "),
      season: "previous"
    });
  }

  return {
    success: true,
    hasPrevSeasonLink: !!prevMeta.spreadsheetId,
    prevStartDateStr: prevMeta.startDateStr || "",
    prevEndDateStr: prevMeta.endDateStr || "",
    prevSignups: prevSignupsArr,
    prevLeaves: prevLeavesList,
    prevSchedule: prevScheduleList,
    prevHeaders: prevHeadersList
  };
}

function searchStudentPrevSeasonData(studentName) {
  try {
    studentName = studentName ? String(studentName).trim() : "";
    if (!studentName) return { success: false, message: "請輸入姓名！" };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var targetKey = normalizeRegistrationName(studentName);
    var res = loadStudentPrevSeasonPayload_(ss, targetKey, studentName, null, null);
    return JSON.parse(JSON.stringify(res));
  } catch (err) {
    Logger.log("searchStudentPrevSeasonData 異常: " + err.toString());
    return { success: false, message: "上一季資料讀取異常: " + err.toString() };
  }
}

function searchStudentData(studentName, includePrev) {
  try {
    studentName = studentName ? String(studentName).trim() : "";
    if (!studentName) return { success: false, message: "請輸入姓名！" };

    var shouldLoadPrev = (includePrev === true);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var classStudentsSheet = getSystemSheet_(ss, "ClassStudents");
    var billingSheet = getSystemSheet_(ss, "StudentBilling");
    var paymentSheet = getSystemSheet_(ss, "PaymentRecords");
    var leavesSheet = getSystemSheet_(ss, "Leaves");
    var signupSheet = getSystemSheet_(ss, "Signups");
    var reportsSheet = getSystemSheet_(ss, "Reports");

    var currentCfg = getYearAndMonth(ss);
    var prevMeta = getPrevSeasonMeta_(ss);

    var targetKey = normalizeRegistrationName(studentName);
    var scheduleResults = [];
    var billingResult = null;
    var paymentRecordsList = [];
    var cleanVal = cleanSearchCellVal_;

    if (classStudentsSheet && classStudentsSheet.getLastRow() > 1 && classStudentsSheet.getLastColumn() > 1) {
      var data = classStudentsSheet.getDataRange().getValues();
      var headers = data[0];
      for (var r = 1; r < data.length; r++) {
        var timeSlot = cleanVal(data[r][0]);
        if (!timeSlot) continue;

        for (var c = 1; c < data[r].length; c++) {
          var cellText = cleanVal(data[r][c]);
          if (!cellText || cellText === "有空" || cellText === "客滿" || cellText === "不開放") continue;

          var parts = cellText.split(" / ");
          parts.forEach(function(part) {
            part = part.trim();
            var match = part.match(/^(.*?)(?:\s*\(([^()]+)\))$/);
            if (match) {
              var courseName = match[1].replace(/\s*\(\$\d+\/hr\)/g, "").trim();
              var rawNames = match[2];
              var studentNames = rawNames.split(",").map(function(s) { return cleanVal(s); }).filter(Boolean);

              var isMatched = studentNames.some(function(name) { 
                return normalizeRegistrationName(name) === targetKey; 
              });

              if (isMatched) {
                scheduleResults.push({ 
                  day: cleanVal(headers[c]), 
                  time: timeSlot, 
                  course: courseName, 
                  isLeave: false,
                  season: "current"
                });
              }
            }
          });
        }
      }
    }

    var familyBillingResult = null;
    if (billingSheet && billingSheet.getLastRow() > 1) {
      var bData = billingSheet.getDataRange().getValues();
      for (var i = 1; i < bData.length; i++) {
        var bName = cleanVal(bData[i][0]);
        if (bName && normalizeRegistrationName(bName) === targetKey) {
          var rawHrs = parseFloat(bData[i][3]);
          var rawPrice = parseFloat(bData[i][4]);
          billingResult = { 
            name: bName, 
            email: cleanVal(bData[i][1]), 
            details: cleanVal(bData[i][2]), 
            totalHours: isNaN(rawHrs) ? 0 : roundBillingNum_(rawHrs), 
            totalPrice: isNaN(rawPrice) ? 0 : roundBillingNum_(rawPrice) 
          };
          break;
        }
      }
      if (billingResult && billingResult.email) {
        familyBillingResult = buildFamilyBillingInfoFromRows_(bData, billingResult.email, billingResult.name);
      }
    }

    if (paymentSheet && paymentSheet.getLastRow() > 1) {
      var payDisplayData = paymentSheet.getDataRange().getDisplayValues();
      var payRawData = paymentSheet.getDataRange().getValues();

      for (var pi = 1; pi < payDisplayData.length; pi++) {
        var pName = cleanVal(payDisplayData[pi][1]);
        if (pName && normalizeRegistrationName(pName) === targetKey) {
          var pTime = payDisplayData[pi][0] || "";
          var pNote = payDisplayData[pi][2] || "";
          var vAmt = parseFloat(payRawData[pi][3]);

          paymentRecordsList.push({
            time: pTime,
            note: pNote,
            verifiedAmount: isNaN(vAmt) ? 0 : vAmt,
            status: (!isNaN(vAmt) && vAmt !== 0 ? "已核銷" : "待對帳")
          });
        }
      }
    }

    var leaveResults = [];
    if (leavesSheet && leavesSheet.getLastRow() > 1) {
      var lData = leavesSheet.getDataRange().getValues();
      for (var j = 1; j < lData.length; j++) {
        var lName = cleanVal(lData[j][1]);
        if (lName && normalizeRegistrationName(lName) === targetKey) {
          var applyTimeStr = "";
          try {
            if (lData[j][0] instanceof Date && !isNaN(lData[j][0].getTime())) {
              applyTimeStr = Utilities.formatDate(lData[j][0], Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm");
            } else {
              applyTimeStr = cleanVal(lData[j][0]);
            }
          } catch(e) {
            applyTimeStr = cleanVal(lData[j][0]);
          }

          var dateTimeSlot = cleanVal(lData[j][3]);
          var courseName = cleanVal(lData[j][4]);
          var reason = cleanVal(lData[j][5]);
          var status = cleanVal(lData[j][6]) || "待審核";

          leaveResults.push({ 
            applyTime: applyTimeStr, 
            dateTimeSlot: dateTimeSlot, 
            courseName: courseName, 
            reason: reason, 
            status: status, 
            rowIndex: j + 1,
            season: "current"
          });

          if (status === "已核准" && dateTimeSlot) {
            var dateMatch = dateTimeSlot.match(/^(\S+\s+\S+)\s+(.+)$/);
            if (dateMatch) {
              scheduleResults.push({ 
                day: dateMatch[1].replace("週", "星期"), 
                time: dateMatch[2].trim(), 
                course: courseName, 
                isLeave: true,
                season: "current"
              });
            }
          }
        }
      }
    }

    // 快速首載只讀本季報名紀錄，避免於查詢初期開啟上一季試算表／DriveApp
    var currentSignupMap = {};
    var sData = null;
    if (signupSheet && signupSheet.getLastRow() > 1) {
      sData = signupSheet.getDataRange().getValues();
      for (var k = 1; k < sData.length; k++) {
        var sName = cleanVal(sData[k][1]);
        if (sName && normalizeRegistrationName(sName) === targetKey) {
          var sEmail = cleanVal(sData[k][2]);
          var courseType = cleanVal(sData[k][3]);
          var slotsStr = cleanVal(sData[k][4]);
          if (!slotsStr) continue;

          slotsStr.split("|").map(function(s) { return cleanVal(s); }).filter(Boolean).forEach(function(slot) {
            var curInfo = parseSlotDateInfo_(slot, currentCfg.startDate, currentCfg.endDate);
            if (curInfo.valid && curInfo.inRange) {
              if (!currentSignupMap[courseType]) {
                currentSignupMap[courseType] = { name: sName, email: sEmail, courseType: courseType, uniqueSlots: [], season: "current" };
              }
              if (currentSignupMap[courseType].uniqueSlots.indexOf(slot) === -1) {
                currentSignupMap[courseType].uniqueSlots.push(slot);
              }
            }
          });
        }
      }
    }

    var signupResults = [];
    for (var skey in currentSignupMap) {
      signupResults.push({ 
        name: currentSignupMap[skey].name, 
        email: currentSignupMap[skey].email, 
        courseType: currentSignupMap[skey].courseType, 
        slotsStr: currentSignupMap[skey].uniqueSlots.join(" | "),
        season: "current"
      });
    }

    var prevSeasonLoadedFlag = false;
    var prevHeadersResults = [];
    if (shouldLoadPrev) {
      var prevPayload = loadStudentPrevSeasonPayload_(ss, targetKey, studentName, prevMeta, sData);
      if (prevPayload) {
        if (prevPayload.hasPrevSeasonLink) {
          prevMeta.spreadsheetId = prevMeta.spreadsheetId || "linked";
          if (prevPayload.prevStartDateStr) prevMeta.startDateStr = prevPayload.prevStartDateStr;
          if (prevPayload.prevEndDateStr) prevMeta.endDateStr = prevPayload.prevEndDateStr;
        }
        (prevPayload.prevSignups || []).forEach(function(ps) { signupResults.push(ps); });
        (prevPayload.prevLeaves || []).forEach(function(pl) { leaveResults.push(pl); });
        (prevPayload.prevSchedule || []).forEach(function(psched) { scheduleResults.push(psched); });
        prevHeadersResults = prevPayload.prevHeaders || [];
      }
      prevSeasonLoadedFlag = true;
    }

    var reportsList = [];
    if (reportsSheet && reportsSheet.getLastRow() > 1) {
      var repData = reportsSheet.getDataRange().getValues();
      for (var rp = 1; rp < repData.length; rp++) {
        var repName = cleanVal(repData[rp][1]);
        if (repName && normalizeRegistrationName(repName) === targetKey) {
          var repTimeStr = "";
          try {
            if (repData[rp][0] instanceof Date && !isNaN(repData[rp][0].getTime())) {
              repTimeStr = Utilities.formatDate(repData[rp][0], Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm");
            } else {
              repTimeStr = cleanVal(repData[rp][0]);
            }
          } catch(e) {
            repTimeStr = cleanVal(repData[rp][0]);
          }

          reportsList.push({
            time: repTimeStr,
            category: cleanVal(repData[rp][3]),
            detail: cleanVal(repData[rp][4]),
            reply: cleanVal(repData[rp][5]),
            status: cleanVal(repData[rp][6]) || "待處理"
          });
        }
      }
    }

    return JSON.parse(JSON.stringify({ 
      success: true, 
      schedule: scheduleResults, 
      prevHeaders: prevHeadersResults,
      billing: billingResult, 
      familyBilling: familyBillingResult,
      leaves: leaveResults, 
      signups: signupResults, 
      payments: paymentRecordsList,
      reports: reportsList,
      hasPrevSeasonLink: !!prevMeta.spreadsheetId,
      prevSeasonLoaded: prevSeasonLoadedFlag,
      prevStartDateStr: prevMeta.startDateStr || "",
      prevEndDateStr: prevMeta.endDateStr || ""
    }));

  } catch (err) {
    Logger.log("searchStudentData 致命錯誤: " + err.toString());
    return { success: false, message: "後台處理異常: " + err.toString() };
  }
}

// ==========================================
// ★ 修正 doGet 確保必要工作表完整建立
// ==========================================
function doGet(e) {
  // 有課表快取代表一分鐘內已初始化過，不必每次開頁都重新檢查所有工作表
  if (!readTimetableCache_()) {
    ensureMasterTimetableAndPricingSheets_();
    ensureRegistrationSheets();
    ensurePaymentRecordsSheet();
    ensureReportsSheet();
  }
  var action = e ? e.parameter.action : null;
  if (!action) {
    return HtmlService.createHtmlOutputFromFile('index')
                         .setTitle('學期選課與排課意願登記系統')
                         .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

// ==========================================
// ★ 修正 getTimetableDataForJson 防呆與完整傳回所有屬性
// ==========================================
var TIMETABLE_CACHE_KEY_ = "TIMETABLE_V1";
var TIMETABLE_CACHE_SECONDS_ = 60;
var TIMETABLE_CACHE_CHUNK_ = 30000; // CacheService 每個 key 上限 100KB，中文字佔 3 bytes

function readTimetableCache_() {
  try {
    var cache = CacheService.getScriptCache();
    var meta = JSON.parse(cache.get(TIMETABLE_CACHE_KEY_) || "null");
    if (!meta) return null;
    var keys = [];
    for (var i = 0; i < meta.count; i++) keys.push(TIMETABLE_CACHE_KEY_ + "_" + meta.id + "_" + i);
    var parts = cache.getAll(keys);
    var json = "";
    for (var k = 0; k < keys.length; k++) {
      if (!parts[keys[k]]) return null;
      json += parts[keys[k]];
    }
    return JSON.parse(json);
  } catch (e) {
    return null;
  }
}

function writeTimetableCache_(result) {
  try {
    var json = JSON.stringify(result);
    var id = Utilities.getUuid();
    var parts = {};
    var count = 0;
    for (var pos = 0; pos < json.length; pos += TIMETABLE_CACHE_CHUNK_) {
      parts[TIMETABLE_CACHE_KEY_ + "_" + id + "_" + count] = json.substr(pos, TIMETABLE_CACHE_CHUNK_);
      count++;
    }
    var cache = CacheService.getScriptCache();
    cache.putAll(parts, TIMETABLE_CACHE_SECONDS_);
    cache.put(TIMETABLE_CACHE_KEY_, JSON.stringify({ id: id, count: count }), TIMETABLE_CACHE_SECONDS_);
  } catch (e) {
    Logger.log("課表快取寫入略過: " + e.toString());
  }
}

function clearTimetableCache_() {
  try { CacheService.getScriptCache().remove(TIMETABLE_CACHE_KEY_); } catch (e) {}
}

function getTimetableDataForJson() {
  var cached = readTimetableCache_();
  if (cached) return cached;
  var result = buildTimetableData_();
  if (result && result.success) writeTimetableCache_(result);
  return result;
}

function buildTimetableData_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var yearConfig = ensureMasterTimetableAndPricingSheets_();
    var masterSheet = getSystemSheet_(ss, "MasterTimetable");
    var statusSheet = getSystemSheet_(ss, "ClassStatus");
    var rawPricingValues = readPricingValues_(ss);
    var transMap = getDynamicCourseTranslationMap_(ss, rawPricingValues || []);
    GLOBAL_TRANS_CACHE_ = transMap;

    var limitHours = (yearConfig && yearConfig.selectionLimitHours) || 24;
    var titles = getPageTitles_(yearConfig.pageTitle);
    var calendarConfig = (yearConfig && yearConfig.calendarConfig) || getCalendarConfig_(ss);
    var tz = (calendarConfig && calendarConfig.timeZone) || ss.getSpreadsheetTimeZone() || "Asia/Taipei";

    var notesZh = (yearConfig && yearConfig.notesZh) || getSystemNotesForJson("zh");
    var systemNotesData = {
      zh: rpcSafe_(notesZh, tz),
      en: rpcSafe_({
        usageNote: translateCached_(notesZh.usageNote, "zh-TW", "en"),
        discountNote: translateCached_(notesZh.discountNote, "zh-TW", "en"),
        weeklyBatchNote: translateCached_(notesZh.weeklyBatchNote, "zh-TW", "en")
      }, tz)
    };

    var lastRow = masterSheet ? masterSheet.getLastRow() : 0;
    var lastColumn = masterSheet ? masterSheet.getLastColumn() : 0;

    var headers = [];
    var timeSlots = [];
    var matrix = [];
    var timeSlotBackgrounds = [];
    var timeSlotFontColors = [];
    var headerCornerBackground = "";
    var headerCornerFontColor = "";

    if (masterSheet && lastRow >= 2 && lastColumn >= 2) {
      headers = masterSheet.getRange(1, 2, 1, lastColumn - 1).getDisplayValues()[0].map(function(h) { return String(h || "").trim(); });
      var firstColumn = masterSheet.getRange(1, 1, lastRow, 1);
      timeSlots = firstColumn.getDisplayValues().slice(1).map(function(row) { return String(row[0] || "").trim(); });
      timeSlotBackgrounds = firstColumn.getBackgrounds().map(function(r) { return r[0]; });
      timeSlotFontColors = firstColumn.getFontColors().map(function(r) { return r[0]; });
      headerCornerBackground = timeSlotBackgrounds.shift();
      headerCornerFontColor = timeSlotFontColors.shift();
      matrix = masterSheet.getRange(2, 2, lastRow - 1, lastColumn - 1).getValues();
    }

    var statusMatrix = [];
    if (statusSheet && statusSheet.getLastRow() >= 2 && statusSheet.getLastColumn() >= 2 && lastRow >= 2 && lastColumn >= 2) {
      var sRow = Math.min(statusSheet.getLastRow() - 1, lastRow - 1);
      var sCol = Math.min(statusSheet.getLastColumn() - 1, lastColumn - 1);
      statusMatrix = statusSheet.getRange(2, 2, sRow, sCol).getValues();
    } else {
      for (var r = 0; r < Math.max(0, lastRow - 1); r++) {
        var rowArr = [];
        for (var c = 0; c < Math.max(0, lastColumn - 1); c++) rowArr.push("");
        statusMatrix.push(rowArr);
      }
    }

    var prevMetaJson = getPrevSeasonMeta_(ss);

    return rpcSafe_({
      success: true,
      spreadsheetUrl: ss.getUrl(),
      headers: headers,
      timeSlots: timeSlots,
      timeSlotBackgrounds: timeSlotBackgrounds,
      timeSlotFontColors: timeSlotFontColors,
      headerCornerBg: headerCornerBackground,
      headerCornerColor: headerCornerFontColor,
      matrix: matrix,
      statusMatrix: statusMatrix,
      selectionLimitHours: limitHours,
      year: yearConfig.year,
      month: yearConfig.month,
      pageTitleZh: titles.zh,
      pageTitleEn: titles.en,
      stopDateStr: yearConfig.stopDateStr,
      startDateStr: formatDateToYMD_(yearConfig.startDate),
      endDateStr: formatDateToYMD_(yearConfig.endDate),
      hasPrevSeasonLink: !!prevMetaJson.spreadsheetId,
      prevStartDateStr: prevMetaJson.startDateStr || "",
      prevEndDateStr: prevMetaJson.endDateStr || "",
      courseCapacityStatus: getCourseCapacityStatusForJson(),
      courseTranslations: transMap,
      calendarConfig: rpcSafe_(calendarConfig, tz),
      marqueeZh: yearConfig.marqueeZh || "",
      marqueeEn: yearConfig.marqueeEn || "",
      pricingData: rawPricingValues,
      systemNotes: systemNotesData,
      consecutiveDiscountRules: getConsecutiveDiscountRules(ss, transMap),
      buyFreeRules: getBuyFreeRules(ss, transMap)
    }, tz);
  } catch (err) {
    Logger.log("getTimetableDataForJson 異常: " + (err && err.stack ? err.stack : String(err)));
    return {
      success: false,
      error: "後端課表讀取異常: " + (err && err.message ? err.message : String(err))
    };
  }
}

function getPricingDataForJson() {
  var sheet = getSystemSheet_(SpreadsheetApp.getActiveSpreadsheet(), "CoursePricing");
  if (!sheet || sheet.getLastRow() < 1) return null;
  return rpcSafe_(sheet.getDataRange().getValues());
}

// ==========================================
// ★ 擴充 Registration Successful：增加第 9 欄 (I 欄) 信件中英文
// ==========================================
// 一次讀完名單建成索引，避免批次作業每筆都重讀整張工作表
function buildRegistrationNameIndex_(approvedSheet) {
  var index = {};
  var lastRow = approvedSheet.getLastRow();
  if (lastRow < 2) return index;
  approvedSheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(function(row) {
    var key = normalizeRegistrationName(row[0]);
    if (key) index[key] = true;
  });
  return index;
}

var REGISTRATION_HEADER_CHECKED_ = false;

function ensureRegistrationSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var pending = getSystemSheet_(ss, "Pending Review");
  if (!pending) {
    pending = ss.insertSheet("Pending Review");
    pending.getRange(1, 1, 1, 3).setValues([["時間", "姓名-電話", "Gmail"]]);
    pending.setFrozenRows(1);
    pending.getRange("A1:C1").setFontWeight("bold").setBackground("#edf2f7");
    pending.autoResizeColumns(1, 3);
  }

  var approved = getSystemSheet_(ss, "Registration Successful");
  if (!approved) {
    approved = ss.insertSheet("Registration Successful");
    approved.getRange(1, 1, 1, 11).setValues([[
      "Name-Phone", "Gmail", "自動共用行事曆", "是否寄提醒信(true/false)", "上課前幾小時提醒", "上一季結總金額(欠多少錢)", "是否寄選課即時收據(true/false)", "限制選課(逗號分隔)", "信件中英文", "選課習慣(文字說明)", "選課習慣"
    ]]);
    approved.setFrozenRows(1);
    approved.getRange("A1:K1").setFontWeight("bold").setBackground("#c6f6d5");
    approved.autoResizeColumns(1, 11);
  } else if (!REGISTRATION_HEADER_CHECKED_) {
    var curLastCol = approved.getLastColumn();
    if (curLastCol < 9 || String(approved.getRange("I1").getValue()).trim() !== "信件中英文") {
      approved.getRange("I1").setValue("信件中英文").setFontWeight("bold").setBackground("#c6f6d5");
    }
    if (curLastCol < 10 || String(approved.getRange("J1").getValue()).trim() !== "選課習慣(文字說明)") {
      approved.getRange("J1").setValue("選課習慣(文字說明)").setFontWeight("bold").setBackground("#c6f6d5");
    }
    if (curLastCol < 11 || String(approved.getRange("K1").getValue()).trim() !== "選課習慣") {
      approved.getRange("K1").setValue("選課習慣").setFontWeight("bold").setBackground("#c6f6d5");
    }
  }

  REGISTRATION_HEADER_CHECKED_ = true;

  return { pending: pending, approved: approved };
}

function ensurePaymentRecordsSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getSystemSheet_(ss, "PaymentRecords");
  if (!sheet) {
    sheet = ss.insertSheet("PaymentRecords");
    sheet.getRange(1, 1, 1, 4).setValues([["提交時間", "學生ID(姓名-電話)", "付款金額與日期/備註", "已核銷金額(元)(教師手動輸入)"]]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#fed7d7");
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 4);
  }
  return sheet;
}

function ensureReportsSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getSystemSheet_(ss, "Reports");
  if (!sheet) {
    sheet = ss.insertSheet("Reports");
    sheet.appendRow(["提交時間", "學生ID(姓名-電話)", "信箱", "問題類別", "具體描述", "教師回覆內容", "處理狀態"]);
    sheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#feebc8").setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 7);
  }
  return sheet;
}

function findRegistrationByName(sheet, studentName) {
  if (!sheet || sheet.getLastRow() < 2) return null;
  var data = sheet.getDataRange().getValues();
  var key = normalizeRegistrationName(studentName);
  var sheetKey = normalizeSheetKey_(sheet.getName());
  var isApproved = (sheetKey === "registrationsuccessful" || sheetKey === "成功" || sheetKey === "註冊成功");
  
  for (var i = 1; i < data.length; i++) {
    var nameCol = isApproved ? 0 : 1;
    var emailCol = isApproved ? 1 : 2;
    var name = normalizeRegistrationName(data[i][nameCol]);
    
    if (name && name === key) {
      var rawAutoShare = isApproved ? data[i][2] : false;
      var rawReminder = isApproved ? data[i][3] : false;
      var rawHours = isApproved ? data[i][4] : 24;
      var rawRollover = isApproved ? data[i][5] : 0;
      var rawReceipt = isApproved ? (data[i][6] !== false && String(data[i][6]).toLowerCase() !== "false") : true;
      var rawAllowedCourses = isApproved && data[i][7] ? String(data[i][7]).trim() : "";
      var rawEmailLang = isApproved && data[i][8] ? String(data[i][8]).trim() : "中英文";
      var rawHabitNote = isApproved && data[i][9] ? String(data[i][9]).trim() : "";
      var rawHabitSlots = isApproved && data[i][10] ? String(data[i][10]).trim() : "";

      return {
        row: i + 1,
        name: data[i][nameCol] ? data[i][nameCol].toString().trim() : "",
        email: data[i][emailCol] ? data[i][emailCol].toString().trim() : "",
        autoShareCalendar: (rawAutoShare === true || String(rawAutoShare).toLowerCase() === "true"),
        sendReminder: (rawReminder === true || String(rawReminder).toLowerCase() === "true"),
        reminderHours: parseFloat(rawHours) || 24,
        rolloverBalance: parseFloat(rawRollover) || 0,
        sendReceiptEmail: rawReceipt,
        allowedCourses: rawAllowedCourses,
        emailLang: rawEmailLang || "中英文",
        habitNote: rawHabitNote,
        habitSlots: rawHabitSlots
      };
    }
  }
  return null;
}

function getStudentSettings(studentName) {
  var sheets = ensureRegistrationSheets();
  var approved = findRegistrationByName(sheets.approved, studentName);
  if (!approved) return { success: false, message: "找不到該學生的註冊資料。" };
  return rpcSafe_({
    success: true,
    name: approved.name,
    email: approved.email,
    autoShareCalendar: approved.autoShareCalendar === true,
    sendReminder: approved.sendReminder === true,
    reminderHours: approved.reminderHours || 24,
    sendReceiptEmail: approved.sendReceiptEmail !== false,
    emailLang: approved.emailLang || "中英文"
  });
}

function updateStudentSettings(studentName, settings) {
  var sheets = ensureRegistrationSheets();
  var approved = findRegistrationByName(sheets.approved, studentName);
  if (!approved) return { success: false, message: "找不到該學生的註冊資料。" };

  var isAutoShare = settings && (settings.autoShareCalendar === true || String(settings.autoShareCalendar).toLowerCase() === "true");
  var isSendReminder = settings && (settings.sendReminder === true || String(settings.sendReminder).toLowerCase() === "true");
  var isSendReceipt = settings && (settings.sendReceiptEmail === true || String(settings.sendReceiptEmail).toLowerCase() === "true");
  var reminderHours = settings && settings.reminderHours ? parseFloat(settings.reminderHours) : 24;

  sheets.approved.getRange(approved.row, 3).setValue(isAutoShare);
  sheets.approved.getRange(approved.row, 4).setValue(isSendReminder);
  sheets.approved.getRange(approved.row, 5).setValue(reminderHours);
  sheets.approved.getRange(approved.row, 7).setValue(isSendReceipt);

  if (settings && settings.emailLang) {
    sheets.approved.getRange(approved.row, 9).setValue(settings.emailLang);
  }

  if (isAutoShare && approved.email) {
    try { shareStudentCalendar(approved.name, approved.email); } catch (e) {}
  }

  return { 
    success: true, 
    autoShareCalendar: isAutoShare, 
    sendReminder: isSendReminder, 
    reminderHours: reminderHours,
    sendReceiptEmail: isSendReceipt
  };
}

function submitPaymentReportFromWeb(formData) {
  var sheet = ensurePaymentRecordsSheet();
  var sName = sanitizeSheetCellText_(formData && formData.name ? formData.name : "");
  var note = sanitizeSheetCellText_(formData && formData.note ? formData.note : "");
  var payTime = formData && formData.clientTime ? sanitizeSheetCellText_(formData.clientTime) : new Date();

  if (!sName) return { status: "error", message: "缺少學生姓名-電話！" };
  if (!note) return { status: "error", message: "請填寫付款金額與日期或備註！" };

  sheet.appendRow([payTime, sName, note, 0]);
  syncWeeklyStatus(false);
  return { status: "success" };
}

// ==========================================
// ★ 選課衝突過濾
// ==========================================
function submitSignupFromWeb(formData) {
  var result = submitSignupCore_(formData);
  if (result && result.status === "success") {
    var isTeacherEmail = (formData && formData.isTeacherOverride === true) || (formData && formData.email && formData.email.toString().trim().toLowerCase() === "teacher");
    if (!isTeacherEmail && formData && formData.email && String(formData.email).indexOf("@") !== -1) {
      try {
        queueSignupReceipt_(formData, result.successfulSlots);
      } catch (err) {
        Logger.log("選課收據排入佇列失敗: " + err.toString()); // 選課已成功，不因寄信問題回報失敗
      }
    }
  }
  return result;
}

function submitSignupCore_(formData) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
  var signupSheet = getSystemSheet_(ss, "Signups");
  if (!signupSheet) {
    signupSheet = ss.insertSheet("Signups");
    signupSheet.getRange(1, 1, 1, 5).setValues([["時間", "名字", "gmail", "種類", "節數"]]);
  }
  
  var config = getYearAndMonth();
  var transMap = getDynamicCourseTranslationMap_();
  var slots = (formData.slots || "").split("|").map(function(s) { return s.trim(); }).filter(Boolean);
  var isTeacherEmail = (formData.isTeacherOverride === true) || (formData.email && formData.email.toString().trim().toLowerCase() === "teacher");
  
  if (!isTeacherEmail && config.stopDate) {
    var nowCheck = new Date();
    var stopCheck = new Date(config.stopDate.getFullYear(), config.stopDate.getMonth(), config.stopDate.getDate(), 0, 0, 0);
    if (nowCheck >= stopCheck) {
      return { 
        status: "error", 
        isAllConflicted: true,
        formData: formData,
        message: "選課失敗：系統已於 " + config.stopDateStr + " 起全面停止選課！",
        messageEn: "Registration failed: Course selection has closed since " + config.stopDateStr + "!"
      };
    }
  }

  var rawCourseName = (formData.classType || "").split(" ($")[0].split(" (")[0].trim();
  var cleanCourseName = normalizeCourseNameForRule(rawCourseName);
  var targetStudentKey = normalizeRegistrationName(formData.name);

  var capacityRules = getCourseCapacityRules();
  var currentCourseCapacity = 999;
  for (var capI = 0; capI < capacityRules.length; capI++) {
    if (capacityRules[capI].courseName === cleanCourseName) {
      currentCourseCapacity = capacityRules[capI].capacity;
      break;
    }
  }

  var csSheet = getSystemSheet_(ss, "ClassStudents");
  var csData = csSheet ? csSheet.getDataRange().getValues() : [];
  var csHeaders = csData.length > 0 ? csData[0].map(normalizeSlotName) : [];

  var csTimeRowIndexMap = {};
  for (var tr = 1; tr < csData.length; tr++) {
    var tSlotStr = String(csData[tr][0] || "").replace(/\s+/g, " ").trim();
    if (tSlotStr) csTimeRowIndexMap[tSlotStr] = tr;
  }

  var clientNowMs = formData && formData.clientTime ? new Date(formData.clientTime).getTime() : new Date().getTime();
  if (isNaN(clientNowMs)) clientNowMs = new Date().getTime();
  var limitHours = getSelectionRuleHours();

  var successfulSlots = [];
  var conflictedSlots = [];

  slots.forEach(function(slotKey) {
    var normSlot = normalizeSlotName(slotKey);
    var isConflicted = false;
    var reasonZh = "";
    var reasonEn = "";

    if (!isTeacherEmail) {
      var dateMatch = slotKey.match(/\((\d+)\/(\d+)\)/);
      var timeMatch = slotKey.match(/(\d{1,2}):(\d{2})/);
      if (dateMatch && timeMatch) {
        var m = parseInt(dateMatch[1], 10);
        var d = parseInt(dateMatch[2], 10);
        var h = parseInt(timeMatch[1], 10);
        var min = parseInt(timeMatch[2], 10);
        var classYear = config.year;
        if (config.startDate && config.endDate) {
          var startY = config.startDate.getFullYear();
          var startM = config.startDate.getMonth() + 1;
          var endY = config.endDate.getFullYear();
          if (endY > startY && m < startM) classYear = endY;
          else classYear = startY;
        }
        var classStartMs = new Date(classYear, m - 1, d, h, min, 0).getTime();
        var diffHours = (classStartMs - clientNowMs) / (1000 * 60 * 60);
        if (diffHours < limitHours) {
          isConflicted = true;
          reasonZh = "已超過選課期限";
          reasonEn = "Past selection deadline";
        }
      }
    }

    if (!isConflicted && csData.length > 1) {
      var timeRangeMatch = normSlot.match(/(\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2})/);
      var slotTimePart = timeRangeMatch ? timeRangeMatch[1].replace(/\s+/g, " ").trim() : "";
      var slotDatePart = (timeRangeMatch && timeRangeMatch.index !== undefined) ? normSlot.substring(0, timeRangeMatch.index).trim() : "";
      var dateTagMatch = slotDatePart.match(/\((\d{1,2}\/\d{1,2})\)/);
      var dateOnlyTag = dateTagMatch ? dateTagMatch[1] : "";

      var targetCol = -1;
      for (var c = 1; c < csHeaders.length; c++) {
        if (dateOnlyTag && csHeaders[c].indexOf("(" + dateOnlyTag + ")") !== -1) {
          targetCol = c;
          break;
        }
      }

      var targetRow = csTimeRowIndexMap[slotTimePart] || -1;

      if (targetCol !== -1 && targetRow !== -1) {
        var cellContent = String(csData[targetRow][targetCol] || "").trim();

        if (cellContent === "不開放") {
          isConflicted = true;
          reasonZh = "該時段老師不開放";
          reasonEn = "Slot closed by teacher";
        } else if (cellContent === "客滿") {
          isConflicted = true;
          reasonZh = "該時段已客滿";
          reasonEn = "Slot is full";
        } else if (cellContent !== "有空" && cellContent !== "") {
          var cMatch = cellContent.match(/^(.*?)(?:\s*\((.*)\))$/);
          var existingCourse = cMatch ? cMatch[1].trim() : cellContent;
          var bookedStudentsStr = cMatch ? cMatch[2].trim() : "";
          var normExisting = normalizeCourseNameForRule(existingCourse);

          if (normExisting !== cleanCourseName) {
            isConflicted = true;
            var enExist = transMap.zhToEn[existingCourse] || existingCourse;
            reasonZh = "已被其他課程佔用 (" + existingCourse + ")";
            reasonEn = "Occupied by other class (" + enExist + ")";
          } else {
            var bookedStudentsList = bookedStudentsStr.split(",").map(function(s){ return normalizeRegistrationName(s); });
            if (bookedStudentsList.indexOf(targetStudentKey) !== -1) {
              isConflicted = true;
              reasonZh = "您在此時段已有排課，不可重複選課";
              reasonEn = "You already have a class in this slot";
            } else if (bookedStudentsList.length >= currentCourseCapacity) {
              isConflicted = true;
              reasonZh = "該班人數已達上限 (" + currentCourseCapacity + "人)";
              reasonEn = "Class capacity full (" + currentCourseCapacity + " students)";
            }
          }
        }
      }
    }

    if (isConflicted) {
      conflictedSlots.push({
        slot: slotKey,
        msgZh: slotKey + " 【" + reasonZh + "】",
        msgEn: slotKey.replace(/週日|星期日/g, "Sun").replace(/週一|星期一/g, "Mon").replace(/週二|星期二/g, "Tue").replace(/週三|星期三/g, "Wed").replace(/週四|星期四/g, "Thu").replace(/週五|星期五/g, "Fri").replace(/週六|星期六/g, "Sat") + " [" + reasonEn + "]"
      });
    } else {
      successfulSlots.push(slotKey);
    }
  });

  if (successfulSlots.length === 0) {
    return {
      status: "error",
      isAllConflicted: true,
      formData: formData,
      successfulSlots: [],
      conflictedSlots: conflictedSlots
    };
  }

  var signupTime = formData.clientTime ? formData.clientTime : new Date();
  var standardName = formatStudentNameToStandard_(formData.name);
  signupSheet.appendRow([signupTime, standardName, formData.email, formData.classType, successfulSlots.join(" | ")]);

  syncWeeklyStatusCore_(false);

  var courseOpenedAutoEnabled = false;
  if (isTeacherEmail) {
    try {
      var cfgSheetTeacher = getSystemSheet_(ss, "Config");
      if (cfgSheetTeacher) {
        var rawOpenedNow = cfgSheetTeacher.getRange("B33").getValue();
        var alreadyOpened = (rawOpenedNow === true || String(rawOpenedNow).trim().toLowerCase() === "true");
        if (!alreadyOpened) {
          cfgSheetTeacher.getRange("A33").setValue("老師是否已開好課(true/false)");
          cfgSheetTeacher.getRange("B33").setValue(true);
          clearSheetSnapshots_();
          courseOpenedAutoEnabled = true;
        }
      }
    } catch (cfgErr) {
      Logger.log("老師選課送出後自動設定 Config!B33=true 失敗: " + cfgErr.toString());
    }
  }

  return { 
    status: "success", 
    formData: formData,
    successfulSlots: successfulSlots,
    conflictedSlots: conflictedSlots,
    courseOpenedAutoEnabled: courseOpenedAutoEnabled
  };
  } finally {
    lock.releaseLock();
  }
}

function sendMailFromTeacher_(toEmail, subject, body) {
  if (!toEmail) return;
  var calConfig = getCalendarConfig_();
  var teacherGmail = calConfig.teacherGmail || "";

  var mailOptions = {
    to: toEmail,
    subject: subject,
    body: body,
    name: "智慧排課系統"
  };

  if (teacherGmail) {
    mailOptions.replyTo = teacherGmail;
    try {
      var aliases = GmailApp.getAliases() || [];
      var cleanTeacherMail = teacherGmail.toLowerCase().trim();
      var isAlias = aliases.some(function(a) { return a.toLowerCase().trim() === cleanTeacherMail; });
      if (isAlias) {
        mailOptions.from = teacherGmail;
      }
    } catch(e) {}
  }

  GmailApp.sendEmail(mailOptions.to, mailOptions.subject, mailOptions.body, mailOptions);
}

// ==========================================
// 選課收據佇列：選課當下只排隊，由一次性觸發器在背景寄出
// ==========================================
var RECEIPT_QUEUE_PREFIX_ = "RECEIPT_QUEUE_";
var RECEIPT_MAX_ATTEMPTS_ = 3;
var RECEIPT_BATCH_SIZE_ = 50;

// 同一個背景工作只排一次；呼叫端須持有 ScriptLock，避免重複建立觸發器
function scheduleOnce_(handler, delayMs) {
  var exists = ScriptApp.getProjectTriggers().some(function(t) { return t.getHandlerFunction() === handler; });
  if (!exists) ScriptApp.newTrigger(handler).timeBased().after(delayMs).create();
}

function deleteTriggersFor_(handler) {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === handler) ScriptApp.deleteTrigger(t);
  });
}

function queueSignupReceipt_(formData, successfulSlots) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var job = {
      name: formData.name,
      email: formData.email,
      classType: formData.classType,
      slots: (successfulSlots || []).join(" | "),
      attempts: 0
    };
    PropertiesService.getScriptProperties()
      .setProperty(RECEIPT_QUEUE_PREFIX_ + new Date().getTime() + "_" + Utilities.getUuid(), JSON.stringify(job));
    scheduleOnce_("processReceiptQueue", 1000);
  } finally {
    lock.releaseLock();
  }
}

function processReceiptQueue() {
  var props = PropertiesService.getScriptProperties();
  var jobs = [];

  // 在鎖內取走工作並刪除觸發器；之後才進來的收據會自己建立新的觸發器
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    deleteTriggersFor_("processReceiptQueue");
    var keys = props.getKeys().filter(function(k) { return k.indexOf(RECEIPT_QUEUE_PREFIX_) === 0; }).sort();
    keys.slice(0, RECEIPT_BATCH_SIZE_).forEach(function(key) {
      jobs.push({ key: key, data: JSON.parse(props.getProperty(key)) });
      props.deleteProperty(key);
    });
    if (keys.length > RECEIPT_BATCH_SIZE_) scheduleOnce_("processReceiptQueue", 60000);
  } finally {
    lock.releaseLock();
  }

  var retries = [];
  jobs.forEach(function(job) {
    try {
      sendSignupReceipt_(job.data);
    } catch (err) {
      job.data.attempts++;
      Logger.log("選課收據寄送失敗（第 " + job.data.attempts + " 次）: " + err.toString());
      if (job.data.attempts < RECEIPT_MAX_ATTEMPTS_) retries.push(job);
    }
  });
  if (retries.length === 0) return;

  lock.waitLock(30000);
  try {
    retries.forEach(function(job) { props.setProperty(job.key, JSON.stringify(job.data)); });
    scheduleOnce_("processReceiptQueue", 5 * 60 * 1000);
  } finally {
    lock.releaseLock();
  }
}

function sendSignupReceipt_(formData) {
  if (!formData || !formData.email || String(formData.email).indexOf("@") === -1) return;
  var studentRecord = findRegistrationByName(ensureRegistrationSheets().approved, formData.name);
  if (!studentRecord || !studentRecord.sendReceiptEmail) return;
        var userLang = (studentRecord.emailLang || "中英文").toLowerCase().trim();
        var transMap = getDynamicCourseTranslationMap_();

        var rawClassType = formData.classType || "";
        var rawCoursePart = rawClassType.split(" ($")[0].split(" (")[0].trim();
        var priceMatch = rawClassType.match(/\$(\d+)/);
        var priceStr = priceMatch ? " ($" + priceMatch[1] + "/hr)" : "";

        var cleanZhCourse = (transMap.enToZh && transMap.enToZh[rawCoursePart]) ? transMap.enToZh[rawCoursePart] : rawCoursePart;
        var cleanEnCourse = (transMap.zhToEn && transMap.zhToEn[cleanZhCourse]) ? transMap.zhToEn[cleanZhCourse] : cleanZhCourse;

        var classTypeZh = cleanZhCourse + priceStr;
        var classTypeEn = cleanEnCourse + priceStr;

        var slots = (formData.slots || "").split("|").map(function(s) { return s.trim(); }).filter(Boolean);
        var slotsListZh = slots.map(function(s, idx) { return "  " + (idx + 1) + ". " + s; }).join("\n");
        var slotsListEn = slots.map(function(s, idx) {
          var enSlot = s.replace(/週日|星期日/g, "Sun")
                        .replace(/週一|星期一/g, "Mon")
                        .replace(/週二|星期二/g, "Tue")
                        .replace(/週三|星期三/g, "Wed")
                        .replace(/週四|星期四/g, "Thu")
                        .replace(/週五|星期五/g, "Fri")
                        .replace(/週六|星期六/g, "Sat");
          return "  " + (idx + 1) + ". " + enSlot;
        }).join("\n");

        var subject = "";
        var mailBody = "";

        if (userLang === "英文" || userLang === "en" || userLang === "english") {
          subject = "Registration Receipt - " + formData.name;
          mailBody = 
            "Dear " + formData.name + ",\n\n" +
            "Your course registration has been successfully received!\n\n" +
            "● Course: " + classTypeEn + "\n" +
            "● Selected Slots:\n" + slotsListEn + "\n\n" +
            "Thank you for registering! This is an automated confirmation receipt.";
        } else if (userLang === "中文" || userLang === "zh") {
          subject = "選課成功收據通知 - " + formData.name;
          mailBody = 
            "您好 " + formData.name + "，\n\n" +
            "您已成功完成選課登記！\n\n" +
            "● 登記課程：" + classTypeZh + "\n" +
            "● 選取時段：\n" + slotsListZh + "\n\n" +
            "感謝您的登記！此信件為系統自動發送之收據通知。";
        } else {
          subject = "Registration Receipt / 選課成功收據通知 - " + formData.name;
          mailBody = 
            "Dear " + formData.name + ",\n\n" +
            "Your course registration has been successfully received!\n\n" +
            "● Course: " + classTypeEn + "\n" +
            "● Selected Slots:\n" + slotsListEn + "\n\n" +
            "----------------------------------------\n\n" +
            "您好，您已成功完成選課登記！\n\n" +
            "● 登記課程：" + classTypeZh + "\n" +
            "● 選取時段：\n" + slotsListZh + "\n\n" +
            "感謝您的登記！此信件為系統自動發送之收據通知。";
        }

        sendMailFromTeacher_(formData.email, subject, mailBody);
}

function parseSelectionWithGemini(userPrompt) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  var apiKey = "";
  if (configSheet) {
    apiKey = String(configSheet.getRange("B21").getValue() || "").trim();
  }
  
  if (!apiKey) {
    return { success: false, message: "後台尚未設定 Gemini API Key，請至 Config!B21 設定。" };
  }

  var timetableData = getTimetableDataForJson() || {};
  var pricingData = getPricingDataForJson() || [];
  var capacityRules = getCourseCapacityRules() || [];
  
  var availableCourses = [];
  if (pricingData && Array.isArray(pricingData) && pricingData.length > 1) {
    for (var i = 1; i < pricingData.length; i++) {
      if (pricingData[i]) {
        var en = String(pricingData[i][0] || "").trim();
        var zh = String(pricingData[i][1] || "").trim();
        if (zh) availableCourses.push(zh);
        if (en && en !== zh) availableCourses.push(en);
      }
    }
  }

  var timeSlots = timetableData.timeSlots || [];
  var headers = timetableData.headers || [];
  var masterMatrix = timetableData.matrix || [];
  var statusMatrix = timetableData.statusMatrix || [];

  var slotLiveStatusMap = {};
  for (var r = 0; r < timeSlots.length; r++) {
    for (var c = 0; c < headers.length; c++) {
      var slotKey = headers[c].replace("星期", "週") + " " + timeSlots[r];
      var mVal = (masterMatrix[r] && masterMatrix[r][c]) ? String(masterMatrix[r][c]).trim() : "不開放";
      var sVal = (statusMatrix[r] && statusMatrix[r][c]) ? String(statusMatrix[r][c]).trim() : "";

      var isAvailable = (mVal === "有空" || mVal === "1" || mVal === "true");
      var currentStatus = sVal || (isAvailable ? "有空" : mVal);
      
      slotLiveStatusMap[slotKey] = currentStatus;
    }
  }

  var systemInstruction = 
    "You are an intelligent scheduling assistant for a tutoring system.\n" +
    "Analyze the student's input and extract their full Student ID in 'Name Phone' format, matching course name, and selectable time slots.\n\n" +
    "=== SYSTEM LIVE DATA ===\n" +
    "● Available courses: " + JSON.stringify(availableCourses) + "\n" +
    "● Available weekdays/headers: " + JSON.stringify(headers) + "\n" +
    "● Available daily time slots: " + JSON.stringify(timeSlots) + "\n" +
    "● Course Capacity Limits: " + JSON.stringify(capacityRules) + "\n" +
    "● Live Slot Status & Occupancy: " + JSON.stringify(slotLiveStatusMap) + "\n\n" +
    "=== CRITICAL SCHEDULING RULES ===\n" +
    "1. Student ID Extraction: If the input contains a name and phone number, extract it as 'Name Phone'. DO NOT omit the phone number!\n" +
    "2. Course Matching: Match the course accurately to one of the exact strings in Available courses.\n" +
    "3. Slot Availability Check: DO NOT select slots marked as '不開放' or '客滿'. If a slot has an ongoing course, ONLY select if the student requested the SAME course and it is not full.\n" +
    "4. Slot Key Format: Each slot string in 'matchedSlots' MUST strictly match: 'Weekday (M/D) HH:MM - HH:MM'.\n" +
    "5. Output format: Respond ONLY with a valid JSON object without markdown code blocks:\n" +
    "{\n" +
    "  \"studentName\": \"extracted full Name Phone or empty\",\n" +
    "  \"courseName\": \"matched course name or empty\",\n" +
    "  \"matchedSlots\": [\"exact slot string 1\", \"exact slot string 2\"],\n" +
    "  \"skippedSlots\": [\"skipped slot string because full/closed/conflict\"],\n" +
    "  \"replyMessage\": \"A brief friendly bilingual confirmation message\"\n" +
    "}";

  var modelsToTry = [
    "gemini-1.5-flash",
    "gemini-1.5-pro",
    "gemini-2.0-flash",
    "gemini-2.0-flash-exp"
  ];

  try {
    var listUrl = "https://generativelanguage.googleapis.com/v1beta/models?key=" + apiKey;
    var listRes = UrlFetchApp.fetch(listUrl, { muteHttpExceptions: true });
    if (listRes.getResponseCode() === 200) {
      var listJson = JSON.parse(listRes.getContentText());
      if (listJson.models && Array.isArray(listJson.models)) {
        var onlineModels = listJson.models
          .filter(function(m) { 
            return m.name && m.supportedGenerationMethods && m.supportedGenerationMethods.indexOf("generateContent") !== -1;
          })
          .map(function(m) { 
            return m.name.replace(/^models\//, ""); 
          });

        if (onlineModels.length > 0) {
          onlineModels.sort();
          modelsToTry = onlineModels;
        }
      }
    }
  } catch(err) {
    Logger.log("動態查詢線上模型略過: " + err.toString());
  }

  var lastErrorMsg = "";

  for (var mIdx = 0; mIdx < modelsToTry.length; mIdx++) {
    var modelName = modelsToTry[mIdx];
    var url = "https://generativelanguage.googleapis.com/v1beta/models/" + modelName + ":generateContent?key=" + apiKey;
    
    var payload = {
      contents: [
        {
          role: "user",
          parts: [
            { text: systemInstruction + "\n\nUser Input: " + userPrompt }
          ]
        }
      ],
      generationConfig: {
        temperature: 0.2,
        responseMimeType: "application/json"
      }
    };

    try {
      var options = {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      };
      
      var response = UrlFetchApp.fetch(url, options);
      var resCode = response.getResponseCode();
      var resText = response.getContentText();
      var resJson = JSON.parse(resText);
      
      if (resCode === 200 && resJson.candidates && resJson.candidates.length > 0) {
        var contentText = resJson.candidates[0].content.parts[0].text;
        var cleanJsonStr = contentText.replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/```$/i, "").trim();
        var parsedResult = JSON.parse(cleanJsonStr);
        return { success: true, data: parsedResult, modelUsed: modelName };
      } else {
        lastErrorMsg = (resJson.error ? resJson.error.message : ("HTTP " + resCode));
      }
    } catch(e) {
      lastErrorMsg = e.toString();
    }
  }

  return { success: false, message: "AI 解析失敗 (已自動探測所有可用版本)：" + lastErrorMsg };
}

function manualBackupMasterTimetable() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var origTz = ss.getSpreadsheetTimeZone() || "Asia/Taipei";
  var timeStr = Utilities.formatDate(new Date(), origTz, "yyyy-MM-dd_HH-mm-ss");
  var backupTitle = "手動備份MasterTimetable_" + timeStr;
  var folderName = "MasterTimetable備份";
  var folders = DriveApp.getFoldersByName(folderName);
  var targetFolder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
  
  var newSs = SpreadsheetApp.create(backupTitle);
  newSs.setSpreadsheetTimeZone(origTz);

  ss.getSheets().forEach(function(origSheet) {
    var cp = origSheet.copyTo(newSs);
    cp.setName(origSheet.getName());
    try { if (origSheet.getTabColor()) cp.setTabColor(origSheet.getTabColor()); } catch(e) {}
  });
  var def = newSs.getSheetByName("工作表1") || newSs.getSheetByName("Sheet1");
  if (def && newSs.getSheets().length > 1) newSs.deleteSheet(def);
  DriveApp.getFileById(newSs.getId()).moveTo(targetFolder);
  SpreadsheetApp.getUi().alert("✅ 備份完成！時區 (" + origTz + ") 已完整同步並存放於 Google 雲端硬碟的「MasterTimetable備份」資料夾中。");
}

function checkAutoBackup_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) return;
  var days = parseFloat(configSheet.getRange("B16").getValue()) || 0;
  if (days <= 0) return;

  var props = PropertiesService.getScriptProperties();
  var lastBackup = parseFloat(props.getProperty("LAST_AUTO_BACKUP_TIME")) || 0;
  var now = new Date().getTime();

  if (now - lastBackup >= days * 24 * 60 * 60 * 1000) {
    try {
      var origTz = ss.getSpreadsheetTimeZone() || "Asia/Taipei";
      var timeStr = Utilities.formatDate(new Date(), origTz, "yyyy-MM-dd_HH-mm-ss");
      var backupTitle = "自動備份MasterTimetable_" + timeStr;
      var folderName = "MasterTimetable備份";
      var folders = DriveApp.getFoldersByName(folderName);
      var targetFolder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

      var newSs = SpreadsheetApp.create(backupTitle);
      newSs.setSpreadsheetTimeZone(origTz);

      ss.getSheets().forEach(function(origSheet) {
        var cp = origSheet.copyTo(newSs);
        cp.setName(origSheet.getName());
        try { if (origSheet.getTabColor()) cp.setTabColor(origSheet.getTabColor()); } catch(e) {}
      });
      var def = newSs.getSheetByName("工作表1") || newSs.getSheetByName("Sheet1");
      if (def && newSs.getSheets().length > 1) newSs.deleteSheet(def);

      var backupConfigSheet = getSystemSheet_(newSs, "Config");
      if (backupConfigSheet) {
        backupConfigSheet.getRange("B16").setValue(0);
      }

      DriveApp.getFileById(newSs.getId()).moveTo(targetFolder);
      props.setProperty("LAST_AUTO_BACKUP_TIME", String(now));
    } catch (e) {
      Logger.log("自動備份失敗: " + e.toString());
    }
  }
}

function isValidBillingEmail_(email) {
  var e = email ? email.toString().trim().toLowerCase() : "";
  return !!(e && /^[^\s@]+@[^\s@]+\.[^\s@]+$/i.test(e));
}

function roundBillingNum_(val) {
  var n = parseFloat(val);
  return isNaN(n) ? 0 : Math.round(n * 100) / 100;
}

function normalizeEmailLangPref_(lang) {
  var l = (lang || "中英文").toString().toLowerCase().trim();
  if (l === "英文" || l === "en") return "en";
  if (l === "中文" || l === "zh") return "zh";
  return "both";
}

function pickFamilyEmailLang_(members) {
  if (!members || members.length === 0) return "both";
  var firstPref = normalizeEmailLangPref_(members[0].lang);
  for (var i = 1; i < members.length; i++) {
    if (normalizeEmailLangPref_(members[i].lang) !== firstPref) {
      return "both";
    }
  }
  return firstPref;
}

function translateBillingDetails_(rawDetails, transMap) {
  var detailsZh = (rawDetails || "").toString();
  var detailsEn = (rawDetails || "").toString();

  if (transMap && transMap.zhToEn) {
    var zhKeys = Object.keys(transMap.zhToEn).sort(function(a, b) { return b.length - a.length; });
    zhKeys.forEach(function(zh) {
      if (zh && transMap.zhToEn[zh]) {
        detailsEn = detailsEn.split(zh).join(transMap.zhToEn[zh]);
      }
    });
  }

  if (transMap && transMap.enToZh) {
    var enKeys = Object.keys(transMap.enToZh).sort(function(a, b) { return b.length - a.length; });
    enKeys.forEach(function(en) {
      if (en && transMap.enToZh[en]) {
        detailsZh = detailsZh.split(en).join(transMap.enToZh[en]);
      }
    });
  }

  detailsEn = detailsEn
    .replace(/無本季選修課程\s*\(0小時\)/g, "No registered courses (0 hrs)")
    .replace(/買(\d+)送1：/g, "Buy $1 Get 1: ")
    .replace(/(\d+)\s*堂免費/g, "$1 free lesson(s)")
    .replace(/連續堂數折扣：/g, "Consecutive lesson discount: ")
    .replace(/上一季結總金額\(欠款\):\s*/g, "Previous Season Balance: ")
    .replace(/已核銷扣抵:\s*/g, "Verified Deduction: ")
    .replace(/(\d+)\s*堂/g, "$1 lesson(s)")
    .replace(/(\d+)\s*小時/g, "$1 hrs");

  return { zh: detailsZh, en: detailsEn };
}

function buildFamilyBillingInfoFromRows_(bData, targetEmail, currentStudentName, studentLangMap) {
  if (!bData || bData.length < 2 || !isValidBillingEmail_(targetEmail)) return null;
  var normEmail = targetEmail.toString().trim().toLowerCase();
  var currentKey = currentStudentName ? normalizeRegistrationName(currentStudentName) : "";
  var members = [];
  var seenKeys = {};
  var totalHoursSum = 0;
  var totalPriceSum = 0;

  for (var i = 1; i < bData.length; i++) {
    var rowName = bData[i][0] ? bData[i][0].toString().trim() : "";
    var rowEmail = bData[i][1] ? bData[i][1].toString().trim().toLowerCase() : "";
    if (!rowName || rowEmail !== normEmail) continue;
    var rowKey = normalizeRegistrationName(rowName);
    if (seenKeys[rowKey]) continue;
    seenKeys[rowKey] = true;

    var hrs = roundBillingNum_(bData[i][3]);
    var price = roundBillingNum_(bData[i][4]);
    var details = bData[i][2] ? bData[i][2].toString().trim() : "";
    var langPref = (studentLangMap && studentLangMap[rowKey]) ? studentLangMap[rowKey] : "中英文";

    members.push({
      name: rowName,
      totalHours: hrs,
      totalPrice: price,
      details: details,
      lang: langPref,
      isCurrent: !!(currentKey && rowKey === currentKey)
    });
    totalHoursSum += hrs;
    totalPriceSum += price;
  }

  if (members.length < 2) return null;

  return {
    email: normEmail,
    memberCount: members.length,
    totalHours: roundBillingNum_(totalHoursSum),
    totalPrice: roundBillingNum_(totalPriceSum),
    members: members
  };
}

function groupStudentsForFamilyBills_(students) {
  var groupMap = {};
  var groups = [];
  (students || []).forEach(function(st) {
    if (!st || !st.name || !isValidBillingEmail_(st.email)) return;
    var normEmail = st.email.toString().trim().toLowerCase();
    var normalized = {
      name: st.name.toString().trim(),
      email: normEmail,
      details: (st.details || "").toString().trim(),
      totalHours: roundBillingNum_(st.totalHours),
      totalPrice: roundBillingNum_(st.totalPrice),
      lang: st.lang || "中英文"
    };
    if (!groupMap[normEmail]) {
      groupMap[normEmail] = {
        email: normEmail,
        members: [],
        totalHours: 0,
        totalPrice: 0,
        lang: "中英文"
      };
      groups.push(groupMap[normEmail]);
    }
    groupMap[normEmail].members.push(normalized);
    groupMap[normEmail].totalHours = roundBillingNum_(groupMap[normEmail].totalHours + normalized.totalHours);
    groupMap[normEmail].totalPrice = roundBillingNum_(groupMap[normEmail].totalPrice + normalized.totalPrice);
  });

  groups.forEach(function(g) {
    var langMode = pickFamilyEmailLang_(g.members);
    g.lang = (langMode === "en") ? "英文" : (langMode === "zh" ? "中文" : "中英文");
  });

  return groups;
}

function collectStudentLangMap_(regSheet) {
  var studentLangMap = {};
  if (regSheet && regSheet.getLastRow() > 1) {
    var rData = regSheet.getDataRange().getValues();
    for (var ri = 1; ri < rData.length; ri++) {
      var rName = rData[ri][0] ? rData[ri][0].toString().trim() : "";
      var rLang = rData[ri][8] ? rData[ri][8].toString().trim() : "中英文";
      if (rName) studentLangMap[normalizeRegistrationName(rName)] = rLang;
    }
  }
  return studentLangMap;
}

function sendTuitionBillsToAll() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var billingSheet = getSystemSheet_(ss, "StudentBilling");
  var regSheet = getSystemSheet_(ss, "Registration Successful");
  
  if (!billingSheet || billingSheet.getLastRow() < 2) {
    ui.alert("⚠️ 找不到 'StudentBilling' 資料，請先執行排課同步與統計！");
    return;
  }

  var studentLangMap = collectStudentLangMap_(regSheet);
  var data = billingSheet.getDataRange().getValues();
  var studentsToSend = [];

  for (var i = 1; i < data.length; i++) {
    var name = data[i][0] ? data[i][0].toString().trim() : "";
    var email = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
    var details = data[i][2] ? data[i][2].toString().trim() : "";
    var totalHours = roundBillingNum_(data[i][3]);
    var totalPrice = roundBillingNum_(data[i][4]);
    var langPref = studentLangMap[normalizeRegistrationName(name)] || "中英文";

    if (name && isValidBillingEmail_(email)) {
      studentsToSend.push({ name: name, email: email, details: details, totalHours: totalHours, totalPrice: totalPrice, lang: langPref });
    }
  }

  if (studentsToSend.length === 0) {
    ui.alert("⚠️ 沒有找到包含有效 Email 的學生帳單資料。");
    return;
  }

  var familyGroups = groupStudentsForFamilyBills_(studentsToSend);
  var sharedFamilyCount = familyGroups.filter(function(g) { return g.members.length > 1; }).length;
  var confirmMsg = "即將依語言偏好發送繳費單給 " + studentsToSend.length + " 位學生（共合併為 " + familyGroups.length + " 封信）";
  if (sharedFamilyCount > 0) {
    confirmMsg += "，其中 " + sharedFamilyCount + " 組共用 Gmail 的家庭將合併寄出一封含「家庭總額＋個人明細」的通知信";
  }
  confirmMsg += "。\n確定要立即發送嗎？";

  var response = ui.alert("📧 確認發送繳費單", confirmMsg, ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;

  var successCount = 0, failCount = 0, errors = [];

  familyGroups.forEach(function(group) {
    try {
      sendFamilyTuitionBillEmail_(group, "");
      successCount++;
    } catch (err) {
      failCount++;
      var label = group.members.map(function(m) { return m.name; }).join("、");
      errors.push(label + " (" + group.email + "): " + err.toString());
    }
  });

  var resultMsg = "✅ 繳費單寄送完成！\n成功發送：" + successCount + " 封（涵蓋 " + studentsToSend.length + " 位學生）\n失敗：" + failCount + " 封";
  if (errors.length > 0) {
    resultMsg += "\n\n失敗名單：\n" + errors.join("\n");
  }
  ui.alert(resultMsg);
}

function sendTuitionBillsToAllFromAdmin(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var billingSheet = getSystemSheet_(ss, "StudentBilling");
  var regSheet = getSystemSheet_(ss, "Registration Successful");
  
  if (!billingSheet || billingSheet.getLastRow() < 2) {
    return { success: false, message: "找不到 'StudentBilling' 資料，請先執行排課同步與統計！" };
  }

  var studentLangMap = collectStudentLangMap_(regSheet);
  var data = billingSheet.getDataRange().getValues();
  var studentsToSend = [];

  for (var i = 1; i < data.length; i++) {
    var name = data[i][0] ? data[i][0].toString().trim() : "";
    var email = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
    var details = data[i][2] ? data[i][2].toString().trim() : "";
    var totalHours = roundBillingNum_(data[i][3]);
    var totalPrice = roundBillingNum_(data[i][4]);
    var langPref = studentLangMap[normalizeRegistrationName(name)] || "中英文";

    if (name && isValidBillingEmail_(email)) {
      studentsToSend.push({ name: name, email: email, details: details, totalHours: totalHours, totalPrice: totalPrice, lang: langPref });
    }
  }

  if (studentsToSend.length === 0) {
    return { success: false, message: "沒有找到包含有效 Email 的學生帳單資料。" };
  }

  var familyGroups = groupStudentsForFamilyBills_(studentsToSend);
  var sharedFamilyCount = familyGroups.filter(function(g) { return g.members.length > 1; }).length;
  var successCount = 0, failCount = 0, errors = [];

  familyGroups.forEach(function(group) {
    try {
      sendFamilyTuitionBillEmail_(group, "");
      successCount++;
    } catch (err) {
      failCount++;
      var label = group.members.map(function(m) { return m.name; }).join("、");
      errors.push(label + " (" + group.email + "): " + err.toString());
    }
  });

  return {
    success: true,
    total: familyGroups.length,
    studentCount: studentsToSend.length,
    sharedFamilyCount: sharedFamilyCount,
    sent: successCount,
    failed: failCount,
    errors: errors
  };
}

function sendFamilyTuitionBillEmail_(familyGroup, focusStudentName) {
  var members = (familyGroup && familyGroup.members) ? familyGroup.members : [];
  if (!familyGroup || members.length === 0) return;

  var transMap = getDynamicCourseTranslationMap_();
  var langMode = normalizeEmailLangPref_(familyGroup.lang || pickFamilyEmailLang_(members));
  var email = familyGroup.email;

  if (members.length === 1) {
    var student = members[0];
    var transSingle = translateBillingDetails_(student.details, transMap);
    var subject = "";
    var body = "";

    if (langMode === "en") {
      subject = "Tuition Payment Notice - " + student.name;
      body = 
        "Dear " + student.name + ",\n\n" +
        "Here is your semester tuition bill details:\n\n" +
        "========================================\n" +
        "【 Tuition Bill Details 】\n" +
        "========================================\n\n" +
        "● Student ID: " + student.name + "\n" +
        "● Email: " + email + "\n" +
        "● Total Hours: " + student.totalHours + " hrs\n" +
        "● Total Tuition Due: $" + student.totalPrice + "\n\n" +
        "● Course Breakdown:\n" + transSingle.en + "\n\n" +
        "----------------------------------------\n" +
        "※ This is an automated email from the system. Thank you!";
    } else if (langMode === "zh") {
      subject = "學費繳費通知單 - " + student.name;
      body = 
        "您好 " + student.name + "，\n\n" +
        "以下是您的本學期學費繳費明細：\n\n" +
        "========================================\n" +
        "【 學費繳費通知單 】\n" +
        "========================================\n\n" +
        "● 學生ID(姓名-電話): " + student.name + "\n" +
        "● Email 信箱: " + email + "\n" +
        "● 總上課時數: " + student.totalHours + " 小時\n" +
        "● 應繳總學費: $" + student.totalPrice + "\n\n" +
        "● 課程與折扣明細:\n" + transSingle.zh + "\n\n" +
        "----------------------------------------\n" +
        "※ 此信件由系統自動發送，請依指定方式完成繳費，謝謝！";
    } else {
      subject = "Tuition Payment Notice / 學費繳費通知單 - " + student.name;
      body =
        "Dear " + student.name + ",\n\n" +
        "Here is your semester tuition bill details:\n\n" +
        "========================================\n" +
        "【 Tuition Bill Details / 學費繳費通知單 】\n" +
        "========================================\n\n" +
        "● Student ID: " + student.name + "\n" +
        "● Email: " + email + "\n" +
        "● Total Hours: " + student.totalHours + " hrs\n" +
        "● Total Tuition Due: $" + student.totalPrice + "\n\n" +
        "● Course Breakdown (English):\n" + transSingle.en + "\n\n" +
        "----------------------------------------\n\n" +
        "您好，以下是您的本學期學費繳費明細：\n\n" +
        "● 學生ID(姓名-電話): " + student.name + "\n" +
        "● Email 信箱: " + email + "\n" +
        "● 總上課時數: " + student.totalHours + " 小時\n" +
        "● 應繳總學費: $" + student.totalPrice + "\n\n" +
        "● 課程與折扣明細 (中文):\n" + transSingle.zh + "\n\n" +
        "----------------------------------------\n" +
        "※ 此信件由系統自動發送，請依指定方式完成繳費，謝謝！";
    }

    sendMailFromTeacher_(email, subject, body);
    return;
  }

  // Multi-student family consolidated bill (shows BOTH family total & individual breakdown)
  var focusKey = focusStudentName ? normalizeRegistrationName(focusStudentName) : "";
  var namesJoinZh = members.map(function(m) { return m.name; }).join("、");
  var namesJoinEn = members.map(function(m) { return m.name; }).join(", ");
  var memberCount = members.length;
  var famHours = roundBillingNum_(familyGroup.totalHours);
  var famPrice = roundBillingNum_(familyGroup.totalPrice);

  var enSummaryLines = [];
  var enDetailBlocks = [];
  var zhSummaryLines = [];
  var zhDetailBlocks = [];

  members.forEach(function(m, idx) {
    var trans = translateBillingDetails_(m.details, transMap);
    var isFocus = !!(focusKey && normalizeRegistrationName(m.name) === focusKey);
    var markEn = isFocus ? " [Selected]" : "";
    var markZh = isFocus ? "【目前查詢】" : "";
    var hrs = roundBillingNum_(m.totalHours);
    var price = roundBillingNum_(m.totalPrice);

    enSummaryLines.push("  - " + m.name + markEn + ": " + hrs + " hrs | $" + price);
    zhSummaryLines.push("  - " + m.name + markZh + "：" + hrs + " 小時｜$" + price);

    enDetailBlocks.push(
      "[" + (idx + 1) + "] " + m.name + markEn + "\n" +
      "● Individual Hours: " + hrs + " hrs\n" +
      "● Individual Due: $" + price + "\n" +
      "● Course Breakdown:\n" + trans.en
    );
    zhDetailBlocks.push(
      "[" + (idx + 1) + "] " + m.name + markZh + "\n" +
      "● 個人總上課時數: " + hrs + " 小時\n" +
      "● 個人應繳學費: $" + price + "\n" +
      "● 課程與折扣明細:\n" + trans.zh
    );
  });

  var famSubject = "";
  var famBody = "";

  if (langMode === "en") {
    famSubject = "Family Tuition Payment Notice (" + memberCount + " Students) - " + namesJoinEn;
    famBody =
      "Dear Family of " + namesJoinEn + ",\n\n" +
      "Because the following " + memberCount + " students share the email address (" + email + "), here is your combined family tuition summary along with each student's individual bill:\n\n" +
      "========================================\n" +
      "【 Family Total Summary 】\n" +
      "========================================\n" +
      "● Shared Email: " + email + "\n" +
      "● Number of Students: " + memberCount + "\n" +
      "● Family Total Hours: " + famHours + " hrs\n" +
      "● Family Total Tuition Due: $" + famPrice + "\n\n" +
      "● Individual Amounts:\n" + enSummaryLines.join("\n") + "\n\n" +
      "========================================\n" +
      "【 Individual Bill Details 】\n" +
      "========================================\n\n" +
      enDetailBlocks.join("\n\n----------------------------------------\n\n") + "\n\n" +
      "----------------------------------------\n" +
      "※ This is an automated email from the system. Thank you!";
  } else if (langMode === "zh") {
    famSubject = "家庭學費繳費通知單（共 " + memberCount + " 位） - " + namesJoinZh;
    famBody =
      "您好 " + namesJoinZh + " 家長／同學，\n\n" +
      "由於以下 " + memberCount + " 位學生共用同一個 Email（" + email + "），本信件一併列出「家庭應繳總額」與「各學生個人明細」：\n\n" +
      "========================================\n" +
      "【 家庭應繳總額 】\n" +
      "========================================\n" +
      "● 共用 Email 信箱: " + email + "\n" +
      "● 家庭學生人數: " + memberCount + " 位\n" +
      "● 家庭總上課時數: " + famHours + " 小時\n" +
      "● 家庭應繳總學費: $" + famPrice + "\n\n" +
      "● 各學生應繳小計:\n" + zhSummaryLines.join("\n") + "\n\n" +
      "========================================\n" +
      "【 個人學費與課程明細 】\n" +
      "========================================\n\n" +
      zhDetailBlocks.join("\n\n----------------------------------------\n\n") + "\n\n" +
      "----------------------------------------\n" +
      "※ 此信件由系統自動發送，請依指定方式完成繳費，謝謝！";
  } else {
    famSubject = "Family Tuition Notice / 家庭學費繳費通知單 (" + memberCount + ") - " + namesJoinZh;
    famBody =
      "Dear Family of " + namesJoinEn + ",\n\n" +
      "Because the following " + memberCount + " students share the email address (" + email + "), here is your combined family tuition summary along with each student's individual bill:\n\n" +
      "========================================\n" +
      "【 Family Total Summary / 家庭應繳總額 】\n" +
      "========================================\n" +
      "● Shared Email: " + email + "\n" +
      "● Students: " + memberCount + "\n" +
      "● Family Total Hours: " + famHours + " hrs\n" +
      "● Family Total Tuition Due: $" + famPrice + "\n\n" +
      "● Individual Amounts:\n" + enSummaryLines.join("\n") + "\n\n" +
      "【 Individual Bill Details (English) 】\n\n" +
      enDetailBlocks.join("\n\n- - - - - - - - - - - - - - - - - - - -\n\n") + "\n\n" +
      "========================================\n\n" +
      "您好 " + namesJoinZh + " 家長／同學，\n\n" +
      "由於以下 " + memberCount + " 位學生共用同一個 Email（" + email + "），以下列出「家庭應繳總額」與「各學生個人明細」：\n\n" +
      "● 共用 Email 信箱: " + email + "\n" +
      "● 家庭學生人數: " + memberCount + " 位\n" +
      "● 家庭總上課時數: " + famHours + " 小時\n" +
      "● 家庭應繳總學費: $" + famPrice + "\n\n" +
      "● 各學生應繳小計:\n" + zhSummaryLines.join("\n") + "\n\n" +
      "【 個人學費與課程明細 (中文) 】\n\n" +
      zhDetailBlocks.join("\n\n- - - - - - - - - - - - - - - - - - - -\n\n") + "\n\n" +
      "----------------------------------------\n" +
      "※ 此信件由系統自動發送，請依指定方式完成繳費，謝謝！";
  }

  sendMailFromTeacher_(email, famSubject, famBody);
}

function sendSingleTuitionBillEmail_(student, familyBilling) {
  if (familyBilling && familyBilling.memberCount > 1 && familyBilling.members && familyBilling.members.length > 1) {
    var group = {
      email: familyBilling.email,
      members: familyBilling.members,
      totalHours: familyBilling.totalHours,
      totalPrice: familyBilling.totalPrice,
      lang: (function() {
        var m = pickFamilyEmailLang_(familyBilling.members);
        return m === "en" ? "英文" : (m === "zh" ? "中文" : "中英文");
      })()
    };
    sendFamilyTuitionBillEmail_(group, student.name);
    return;
  }

  sendFamilyTuitionBillEmail_({
    email: student.email,
    members: [student],
    totalHours: roundBillingNum_(student.totalHours),
    totalPrice: roundBillingNum_(student.totalPrice),
    lang: student.lang || "中英文"
  }, student.name);
}

function sendSingleBillFromAdmin(pwd, studentName) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var billingSheet = getSystemSheet_(ss, "StudentBilling");
  var regSheet = getSystemSheet_(ss, "Registration Successful");
  if (!billingSheet || billingSheet.getLastRow() < 2) {
    return { success: false, message: "無學費帳單資料，請先執行統計。" };
  }

  var studentLangMap = collectStudentLangMap_(regSheet);
  var data = billingSheet.getDataRange().getValues();
  var targetStudent = null;
  var targetKey = normalizeRegistrationName(studentName);

  for (var i = 1; i < data.length; i++) {
    var name = data[i][0] ? data[i][0].toString().trim() : "";
    if (normalizeRegistrationName(name) === targetKey) {
      targetStudent = {
        name: name,
        email: data[i][1] ? data[i][1].toString().trim().toLowerCase() : "",
        details: data[i][2] ? data[i][2].toString().trim() : "",
        totalHours: roundBillingNum_(data[i][3]),
        totalPrice: roundBillingNum_(data[i][4]),
        lang: studentLangMap[targetKey] || "中英文"
      };
      break;
    }
  }

  if (!targetStudent) {
    return { success: false, message: "找不到學生「" + studentName + "」的帳單資料。" };
  }
  if (!isValidBillingEmail_(targetStudent.email)) {
    return { success: false, message: "該學生未填寫有效信箱，無法發送。" };
  }

  var familyBilling = buildFamilyBillingInfoFromRows_(data, targetStudent.email, targetStudent.name, studentLangMap);

  try {
    sendSingleTuitionBillEmail_(targetStudent, familyBilling);
    return {
      success: true,
      email: targetStudent.email,
      familyMemberCount: familyBilling ? familyBilling.memberCount : 1,
      familyTotalPrice: familyBilling ? familyBilling.totalPrice : targetStudent.totalPrice
    };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

function approveAllPendingFromAdmin(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ensureRegistrationSheets();
  var pendingSheet = sheets.pending;
  var approvedSheet = sheets.approved;

  if (!pendingSheet || pendingSheet.getLastRow() < 2) {
    return { success: true, count: 0, message: "目前無待審核名單。" };
  }

  var pData = pendingSheet.getDataRange().getValues();
  var approvedCount = 0;
  var approvedIndex = buildRegistrationNameIndex_(approvedSheet);

  for (var i = 1; i < pData.length; i++) {
    var name = pData[i][1] ? pData[i][1].toString().trim() : "";
    var email = pData[i][2] ? pData[i][2].toString().trim() : "";

    if (name) {
      var nameKey = normalizeRegistrationName(name);
      if (!approvedIndex[nameKey]) {
        approvedSheet.appendRow([name, email, false, false, 24, 0, true, "", "中英文", "", ""]);
        approvedIndex[nameKey] = true;
        approvedCount++;
      }
    }
  }

  pendingSheet.deleteRows(2, pendingSheet.getLastRow() - 1);
  syncWeeklyStatus(false);
  return { success: true, count: approvedCount };
}

function triggerFullSyncFromAdmin(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  try {
    PropertiesService.getScriptProperties().deleteProperty("CALENDAR_LAST_SCHEDULE_HASH");
    syncWeeklyStatus(true);
    return { success: true };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

function extractWeeklyHabitTemplate_(masterSheet) {
  if (!masterSheet || masterSheet.getLastRow() < 2 || masterSheet.getLastColumn() < 2) return {};
  var data = masterSheet.getDataRange().getValues();
  var headers = data[0];
  var totalCols = headers.length - 1;
  if (totalCols < 7) return {};

  var weekdayMap = { "週一": 1, "星期一": 1, "Mon": 1, "週二": 2, "星期二": 2, "Tue": 2, "週三": 3, "星期三": 3, "Wed": 3, "週四": 4, "星期四": 4, "Thu": 4, "週五": 5, "星期五": 5, "Fri": 5, "週六": 6, "星期六": 6, "Sat": 6, "週日": 7, "星期日": 7, "Sun": 7 };

  var weekdayCols = { 1: [], 2: [], 3: [], 4: [], 5: [], 6: [], 7: [] };
  for (var c = headers.length - 1; c >= 1; c--) {
    var hText = headers[c] ? headers[c].toString().trim() : "";
    var dWeek = -1;
    for (var wk in weekdayMap) {
      if (hText.indexOf(wk) !== -1) { dWeek = weekdayMap[wk]; break; }
    }
    if (dWeek !== -1 && weekdayCols[dWeek].length < 3) {
      weekdayCols[dWeek].push(c);
    }
  }

  var weekTemplate = {};
  for (var r = 1; r < data.length; r++) {
    var timeSlot = data[r][0] ? data[r][0].toString().trim() : "";
    if (!timeSlot) continue;

    for (var dWeek = 1; dWeek <= 7; dWeek++) {
      var cols = weekdayCols[dWeek];
      if (cols.length === 0) continue;

      var statusCounts = {};
      for (var ci = 0; ci < cols.length; ci++) {
        var cIdx = cols[ci];
        var cellVal = data[r][cIdx] ? data[r][cIdx].toString().trim() : "不開放";
        if (cellVal && cellVal !== "不開放") {
          statusCounts[cellVal] = (statusCounts[cellVal] || 0) + 1;
        }
      }

      for (var st in statusCounts) {
        if (statusCounts[st] >= 2) {
          weekTemplate[dWeek + "__" + timeSlot] = st;
          break;
        }
      }
    }
  }

  return weekTemplate;
}

function initNextQuarter() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  var confirmMsg = 
    "⚠️ 確認執行「下一季」結轉與新學期初始化：\n\n" +
    "1. 【習慣自動套用】將分析上季最後三週（重複滿2次），組裝成一週範本並自動套用至新學期整個月！\n" +
    "2. 【立即安全凍結】將先自動將「停止選課日」設為起始日，凍結選課防止衝突\n" +
    "3. 【上一季同步資料夾】將剛結束之本季快照存於「上一季資料夾」並保留雙向請假與學費同步功能\n" +
    "4. 【上上一季自動封存】原上一季若已存在，將清空敏感設定並以無程式碼純資料封存移入「之前選課資料」\n" +
    "5. 【學費結轉】本季結算學費直接過帳至每位學生的「上一季結總金額(欠款)」\n" +
    "6. 【課表與歷史】MasterTimetable A欄每日時間與 Signups 報名紀錄完整保留\n\n" +
    "確定要開始執行換季嗎？";
                   
  var response = ui.alert("🔄 確認進入下一季", confirmMsg, ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;

  var configSheet = getSystemSheet_(ss, "Config");
  var yearConfig = getYearAndMonth(ss);
  var currentStartDateStr = formatDateToYMD_(yearConfig.startDate);
  var currentEndDateStr = formatDateToYMD_(yearConfig.endDate);
  var oldStartDateStrFile = currentStartDateStr.replace(/\//g, "-");
  var oldEndDateStrFile = currentEndDateStr.replace(/\//g, "-");

  if (configSheet) {
    configSheet.getRange("B17").setValue(currentStartDateStr);
    SpreadsheetApp.flush();
  }

  var masterSheet = getSystemSheet_(ss, "MasterTimetable");
  var weekHabitTemplate = extractWeeklyHabitTemplate_(masterSheet);

  var billingSheet = getSystemSheet_(ss, "StudentBilling");
  var balanceMap = {};
  if (billingSheet && billingSheet.getLastRow() > 1) {
    var bData = billingSheet.getDataRange().getValues();
    for (var bi = 1; bi < bData.length; bi++) {
      var sName = bData[bi][0] ? bData[bi][0].toString().trim() : "";
      var due = parseFloat(bData[bi][4]);
      if (sName && !isNaN(due)) {
        balanceMap[normalizeRegistrationName(sName)] = due;
      }
    }
  }

  var prevFolder = getOrCreateSiblingSubfolder_(ss, "上一季資料夾");
  var archiveFolder = getOrCreateSiblingSubfolder_(ss, "之前選課資料");

  // 先將原有的「上一季」(現在成為上上一季) 封存並清空敏感欄位與程式碼連結，移入「之前選課資料」
  var oldPrevMeta = getPrevSeasonMeta_(ss);
  var archivedOldPrev = false;
  if (oldPrevMeta.spreadsheetId) {
    archivedOldPrev = archiveAndScrubPreviousSeasonSpreadsheet_(oldPrevMeta.spreadsheetId, archiveFolder);
  }

  // 將剛剛結束的這一季快照至「上一季資料夾」（無程式碼純資料副本 + 保留同步結算功能）
  var newPrevSs = createPreviousSeasonSyncSpreadsheet_(ss, prevFolder, oldStartDateStrFile, oldEndDateStrFile);
  setPrevSeasonMeta_(ss, newPrevSs.getId(), currentStartDateStr, currentEndDateStr);
  migrateCalendarPropsToPrevSeason_(oldPrevMeta ? oldPrevMeta.spreadsheetId : "", newPrevSs.getId());

  var regSheet = getSystemSheet_(ss, "Registration Successful");
  if (regSheet && regSheet.getLastRow() > 1) {
    var rData = regSheet.getDataRange().getValues();
    for (var ri = 1; ri < rData.length; ri++) {
      var regName = rData[ri][0] ? rData[ri][0].toString().trim() : "";
      var key = normalizeRegistrationName(regName);
      var currentBalance = (key in balanceMap) ? balanceMap[key] : 0;
      regSheet.getRange(ri + 1, 6).setValue(currentBalance);
    }
    // 下一期清空 K 欄「選課習慣」，保留 J 欄「選課習慣(文字說明)」供新學期 AI 參考延續
    regSheet.getRange(2, 11, regSheet.getLastRow() - 1, 1).clearContent();
  }

  var nextStartDate = new Date(yearConfig.endDate.getTime() + 24 * 60 * 60 * 1000);
  var nextStartDateStr = formatDateToYMD_(nextStartDate);

  if (configSheet) {
    configSheet.getRange("B1").setValue(nextStartDateStr);
    configSheet.getRange("B2").setValue("");
    configSheet.getRange("B17").setValue(""); 
    configSheet.getRange("A18:B18").clearContent();
    configSheet.getRange("A33").setValue("老師是否已開好課(true/false)");
    configSheet.getRange("B33").setValue(false);
    clearSheetSnapshots_();
  }

  var totalDays = updateMasterTimetableHeaders(ss);
  var appliedCount = 0;

  if (masterSheet && masterSheet.getLastRow() > 1 && totalDays > 0) {
    var newLastRow = masterSheet.getLastRow();
    var newHeaders = masterSheet.getRange(1, 2, 1, totalDays).getValues()[0];
    var timeSlots = masterSheet.getRange(2, 1, newLastRow - 1, 1).getValues().map(function(r) { return r[0].toString().trim(); });

    var weekdayMap = { "週一": 1, "星期一": 1, "Mon": 1, "週二": 2, "星期二": 2, "Tue": 2, "週三": 3, "星期三": 3, "Wed": 3, "週四": 4, "星期四": 4, "Thu": 4, "週五": 5, "星期五": 5, "Fri": 5, "週六": 6, "星期六": 6, "Sat": 6, "週日": 7, "星期日": 7, "Sun": 7 };

    var newMatrix = [];
    for (var r = 0; r < timeSlots.length; r++) {
      var rowArr = [];
      var tSlot = timeSlots[r];

      for (var c = 0; c < newHeaders.length; c++) {
        var hText = newHeaders[c] ? newHeaders[c].toString().trim() : "";
        var dWeek = -1;
        for (var wk in weekdayMap) {
          if (hText.indexOf(wk) !== -1) { dWeek = weekdayMap[wk]; break; }
        }

        var key = dWeek + "__" + tSlot;
        if (weekHabitTemplate[key]) {
          rowArr.push(weekHabitTemplate[key]);
          appliedCount++;
        } else {
          rowArr.push("不開放");
        }
      }
      newMatrix.push(rowArr);
    }
    masterSheet.getRange(2, 2, newLastRow - 1, totalDays).setValues(newMatrix);
  }

  var sheetsToClear = ["ClassStatus", "ClassStudents", "PaymentRecords", "Leaves"];
  sheetsToClear.forEach(function(sName) {
    var s = getSystemSheet_(ss, sName);
    if (s && s.getLastRow() > 1) {
      s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).clearContent();
    }
  });

  syncWeeklyStatus(true);

  var resultMsg = 
    "✅ 新一季結轉完成！\n\n" +
    "⚡ 【習慣自動套用】已將上季常態習慣（滿2次）組裝為一週範本，並套用至新學期整月（共填入 " + appliedCount + " 個時段）！\n" +
    "✨ 【當前試算表】已原地重置（網址不變、免重新部署 Web App）\n" +
    "🗂️ 【上一季資料夾】已保留剛剛結束季度之無程式碼副本，支援跨季請假自動扣抵並同步學費\n" +
    (archivedOldPrev ? "📦 【上上一季封存】原上一季已清空密碼/金鑰與同步連結並封存至「之前選課資料」\n" : "") +
    "📅 新起始日已設為：" + nextStartDateStr + "\n" +
    "⏰ MasterTimetable A欄時段與 Signups 歷史完整保留\n" +
    "💰 學費欠款已精準過帳至每位學生名下！\n" +
    "⚙️ Config!B33「老師是否已開好課」已自動重設為 false（待老師本季選課送出後再開啟）\n" +
    "🧹 已清空 K 欄「選課習慣」（舊預選時段），保留 J 欄「選課習慣(文字說明)」供下一季 AI 參考";

  ui.alert(resultMsg);
}

function initNextQuarterFromAdmin(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  var yearConfig = getYearAndMonth(ss);
  var currentStartDateStr = formatDateToYMD_(yearConfig.startDate);
  var currentEndDateStr = formatDateToYMD_(yearConfig.endDate);
  var oldStartDateStrFile = currentStartDateStr.replace(/\//g, "-");
  var oldEndDateStrFile = currentEndDateStr.replace(/\//g, "-");

  if (configSheet) {
    configSheet.getRange("B17").setValue(currentStartDateStr);
    SpreadsheetApp.flush();
  }

  var masterSheet = getSystemSheet_(ss, "MasterTimetable");
  var weekHabitTemplate = extractWeeklyHabitTemplate_(masterSheet);

  var billingSheet = getSystemSheet_(ss, "StudentBilling");
  var balanceMap = {};
  if (billingSheet && billingSheet.getLastRow() > 1) {
    var bData = billingSheet.getDataRange().getValues();
    for (var bi = 1; bi < bData.length; bi++) {
      var sName = bData[bi][0] ? bData[bi][0].toString().trim() : "";
      var due = parseFloat(bData[bi][4]);
      if (sName && !isNaN(due)) {
        balanceMap[normalizeRegistrationName(sName)] = due;
      }
    }
  }

  var prevFolder = getOrCreateSiblingSubfolder_(ss, "上一季資料夾");
  var archiveFolder = getOrCreateSiblingSubfolder_(ss, "之前選課資料");

  // 1. 若已有「上一季」，此時已退位成「上上一季」-> 清除敏感資料/連結並封存移至「之前選課資料」
  var oldPrevMeta = getPrevSeasonMeta_(ss);
  var archivedOldPrev = false;
  if (oldPrevMeta.spreadsheetId) {
    archivedOldPrev = archiveAndScrubPreviousSeasonSpreadsheet_(oldPrevMeta.spreadsheetId, archiveFolder);
  }

  // 2. 將剛結束之本季快照存於「上一季資料夾」（無程式碼純資料副本 + 保留同步功能）
  var newPrevSs = createPreviousSeasonSyncSpreadsheet_(ss, prevFolder, oldStartDateStrFile, oldEndDateStrFile);
  setPrevSeasonMeta_(ss, newPrevSs.getId(), currentStartDateStr, currentEndDateStr);
  migrateCalendarPropsToPrevSeason_(oldPrevMeta ? oldPrevMeta.spreadsheetId : "", newPrevSs.getId());

  var regSheet = getSystemSheet_(ss, "Registration Successful");
  if (regSheet && regSheet.getLastRow() > 1) {
    var rData = regSheet.getDataRange().getValues();
    for (var ri = 1; ri < rData.length; ri++) {
      var regName = rData[ri][0] ? rData[ri][0].toString().trim() : "";
      var key = normalizeRegistrationName(regName);
      var currentBalance = (key in balanceMap) ? balanceMap[key] : 0;
      regSheet.getRange(ri + 1, 6).setValue(currentBalance);
    }
    // 下一期清空 K 欄「選課習慣」，保留 J 欄「選課習慣(文字說明)」供新學期 AI 參考延續
    regSheet.getRange(2, 11, regSheet.getLastRow() - 1, 1).clearContent();
  }

  var nextStartDate = new Date(yearConfig.endDate.getTime() + 24 * 60 * 60 * 1000);
  var nextStartDateStr = formatDateToYMD_(nextStartDate);

  if (configSheet) {
    configSheet.getRange("B1").setValue(nextStartDateStr);
    configSheet.getRange("B2").setValue("");
    configSheet.getRange("B17").setValue("");
    configSheet.getRange("A18:B18").clearContent();
    configSheet.getRange("A33").setValue("老師是否已開好課(true/false)");
    configSheet.getRange("B33").setValue(false);
    clearSheetSnapshots_();
  }

  var totalDays = updateMasterTimetableHeaders(ss);
  var appliedCount = 0;

  if (masterSheet && masterSheet.getLastRow() > 1 && totalDays > 0) {
    var newLastRow = masterSheet.getLastRow();
    var newHeaders = masterSheet.getRange(1, 2, 1, totalDays).getValues()[0];
    var timeSlots = masterSheet.getRange(2, 1, newLastRow - 1, 1).getValues().map(function(r) { return r[0].toString().trim(); });

    var weekdayMap = { "週一": 1, "星期一": 1, "Mon": 1, "週二": 2, "星期二": 2, "Tue": 2, "週三": 3, "星期三": 3, "Wed": 3, "週四": 4, "星期四": 4, "Thu": 4, "週五": 5, "星期五": 5, "Fri": 5, "週六": 6, "星期六": 6, "Sat": 6, "週日": 7, "星期日": 7, "Sun": 7 };

    var newMatrix = [];
    for (var r = 0; r < timeSlots.length; r++) {
      var rowArr = [];
      var tSlot = timeSlots[r];

      for (var c = 0; c < newHeaders.length; c++) {
        var hText = newHeaders[c] ? newHeaders[c].toString().trim() : "";
        var dWeek = -1;
        for (var wk in weekdayMap) {
          if (hText.indexOf(wk) !== -1) { dWeek = weekdayMap[wk]; break; }
        }

        var key = dWeek + "__" + tSlot;
        if (weekHabitTemplate[key]) {
          rowArr.push(weekHabitTemplate[key]);
          appliedCount++;
        } else {
          rowArr.push("不開放");
        }
      }
      newMatrix.push(rowArr);
    }
    masterSheet.getRange(2, 2, newLastRow - 1, totalDays).setValues(newMatrix);
  }

  var sheetsToClear = ["ClassStatus", "ClassStudents", "PaymentRecords", "Leaves"];
  sheetsToClear.forEach(function(sName) {
    var s = getSystemSheet_(ss, sName);
    if (s && s.getLastRow() > 1) {
      s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).clearContent();
    }
  });

  syncWeeklyStatus(true);

  return {
    success: true,
    nextStartDate: nextStartDateStr,
    appliedCount: appliedCount,
    prevSeasonSpreadsheetId: newPrevSs.getId(),
    archivedOldPrev: archivedOldPrev,
    courseOpenedReset: true
  };
}

function sendForgotPasswordEmail(email) {
  var sheets = ensureRegistrationSheets();
  var targetEmail = String(email || "").trim().toLowerCase();
  if (!targetEmail) return { success: false, message: "請輸入 Email！" };

  var approved = sheets.approved;
  if (!approved || approved.getLastRow() < 2) return { success: false, message: "找不到資料。" };

  var data = approved.getDataRange().getValues();
  var namePhones = [];

  for (var i = 1; i < data.length; i++) {
    var namePhone = data[i][0] ? data[i][0].toString().trim() : "";
    var rowEmail = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
    if (namePhone && rowEmail === targetEmail) namePhones.push(namePhone);
  }

  var unique = {};
  namePhones = namePhones.filter(function(namePhone) {
    var key = normalizeRegistrationName(namePhone);
    if (!key || unique[key]) return false;
    unique[key] = true;
    return true;
  });

  if (namePhones.length === 0) return { success: false, message: "找不到此 Email 對應的姓名-電話。" };

  var subject = "Your Name-Phone Records / 您的姓名-電話資料";
  var records = namePhones.map(function(namePhone, index) { return (index + 1) + ". " + namePhone; }).join("\n");
  var body = "Hello,\n\nHere are your Name-Phone records:\n\n" + records + "\n\n----------------------------------------\n\n您好，以下是您的姓名-電話資料：\n\n" + records;

  sendMailFromTeacher_(targetEmail, subject, body);
  return { success: true, count: namePhones.length };
}

function submitRegistrationRequest(formData) {
  var sheets = ensureRegistrationSheets();
  var name = sanitizeSheetCellText_(formData && formData.name ? formData.name : "");
  var email = formData && formData.email ? formData.email.toString().trim().toLowerCase() : "";
  var regTime = formData && formData.clientTime ? sanitizeSheetCellText_(formData.clientTime) : new Date();

  if (!name) return { status: "error", message: "請填寫姓名-電話！" };
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/i.test(email)) return { status: "error", message: "請填寫正確的 Email 信箱！" };

  var approved = findRegistrationByName(sheets.approved, name);
  if (approved) return { status: "approved", name: approved.name, email: approved.email };

  var pending = findRegistrationByName(sheets.pending, name);
  if (pending) return { status: "pending", name: pending.name, email: pending.email };

  sheets.pending.appendRow([regTime, name, email]);
  return { status: "submitted", name: name, email: email };
}

function verifyApprovedStudent(studentName) {
  try {
    var inputRaw = String(studentName || "").trim();
    var inputKey = normalizeRegistrationName(inputRaw);
    if (!inputKey) {
      return { success: false, message: "請輸入學生ID(姓名-電話)！" };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var approvedSheet = getSystemSheet_(ss, "Registration Successful");
    
    if (!approvedSheet || approvedSheet.getLastRow() < 2) {
      ensureRegistrationSheets();
      approvedSheet = getSystemSheet_(ss, "Registration Successful");
    }

    if (!approvedSheet || approvedSheet.getLastRow() < 2) {
      return { success: false, message: "⚠️ 目前名冊尚無審核通過的學生，請先至右上角註冊並由老師核准！" };
    }

    var data = approvedSheet.getDataRange().getValues();
    var exactMatch = null;
    var prefixMatches = [];

    for (var i = 1; i < data.length; i++) {
      var rawName = data[i][0] ? data[i][0].toString().trim() : "";
      if (!rawName) continue;
      var stdKey = normalizeRegistrationName(rawName);

      var studentObj = {
        row: i + 1,
        name: rawName,
        email: data[i][1] ? data[i][1].toString().trim() : "",
        autoShareCalendar: (data[i][2] === true || String(data[i][2]).toLowerCase() === "true"),
        sendReminder: (data[i][3] === true || String(data[i][3]).toLowerCase() === "true"),
        reminderHours: parseFloat(data[i][4]) || 24,
        rolloverBalance: parseFloat(data[i][5]) || 0,
        sendReceiptEmail: (data[i][6] !== false && String(data[i][6]).toLowerCase() !== "false"),
        allowedCourses: data[i][7] ? String(data[i][7]).trim() : "",
        emailLang: data[i][8] ? String(data[i][8]).trim() : "中英文",
        habitNote: data[i][9] ? String(data[i][9]).trim() : "",
        habitSlots: data[i][10] ? String(data[i][10]).trim() : ""
      };

      if (stdKey === inputKey) {
        exactMatch = studentObj;
        break;
      }

      if (inputKey.length >= 4 && stdKey.indexOf(inputKey) === 0) {
        prefixMatches.push(studentObj);
      }
    }

    if (exactMatch) {
      return rpcSafe_({ 
        success: true, 
        name: exactMatch.name, 
        email: exactMatch.email,
        autoShareCalendar: exactMatch.autoShareCalendar,
        sendReminder: exactMatch.sendReminder,
        reminderHours: exactMatch.reminderHours,
        sendReceiptEmail: exactMatch.sendReceiptEmail,
        allowedCourses: exactMatch.allowedCourses,
        emailLang: exactMatch.emailLang,
        habitNote: exactMatch.habitNote,
        habitSlots: exactMatch.habitSlots,
        isAutoCompleted: false
      });
    }

    if (inputKey.length >= 4 && prefixMatches.length === 1) {
      var uniqueMatch = prefixMatches[0];
      return rpcSafe_({ 
        success: true, 
        name: uniqueMatch.name, 
        email: uniqueMatch.email,
        autoShareCalendar: uniqueMatch.autoShareCalendar,
        sendReminder: uniqueMatch.sendReminder,
        reminderHours: uniqueMatch.reminderHours,
        sendReceiptEmail: uniqueMatch.sendReceiptEmail,
        allowedCourses: uniqueMatch.allowedCourses,
        emailLang: uniqueMatch.emailLang,
        habitNote: uniqueMatch.habitNote,
        habitSlots: uniqueMatch.habitSlots,
        isAutoCompleted: true
      });
    }

    if (inputKey.length >= 4 && prefixMatches.length > 1) {
      return { 
        success: false, 
        message: "⚠️ 找到 " + prefixMatches.length + " 位前段相符的同學，請再多輸入幾碼以利唯一辨識！" 
      };
    }

    return { success: false, message: "⚠️ 此姓名-電話尚未審核通過，請先註冊並等待老師審核。" };

  } catch(err) {
    Logger.log("verifyApprovedStudent 異常: " + err.toString());
    return { success: false, message: "後端驗證異常: " + err.message };
  }
}

function approveSelectedRegistration() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ensureRegistrationSheets();
  var active = ss.getActiveSheet();
  var activeKey = normalizeSheetKey_(active.getName());
  if (activeKey !== "pendingreview" && activeKey !== "審核中") {
    SpreadsheetApp.getUi().alert("請先切換到「Pending Review」分頁，選取要核准的資料列。");
    return;
  }

  var row = active.getActiveRange().getRow();
  if (row <= 1) {
    SpreadsheetApp.getUi().alert("請選取第 2 列以後的審核資料。");
    return;
  }

  var values = active.getRange(row, 1, 1, 3).getValues()[0];
  var name = values[1] ? values[1].toString().trim() : "";
  var email = values[2] ? values[2].toString().trim() : "";
  if (!name) {
    SpreadsheetApp.getUi().alert("選取的資料沒有姓名-電話。");
    return;
  }

  var existing = findRegistrationByName(sheets.approved, name);
  if (!existing) sheets.approved.appendRow([name, email, false, false, 24, 0, true, "", "中英文", "", ""]);
  active.deleteRow(row);
  SpreadsheetApp.getUi().alert("✅ 已將「" + name + "」加入「Registration Successful」分頁。");
}

function createLeavesSheetAndAlert() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getSystemSheet_(ss, "Leaves");
  if (!sheet) {
    sheet = ss.insertSheet("Leaves");
    sheet.appendRow(["提交時間", "學生姓名", "信箱", "請假日期時段", "請假課程", "請假原因", "審核狀態"]);
    sheet.getRange(1, 1, 1, 7).setBackground("#fffaf0").setFontColor("#dd6b20").setFontWeight("bold").setHorizontalAlignment("center");
    SpreadsheetApp.getUi().alert("✅ 'Leaves' 假單工作表已建立！");
  } else {
    SpreadsheetApp.getUi().alert("ℹ️ 'Leaves' 工作表已存在。");
  }
}

function isLeaveTeacherEmailEnabled_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) {
    getYearAndMonth(ss);
    configSheet = getSystemSheet_(ss, "Config");
  }
  if (!configSheet) return false;
  ensureConfigRows_(configSheet);
  var rawVal = configSheet.getRange("B11").getValue();
  if (rawVal === "" || rawVal === null || rawVal === undefined) {
    var meta = getYearAndMonth(ss);
    return !!(meta && meta.leaveNotifyTeacherEmail);
  }
  return (rawVal === true || String(rawVal).trim().toLowerCase() === "true");
}

function sendTeacherLeaveNotificationEmail_(ss, info) {
  try {
    var activeSs = ss || SpreadsheetApp.getActiveSpreadsheet();
    if (!isLeaveTeacherEmailEnabled_(activeSs)) {
      return false;
    }
    var calConfig = getCalendarConfig_(activeSs);
    var teacherGmail = calConfig && calConfig.teacherGmail ? String(calConfig.teacherGmail).replace(/[\r\n]+/g, "").trim() : "";
    if (!teacherGmail || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(teacherGmail)) {
      return false;
    }

    var isPrev = info && info.season === "previous";
    var studentName = String((info && info.studentName) || "").replace(/[\r\n]+/g, " ").trim();
    var rawStudentEmail = String((info && info.studentEmail) || "").replace(/[\r\n]+/g, "").trim();
    var validStudentEmail = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(rawStudentEmail) ? rawStudentEmail : "";
    var courseName = String((info && info.courseName) || "").replace(/[\r\n]+/g, " ").trim();
    var reason = String((info && info.reason) || "").trim();
    var limitHours = (info && typeof info.limitHours === "number") ? info.limitHours : getLeaveRuleHours(activeSs);

    var slotsList = (info && Array.isArray(info.slotsList) && info.slotsList.length > 0)
      ? info.slotsList
      : [{
          slotStr: String((info && info.slotStr) || "").replace(/[\r\n]+/g, " ").trim(),
          status: (info && info.status === "已核准") ? "已核准" : "待審核"
        }];

    var totalSlots = slotsList.length;
    var approvedCount = 0;
    var pendingCount = 0;
    for (var i = 0; i < totalSlots; i++) {
      if (slotsList[i].status === "已核准") approvedCount++;
      else pendingCount++;
    }

    var submitTimeStr = "";
    try {
      var rawT = info && info.submitTime ? info.submitTime : new Date();
      if (rawT instanceof Date && !isNaN(rawT.getTime())) {
        submitTimeStr = Utilities.formatDate(rawT, calConfig.timeZone || "Asia/Taipei", "yyyy-MM-dd HH:mm");
      } else {
        submitTimeStr = String(rawT).replace(/[\r\n]+/g, " ").trim();
      }
    } catch (te) {
      submitTimeStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd HH:mm");
    }

    var seasonLabel = isPrev ? "上一季（跨季請假）" : "本季";
    var firstSlotStr = String(slotsList[0].slotStr || "").replace(/[\r\n]+/g, " ").trim();
    var subjectStatusLabel = "";
    var statusDetail = "";
    if (totalSlots === 1) {
      subjectStatusLabel = (approvedCount === 1) ? "已核准" : "待審核";
      statusDetail = (approvedCount === 1)
        ? "✅ 已核准（符合提前 " + limitHours + " 小時請假規定，已自動釋出名額並重算帳單／結餘）"
        : "⏳ 待審核（未達提前 " + limitHours + " 小時請假門檻，請至老師管理後台「📋 請假審核」進行審核）";
    } else {
      if (approvedCount === totalSlots) {
        subjectStatusLabel = "已核准・共 " + totalSlots + " 堂";
        statusDetail = "✅ 全數 " + totalSlots + " 堂皆已自動核准（符合提前 " + limitHours + " 小時規定，已自動釋出名額並重算帳單／結餘）";
      } else if (pendingCount === totalSlots) {
        subjectStatusLabel = "待審核・共 " + totalSlots + " 堂";
        statusDetail = "⏳ 全數 " + totalSlots + " 堂皆為待審核，請至老師管理後台「📋 請假審核」進行審核";
      } else {
        subjectStatusLabel = "已核准 " + approvedCount + " 堂 / 待審核 " + pendingCount + " 堂";
        statusDetail = "✅ 自動核准 " + approvedCount + " 堂、⏳ 待審核 " + pendingCount + " 堂（請至老師管理後台「📋 請假審核」處理待審核時段）";
      }
    }

    var subject = "【" + subjectStatusLabel + "】" +
      (isPrev ? "上一季跨季" : "學生") +
      (totalSlots > 1 ? "連續請假通知 - " : "請假通知 - ") +
      studentName +
      (totalSlots > 1 ? (" (共 " + totalSlots + " 堂)") : (" (" + firstSlotStr + ")"));

    var slotsBodyText = totalSlots === 1
      ? ("📅 請假時段：" + firstSlotStr + "\n")
      : ("📅 請假時段（共 " + totalSlots + " 堂）：\n" + slotsList.map(function(item) {
          var sText = String(item.slotStr || "").replace(/[\r\n]+/g, " ").trim();
          var tag = item.status === "已核准" ? "✅ 已核准" : "⏳ 待審核";
          return "   • " + sText + " — " + tag;
        }).join("\n") + "\n");

    var linkUrl = "";
    try {
      linkUrl = getWebAppTargetUrl_() || activeSs.getUrl();
    } catch (ue) {}

    var body =
      "老師您好，系統收到學生" + (totalSlots > 1 ? "一次送出的多筆請假申請" : "一筆新的請假申請") + "並已完成自動判定：\n\n" +
      "──────────────────────────────\n" +
      "📌 審核判定：" + statusDetail + "\n" +
      "🗂️ 請假季別：" + seasonLabel + "\n" +
      "👤 學生姓名：" + studentName + "\n" +
      "📧 學生信箱：" + (validStudentEmail || "未填寫") + "\n" +
      "📚 請假課程：" + courseName + "\n" +
      slotsBodyText +
      "📝 請假原因：" + (reason || "未填寫") + "\n" +
      "⏰ 提交時間：" + submitTimeStr + "\n" +
      "──────────────────────────────\n" +
      (linkUrl ? ("\n🔗 管理入口：" + linkUrl + "\n") : "");

    var mailOptions = {
      name: "智慧排課系統"
    };
    if (validStudentEmail) {
      mailOptions.replyTo = validStudentEmail;
    }

    GmailApp.sendEmail(teacherGmail, subject, body, mailOptions);
    return true;
  } catch (err) {
    Logger.log("sendTeacherLeaveNotificationEmail_ 寄信略過: " + (err && err.message ? err.message : String(err)));
    return false;
  }
}

function buildActiveLeaveSlotSet_(leaveSheet, studentName, courseName, transMap) {
  var existingSet = {};
  if (!leaveSheet || leaveSheet.getLastRow() < 2) return existingSet;
  var normTargetStudent = normalizeRegistrationName(studentName || "");
  var normTargetCourse = normalizeCourseNameForRule(courseName || "", transMap);
  var rows = leaveSheet.getDataRange().getValues();
  for (var r = 1; r < rows.length; r++) {
    var rowStatus = rows[r][6] ? String(rows[r][6]).trim() : "";
    if (rowStatus === "已拒絕" || rowStatus === "Rejected") continue;
    var rowStudent = rows[r][1] ? normalizeRegistrationName(String(rows[r][1])) : "";
    if (rowStudent !== normTargetStudent) continue;
    var rowCourse = rows[r][4] ? normalizeCourseNameForRule(String(rows[r][4]), transMap) : "";
    if (rowCourse !== normTargetCourse) continue;
    var rawRowSlot = rows[r][3] ? String(rows[r][3]).trim() : "";
    if (rawRowSlot) {
      existingSet[normalizeSlotName(rawRowSlot)] = true;
      existingSet[rawRowSlot] = true;
    }
  }
  return existingSet;
}

function submitLeaveFromWeb(formData) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = getYearAndMonth(ss);
  var leaveTime = formData && formData.clientTime ? formData.clientTime : new Date();

  var rawSlotList = [];
  if (formData && Array.isArray(formData.dateTimeSlots) && formData.dateTimeSlots.length > 0) {
    rawSlotList = formData.dateTimeSlots;
  } else if (formData && formData.dateTimeSlot) {
    rawSlotList = [formData.dateTimeSlot];
  }

  var dedupSlots = [];
  var seenSlotKeys = {};
  for (var i = 0; i < rawSlotList.length; i++) {
    var trimmedSlot = String(rawSlotList[i] || "").trim();
    if (!trimmedSlot) continue;
    var dedupKey = normalizeSlotName(trimmedSlot) || trimmedSlot;
    if (seenSlotKeys[dedupKey]) continue;
    seenSlotKeys[dedupKey] = true;
    dedupSlots.push(trimmedSlot);
  }

  if (dedupSlots.length === 0) {
    return {
      status: "error",
      message: "請假失敗：請至少選擇一個要請假的日期與時段！"
    };
  }

  var clientNowMs = formData && formData.clientTime ? new Date(formData.clientTime).getTime() : new Date().getTime();
  if (isNaN(clientNowMs)) clientNowMs = new Date().getTime();

  var preferPrev = (formData && formData.season === "previous");
  var transMap = getDynamicCourseTranslationMap_(ss);

  var parsedCurList = dedupSlots.map(function(sl) {
    return {
      slotStr: sl,
      info: parseSlotDateInfo_(sl, config.startDate, config.endDate)
    };
  });
  var hasAnyCurInRange = parsedCurList.some(function(item) { return item.info.valid && item.info.inRange; });

  // ★ 效能分流鐵律：只要請假時間落於本季起訖日內（且非明確指定上一季課程），絕不開啟或呼叫「上一季資料夾」
  if (!preferPrev && hasAnyCurInRange) {
    var sheet = getSystemSheet_(ss, "Leaves");
    if (!sheet) {
      sheet = ss.insertSheet("Leaves");
      sheet.appendRow(["提交時間", "學生姓名", "信箱", "請假日期時段", "請假課程", "請假原因", "審核狀態"]);
    }

    var existingCurSet = buildActiveLeaveSlotSet_(sheet, formData.name, formData.courseName, transMap);
    var limitHours = getLeaveRuleHours(ss);

    var curRowsToAppend = [];
    var curAppendedItems = [];
    var curApprovedCount = 0;
    var curPendingCount = 0;
    var curSkippedPast = 0;
    var curSkippedDup = 0;
    var curSkippedOut = 0;

    for (var ci = 0; ci < parsedCurList.length; ci++) {
      var curSlotStr = parsedCurList[ci].slotStr;
      var curInfo = parsedCurList[ci].info;
      if (!curInfo.valid || !curInfo.inRange) {
        curSkippedOut++;
        continue;
      }
      if (curInfo.classStartMs < clientNowMs) {
        curSkippedPast++;
        continue;
      }
      var curKey = normalizeSlotName(curSlotStr) || curSlotStr;
      if (existingCurSet[curKey] || existingCurSet[curSlotStr]) {
        curSkippedDup++;
        continue;
      }

      var diffHours = (curInfo.classStartMs - clientNowMs) / (1000 * 60 * 60);
      var status = (diffHours >= limitHours) ? "已核准" : "待審核";
      if (status === "已核准") curApprovedCount++;
      else curPendingCount++;

      existingCurSet[curKey] = true;
      existingCurSet[curSlotStr] = true;

      curRowsToAppend.push([
        sanitizeSheetCellText_(leaveTime),
        sanitizeSheetCellText_(formData.name),
        sanitizeSheetCellText_(formData.email),
        sanitizeSheetCellText_(curSlotStr),
        sanitizeSheetCellText_(formData.courseName),
        sanitizeSheetCellText_(formData.reason),
        status
      ]);
      curAppendedItems.push({ slotStr: curSlotStr, status: status });
    }

    if (curRowsToAppend.length === 0) {
      if (curSkippedPast > 0 && curSkippedDup === 0 && curSkippedOut === 0) {
        return {
          status: "error",
          message: "請假失敗：所選課程皆已過上課時間，無法補請假！"
        };
      }
      if (curSkippedDup > 0 && curSkippedPast === 0 && curSkippedOut === 0) {
        return {
          status: "error",
          message: "請假失敗：所選時段皆已有待審核或已核准的請假紀錄！"
        };
      }
      return {
        status: "error",
        message: "請假失敗：沒有可送出的有效請假時段。"
      };
    }

    var curStartRow = sheet.getLastRow() + 1;
    sheet.getRange(curStartRow, 1, curRowsToAppend.length, 7).setValues(curRowsToAppend);
    syncWeeklyStatus(curApprovedCount > 0);

    var curNotified = sendTeacherLeaveNotificationEmail_(ss, {
      season: "current",
      status: (curApprovedCount > 0 && curPendingCount === 0) ? "已核准" : "待審核",
      slotsList: curAppendedItems,
      studentName: formData.name,
      studentEmail: formData.email,
      slotStr: curAppendedItems[0].slotStr,
      courseName: formData.courseName,
      reason: formData.reason,
      submitTime: leaveTime,
      limitHours: limitHours
    });

    return {
      status: "success",
      count: curAppendedItems.length,
      approvedCount: curApprovedCount,
      pendingCount: curPendingCount,
      skippedPastCount: curSkippedPast,
      skippedDupCount: curSkippedDup,
      autoApproved: (curApprovedCount > 0 && curPendingCount === 0),
      season: "current",
      teacherNotified: curNotified
    };
  }

  // 非本季範圍時段或明確指定上一季課程 -> 檢查是否屬於目前仍連結之上一季區間
  var prevMeta = getPrevSeasonMeta_(ss);
  if (!prevMeta.spreadsheetId) {
    var discoveredSubmitPrev = discoverPrevSeasonFromFolder_(ss);
    if (discoveredSubmitPrev && discoveredSubmitPrev.spreadsheetId) {
      prevMeta = discoveredSubmitPrev;
    }
  }
  if (prevMeta.spreadsheetId && (!prevMeta.startDate || !prevMeta.endDate)) {
    try {
      var prevMetaSsFallback = SpreadsheetApp.openById(prevMeta.spreadsheetId);
      var prevMetaCfgFallback = getYearAndMonth(prevMetaSsFallback);
      if (prevMetaCfgFallback && prevMetaCfgFallback.startDate && prevMetaCfgFallback.endDate) {
        prevMeta.startDate = prevMetaCfgFallback.startDate;
        prevMeta.endDate = prevMetaCfgFallback.endDate;
        prevMeta.startDateStr = formatDateToYMD_(prevMetaCfgFallback.startDate);
        prevMeta.endDateStr = formatDateToYMD_(prevMetaCfgFallback.endDate);
      }
    } catch (ePrevMeta) {}
  }
  if (prevMeta.spreadsheetId) {
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var prevSs = SpreadsheetApp.openById(prevMeta.spreadsheetId);
      var pmSubmitHeaderMap = {};
      var pmSheetSubmit = getSystemSheet_(prevSs, "MasterTimetable");
      if (pmSheetSubmit && pmSheetSubmit.getLastColumn() > 1) {
        var pmSubmitHeaders = pmSheetSubmit.getRange(1, 2, 1, pmSheetSubmit.getLastColumn() - 1).getDisplayValues()[0];
        for (var hi = 0; hi < pmSubmitHeaders.length; hi++) {
          var normH = normalizeSlotName(pmSubmitHeaders[hi]);
          if (normH) pmSubmitHeaderMap[normH] = true;
        }
      }

      var prevLeaveSheet = getSystemSheet_(prevSs, "Leaves");
      if (!prevLeaveSheet) {
        prevLeaveSheet = prevSs.insertSheet("Leaves");
        prevLeaveSheet.appendRow(["提交時間", "學生姓名", "信箱", "請假日期時段", "請假課程", "請假原因", "審核狀態"]);
      }

      var prevTransMap = getDynamicCourseTranslationMap_(prevSs);
      var existingPrevSet = buildActiveLeaveSlotSet_(prevLeaveSheet, formData.name, formData.courseName, prevTransMap);
      var prevLimitHours = getLeaveRuleHours(prevSs);

      var prevRowsToAppend = [];
      var prevAppendedItems = [];
      var prevApprovedCount = 0;
      var prevPendingCount = 0;
      var prevSkippedDup = 0;
      var prevSkippedOut = 0;

      for (var pi = 0; pi < dedupSlots.length; pi++) {
        var pSlotStr = dedupSlots[pi];
        var prevInfo = (prevMeta.startDate && prevMeta.endDate)
          ? parseSlotDateInfo_(pSlotStr, prevMeta.startDate, prevMeta.endDate)
          : { valid: false, inRange: false, classStartMs: 0 };

        var inPrevHeaderFallback = false;
        if (!prevInfo.inRange) {
          var slotDayPart = normalizeSlotName(pSlotStr.replace(/\s+\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2}.*$/, "").trim());
          inPrevHeaderFallback = !!pmSubmitHeaderMap[slotDayPart];
        }

        if (!((prevInfo.valid && prevInfo.inRange) || inPrevHeaderFallback || preferPrev)) {
          prevSkippedOut++;
          continue;
        }

        var prevKey = normalizeSlotName(pSlotStr) || pSlotStr;
        if (existingPrevSet[prevKey] || existingPrevSet[pSlotStr]) {
          prevSkippedDup++;
          continue;
        }

        var prevDiffHours = prevInfo.valid ? ((prevInfo.classStartMs - clientNowMs) / (1000 * 60 * 60)) : -1;
        var prevStatus = (prevInfo.valid && prevInfo.classStartMs >= clientNowMs && prevDiffHours >= prevLimitHours) ? "已核准" : "待審核";
        if (prevStatus === "已核准") prevApprovedCount++;
        else prevPendingCount++;

        existingPrevSet[prevKey] = true;
        existingPrevSet[pSlotStr] = true;

        prevRowsToAppend.push([
          sanitizeSheetCellText_(leaveTime),
          sanitizeSheetCellText_(formData.name),
          sanitizeSheetCellText_(formData.email),
          sanitizeSheetCellText_(pSlotStr),
          sanitizeSheetCellText_(formData.courseName),
          sanitizeSheetCellText_(formData.reason),
          prevStatus
        ]);
        prevAppendedItems.push({ slotStr: pSlotStr, status: prevStatus });
      }

      if (prevRowsToAppend.length > 0) {
        var prevStartRow = prevLeaveSheet.getLastRow() + 1;
        prevLeaveSheet.getRange(prevStartRow, 1, prevRowsToAppend.length, 7).setValues(prevRowsToAppend);
        SpreadsheetApp.flush();

        if (prevApprovedCount > 0) {
          syncWeeklyStatusCore_(false, prevSs);
          syncPrevSeasonBalancesToCurrent_(ss, prevSs, normalizeRegistrationName(formData.name));
          calculateStudentBilling(ss);
        }

        var prevNotified = sendTeacherLeaveNotificationEmail_(ss, {
          season: "previous",
          status: (prevApprovedCount > 0 && prevPendingCount === 0) ? "已核准" : "待審核",
          slotsList: prevAppendedItems,
          studentName: formData.name,
          studentEmail: formData.email,
          slotStr: prevAppendedItems[0].slotStr,
          courseName: formData.courseName,
          reason: formData.reason,
          submitTime: leaveTime,
          limitHours: prevLimitHours
        });

        return {
          status: "success",
          count: prevAppendedItems.length,
          approvedCount: prevApprovedCount,
          pendingCount: prevPendingCount,
          skippedPastCount: 0,
          skippedDupCount: prevSkippedDup,
          autoApproved: (prevApprovedCount > 0 && prevPendingCount === 0),
          season: "previous",
          teacherNotified: prevNotified
        };
      }

      if (prevSkippedDup > 0 && prevSkippedOut === 0) {
        return {
          status: "error",
          message: "請假失敗：所選上一季時段皆已有待審核或已核准的請假紀錄！"
        };
      }
    } catch (prevErr) {
      return {
        status: "error",
        message: "上一季請假同步失敗：" + (prevErr && prevErr.message ? prevErr.message : String(prevErr))
      };
    } finally {
      lock.releaseLock();
    }
  }

  return {
    status: "error",
    message: "請假失敗：此上課日期超出本季 (" + formatDateToYMD_(config.startDate) + "~" + formatDateToYMD_(config.endDate) + ")" +
      (prevMeta.spreadsheetId ? " 及上一季 (" + prevMeta.startDateStr + "~" + prevMeta.endDateStr + ")" : "") +
      " 有效請假區間！"
  };
}

function submitReportFromWeb(formData) {
  var sheet = ensureReportsSheet();
  var reportTime = formData && formData.clientTime ? sanitizeSheetCellText_(formData.clientTime) : new Date();
  var sName = sanitizeSheetCellText_(formData && formData.name ? formData.name : "");
  var sEmail = sanitizeSheetCellText_(formData && formData.email ? formData.email : "");
  var category = sanitizeSheetCellText_(formData && formData.category ? formData.category : "其他");
  var detail = sanitizeSheetCellText_(formData && formData.detail ? formData.detail : "");

  sheet.appendRow([reportTime, sName, sEmail, category, detail, "", "待處理"]);
  return { status: "success" };
}

function updateReportReplyFromAdmin(pwd, payload) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var sheet = ensureReportsSheet();
  var rowIndex = payload.rowIndex;
  var replyText = payload.replyText ? String(payload.replyText).trim() : "";
  var sendEmail = payload.sendEmail === true;

  if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) {
    return { success: false, message: "無效的列數。" };
  }

  var rowData = sheet.getRange(rowIndex, 1, 1, Math.max(sheet.getLastColumn(), 7)).getValues()[0];
  var studentName = rowData[1] ? String(rowData[1]).trim() : "";
  var studentEmail = rowData[2] ? String(rowData[2]).trim().toLowerCase() : "";
  var category = rowData[3] ? String(rowData[3]).trim() : "其他";
  var questionDetail = rowData[4] ? String(rowData[4]).trim() : "";

  var finalStatus = "已回覆";
  var emailSentSuccess = false;

  if (sendEmail) {
    if (!studentEmail || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/i.test(studentEmail)) {
      return { success: false, message: "該學生未填寫有效 Email，無法寄送通知信！" };
    }

    var sheets = ensureRegistrationSheets();
    var studentRecord = findRegistrationByName(sheets.approved, studentName);
    var userLang = (studentRecord && studentRecord.emailLang ? studentRecord.emailLang : "中英文").toLowerCase().trim();

    var subject = "";
    var body = "";

    if (userLang === "英文" || userLang === "en") {
      subject = "Reply to your problem report - " + studentName;
      body =
        "Dear " + studentName + ",\n\n" +
        "Thank you for reaching out. The teacher has reviewed and replied to your report.\n\n" +
        "========================================\n" +
        "【 Report Details & Reply 】\n" +
        "========================================\n\n" +
        "● Category: " + category + "\n" +
        "● Your Message:\n" + questionDetail + "\n\n" +
        "----------------------------------------\n" +
        "【 Teacher's Response 】\n\n" +
        (replyText || "(No text content)") + "\n\n" +
        "========================================\n\n" +
        "※ This is an automated notification email sent by the system.";
    } else if (userLang === "中文" || userLang === "zh") {
      subject = "問題回報處理回覆通知 - " + studentName;
      body =
        "親愛的 " + studentName + " 同學，\n\n" +
        "感謝您的聯繫，老師已親自查閱並回覆您提交的問題回報。\n\n" +
        "========================================\n" +
        "【 問題回報與處理結果 】\n" +
        "========================================\n\n" +
        "● 問題類別: " + category + "\n" +
        "● 您的提問描述:\n" + questionDetail + "\n\n" +
        "----------------------------------------\n" +
        "【 老師回覆內容 】\n\n" +
        (replyText || "(無文字備註)") + "\n\n" +
        "========================================\n\n" +
        "※ 此信件由系統自動寄發通知。";
    } else {
      subject = "Reply to your problem report / 問題回報處理回覆通知 - " + studentName;
      body =
        "Dear Student / 親愛的同學,\n\n" +
        "Thank you for reaching out. The teacher has reviewed and replied to your report.\n\n" +
        "========================================\n" +
        "【 Report Details & Reply / 問題回報與處理結果 】\n" +
        "========================================\n\n" +
        "● Category / 問題類別: " + category + "\n" +
        "● Your Message / 您的提問描述:\n" + questionDetail + "\n\n" +
        "----------------------------------------\n" +
        "【 Teacher's Response / 老師回覆內容 】\n\n" +
        (replyText || "(No text content / 無文字備註)") + "\n\n" +
        "========================================\n\n" +
        "※ This is an automated notification email sent by the system.\n" +
        "※ 此信件由系統自動寄發通知。";
    }

    try {
      sendMailFromTeacher_(studentEmail, subject, body);
      emailSentSuccess = true;
      finalStatus = "已回覆 (已寄信通知)";
    } catch(err) {
      return { success: false, message: "回覆已寫入，但寄信失敗: " + err.toString() };
    }
  }

  sheet.getRange(rowIndex, 6).setValue(replyText);
  sheet.getRange(rowIndex, 7).setValue(finalStatus);

  return {
    success: true,
    emailSent: emailSentSuccess,
    status: finalStatus
  };
}

function clearWeeklySignups() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert('⚠️ 警告', '您確定要清空所有的學生報名資料嗎？', ui.ButtonSet.YES_NO);
  if (response == ui.Button.YES) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = getSystemSheet_(ss, "Signups");
    if (sheet && sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
    }
    syncWeeklyStatus(true);
    ui.alert('✅ 選課紀錄已完全重置！');
  }
}

function getStudentHistoricalHabitSlots(studentName) {
  studentName = studentName ? studentName.toString().trim() : "";
  if (!studentName) return { success: false, message: "缺少學生姓名" };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = getYearAndMonth();
  var startDate = config.startDate;

  var msPerDay = 24 * 60 * 60 * 1000;
  var w1Start = new Date(startDate.getTime() - 7 * msPerDay);
  var w2Start = new Date(startDate.getTime() - 14 * msPerDay);
  var w3Start = new Date(startDate.getTime() - 21 * msPerDay);

  var weekdayMap = { "週一": 1, "星期一": 1, "Mon": 1, "週二": 2, "星期二": 2, "Tue": 2, "週三": 3, "星期三": 3, "Wed": 3, "週四": 4, "星期四": 4, "Thu": 4, "週五": 5, "星期五": 5, "Fri": 5, "週六": 6, "星期六": 6, "Sat": 6, "週日": 7, "星期日": 7, "Sun": 7 };
  var slotWeekHits = {};

  var signupSheet = getSystemSheet_(ss, "Signups");
  if (signupSheet && signupSheet.getLastRow() > 1) {
    var data = signupSheet.getDataRange().getValues();
    var targetKey = normalizeRegistrationName(studentName);

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (normalizeRegistrationName(row[1]) !== targetKey) continue;

      var rowTime = row[0] instanceof Date ? row[0] : new Date(row[0]);
      var rowYear = (rowTime instanceof Date && !isNaN(rowTime.getTime())) ? rowTime.getFullYear() : startDate.getFullYear();
      var slotsStr = row[4] ? row[4].toString().trim() : "";
      if (!slotsStr) continue;

      slotsStr.split("|").map(function(s) { return s.trim(); }).filter(Boolean).forEach(function(slot) {
        var dateMatch = slot.match(/\((\d{1,2})\/(\d{1,2})\)/);
        var timeMatch = slot.match(/(\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2})/);
        if (!dateMatch || !timeMatch) return;

        var m = parseInt(dateMatch[1], 10);
        var d = parseInt(dateMatch[2], 10);
        var timeSlot = timeMatch[1].trim();

        var colIndex = -1;
        for (var wk in weekdayMap) {
          if (slot.indexOf(wk) !== -1) { colIndex = weekdayMap[wk]; break; }
        }
        if (colIndex === -1) return;

        var classYear = rowYear;
        if (startDate.getMonth() === 0 && m === 12) classYear = startDate.getFullYear() - 1;
        var classDate = new Date(classYear, m - 1, d, 0, 0, 0);

        var key = colIndex + "__" + timeSlot;
        if (!slotWeekHits[key]) slotWeekHits[key] = { w1: false, w2: false, w3: false };

        if (classDate >= w1Start && classDate < startDate) slotWeekHits[key].w1 = true;
        else if (classDate >= w2Start && classDate < w1Start) slotWeekHits[key].w2 = true;
        else if (classDate >= w3Start && classDate < w2Start) slotWeekHits[key].w3 = true;
      });
    }
  }

  var qualifiedSlots = [];
  for (var k in slotWeekHits) {
    var hit = slotWeekHits[k];
    var hitCount = (hit.w1 ? 1 : 0) + (hit.w2 ? 1 : 0) + (hit.w3 ? 1 : 0);
    if (hitCount >= 2) {
      var parts = k.split("__");
      qualifiedSlots.push({ colIndex: parseInt(parts[0], 10), timeSlot: parts[1], weeksCount: hitCount });
    }
  }

  return rpcSafe_({ success: true, studentName: studentName, slots: qualifiedSlots });
}

// ==========================================
// 老師管理控制台資料提供
// ==========================================
function loadAdminPrevSeasonPayload_(ss, prevMetaOverride) {
  var prevMetaAdmin = prevMetaOverride || getPrevSeasonMeta_(ss);
  if (!prevMetaAdmin.spreadsheetId) {
    var discoveredAdminPrev = discoverPrevSeasonFromFolder_(ss);
    if (discoveredAdminPrev && discoveredAdminPrev.spreadsheetId) {
      prevMetaAdmin = discoveredAdminPrev;
    }
  }
  var prevSeasonInfo = {
    linked: !!prevMetaAdmin.spreadsheetId,
    deferred: false,
    spreadsheetId: prevMetaAdmin.spreadsheetId || "",
    url: "",
    name: "",
    startDateStr: prevMetaAdmin.startDateStr || "",
    endDateStr: prevMetaAdmin.endDateStr || "",
    leaveCount: 0,
    pendingLeaveCount: 0,
    error: ""
  };
  var prevLeaves = [];

  if (prevMetaAdmin.spreadsheetId) {
    try {
      var prevAdminSs = SpreadsheetApp.openById(prevMetaAdmin.spreadsheetId);
      prevSeasonInfo.url = prevAdminSs.getUrl();
      prevSeasonInfo.name = prevAdminSs.getName();
      if (!prevSeasonInfo.startDateStr || !prevSeasonInfo.endDateStr) {
        var prevAdminCfg = getYearAndMonth(prevAdminSs);
        if (prevAdminCfg) {
          if (!prevSeasonInfo.startDateStr && prevAdminCfg.startDate) prevSeasonInfo.startDateStr = formatDateToYMD_(prevAdminCfg.startDate);
          if (!prevSeasonInfo.endDateStr && prevAdminCfg.endDate) prevSeasonInfo.endDateStr = formatDateToYMD_(prevAdminCfg.endDate);
        }
      }
      var prevAdminLeaves = getSystemSheet_(prevAdminSs, "Leaves");
      if (prevAdminLeaves && prevAdminLeaves.getLastRow() > 1) {
        var plDataAdmin = prevAdminLeaves.getDataRange().getValues();
        for (var pj = 1; pj < plDataAdmin.length; pj++) {
          var plt = plDataAdmin[pj][0] instanceof Date
            ? Utilities.formatDate(plDataAdmin[pj][0], prevAdminSs.getSpreadsheetTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm")
            : String(plDataAdmin[pj][0]);
          var plStatus = plDataAdmin[pj][6] ? plDataAdmin[pj][6].toString().trim() : "待審核";
          prevSeasonInfo.leaveCount++;
          if (plStatus !== "已核准" && plStatus !== "已拒絕") prevSeasonInfo.pendingLeaveCount++;
          prevLeaves.push({
            rowIndex: pj + 1,
            time: plt,
            name: plDataAdmin[pj][1] ? plDataAdmin[pj][1].toString().trim() : "",
            email: plDataAdmin[pj][2] ? plDataAdmin[pj][2].toString().trim() : "",
            dateTimeSlot: plDataAdmin[pj][3] ? plDataAdmin[pj][3].toString().trim() : "",
            courseName: plDataAdmin[pj][4] ? plDataAdmin[pj][4].toString().trim() : "",
            reason: plDataAdmin[pj][5] ? plDataAdmin[pj][5].toString().trim() : "",
            status: plStatus,
            season: "previous"
          });
        }
      }
    } catch (prevAdminErr) {
      prevSeasonInfo.error = prevAdminErr && prevAdminErr.message ? prevAdminErr.message : String(prevAdminErr);
    }
  }

  return {
    prevSeasonInfo: prevSeasonInfo,
    prevLeaves: prevLeaves
  };
}

function getPrevSeasonAdminData(pwd) {
  try {
    var auth = verifyAdminAuth_(pwd);
    if (!auth.success) return { success: false, message: auth.message };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var payload = loadAdminPrevSeasonPayload_(ss, null);
    return rpcSafe_({
      success: true,
      prevSeasonInfo: payload.prevSeasonInfo,
      prevLeaves: payload.prevLeaves
    }, ss.getSpreadsheetTimeZone() || "Asia/Taipei");
  } catch (err) {
    return {
      success: false,
      message: "上一季後台資料讀取異常: " + (err && err.message ? err.message : String(err))
    };
  }
}

function getTeacherAdminData(pwd, includePrev) {
  try {
    var auth = verifyAdminAuth_(pwd);
    if (!auth.success) return { success: false, message: auth.message };

    var shouldLoadPrev = (includePrev === true);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureMasterTimetableAndPricingSheets_();
    ensureRegistrationSheets();
    ensurePaymentRecordsSheet();
    ensureReportsSheet();
    ensureGmailInboxSheet_(ss);

    var pendingSheet = getSystemSheet_(ss, "Pending Review");
    var pendingList = [];
    if (pendingSheet && pendingSheet.getLastRow() > 1) {
      var pData = pendingSheet.getDataRange().getValues();
      for (var i = 1; i < pData.length; i++) {
        var t = pData[i][0] instanceof Date ? Utilities.formatDate(pData[i][0], Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm") : String(pData[i][0]);
        pendingList.push({
          rowIndex: i + 1,
          time: t,
          name: pData[i][1] ? pData[i][1].toString().trim() : "",
          email: pData[i][2] ? pData[i][2].toString().trim() : ""
        });
      }
    }

    var approvedSheet = getSystemSheet_(ss, "Registration Successful");
    var approvedList = [];
    if (approvedSheet && approvedSheet.getLastRow() > 1) {
      var aData = approvedSheet.getDataRange().getValues();
      for (var ai = 1; ai < aData.length; ai++) {
        var sName = aData[ai][0] ? aData[ai][0].toString().trim() : "";
        var sEmail = aData[ai][1] ? aData[ai][1].toString().trim() : "";
        var sAllowed = aData[ai][7] ? aData[ai][7].toString().trim() : "";
        var sEmailLang = aData[ai][8] ? aData[ai][8].toString().trim() : "中英文";
        var sHabitNote = aData[ai][9] ? aData[ai][9].toString().trim() : "";
        var sHabitSlots = aData[ai][10] ? aData[ai][10].toString().trim() : "";
        if (sName) {
          approvedList.push({
            rowIndex: ai + 1,
            name: sName,
            email: sEmail,
            allowedCourses: sAllowed,
            emailLang: sEmailLang,
            habitNote: sHabitNote,
            habitSlots: sHabitSlots
          });
        }
      }
    }

    var leavesSheet = getSystemSheet_(ss, "Leaves");
    var leavesList = [];
    if (leavesSheet && leavesSheet.getLastRow() > 1) {
      var lData = leavesSheet.getDataRange().getValues();
      for (var j = 1; j < lData.length; j++) {
        var lt = lData[j][0] instanceof Date ? Utilities.formatDate(lData[j][0], Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm") : String(lData[j][0]);
        leavesList.push({
          rowIndex: j + 1,
          time: lt,
          name: lData[j][1] ? lData[j][1].toString().trim() : "",
          email: lData[j][2] ? lData[j][2].toString().trim() : "",
          dateTimeSlot: lData[j][3] ? lData[j][3].toString().trim() : "",
          courseName: lData[j][4] ? lData[j][4].toString().trim() : "",
          reason: lData[j][5] ? lData[j][5].toString().trim() : "",
          status: lData[j][6] ? lData[j][6].toString().trim() : "待審核",
          season: "current"
        });
      }
    }

    var prevMetaAdmin = getPrevSeasonMeta_(ss);
    var prevSeasonInfo = {
      linked: !!prevMetaAdmin.spreadsheetId,
      deferred: !!prevMetaAdmin.spreadsheetId,
      spreadsheetId: prevMetaAdmin.spreadsheetId || "",
      url: "",
      name: "",
      startDateStr: prevMetaAdmin.startDateStr || "",
      endDateStr: prevMetaAdmin.endDateStr || "",
      leaveCount: 0,
      pendingLeaveCount: 0,
      error: ""
    };
    var adminPrevLoadedFlag = false;
    if (shouldLoadPrev) {
      var prevAdminPayload = loadAdminPrevSeasonPayload_(ss, prevMetaAdmin);
      prevSeasonInfo = prevAdminPayload.prevSeasonInfo;
      (prevAdminPayload.prevLeaves || []).forEach(function(pl) {
        leavesList.push(pl);
      });
      adminPrevLoadedFlag = true;
    }

    var paySheet = getSystemSheet_(ss, "PaymentRecords");
    var paymentsList = [];
    if (paySheet && paySheet.getLastRow() > 1) {
      var payDisplayData = paySheet.getDataRange().getDisplayValues();
      var payRawData = paySheet.getDataRange().getValues();
      for (var k = 1; k < payDisplayData.length; k++) {
        paymentsList.push({
          rowIndex: k + 1,
          time: payDisplayData[k][0] || "",
          name: payDisplayData[k][1] ? payDisplayData[k][1].toString().trim() : "",
          note: payDisplayData[k][2] ? payDisplayData[k][2].toString().trim() : "",
          verifiedAmount: parseFloat(payRawData[k][3]) || 0
        });
      }
    }

    var billingSheet = getSystemSheet_(ss, "StudentBilling");
    var billingList = [];
    if (billingSheet && billingSheet.getLastRow() > 1) {
      var bData = billingSheet.getDataRange().getValues();
      for (var b = 1; b < bData.length; b++) {
        billingList.push({
          name: bData[b][0] ? bData[b][0].toString().trim() : "",
          email: bData[b][1] ? bData[b][1].toString().trim() : "",
          details: bData[b][2] ? bData[b][2].toString().trim() : "",
          totalHours: bData[b][3],
          totalPrice: bData[b][4]
        });
      }
    }

    var reportsSheet = getSystemSheet_(ss, "Reports");
    var reportsList = [];
    if (reportsSheet && reportsSheet.getLastRow() > 1) {
      var repData = reportsSheet.getDataRange().getValues();
      for (var rpi = 1; rpi < repData.length; rpi++) {
        var rTime = repData[rpi][0] instanceof Date ? Utilities.formatDate(repData[rpi][0], Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm") : String(repData[rpi][0]);
        reportsList.push({
          rowIndex: rpi + 1,
          time: rTime,
          name: repData[rpi][1] ? repData[rpi][1].toString().trim() : "",
          email: repData[rpi][2] ? repData[rpi][2].toString().trim() : "",
          category: repData[rpi][3] ? repData[rpi][3].toString().trim() : "",
          detail: repData[rpi][4] ? repData[rpi][4].toString().trim() : "",
          reply: repData[rpi][5] ? repData[rpi][5].toString().trim() : "",
          status: repData[rpi][6] ? repData[rpi][6].toString().trim() : "待處理"
        });
      }
    }

    var signupSheet = getSystemSheet_(ss, "Signups");
    var signupsList = [];
    var yearConfig = getYearAndMonth();
    
    var startLimit = yearConfig.startDate ? new Date(yearConfig.startDate.getFullYear(), yearConfig.startDate.getMonth(), yearConfig.startDate.getDate(), 0, 0, 0) : null;
    var endLimit = yearConfig.endDate ? new Date(yearConfig.endDate.getFullYear(), yearConfig.endDate.getMonth(), yearConfig.endDate.getDate(), 23, 59, 59) : null;

    if (signupSheet && signupSheet.getLastRow() > 1 && startLimit && endLimit) {
      var sData = signupSheet.getDataRange().getValues();

      for (var sIdx = 1; sIdx < sData.length; sIdx++) {
        var row = sData[sIdx];
        var rawTime = row[0];
        var sName = row[1] ? row[1].toString().trim() : "";
        var sEmail = row[2] ? row[2].toString().trim() : "";
        var cType = row[3] ? row[3].toString().trim() : "";
        var slotsStr = row[4] ? row[4].toString().trim() : "";

        if (!sName || !cType || !slotsStr) continue;

        var slots = slotsStr.split("|").map(function(s) { return s.trim(); }).filter(Boolean);
        var matchedSlotsInSemester = [];

        for (var sk = 0; sk < slots.length; sk++) {
          var slotItem = slots[sk];
          var dateMatch = slotItem.match(/\((\d{1,2})\/(\d{1,2})\)/);
          if (dateMatch) {
            var m = parseInt(dateMatch[1], 10);
            var d = parseInt(dateMatch[2], 10);

            var targetYear = yearConfig.year;
            if (yearConfig.startDate && yearConfig.endDate) {
              var startY = yearConfig.startDate.getFullYear();
              var startM = yearConfig.startDate.getMonth() + 1;
              var endY = yearConfig.endDate.getFullYear();
              if (endY > startY && m < startM) {
                targetYear = endY;
              } else {
                targetYear = startY;
              }
            }

            var slotDate = new Date(targetYear, m - 1, d, 0, 0, 0);

            if (slotDate >= startLimit && slotDate <= endLimit) {
              matchedSlotsInSemester.push(slotItem);
            }
          }
        }

        if (matchedSlotsInSemester.length > 0) {
          var timeStr = (rawTime instanceof Date && !isNaN(rawTime.getTime()))
            ? Utilities.formatDate(rawTime, Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd HH:mm")
            : String(rawTime || "");

          signupsList.push({
            rowIndex: sIdx + 1,
            time: timeStr,
            name: sName,
            email: sEmail,
            courseType: cType,
            slots: matchedSlotsInSemester.join(" | ")
          });
        }
      }
    }

    var configSheet = getSystemSheet_(ss, "Config");
    var configObj = {};
    if (configSheet) {
      ensureConfigRows_(configSheet);
      var lastCol = Math.max(configSheet.getLastColumn(), 2);
      configObj.startDate = configSheet.getRange("B1").getDisplayValue();
      configObj.endDate = configSheet.getRange("B2").getDisplayValue();
      configObj.leaveHours = configSheet.getRange("B3").getValue();
      configObj.selectionHours = configSheet.getRange("B4").getValue();
      configObj.consecutiveCourses = configSheet.getRange(5, 2, 1, lastCol - 1).getDisplayValues()[0];
      configObj.consecutiveRates = configSheet.getRange(6, 2, 1, lastCol - 1).getValues()[0];
      configObj.buyFreeCourses = configSheet.getRange(7, 2, 1, lastCol - 1).getDisplayValues()[0];
      configObj.buyFreeCounts = configSheet.getRange(8, 2, 1, lastCol - 1).getValues()[0];
      configObj.capacityCourses = configSheet.getRange(9, 2, 1, lastCol - 1).getDisplayValues()[0];
      configObj.capacityCounts = configSheet.getRange(10, 2, 1, lastCol - 1).getValues()[0];
      var rawLeaveNotifyCfg = configSheet.getRange("B11").getValue();
      configObj.leaveNotifyTeacherEmail = (rawLeaveNotifyCfg === true || String(rawLeaveNotifyCfg).trim().toLowerCase() === "true");
      configObj.teacherGmail = configSheet.getRange("B12").getValue();
      configObj.calendarSync = configSheet.getRange("B13").getValue() === true || String(configSheet.getRange("B13").getValue()).toLowerCase() === "true";
      configObj.pageTitle = configSheet.getRange("B14").getValue();
      configObj.autoClearDays = configSheet.getRange("B15").getValue();
      configObj.autoBackupDays = configSheet.getRange("B16").getValue();
      configObj.stopDate = configSheet.getRange("B17").getDisplayValue();
      configObj.adminPassword = "";
      configObj.hasAdminPassword = true;
      configObj.marquee = configSheet.getRange("B20").getValue();
      var rawGeminiKey = String(configSheet.getRange("B21").getValue() || "").trim();
      configObj.geminiApiKey = "";
      configObj.hasGeminiApiKey = !!rawGeminiKey;
      configObj.geminiApiKeyMasked = rawGeminiKey
        ? (rawGeminiKey.length > 10 ? (rawGeminiKey.slice(0, 6) + "****" + rawGeminiKey.slice(-4)) : "********")
        : "";
      configObj.calendarTimezone = configSheet.getRange("B22").getValue() || ss.getSpreadsheetTimeZone() || "Asia/Taipei";
      configObj.usageNote = configSheet.getRange("B23").getValue() || DEFAULT_USAGE_NOTE;
      configObj.discountNote = configSheet.getRange("B24").getValue() || DEFAULT_DISCOUNT_NOTE;
      configObj.weeklyBatchNote = configSheet.getRange("B25").getValue() || DEFAULT_WEEKLY_BATCH_NOTE;
      configObj.webAppUrl = configSheet.getRange("B26").getDisplayValue() || "";
      var rawRemCfg = configSheet.getRange("B27").getValue();
      configObj.reminderEmailEnabled = (rawRemCfg === true || String(rawRemCfg).trim().toLowerCase() === "true");
      var rawGmailHourlyCfg = configSheet.getRange("B31").getValue();
      configObj.gmailAiHourlyEnabled = (rawGmailHourlyCfg === true || String(rawGmailHourlyCfg).trim().toLowerCase() === "true");
      var rawGmailAutoCfg = configSheet.getRange("B32").getValue();
      configObj.gmailAiAutoApprove = (rawGmailAutoCfg === true || String(rawGmailAutoCfg).trim().toLowerCase() === "true");
      var rawCourseOpenedCfg = configSheet.getRange("B33").getValue();
      configObj.courseOpened = (rawCourseOpenedCfg === true || String(rawCourseOpenedCfg).trim().toLowerCase() === "true");
      var adminGmailCtx = getGmailExecutionContext_(ss);
      configObj.executingGmail = adminGmailCtx.execEmail;
      configObj.gmailMatchMode = adminGmailCtx.mode;
    }

    var masterSheet = getSystemSheet_(ss, "MasterTimetable");
    var masterData = { headers: [], timeSlots: [], matrix: [], timeSlotBackgrounds: [], timeSlotFontColors: [] };
    if (masterSheet && masterSheet.getLastRow() > 1 && masterSheet.getLastColumn() > 1) {
      var mRows = masterSheet.getLastRow();
      var mCols = masterSheet.getLastColumn();
      masterData.headers = masterSheet.getRange(1, 2, 1, mCols - 1).getDisplayValues()[0].map(function(h) { return String(h || "").trim(); });
      masterData.timeSlots = masterSheet.getRange(2, 1, mRows - 1, 1).getDisplayValues().map(function(r) { return String(r[0] || "").trim(); });
      masterData.timeSlotBackgrounds = masterSheet.getRange(2, 1, mRows - 1, 1).getBackgrounds().map(function(r) { return r[0]; });
      masterData.timeSlotFontColors = masterSheet.getRange(2, 1, mRows - 1, 1).getFontColors().map(function(r) { return r[0]; });
      masterData.matrix = masterSheet.getRange(2, 2, mRows - 1, mCols - 1).getValues();
    }

    var csSheet = getSystemSheet_(ss, "ClassStudents");
    var classStudentsData = { headers: [], timeSlots: [], matrix: [] };
    if (csSheet && csSheet.getLastRow() > 1 && csSheet.getLastColumn() > 1) {
      var csRows = csSheet.getLastRow();
      var csCols = csSheet.getLastColumn();
      classStudentsData.headers = csSheet.getRange(1, 2, 1, csCols - 1).getDisplayValues()[0].map(function(h) { return String(h || "").trim(); });
      classStudentsData.timeSlots = csSheet.getRange(2, 1, csRows - 1, 1).getDisplayValues().map(function(r) { return String(r[0] || "").trim(); });
      classStudentsData.matrix = csSheet.getRange(2, 2, csRows - 1, csCols - 1).getValues();
    }

    return rpcSafe_({
      success: true,
      spreadsheetUrl: ss.getUrl(),
      pending: pendingList,
      approvedStudents: approvedList,
      leaves: leavesList,
      payments: paymentsList,
      billings: billingList,
      reports: reportsList,
      gmailInbox: getGmailInboxList_(ss),
      signups: signupsList,
      config: configObj,
      prevSeasonInfo: prevSeasonInfo,
      prevSeasonLoaded: adminPrevLoadedFlag,
      pricing: getPricingDataForJson() || [],
      master: masterData,
      classStudents: classStudentsData
    }, configObj.calendarTimezone);
  } catch (err) {
    Logger.log("getTeacherAdminData 異常: " + (err && err.stack ? err.stack : String(err)));
    return {
      success: false,
      message: "後台資料讀取異常: " + (err && err.message ? err.message : String(err))
    };
  }
}

function approveStudentFromAdmin(pwd, studentName) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ensureRegistrationSheets();
  var pendingSheet = sheets.pending;
  var approvedSheet = sheets.approved;

  var pData = pendingSheet.getDataRange().getValues();
  var targetKey = normalizeRegistrationName(studentName);
  var targetRow = -1;
  var sEmail = "";
  var origName = studentName;

  for (var i = 1; i < pData.length; i++) {
    if (normalizeRegistrationName(pData[i][1]) === targetKey) {
      targetRow = i + 1;
      origName = pData[i][1];
      sEmail = pData[i][2] || "";
      break;
    }
  }

  if (targetRow === -1) return { success: false, message: "找不到該待審核學生。" };

  var exists = findRegistrationByName(approvedSheet, origName);
  if (!exists) {
    approvedSheet.appendRow([origName, sEmail, false, false, 24, 0, true, "", "中英文", "", ""]);
  }
  pendingSheet.deleteRow(targetRow);
  syncWeeklyStatus(false);
  return { success: true, name: origName };
}

function rejectStudentFromAdmin(pwd, studentName) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pendingSheet = getSystemSheet_(ss, "Pending Review");
  if (!pendingSheet) return { success: false, message: "找不到審核分頁。" };

  var pData = pendingSheet.getDataRange().getValues();
  var targetKey = normalizeRegistrationName(studentName);
  for (var i = 1; i < pData.length; i++) {
    if (normalizeRegistrationName(pData[i][1]) === targetKey) {
      pendingSheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, message: "找不到該學生。" };
}

function saveApprovedStudentSettingsFromAdmin(pwd, studentSettingsList) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ensureRegistrationSheets();
  var approvedSheet = sheets.approved;
  if (!approvedSheet || approvedSheet.getLastRow() < 2) return { success: false, message: "無學生資料。" };

  var aData = approvedSheet.getDataRange().getValues();
  var settingsMap = {};
  
  (studentSettingsList || []).forEach(function(item) {
    settingsMap[normalizeRegistrationName(item.name)] = {
      allowedCourses: item.allowedCourses || "",
      emailLang: item.emailLang || "中英文"
    };
  });

  for (var i = 1; i < aData.length; i++) {
    var key = normalizeRegistrationName(aData[i][0]);
    if (key in settingsMap) {
      approvedSheet.getRange(i + 1, 8).setValue(settingsMap[key].allowedCourses);
      approvedSheet.getRange(i + 1, 9).setValue(settingsMap[key].emailLang);
    }
  }

  return { success: true };
}

function updateLeaveStatusFromAdmin(pwd, rowIndex, status, season) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  if (season === "previous") {
    var prevMeta = getPrevSeasonMeta_(ss);
    if (!prevMeta.spreadsheetId) {
      return { success: false, message: "找不到上一季同步試算表設定。" };
    }
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var prevSs = SpreadsheetApp.openById(prevMeta.spreadsheetId);
      var prevLeavesSheet = getSystemSheet_(prevSs, "Leaves");
      if (!prevLeavesSheet || rowIndex < 2 || rowIndex > prevLeavesSheet.getLastRow()) {
        return { success: false, message: "找不到該上一季假單資料。" };
      }

      var studentNameVal = prevLeavesSheet.getRange(rowIndex, 2).getValue();
      prevLeavesSheet.getRange(rowIndex, 7).setValue(status);
      SpreadsheetApp.flush();

      syncWeeklyStatusCore_(false, prevSs);
      syncPrevSeasonBalancesToCurrent_(ss, prevSs, normalizeRegistrationName(studentNameVal));
      calculateStudentBilling(ss);

      return { success: true, status: status, season: "previous" };
    } catch (err) {
      return { success: false, message: "上一季假單更新失敗：" + (err && err.message ? err.message : String(err)) };
    } finally {
      lock.releaseLock();
    }
  }

  var leavesSheet = getSystemSheet_(ss, "Leaves");
  if (!leavesSheet || rowIndex < 2 || rowIndex > leavesSheet.getLastRow()) {
    return { success: false, message: "找不到該假單資料。" };
  }

  leavesSheet.getRange(rowIndex, 7).setValue(status);
  syncWeeklyStatus(true);
  return { success: true, status: status, season: "current" };
}

function updatePaymentRecordFromAdmin(pwd, payload) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var paySheet = ensurePaymentRecordsSheet();
    var rowIndex = payload.rowIndex;
    var verifiedAmount = parseFloat(payload.verifiedAmount) || 0;

    if (rowIndex && rowIndex >= 2 && rowIndex <= paySheet.getLastRow()) {
      paySheet.getRange(rowIndex, 4).setValue(verifiedAmount);
    } else if (payload.studentName) {
      paySheet.appendRow([new Date(), payload.studentName, payload.note || "教師手動核銷", verifiedAmount]);
    }

    syncWeeklyStatusCore_(false);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// P1: 網頁 PaymentRecords 一次填寫多筆與整批核銷 (單次重算)
// ==========================================
function batchUpdatePaymentRecordsFromAdmin(pwd, payload) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var paySheet = ensurePaymentRecordsSheet();
    var updates = (payload && Array.isArray(payload.updates)) ? payload.updates : [];
    var newRecords = (payload && Array.isArray(payload.newRecords)) ? payload.newRecords : [];

    var updatedCount = 0;
    var lastRow = paySheet.getLastRow();
    for (var u = 0; u < updates.length; u++) {
      var upd = updates[u];
      var rIdx = parseInt(upd.rowIndex, 10);
      var amt = parseFloat(upd.verifiedAmount);
      if (!isNaN(rIdx) && rIdx >= 2 && rIdx <= lastRow && !isNaN(amt)) {
        paySheet.getRange(rIdx, 4).setValue(amt);
        updatedCount++;
      }
    }

    var rowsToAppend = [];
    var nowDate = new Date();
    for (var n = 0; n < newRecords.length; n++) {
      var rec = newRecords[n];
      var sName = rec && rec.studentName ? String(rec.studentName).trim() : "";
      var recAmt = parseFloat(rec && rec.verifiedAmount);
      if (!sName || isNaN(recAmt)) continue;
      var recNote = (rec.note && String(rec.note).trim()) ? String(rec.note).trim() : "教師批次手動核銷";
      rowsToAppend.push([nowDate, sName, recNote, recAmt]);
    }

    if (rowsToAppend.length > 0) {
      var startAppendRow = paySheet.getLastRow() + 1;
      paySheet.getRange(startAppendRow, 1, rowsToAppend.length, 4).setValues(rowsToAppend);
    }

    if (updatedCount > 0 || rowsToAppend.length > 0) {
      syncWeeklyStatusCore_(false);
    }

    return {
      success: true,
      addedCount: rowsToAppend.length,
      updatedCount: updatedCount
    };
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// P1: 後台 CoursePricing 課程與價目管理儲存
// ==========================================
function saveCoursePricingFromAdmin(pwd, rows) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var pricingSheet = getOrCreateSystemSheet_(ss, "CoursePricing");

    var cleanRows = [];
    (rows || []).forEach(function(item) {
      var en = String(item.enName || "").trim();
      var zh = String(item.zhName || "").trim();
      var price = parseFloat(item.price);
      var visible = (item.visible === false || String(item.visible).toLowerCase() === "false") ? "false" : "true";
      if ((en || zh) && !isNaN(price) && price >= 0) {
        cleanRows.push([en || zh, zh || en, price, visible]);
      }
    });

    var headerRow = [["Course Name (EN)", "課程名稱 (ZH)", "Price ($/hr)", "Visible"]];
    var finalValues = headerRow.concat(cleanRows);

    pricingSheet.clearContents();
    pricingSheet.getRange(1, 1, finalValues.length, 4).setValues(finalValues);
    pricingSheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#ebf8ff");
    GLOBAL_TRANS_CACHE_ = null;
    syncWeeklyStatusCore_(false);

    return rpcSafe_({
      success: true,
      pricing: getPricingDataForJson() || [],
      courseTranslations: getDynamicCourseTranslationMap_()
    });
  } finally {
    lock.releaseLock();
  }
}

function saveConfigSettingsFromAdmin(pwd, configData) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) { getYearAndMonth(); configSheet = getSystemSheet_(ss, "Config"); }
  ensureConfigRows_(configSheet);

  if (configData.startDate !== undefined) configSheet.getRange("B1").setValue(configData.startDate);
  if (configData.endDate !== undefined) configSheet.getRange("B2").setValue(configData.endDate);
  if (configData.leaveHours !== undefined) configSheet.getRange("B3").setValue(parseFloat(configData.leaveHours) || 24);
  if (configData.selectionHours !== undefined) configSheet.getRange("B4").setValue(parseFloat(configData.selectionHours) || 24);
  if (configData.leaveNotifyTeacherEmail !== undefined) {
    var leaveNotifyEnabled = (configData.leaveNotifyTeacherEmail === true || String(configData.leaveNotifyTeacherEmail).trim().toLowerCase() === "true");
    configSheet.getRange("A11").setValue("學生請假是否寄信通知老師(true/false)");
    configSheet.getRange("B11").setValue(leaveNotifyEnabled);
    configSheet.getRange("A11").setFontWeight("bold");
  }
  if (configData.teacherGmail !== undefined) configSheet.getRange("B12").setValue(configData.teacherGmail);
  if (configData.calendarSync !== undefined) configSheet.getRange("B13").setValue(configData.calendarSync === true || configData.calendarSync === "true");
  if (configData.pageTitle !== undefined) configSheet.getRange("B14").setValue(configData.pageTitle);
  if (configData.autoClearDays !== undefined) configSheet.getRange("B15").setValue(parseFloat(configData.autoClearDays) || 365);
  if (configData.autoBackupDays !== undefined) configSheet.getRange("B16").setValue(parseFloat(configData.autoBackupDays) || 0);
  if (configData.stopDate !== undefined) configSheet.getRange("B17").setValue(configData.stopDate);
  if (configData.adminPassword !== undefined && String(configData.adminPassword).trim()) {
    configSheet.getRange("B19").setValue(String(configData.adminPassword).trim());
  }
  if (configData.marquee !== undefined) {
    configSheet.getRange("B20").setValue(String(configData.marquee).trim());
  }
  if (configData.clearGeminiApiKey === true) {
    configSheet.getRange("B21").setValue("");
  } else if (configData.geminiApiKey !== undefined && String(configData.geminiApiKey).trim()) {
    configSheet.getRange("B21").setValue(String(configData.geminiApiKey).trim());
  }
  if (configData.calendarTimezone !== undefined && String(configData.calendarTimezone).trim()) {
    var cleanTz = String(configData.calendarTimezone).trim();
    configSheet.getRange("B22").setValue(cleanTz);
    try { ss.setSpreadsheetTimeZone(cleanTz); } catch(e){}
  }
  if (configData.usageNote !== undefined) {
    configSheet.getRange("B23").setValue(String(configData.usageNote).trim());
  }
  if (configData.discountNote !== undefined) {
    configSheet.getRange("B24").setValue(String(configData.discountNote).trim());
  }
  if (configData.weeklyBatchNote !== undefined) {
    configSheet.getRange("B25").setValue(String(configData.weeklyBatchNote).trim());
  }
  if (configData.webAppUrl !== undefined) {
    configSheet.getRange("A26").setValue("Web App 發布網址");
    configSheet.getRange("B26").setValue(String(configData.webAppUrl).trim());
    configSheet.getRange("A26").setFontWeight("bold");
  }
  if (configData.reminderEmailEnabled !== undefined) {
    var remEnabled = (configData.reminderEmailEnabled === true || String(configData.reminderEmailEnabled).trim().toLowerCase() === "true");
    configSheet.getRange("A27").setValue("是否寄提醒信(true/false)");
    configSheet.getRange("B27").setValue(remEnabled);
    configSheet.getRange("A27").setFontWeight("bold");
    if (remEnabled) {
      try { setupHourlyReminderTrigger(); } catch(e) {}
    }
  }
  var gmailTriggerWarning = "";
  if (configData.gmailAiHourlyEnabled !== undefined) {
    clearSheetSnapshots_();
    var gmailHourlyEnabled = (configData.gmailAiHourlyEnabled === true || String(configData.gmailAiHourlyEnabled).trim().toLowerCase() === "true");
    configSheet.getRange("A31").setValue("AI每小時自動讀取並解析Gmail(true/false)");
    configSheet.getRange("B31").setValue(gmailHourlyEnabled);
    configSheet.getRange("A31").setFontWeight("bold");
    var saveGmailCtx = getGmailExecutionContext_(ss);
    if (!gmailHourlyEnabled) {
      try { setupHourlyGmailAiTrigger(false); } catch(e) {}
    } else if (saveGmailCtx.isDirectMatch) {
      try { setupHourlyGmailAiTrigger(true); } catch(e) {}
    } else if (saveGmailCtx.mode === "missing_teacher_gmail") {
      gmailTriggerWarning = "尚未設定 Config!B12 老師 Gmail，已先儲存設定但暫不建立排程。";
    } else {
      try { setupHourlyGmailAiTrigger(true); } catch(e) {}
      gmailTriggerWarning = "目前執行帳號（" + (saveGmailCtx.execEmail || "未知") + "）與老師 Gmail（" + saveGmailCtx.teacherGmail + "）不同；Apps Script 無法跨帳號直讀他人信箱，排程僅會抓取寄給／自動轉寄給老師 Gmail 的信件。若要直讀老師信箱，請改由老師帳號登入後在試算表選單點選「以目前帳號啟動每小時自動讀取」。";
    }
  }
  if (configData.gmailAiAutoApprove !== undefined) {
    var gmailAutoApprove = (configData.gmailAiAutoApprove === true || String(configData.gmailAiAutoApprove).trim().toLowerCase() === "true");
    configSheet.getRange("A32").setValue("GmailInboxAI自動同意執行(true/false)");
    configSheet.getRange("B32").setValue(gmailAutoApprove);
    configSheet.getRange("A32").setFontWeight("bold");
  }
  if (configData.courseOpened !== undefined) {
    var courseOpenedFlag = (configData.courseOpened === true || String(configData.courseOpened).trim().toLowerCase() === "true");
    configSheet.getRange("A33").setValue("老師是否已開好課(true/false)");
    configSheet.getRange("B33").setValue(courseOpenedFlag);
    configSheet.getRange("A33").setFontWeight("bold");
    clearSheetSnapshots_();
  }

  syncWeeklyStatus(false);
  return { success: true, gmailTriggerWarning: gmailTriggerWarning };
}

function saveDiscountsAndLimitsFromAdmin(pwd, discountsData) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) { getYearAndMonth(); configSheet = getSystemSheet_(ss, "Config"); }

  var lastCol = Math.max(configSheet.getLastColumn(), 10);
  configSheet.getRange(5, 2, 6, lastCol - 1).clearContent();

  if (discountsData.consecutive && discountsData.consecutive.length > 0) {
    var cCourses = [], cRates = [];
    discountsData.consecutive.forEach(function(item) {
      if (item.course && parseFloat(item.value) > 0) {
        cCourses.push(item.course.trim());
        cRates.push(parseFloat(item.value));
      }
    });
    if (cCourses.length > 0) {
      configSheet.getRange(5, 2, 1, cCourses.length).setValues([cCourses]);
      configSheet.getRange(6, 2, 1, cRates.length).setValues([cRates]);
    }
  }

  if (discountsData.buyfree && discountsData.buyfree.length > 0) {
    var bCourses = [], bCounts = [];
    discountsData.buyfree.forEach(function(item) {
      if (item.course && parseInt(item.value, 10) > 0) {
        bCourses.push(item.course.trim());
        bCounts.push(parseInt(item.value, 10));
      }
    });
    if (bCourses.length > 0) {
      configSheet.getRange(7, 2, 1, bCourses.length).setValues([bCourses]);
      configSheet.getRange(8, 2, 1, bCounts.length).setValues([bCounts]);
    }
  }

  if (discountsData.capacity && discountsData.capacity.length > 0) {
    var capCourses = [], capCounts = [];
    discountsData.capacity.forEach(function(item) {
      if (item.course && parseInt(item.value, 10) > 0) {
        capCourses.push(item.course.trim());
        capCounts.push(parseInt(item.value, 10));
      }
    });
    if (capCourses.length > 0) {
      configSheet.getRange(9, 2, 1, capCourses.length).setValues([capCourses]);
      configSheet.getRange(10, 2, 1, capCounts.length).setValues([capCounts]);
    }
  }

  syncWeeklyStatus(false);
  return { success: true };
}

function saveMasterTimetableFromAdmin(pwd, payload) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = getSystemSheet_(ss, "MasterTimetable");
  if (!masterSheet) return { success: false, message: "找不到 MasterTimetable。" };

  var matrixValues = payload.matrixValues || payload; 
  var timeSlots = payload.timeSlots || null;
  var backgrounds = payload.backgrounds || null;
  var fontColors = payload.fontColors || null;

  if (matrixValues && matrixValues.length > 0) {
    var numRows = matrixValues.length;
    var numCols = matrixValues[0].length;
    var totalSheetRows = masterSheet.getMaxRows();
    var currentLastRow = masterSheet.getLastRow();

    if (numRows + 1 > totalSheetRows) {
      masterSheet.insertRowsAfter(totalSheetRows, (numRows + 1) - totalSheetRows);
    }

    if (currentLastRow > numRows + 1) {
      masterSheet.getRange(numRows + 2, 1, currentLastRow - (numRows + 1), masterSheet.getLastColumn()).clearContent();
    }

    if (timeSlots && timeSlots.length === numRows) {
      var timeColValues = timeSlots.map(function(t) { return [t]; });
      masterSheet.getRange(2, 1, numRows, 1).setValues(timeColValues);

      if (backgrounds && backgrounds.length === numRows) {
        var bgValues = backgrounds.map(function(b) { return [b || "#ffffff"]; });
        masterSheet.getRange(2, 1, numRows, 1).setBackgrounds(bgValues);
      }
      if (fontColors && fontColors.length === numRows) {
        var fcValues = fontColors.map(function(f) { return [f || "#000000"]; });
        masterSheet.getRange(2, 1, numRows, 1).setFontColors(fcValues);
      }
    }

    masterSheet.getRange(2, 2, numRows, numCols).setValues(matrixValues);
  }

  syncWeeklyStatus(false);
  return { success: true };
}

function getTeacherHabitsFromCurrentMaster(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = getSystemSheet_(ss, "MasterTimetable");
  if (!masterSheet || masterSheet.getLastRow() < 2 || masterSheet.getLastColumn() < 2) {
    return { success: false, message: "當前 MasterTimetable 尚無足夠的排課資料。" };
  }

  var template = extractWeeklyHabitTemplate_(masterSheet);

  return {
    success: true,
    template: template
  };
}

function forceResyncCalendarFromAdmin(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var activeTz = syncSpreadsheetTimezone_();
  var config = getCalendarConfig_();
  if (!config.enabled) {
    return { success: false, message: "目前行事曆功能尚未開啟 (Config!B13 設為 true 才能啟用)。" };
  }
  if (!config.teacherGmail) {
    return { success: false, message: "Config!B12 尚未填寫老師 Gmail 信箱。" };
  }

  var res = executeForceResyncCalendarCore_();
  if (res && res.success) {
    return {
      success: true,
      count: res.count || 0,
      created: res.created || 0,
      updated: res.updated || 0,
      deleted: res.deleted || 0,
      timezone: activeTz
    };
  } else {
    return { success: false, message: res ? res.message : "行事曆處理異常" };
  }
}

// ==========================================
// 一鍵全刪行事曆排課活動（進階服務版：sendUpdates: "none" 不寄任何信）
// ==========================================
function clearAllTutoringCalendarEvents_(scope) {
  return withCalendarLock_(30000, function() {
    // 取消還沒執行的同步，否則剛清空的活動會馬上被加回來
    deleteTriggersFor_("processCalendarSync");
    return deleteTutoringCalendarEvents_(scope);
  });
}

function deleteTutoringCalendarEvents_(scope) {
  var targetScope = (scope === "previous") ? "previous" : "current";
  var primarySs = SpreadsheetApp.getActiveSpreadsheet();
  var primaryConfig = getCalendarConfig_(primarySs);
  var targetSs = primarySs;
  var prevMeta = null;

  if (targetScope === "previous") {
    prevMeta = getPrevSeasonMeta_(primarySs);
    if (!prevMeta.spreadsheetId) {
      var discoveredPrev = discoverPrevSeasonFromFolder_(primarySs);
      if (discoveredPrev && discoveredPrev.spreadsheetId) prevMeta = discoveredPrev;
    }
    if (!prevMeta.spreadsheetId) {
      return {
        success: false,
        message: "目前未連結上一季同步試算表，無法清空上一季行事曆。",
        messageEn: "No linked previous quarter spreadsheet found."
      };
    }
    try {
      targetSs = SpreadsheetApp.openById(prevMeta.spreadsheetId);
    } catch (openErr) {
      var openMsg = (openErr && openErr.message ? openErr.message : String(openErr));
      return {
        success: false,
        message: "開啟上一季試算表失敗: " + openMsg,
        messageEn: "Failed to open previous quarter spreadsheet: " + openMsg
      };
    }
  }

  var targetConfig = (targetScope === "previous") ? getCalendarConfig_(targetSs) : primaryConfig;
  var calendarId = primaryConfig.teacherGmail || targetConfig.teacherGmail;
  if (!calendarId) {
    return {
      success: false,
      message: "尚未於 Config!B12 設定老師 Gmail 信箱。",
      messageEn: "Teacher Gmail is not configured in Config!B12."
    };
  }

  if (typeof Calendar === "undefined" || !Calendar.Events) {
    return {
      success: false,
      message: "尚未在 Apps Script 左側「服務(+)」新增 Google Calendar API (Calendar)！",
      messageEn: "Google Calendar Advanced Service (Calendar) is not enabled in Apps Script."
    };
  }

  var yearConfig = getYearAndMonth(targetSs);
  if ((!yearConfig.startDate || !yearConfig.endDate) && prevMeta && prevMeta.startDate && prevMeta.endDate) {
    yearConfig.startDate = prevMeta.startDate;
    yearConfig.endDate = prevMeta.endDate;
  }
  if (!yearConfig.startDate || !yearConfig.endDate) {
    return {
      success: false,
      message: (targetScope === "previous" ? "上一季" : "本季") + "尚未設定正確的起始日與結束日！",
      messageEn: (targetScope === "previous" ? "Previous quarter" : "Current quarter") + " start/end dates are not configured!"
    };
  }

  var tz = normalizeTimezoneString_(targetConfig.timeZone || primaryConfig.timeZone || "Asia/Taipei");
  var startStr = formatDateToYMD_(yearConfig.startDate) + " 00:00:00";
  var endDateForScan = (targetScope === "previous")
    ? yearConfig.endDate
    : new Date(yearConfig.endDate.getTime() + 24 * 60 * 60 * 1000);
  var endStr = formatDateToYMD_(endDateForScan) + " 23:59:59";

  var scanStart = Utilities.parseDate(startStr, tz, "yyyy/MM/dd HH:mm:ss");
  var scanEnd = Utilities.parseDate(endStr, tz, "yyyy/MM/dd HH:mm:ss");

  var events = [];
  try {
    events = listCalendarEventsNoCache_(calendarId, scanStart, scanEnd);
  } catch(e) {
    return {
      success: false,
      message: "存取行事曆失敗: " + e.toString(),
      messageEn: "Failed to access Google Calendar: " + e.toString()
    };
  }

  var props = PropertiesService.getScriptProperties();
  var allProps = props.getProperties();
  var prefix = (targetScope === "previous")
    ? ("PREV_TEACHER_CALENDAR_EVENT_" + prevMeta.spreadsheetId + "__")
    : "TEACHER_CALENDAR_EVENT__";
  var hashKey = (targetScope === "previous")
    ? ("PREV_CALENDAR_LAST_SCHEDULE_HASH_" + prevMeta.spreadsheetId)
    : "CALENDAR_LAST_SCHEDULE_HASH";

  var protectedOtherSeasonIds = {};
  Object.keys(allProps).forEach(function(pk) {
    if (pk.indexOf(prefix) === 0) return;
    if (pk.indexOf("TEACHER_CALENDAR_EVENT__") === 0 || pk.indexOf("PREV_TEACHER_CALENDAR_EVENT_") === 0) {
      var pVal = allProps[pk];
      if (pVal) {
        protectedOtherSeasonIds[String(pVal).replace(/@google\.com$/i, "")] = true;
      }
    }
  });

  var deletedCount = 0;
  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
    if (isTutoringCalendarEvent_(ev)) {
      var cleanEvId = String(ev.id || "").replace(/@google\.com$/i, "");
      if (protectedOtherSeasonIds[cleanEvId]) continue;
      try {
        deleteCalendarEventNoMail_(calendarId, ev.id);
        deletedCount++;
        Utilities.sleep(40);
      } catch(err) {
        Logger.log("刪除個別活動異常: " + err.toString());
      }
    }
  }

  var keysToDelete = [];
  for (var k in allProps) {
    if (k.indexOf(prefix) === 0) {
      keysToDelete.push(k);
    }
  }
  keysToDelete.forEach(function(k) { props.deleteProperty(k); });
  props.deleteProperty(hashKey);

  return { 
    success: true, 
    count: deletedCount, 
    scope: targetScope,
    rangeStr: formatDateToYMD_(yearConfig.startDate) + " ~ " + formatDateToYMD_(yearConfig.endDate) 
  };
}

function clearAllTutoringCalendarEventsFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var yearConfig = getYearAndMonth(ss);
  var startStr = yearConfig.startDate ? formatDateToYMD_(yearConfig.startDate) : "";
  var endStr = yearConfig.endDate ? formatDateToYMD_(yearConfig.endDate) : "";

  var prevMeta = getPrevSeasonMeta_(ss);
  if (!prevMeta.spreadsheetId) {
    var discoveredPrev = discoverPrevSeasonFromFolder_(ss);
    if (discoveredPrev && discoveredPrev.spreadsheetId) prevMeta = discoveredPrev;
  }
  var hasPrev = !!prevMeta.spreadsheetId;
  var prevStartStr = prevMeta.startDateStr || "";
  var prevEndStr = prevMeta.endDateStr || "";
  if (hasPrev && (!prevStartStr || !prevEndStr)) {
    try {
      var prevSsTmp = SpreadsheetApp.openById(prevMeta.spreadsheetId);
      var prevCfgTmp = getYearAndMonth(prevSsTmp);
      if (prevCfgTmp.startDate) prevStartStr = formatDateToYMD_(prevCfgTmp.startDate);
      if (prevCfgTmp.endDate) prevEndStr = formatDateToYMD_(prevCfgTmp.endDate);
    } catch (e) {}
  }

  var promptMsg = "請輸入數字選擇要清空的行事曆季度：\n\n" +
    "1 ＝ 這一季" + ((startStr && endStr) ? ("（" + startStr + " ~ " + endStr + "）") : "") + "\n" +
    (hasPrev
      ? ("2 ＝ 上一季" + ((prevStartStr && prevEndStr) ? ("（" + prevStartStr + " ~ " + prevEndStr + "）") : ""))
      : "2 ＝ 上一季（目前未連結上一季試算表）");

  var promptRes = ui.prompt("🗑️ 選擇要清空的行事曆季度", promptMsg, ui.ButtonSet.OK_CANCEL);
  if (promptRes.getSelectedButton() !== ui.Button.OK) return;

  var rawChoice = String(promptRes.getResponseText() || "").trim().toLowerCase();
  var chosenScope = "";
  if (rawChoice === "1" || rawChoice === "這一季" || rawChoice === "本季" || rawChoice === "current") {
    chosenScope = "current";
  } else if (rawChoice === "2" || rawChoice === "上一季" || rawChoice === "previous") {
    if (!hasPrev) {
      ui.alert("⚠️ 目前未連結上一季同步試算表，無法清空上一季行事曆。");
      return;
    }
    chosenScope = "previous";
  } else {
    ui.alert("⚠️ 輸入無效，請輸入 1（這一季）或 2（上一季）。");
    return;
  }

  var scopeLabel = (chosenScope === "previous") ? "上一季" : "這一季";
  var rangeStart = (chosenScope === "previous") ? prevStartStr : startStr;
  var rangeEnd = (chosenScope === "previous") ? prevEndStr : endStr;

  var confirm = ui.alert(
    "🗑️ 確認清空行事曆排課活動（" + scopeLabel + "）",
    "⚠️ 確定要刪除 Google 日曆上【" + scopeLabel + "：" + rangeStart + " 至 " + rangeEnd + "】期間內所有帶有排課標記的活動嗎？\n\n" +
    "※ 僅會刪除此區間內的排課活動，老師個人的私人聚會與另一季課程絕對不受影響。\n" +
    "※ 清空後，隨時點選「強制全部重新同步」即可重新生成。",
    ui.ButtonSet.YES_NO
  );

  if (confirm !== ui.Button.YES) return;

  var res = clearAllTutoringCalendarEvents_(chosenScope);
  if (res && res.success) {
    ui.alert("✅ 清空完成！已從 Google 日曆刪除【" + scopeLabel + "】(" + res.rangeStr + ") 共 " + res.count + " 筆排課活動。");
  } else {
    ui.alert("❌ 清空失敗：" + (res ? res.message : "未知錯誤"));
  }
}

function clearAllTutoringCalendarEventsFromAdmin(pwd, scope) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message, messageEn: "Unauthorized" };

  return clearAllTutoringCalendarEvents_(scope === "previous" ? "previous" : "current");
}

function triggerFullAuthorizationFromMenu() {
  var ui = SpreadsheetApp.getUi();
  
  try {
    var aliases = [];
    try {
      aliases = GmailApp.getAliases();
      GmailApp.search("in:inbox", 0, 1);
    } catch(e) {}
    
    var cal = CalendarApp.getDefaultCalendar();
    if (typeof Calendar !== "undefined" && Calendar.CalendarList) {
      Calendar.CalendarList.list({ maxResults: 1 });
    }
    var root = DriveApp.getRootFolder();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var dummyFetch = UrlFetchApp.getRequest("https://www.google.com");
    var dummyTrans = LanguageApp.translate("hello", "en", "zh-TW");
    var triggers = ScriptApp.getProjectTriggers();
    setupSixHourSyncTrigger(); 

    ui.alert(
      "✅ 系統全部權限已重新授權成功！",
      "所有必要功能已全部解鎖並啟動：\n\n" +
      "● Gmail 寄信與別名存取：已解鎖\n" +
      "● 排程觸發器 (每6小時同步)：已正式建立並啟用\n" +
      "● Google 行事曆進階服務 (無信件通知)：已解鎖\n" +
      "● 雲端硬碟自動備份：已解鎖\n" +
      "● 試算表與 UI 視窗操作：已解鎖\n" +
      "● 外部 API (Gemini)：已解鎖\n\n" +
      "系統目前處於最佳完整運作狀態！",
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert("⚠️ 授權中斷或發生錯誤：" + err.toString());
  }
}

function triggerFullAuthorization() {
  triggerFullAuthorizationFromMenu();
}

// ==========================================
// 📬 Gmail 學生信件爬取 + Gemini AI 解析 + 同意("true")執行與刷新
// ==========================================
var GMAIL_INBOX_HEADERS_ = [
  "MessageID",
  "收信時間",
  "寄件者 Email",
  "對應學生ID",
  "信件主旨",
  "信件內容",
  "AI 類型",
  "AI 解析課程",
  "AI 解析時段",
  "AI 請假原因",
  "AI 摘要與建議",
  "AI 判定狀態",
  "同意執行",
  "執行狀態",
  "執行結果與時間",
  "ThreadID"
];

function isCellApprovedTrue_(val) {
  if (val === true) return true;
  if (val === false || val === null || val === undefined) return false;
  var s = String(val).trim().toLowerCase();
  return s === "true" || s === "yes" || s === "1" || s === "是" || s === "同意";
}

function ensureGmailInboxSheet_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getSystemSheet_(ss, "GmailInboxAI");
  if (!sheet) {
    sheet = ss.insertSheet("GmailInboxAI");
    sheet.getRange(1, 1, 1, GMAIL_INBOX_HEADERS_.length).setValues([GMAIL_INBOX_HEADERS_]);
    sheet.getRange(1, 1, 1, GMAIL_INBOX_HEADERS_.length)
      .setFontWeight("bold")
      .setBackground("#1e3a8a")
      .setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    try {
      sheet.setColumnWidth(1, 140);
      sheet.setColumnWidth(2, 130);
      sheet.setColumnWidth(3, 180);
      sheet.setColumnWidth(4, 160);
      sheet.setColumnWidth(5, 220);
      sheet.setColumnWidth(6, 300);
      sheet.setColumnWidth(7, 80);
      sheet.setColumnWidth(8, 170);
      sheet.setColumnWidth(9, 240);
      sheet.setColumnWidth(10, 180);
      sheet.setColumnWidth(11, 240);
      sheet.setColumnWidth(12, 95);
      sheet.setColumnWidth(13, 85);
      sheet.setColumnWidth(14, 95);
      sheet.setColumnWidth(15, 260);
      sheet.setColumnWidth(16, 140);
    } catch (e) {}
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, GMAIL_INBOX_HEADERS_.length).setValues([GMAIL_INBOX_HEADERS_]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function extractEmailAddressOnly_(rawFrom) {
  var s = String(rawFrom || "").trim();
  var angleMatch = s.match(/<([^>]+)>/);
  var candidate = angleMatch ? angleMatch[1] : s;
  var emailMatch = candidate.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
  return emailMatch ? emailMatch[0].trim().toLowerCase() : "";
}

function buildStudentLookupByEmail_(ss) {
  var map = {};
  var regSheet = getSystemSheet_(ss, "Registration Successful");
  if (!regSheet || regSheet.getLastRow() < 2) return map;
  var data = regSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var name = data[i][0] ? String(data[i][0]).trim() : "";
    var email = data[i][1] ? String(data[i][1]).trim().toLowerCase() : "";
    if (!name || !email) continue;
    if (!map[email]) map[email] = [];
    if (map[email].indexOf(name) === -1) map[email].push(name);
  }
  return map;
}

function normalizeGmailCourseForSignup_(courseName, pricingData) {
  var clean = String(courseName || "").split(" ($")[0].trim();
  if (!clean) return "";
  var lower = clean.toLowerCase();
  if (pricingData && Array.isArray(pricingData) && pricingData.length > 1) {
    for (var i = 1; i < pricingData.length; i++) {
      var row = pricingData[i];
      if (!row) continue;
      var en = String(row[0] || "").trim();
      var zh = String(row[1] || "").trim();
      var price = parseFloat(row[2]);
      if ((en && en.toLowerCase() === lower) || (zh && zh.toLowerCase() === lower)) {
        var label = en || zh;
        if (!isNaN(price) && price > 0) return label + " ($" + price + "/hr)";
        return label;
      }
    }
  }
  return clean;
}

function formatGmailRowTimestamp_(val, tz) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz || "Asia/Taipei", "yyyy-MM-dd HH:mm");
  }
  return String(val || "");
}

function parseGmailRowObject_(row, rowIndex, tz) {
  var approvedVal = isCellApprovedTrue_(row[12]);
  return {
    rowIndex: rowIndex,
    messageId: String(row[0] || "").trim(),
    receivedAt: formatGmailRowTimestamp_(row[1], tz),
    senderEmail: String(row[2] || "").trim(),
    studentName: String(row[3] || "").trim(),
    subject: String(row[4] || "").trim(),
    body: String(row[5] || "").trim(),
    aiType: String(row[6] || "待解析").trim(),
    aiCourse: String(row[7] || "").trim(),
    aiSlots: String(row[8] || "").trim(),
    aiReason: String(row[9] || "").trim(),
    aiSummary: String(row[10] || "").trim(),
    aiStatus: String(row[11] || "待解析").trim(),
    approved: approvedVal,
    execStatus: String(row[13] || "待審核").trim(),
    execResult: String(row[14] || "").trim(),
    threadId: String(row[15] || "").trim()
  };
}

function getGmailInboxList_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureGmailInboxSheet_(ss);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || "Asia/Taipei";
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, GMAIL_INBOX_HEADERS_.length).getValues();
  var items = [];
  for (var i = 0; i < data.length; i++) {
    if (!data[i][0] && !data[i][4] && !data[i][5]) continue;
    items.push(parseGmailRowObject_(data[i], i + 2, tz));
  }
  items.reverse();
  return items;
}

var GEMINI_JSON_MODELS_MEM_ = null;
var GEMINI_JSON_KEY_SIG_ = "";

function getGeminiApiKeySig_(apiKey) {
  var s = String(apiKey || "");
  return s.length + "_" + s.slice(-4);
}

function getCachedGeminiModels_(apiKey) {
  var defaultModels = [
    "gemini-helium",
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash",
    "gemini-4-hydrogen"
  ];
  var sig = getGeminiApiKeySig_(apiKey);
  if (GEMINI_JSON_MODELS_MEM_ && GEMINI_JSON_KEY_SIG_ === sig && GEMINI_JSON_MODELS_MEM_.length > 0) {
    return GEMINI_JSON_MODELS_MEM_;
  }
  var cache = null;
  var cacheKey = "gemini_models_v1_" + sig;
  try {
    cache = CacheService.getScriptCache();
    var cachedStr = cache.get(cacheKey);
    if (cachedStr) {
      var parsed = JSON.parse(cachedStr);
      if (Array.isArray(parsed) && parsed.length > 0) {
        GEMINI_JSON_MODELS_MEM_ = parsed;
        GEMINI_JSON_KEY_SIG_ = sig;
        return parsed;
      }
    }
  } catch (ce) {}

  var modelsToTry = defaultModels.slice();
  try {
    var listUrl = "https://generativelanguage.googleapis.com/v1beta/models?key=" + apiKey;
    var listRes = UrlFetchApp.fetch(listUrl, { muteHttpExceptions: true });
    if (listRes.getResponseCode() === 200) {
      var listJson = JSON.parse(listRes.getContentText());
      if (listJson.models && Array.isArray(listJson.models)) {
        var filtered = listJson.models
          .filter(function(m) {
            if (!m.name || !m.supportedGenerationMethods) return false;
            if (m.supportedGenerationMethods.indexOf("generateContent") === -1) return false;
            var id = m.name.replace(/^models\//, "").toLowerCase();
            if (/embedding|tts|image|omni|veo|lyria|live|transcribe|decision|genie|aqa|1\.5-|2\.0-|^gemini-pro$/.test(id)) return false;
            return true;
          })
          .map(function(m) { return m.name.replace(/^models\//, ""); });

        if (filtered.length > 0) {
          var priority = ["gemini-helium", "gemini-3.5-flash-lite", "gemini-2.5-flash", "gemini-4-hydrogen"];
          filtered.sort(function(a, b) {
            var ia = priority.indexOf(a);
            var ib = priority.indexOf(b);
            if (ia !== -1 && ib !== -1) return ia - ib;
            if (ia !== -1) return -1;
            if (ib !== -1) return 1;
            return a.localeCompare(b);
          });
          modelsToTry = filtered.slice(0, 5);
        }
      }
    }
  } catch (err) {
    Logger.log("callGeminiJson_ 查詢模型略過: " + err.toString());
  }

  GEMINI_JSON_MODELS_MEM_ = modelsToTry;
  GEMINI_JSON_KEY_SIG_ = sig;
  if (cache) {
    try { cache.put(cacheKey, JSON.stringify(modelsToTry), 21600); } catch (e) {}
  }
  return modelsToTry;
}

function promoteWorkingGeminiModel_(apiKey, workingModel) {
  var sig = getGeminiApiKeySig_(apiKey);
  var list = (GEMINI_JSON_MODELS_MEM_ && GEMINI_JSON_KEY_SIG_ === sig) ? GEMINI_JSON_MODELS_MEM_.slice() : [];
  list = [workingModel].concat(list.filter(function(m) { return m !== workingModel; })).slice(0, 5);
  GEMINI_JSON_MODELS_MEM_ = list;
  GEMINI_JSON_KEY_SIG_ = sig;
  try {
    CacheService.getScriptCache().put("gemini_models_v1_" + sig, JSON.stringify(list), 21600);
  } catch (e) {}
}

function callGeminiJson_(apiKey, promptText, temperature, options) {
  options = options || {};
  var modelsToTry = getCachedGeminiModels_(apiKey).slice(0, 3);
  var lastErrorMsg = "";
  for (var mIdx = 0; mIdx < modelsToTry.length; mIdx++) {
    var modelName = modelsToTry[mIdx];
    var url = "https://generativelanguage.googleapis.com/v1beta/models/" + modelName + ":generateContent?key=" + apiKey;
    var genConfig = {
      temperature: (typeof temperature === "number") ? temperature : 0.1,
      responseMimeType: "application/json"
    };
    if (options.disableThinking && /gemini-2\.5-flash/i.test(modelName)) {
      genConfig.thinkingConfig = { thinkingBudget: 0 };
    }
    if (options.maxOutputTokens) {
      genConfig.maxOutputTokens = options.maxOutputTokens;
    }
    var payload = {
      contents: [{ role: "user", parts: [{ text: promptText }] }],
      generationConfig: genConfig
    };
    try {
      var res = UrlFetchApp.fetch(url, {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
      var code = res.getResponseCode();
      var json = JSON.parse(res.getContentText());
      if (code === 200 && json.candidates && json.candidates.length > 0) {
        var text = json.candidates[0].content.parts[0].text;
        var clean = String(text || "").replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/```$/i, "").trim();
        var parsed = JSON.parse(clean);
        if (mIdx > 0 || !GEMINI_JSON_MODELS_MEM_ || GEMINI_JSON_MODELS_MEM_[0] !== modelName) {
          promoteWorkingGeminiModel_(apiKey, modelName);
        }
        return { success: true, data: parsed, modelUsed: modelName };
      }
      lastErrorMsg = (json.error ? json.error.message : ("HTTP " + code));
      if (code === 401 || code === 403 || (code === 400 && /api[_ ]?key/i.test(lastErrorMsg))) {
        return { success: false, message: "Gemini API Key 無效或無權限：" + lastErrorMsg };
      }
    } catch (e) {
      lastErrorMsg = e.toString();
    }
  }
  return { success: false, message: "AI 解析失敗：" + lastErrorMsg };
}

function getGmailExecutionContext_(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  var teacherGmail = configSheet ? String(configSheet.getRange("B12").getValue() || "").trim().toLowerCase() : "";
  var execEmail = "";
  try { execEmail = String(Session.getEffectiveUser().getEmail() || "").trim().toLowerCase(); } catch (e) {}
  if (!execEmail) {
    try { execEmail = String(Session.getActiveUser().getEmail() || "").trim().toLowerCase(); } catch (e) {}
  }
  var isAlias = false;
  if (teacherGmail) {
    try {
      var aliases = GmailApp.getAliases() || [];
      isAlias = aliases.some(function(a) { return String(a || "").trim().toLowerCase() === teacherGmail; });
    } catch (e) {}
  }
  var isDirectMatch = !!(teacherGmail && ((execEmail && execEmail === teacherGmail) || isAlias));
  var mode = !teacherGmail ? "missing_teacher_gmail" : (isDirectMatch ? "direct_match" : "forwarded_filter");
  return {
    teacherGmail: teacherGmail,
    execEmail: execEmail,
    isAlias: isAlias,
    isDirectMatch: isDirectMatch,
    mode: mode
  };
}

function isMessageDeliveredToTeacher_(msg, teacherGmail) {
  var target = String(teacherGmail || "").trim().toLowerCase();
  if (!target) return false;
  var fields = [];
  try { fields.push(String(msg.getTo() || "")); } catch (e) {}
  try { fields.push(String(msg.getCc() || "")); } catch (e) {}
  ["Delivered-To", "X-Forwarded-To", "X-Original-To", "Envelope-To"].forEach(function(h) {
    try {
      var hv = msg.getHeader(h);
      if (hv) fields.push(String(hv));
    } catch (e) {}
  });
  var combined = fields.join(" ").toLowerCase();
  return combined.indexOf(target) !== -1;
}

function syncStudentEmailsFromGmailCore_(targetSs, maxThreads) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureGmailInboxSheet_(ss);
  var tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || "Asia/Taipei";
  var limit = Math.min(Math.max(parseInt(maxThreads, 10) || 40, 1), 100);

  var gmailCtx = getGmailExecutionContext_(ss);
  if (!gmailCtx.teacherGmail) {
    return {
      success: false,
      matchMode: "missing_teacher_gmail",
      executingGmail: gmailCtx.execEmail,
      message: "Config!B12 尚未設定「老師 Gmail」。為避免誤讀擁有者或按按鈕帳號的個人信箱，請先至 Config!B12 填入老師 Gmail。"
    };
  }

  var emailToStudents = buildStudentLookupByEmail_(ss);
  var registeredEmails = Object.keys(emailToStudents);
  if (registeredEmails.length === 0) {
    return { success: false, message: "「Registration Successful」尚無有效學生 Email，請先核准學生。" };
  }

  var existingMsgIds = {};
  if (sheet.getLastRow() >= 2) {
    var existingCol = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    for (var ei = 0; ei < existingCol.length; ei++) {
      var mid = String(existingCol[ei][0] || "").trim();
      if (mid) {
        existingMsgIds[mid] = true;
        existingMsgIds[mid.split("#")[0]] = true;
      }
    }
  }

  var queryParts = ["in:inbox", "-from:me", "newer_than:30d"];
  if (!gmailCtx.isDirectMatch) {
    queryParts.push("(to:" + gmailCtx.teacherGmail + " OR deliveredto:" + gmailCtx.teacherGmail + ")");
  }
  if (registeredEmails.length <= 35) {
    queryParts.push("(" + registeredEmails.map(function(e) { return "from:" + e; }).join(" OR ") + ")");
  }
  var query = queryParts.join(" ");

  var threads = [];
  try {
    threads = GmailApp.search(query, 0, limit);
  } catch (err) {
    return { success: false, message: "讀取 Gmail 失敗，請確認已於試算表選單執行「完整重新授權」：" + err.toString() };
  }

  var rowsToAppend = [];
  var skippedDuplicateCount = 0;
  var matchedEmailSet = {};

  for (var ti = 0; ti < threads.length; ti++) {
    var thread = threads[ti];
    var threadId = thread.getId();
    var messages = thread.getMessages();
    for (var mi = 0; mi < messages.length; mi++) {
      var msg = messages[mi];
      var msgId = msg.getId();
      var fromEmail = extractEmailAddressOnly_(msg.getFrom());
      if (!fromEmail || !emailToStudents[fromEmail]) continue;
      if (!gmailCtx.isDirectMatch && !isMessageDeliveredToTeacher_(msg, gmailCtx.teacherGmail)) continue;

      if (existingMsgIds[msgId]) {
        skippedDuplicateCount++;
        continue;
      }

      existingMsgIds[msgId] = true;
      matchedEmailSet[fromEmail] = true;

      var studentDisplay = "待AI辨識";

      var recvTime = Utilities.formatDate(msg.getDate(), tz, "yyyy-MM-dd HH:mm");
      var subject = String(msg.getSubject() || "").trim();
      var body = String(msg.getPlainBody() || "").replace(/\r\n/g, "\n").trim();
      if (body.length > 5000) body = body.substring(0, 5000) + "...";

      rowsToAppend.push([
        msgId,
        recvTime,
        fromEmail,
        studentDisplay,
        subject,
        body,
        "待解析",
        "",
        "",
        "",
        "",
        "待解析",
        false,
        "待審核",
        "",
        threadId
      ]);
    }
  }

  if (rowsToAppend.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToAppend.length, GMAIL_INBOX_HEADERS_.length).setValues(rowsToAppend);
    try {
      var rule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
      sheet.getRange(startRow, 13, rowsToAppend.length, 1).setDataValidation(rule);
    } catch (dvErr) {}
  }

  var notice = "";
  if (!gmailCtx.isDirectMatch) {
    notice = "目前執行帳號為 " + (gmailCtx.execEmail || "非老師帳號") + "，與 Config!B12 老師 Gmail（" + gmailCtx.teacherGmail + "）不同。因 Apps Script 無法跨帳號直讀他人信箱，已改為僅篩選寄給／自動轉寄給 " + gmailCtx.teacherGmail + " 的學生信件（不會讀取其他私人信件）。若要直接讀取老師信箱，請改由老師帳號登入並於選單啟動每小時排程，或在老師 Gmail 設定自動轉寄至 " + (gmailCtx.execEmail || "執行帳號") + "。";
  }

  return {
    success: true,
    fetchedCount: rowsToAppend.length,
    skippedDuplicateCount: skippedDuplicateCount,
    matchedEmailCount: Object.keys(matchedEmailSet).length,
    teacherGmail: gmailCtx.teacherGmail,
    executingGmail: gmailCtx.execEmail,
    matchMode: gmailCtx.mode,
    notice: notice,
    items: getGmailInboxList_(ss)
  };
}

function analyzeGmailInboxWithAICore_(targetSs, targetRowIndex) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureGmailInboxSheet_(ss);
  var configSheet = getSystemSheet_(ss, "Config");
  var apiKey = configSheet ? String(configSheet.getRange("B21").getValue() || "").trim() : "";
  if (!apiKey) {
    return { success: false, message: "後台尚未設定 Gemini API Key，請先至系統設定（Config!B21）填寫金鑰。" };
  }

  if (sheet.getLastRow() < 2) {
    return { success: true, analyzedCount: 0, errorCount: 0, items: [] };
  }

  var pricingData = getPricingDataForJson() || [];
  var timetableData = getTimetableDataForJson() || {};
  var availableCourses = [];
  if (pricingData.length > 1) {
    for (var pi = 1; pi < pricingData.length; pi++) {
      var en = String(pricingData[pi][0] || "").trim();
      var zh = String(pricingData[pi][1] || "").trim();
      if (en) availableCourses.push(en);
      if (zh && zh !== en) availableCourses.push(zh);
    }
  }

  var headers = timetableData.headers || [];
  var timeSlots = timetableData.timeSlots || [];
  var masterMatrix = timetableData.matrix || [];
  var statusMatrix = timetableData.statusMatrix || [];
  var compactOpenSlots = {};
  for (var c = 0; c < headers.length; c++) {
    var dayLabel = headers[c].replace("星期", "週");
    var openList = [];
    for (var r = 0; r < timeSlots.length; r++) {
      var mVal = (masterMatrix[r] && masterMatrix[r][c]) ? String(masterMatrix[r][c]).trim() : "不開放";
      var sVal = (statusMatrix[r] && statusMatrix[r][c]) ? String(statusMatrix[r][c]).trim() : "";
      var effective = sVal || ((mVal === "有空" || mVal === "1" || mVal === "true") ? "有空" : mVal);
      if (!effective || effective === "不開放" || effective === "0" || effective === "false") continue;
      openList.push(timeSlots[r] + (effective === "有空" ? "" : ("(" + effective + ")")));
    }
    if (openList.length > 0) {
      compactOpenSlots[dayLabel] = openList;
    }
  }
  var slotLiveStatusMap = compactOpenSlots;

  var emailToStudents = buildStudentLookupByEmail_(ss);
  var allRegisteredStudents = [];
  var allRegisteredNormMap = {};
  Object.keys(emailToStudents).forEach(function(em) {
    (emailToStudents[em] || []).forEach(function(nm) {
      var nKey = normalizeRegistrationName(nm);
      if (nm && !allRegisteredNormMap[nKey]) {
        allRegisteredNormMap[nKey] = nm;
        allRegisteredStudents.push(nm);
      }
    });
  });

  var rawAutoApproveCfg = configSheet ? configSheet.getRange("B32").getValue() : false;
  var aiAutoApproveEnabled = (rawAutoApproveCfg === true || String(rawAutoApproveCfg).trim().toLowerCase() === "true");

  var signupByStudent = {};
  var signupSheet = getSystemSheet_(ss, "Signups");
  if (signupSheet && signupSheet.getLastRow() > 1) {
    var sData = signupSheet.getDataRange().getValues();
    for (var si = 1; si < sData.length; si++) {
      var sName = String(sData[si][1] || "").trim();
      var sCourse = String(sData[si][3] || "").trim();
      var sSlots = String(sData[si][4] || "").trim();
      if (!sName || !sSlots) continue;
      var sKey = normalizeRegistrationName(sName);
      if (!signupByStudent[sKey]) signupByStudent[sKey] = [];
      signupByStudent[sKey].push(sCourse + ": " + sSlots);
    }
  }

  var totalRows = sheet.getLastRow() - 1;
  var allValues = sheet.getRange(2, 1, totalRows, GMAIL_INBOX_HEADERS_.length).getValues();
  var existingMsgIdSet = {};
  for (var emi = 0; emi < allValues.length; emi++) {
    var emid = String(allValues[emi][0] || "").trim();
    if (emid) existingMsgIdSet[emid] = true;
  }
  var appendRowCursor = sheet.getLastRow() + 1;
  var analyzedCount = 0;
  var splitCount = 0;
  var errorCount = 0;
  var autoApprovedCount = 0;
  var autoApprovedRowNums = [];
  var maxBatch = targetRowIndex ? 1 : 10;

  for (var i = 0; i < allValues.length; i++) {
    if (analyzedCount + errorCount >= maxBatch) break;
    var rowNum = i + 2;
    if (targetRowIndex && rowNum !== parseInt(targetRowIndex, 10)) continue;

    var row = allValues[i];
    var origMsgId = String(row[0] || "").trim();
    var baseMsgId = origMsgId.split("#")[0];
    var isAlreadySplitRow = origMsgId.indexOf("#") !== -1;
    var aiStatus = String(row[11] || "待解析").trim();
    var execStatus = String(row[13] || "待審核").trim();
    if (!targetRowIndex && (aiStatus !== "待解析" || execStatus === "已執行" || execStatus === "已忽略")) continue;

    var senderEmail = String(row[2] || "").trim().toLowerCase();
    var candidates = emailToStudents[senderEmail] || [];
    var subject = String(row[4] || "").trim();
    var body = String(row[5] || "").trim();

    var candidateSignups = {};
    candidates.forEach(function(nm) {
      var key = normalizeRegistrationName(nm);
      if (signupByStudent[key]) candidateSignups[nm] = signupByStudent[key];
    });

    var prompt =
      "你是補習班智慧排課系統的 AI 助理，請分析以下學生寄給老師的 Email，判斷對應的學生ID，並辨識信件中的「所有」操作項目（可能是請假 leave、選課 signup、或其他一般信件 other；**同一封信可以同時包含請假與選課、多門課程，或共用信箱的多位學生**）。\n\n" +
      "=== 系統即時資料 ===\n" +
      "● 寄件者 Email: " + senderEmail + "\n" +
      "● 此 Email 綁定的候選學生名單（可能有多位共用同一信箱）: " + JSON.stringify(candidates) + "\n" +
      "● 系統所有已註冊學生名單（備援參考）: " + JSON.stringify(allRegisteredStudents) + "\n" +
      "● 候選學生目前已報名課程與時段: " + JSON.stringify(candidateSignups) + "\n" +
      "● 系統所有可選課程名稱: " + JSON.stringify(availableCourses) + "\n" +
      "● 本季課表日期標題: " + JSON.stringify(headers) + "\n" +
      "● 每日上課時段: " + JSON.stringify(timeSlots) + "\n" +
      "● 目前各時段狀態: " + JSON.stringify(slotLiveStatusMap) + "\n\n" +
      "=== 學生信件 ===\n" +
      "主旨: " + subject + "\n" +
      "內容:\n" + body + "\n\n" +
      "=== 解析規則 ===\n" +
      "1. 【學生ID判斷（非常重要）】同一個 Gmail 可能有兩位以上學生共用！請務必結合信件主旨、內文署名、稱謂與各自已報名課程，判斷並輸出「完全符合系統名單」的學生ID（例如 \"王小明-0912345678\"）。若信件完全沒有線索且有多位候選學生、無法確定是哪一位，請回傳空字串 \"\"，切勿亂猜。\n" +
      "2. 【單信多項目拆單（非常重要）】如果同一封信同時包含「請假」與「選課」（例如換課／請假順便加課），或涉及不同課程、不同學生，請務必拆成 actions 陣列中的**多個獨立物件**，切勿把請假與選課混在同一個物件裡！若只有單一事項或一般信件，則回傳只有 1 個元素的陣列。\n" +
      "3. 每個物件的 actionType 只能是 \"leave\"（請假）、\"signup\"（選課/加課/預約時段）、\"other\"（詢問/繳費通知/閒聊/無法判斷）。\n" +
      "4. courseName 必須對應「系統所有可選課程名稱」中的精準字串（請假時請優先參考該生已報名課程）。\n" +
      "5. matchedSlots 每個元素必須精準符合「週X (M/D) HH:MM - HH:MM」格式。\n" +
      "6. 若是請假，請擷取 reason；若是其他、無法辨識學生或資訊不足無法確定時段，請於 summary 用繁體中文簡短說明原因與建議。\n" +
      "7. 僅輸出純 JSON（勿加 markdown 區塊）：\n" +
      "{\n" +
      "  \"actions\": [\n" +
      "    {\n" +
      "      \"studentName\": \"精準學生ID或空字串\",\n" +
      "      \"actionType\": \"leave|signup|other\",\n" +
      "      \"courseName\": \"精準課程名稱或空字串\",\n" +
      "      \"matchedSlots\": [\"週X (M/D) HH:MM - HH:MM\"],\n" +
      "      \"reason\": \"請假原因或空字串\",\n" +
      "      \"summary\": \"繁體中文簡短摘要與操作建議\"\n" +
      "    }\n" +
      "  ]\n" +
      "}";

    var aiRes = callGeminiJson_(apiKey, prompt, 0.1);
    if (!aiRes.success || !aiRes.data) {
      errorCount++;
      sheet.getRange(rowNum, 11, 1, 2).setValues([[aiRes.message || "AI 呼叫失敗", "無法解析"]]);
      continue;
    }

    var d = aiRes.data;
    var rawActions = [];
    if (Array.isArray(d.actions) && d.actions.length > 0) {
      rawActions = d.actions;
    } else if (Array.isArray(d) && d.length > 0) {
      rawActions = d;
    } else {
      rawActions = [d];
    }

    var actionableOnly = rawActions.filter(function(item) {
      var t = String((item && item.actionType) || "").trim().toLowerCase();
      return t === "leave" || t === "signup";
    });
    var normalizedActions = actionableOnly.length > 0 ? actionableOnly : [rawActions[0] || { actionType: "other", summary: "一般信件" }];
    if (normalizedActions.length > 6) {
      normalizedActions = normalizedActions.slice(0, 6);
    }

    var totalParts = normalizedActions.length;
    var modelSuffix = aiRes.modelUsed ? (" [" + aiRes.modelUsed + "]") : "";

    var buildParsedAction = function(item, partIdx) {
      var actionTypeRaw = String((item && item.actionType) || "other").trim().toLowerCase();
      var typeLabel = actionTypeRaw === "leave" ? "請假" : (actionTypeRaw === "signup" ? "選課" : "其他");
      var rawParsedStudent = String((item && item.studentName) || "").trim();
      var matchedExactStudent = rawParsedStudent ? (allRegisteredNormMap[normalizeRegistrationName(rawParsedStudent)] || "") : "";
      var finalStudent = matchedExactStudent || "待AI辨識";

      var parsedCourse = String((item && item.courseName) || "").trim();
      var parsedSlotsArr = Array.isArray(item && item.matchedSlots)
        ? item.matchedSlots.map(function(s) { return String(s || "").trim(); }).filter(Boolean)
        : (typeof (item && item.matchedSlots) === "string"
            ? String(item.matchedSlots).split("|").map(function(s) { return s.trim(); }).filter(Boolean)
            : []);
      var parsedSlots = parsedSlotsArr.join(" | ");
      var parsedReason = String((item && item.reason) || "").trim();
      var parsedSummary = String((item && item.summary) || "").trim();
      var isActionableType = (actionTypeRaw === "leave" || actionTypeRaw === "signup");
      var newAiStatus = "一般信件";
      if (isActionableType) {
        if (!matchedExactStudent) {
          newAiStatus = "無法解析";
          parsedSummary = "無法從內文確定學生ID（共用信箱或名單未匹配），請人工確認。" + (parsedSummary ? (" " + parsedSummary) : "");
        } else if (!parsedCourse || !parsedSlots) {
          newAiStatus = "無法解析";
        } else {
          newAiStatus = "已解析";
        }
      }
      var splitTag = totalParts > 1 ? ("[拆單 " + (partIdx + 1) + "/" + totalParts + "] ") : "";
      return {
        finalStudent: finalStudent,
        matchedExactStudent: matchedExactStudent,
        typeLabel: typeLabel,
        parsedCourse: parsedCourse,
        parsedSlots: parsedSlots,
        parsedReason: parsedReason,
        parsedSummary: splitTag + parsedSummary + modelSuffix,
        newAiStatus: newAiStatus,
        isActionableType: isActionableType
      };
    };

    var firstParsed = buildParsedAction(normalizedActions[0], 0);
    if (totalParts > 1 && !isAlreadySplitRow && baseMsgId) {
      var firstSplitId = baseMsgId + "#1";
      sheet.getRange(rowNum, 1).setValue(firstSplitId);
      existingMsgIdSet[firstSplitId] = true;
    }
    sheet.getRange(rowNum, 4).setValue(firstParsed.finalStudent);
    sheet.getRange(rowNum, 7, 1, 6).setValues([[
      firstParsed.typeLabel,
      firstParsed.parsedCourse,
      firstParsed.parsedSlots,
      firstParsed.parsedReason,
      firstParsed.parsedSummary,
      firstParsed.newAiStatus
    ]]);

    if (aiAutoApproveEnabled && firstParsed.newAiStatus === "已解析" && firstParsed.isActionableType && firstParsed.matchedExactStudent && execStatus !== "已執行" && execStatus !== "已忽略") {
      sheet.getRange(rowNum, 13).setValue(true);
      autoApprovedCount++;
      autoApprovedRowNums.push(rowNum);
    }

    if (totalParts > 1) {
      var extraRows = [];
      var extraRowNums = [];
      for (var ai = 1; ai < totalParts; ai++) {
        var splitId = baseMsgId + "#" + (ai + 1);
        if (existingMsgIdSet[splitId]) continue;
        existingMsgIdSet[splitId] = true;
        var parsedExtra = buildParsedAction(normalizedActions[ai], ai);
        var shouldAutoApproveExtra = !!(aiAutoApproveEnabled && parsedExtra.newAiStatus === "已解析" && parsedExtra.isActionableType && parsedExtra.matchedExactStudent);
        extraRows.push([
          splitId,
          row[1],
          row[2],
          parsedExtra.finalStudent,
          row[4],
          row[5],
          parsedExtra.typeLabel,
          parsedExtra.parsedCourse,
          parsedExtra.parsedSlots,
          parsedExtra.parsedReason,
          parsedExtra.parsedSummary,
          parsedExtra.newAiStatus,
          shouldAutoApproveExtra,
          "待審核",
          "",
          row[15] || ""
        ]);
        extraRowNums.push({ rowNum: appendRowCursor, autoApproved: shouldAutoApproveExtra });
        appendRowCursor++;
      }
      if (extraRows.length > 0) {
        sheet.getRange(extraRowNums[0].rowNum, 1, extraRows.length, GMAIL_INBOX_HEADERS_.length).setValues(extraRows);
        splitCount += extraRows.length;
        extraRowNums.forEach(function(info) {
          if (info.autoApproved) {
            autoApprovedCount++;
            autoApprovedRowNums.push(info.rowNum);
          }
        });
      }
    }

    analyzedCount++;
  }

  var autoExecutedCount = 0;
  var autoFailedCount = 0;
  var refreshed = false;
  if (autoApprovedCount > 0) {
    SpreadsheetApp.flush();
    var execRes = processApprovedGmailActionsCore_(ss, autoApprovedRowNums, true);
    autoExecutedCount = execRes.executedCount || 0;
    autoFailedCount = execRes.failedCount || 0;
    refreshed = !!execRes.refreshed;
  }

  return {
    success: true,
    analyzedCount: analyzedCount,
    splitCount: splitCount,
    errorCount: errorCount,
    autoApprovedCount: autoApprovedCount,
    autoExecutedCount: autoExecutedCount,
    autoFailedCount: autoFailedCount,
    refreshed: refreshed,
    items: getGmailInboxList_(ss)
  };
}

function setupHourlyGmailAiTrigger(shouldEnable) {
  var triggers = ScriptApp.getProjectTriggers();
  var existingCount = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "runHourlyGmailAiAutoSync") {
      if (!shouldEnable || existingCount >= 1) {
        try { ScriptApp.deleteTrigger(triggers[i]); } catch (e) {}
      } else {
        existingCount++;
      }
    }
  }
  if (shouldEnable && existingCount === 0) {
    ScriptApp.newTrigger("runHourlyGmailAiAutoSync")
      .timeBased()
      .everyHours(1)
      .create();
    Logger.log("已建立每小時 Gmail AI 自動讀取與解析觸發器！");
  }
}

function setupHourlyGmailAiTriggerFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ctx = getGmailExecutionContext_(ss);
  if (ctx.mode === "missing_teacher_gmail") {
    ui.alert("⚠️ 尚未設定老師 Gmail", "請先在 Config!B12 填入老師的 Gmail 地址，再啟動每小時自動讀取。", ui.ButtonSet.OK);
    return;
  }
  if (!ctx.isDirectMatch) {
    var choice = ui.alert(
      "⚠️ 目前帳號與 Config!B12 不同",
      "目前操作帳號：" + (ctx.execEmail || "未知") + "\n" +
      "Config!B12 老師 Gmail：" + ctx.teacherGmail + "\n\n" +
      "Google Apps Script 的每小時排程只能讀取「建立排程當下這個帳號」的 Gmail。\n" +
      "• 若要直接讀取老師信箱：請改由「" + ctx.teacherGmail + "」登入 Google 後，再回來點此選單。\n" +
      "• 若要繼續以目前帳號建立：程式只會抓取寄給／自動轉寄至 " + ctx.teacherGmail + " 的信件。\n\n" +
      "確定仍要以目前帳號建立排程嗎？",
      ui.ButtonSet.YES_NO
    );
    if (choice !== ui.Button.YES) return;
  }
  var configSheet = getSystemSheet_(ss, "Config");
  if (configSheet) {
    configSheet.getRange("A31").setValue("AI每小時自動讀取並解析Gmail(true/false)").setFontWeight("bold");
    configSheet.getRange("B31").setValue(true);
  }
  setupHourlyGmailAiTrigger(true);
  ui.alert(
    "✅ 已啟動每小時 Gmail AI 自動讀取",
    "排程帳號：" + (ctx.execEmail || "目前帳號") + "\n" +
    "目標老師信箱：" + ctx.teacherGmail + "\n" +
    "讀取模式：" + (ctx.isDirectMatch ? "直接讀取老師 Gmail" : "僅篩選寄給／轉寄至老師 Gmail 的信件"),
    ui.ButtonSet.OK
  );
}

function runHourlyGmailAiAutoSync() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { success: false, message: "Busy" };
  try {
    var cfg = getYearAndMonth();
    if (!cfg || !cfg.gmailAiHourlyEnabled) {
      return { success: true, disabledByConfig: true };
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var syncRes = syncStudentEmailsFromGmailCore_(ss, 40);
    if (!syncRes.success) {
      Logger.log("runHourlyGmailAiAutoSync 抓信失敗：" + (syncRes.message || ""));
      return syncRes;
    }
    var aiRes = analyzeGmailInboxWithAICore_(ss, null);
    var habitRes = null;
    if (cfg && cfg.courseOpened) {
      try {
        habitRes = analyzeStudentHabitsWithAICore_(ss, { forceAll: false, maxBatch: 12 });
      } catch (habitErr) {
        Logger.log("runHourlyGmailAiAutoSync 選課習慣統計略過：" + habitErr.toString());
      }
    }
    Logger.log("runHourlyGmailAiAutoSync 完成：" + JSON.stringify({
      teacherGmail: syncRes.teacherGmail,
      executingGmail: syncRes.executingGmail,
      matchMode: syncRes.matchMode,
      fetched: syncRes.fetchedCount,
      analyzed: aiRes.analyzedCount,
      autoApproved: aiRes.autoApprovedCount,
      autoExecuted: aiRes.autoExecutedCount,
      habitsAnalyzed: habitRes ? (habitRes.analyzedCount || 0) : 0
    }));
    return {
      success: !!aiRes.success,
      fetchedCount: syncRes.fetchedCount || 0,
      analyzedCount: aiRes.analyzedCount || 0,
      autoApprovedCount: aiRes.autoApprovedCount || 0,
      autoExecutedCount: aiRes.autoExecutedCount || 0,
      habitsAnalyzedCount: habitRes ? (habitRes.analyzedCount || 0) : 0,
      refreshed: !!aiRes.refreshed,
      teacherGmail: syncRes.teacherGmail || "",
      executingGmail: syncRes.executingGmail || "",
      matchMode: syncRes.matchMode || "",
      message: aiRes.message || syncRes.notice || ""
    };
  } catch (err) {
    Logger.log("runHourlyGmailAiAutoSync 異常：" + err.toString());
    return { success: false, message: err.toString() };
  } finally {
    lock.releaseLock();
  }
}

function processApprovedGmailActionsCore_(targetSs, targetRowIndex, fullCalendarSync) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureGmailInboxSheet_(ss);
  if (sheet.getLastRow() < 2) {
    return { success: true, executedCount: 0, failedCount: 0, skippedCount: 0, refreshed: false, items: [] };
  }

  var tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || "Asia/Taipei";
  var nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm");
  var pricingData = getPricingDataForJson() || [];
  var totalRows = sheet.getLastRow() - 1;
  var allValues = sheet.getRange(2, 1, totalRows, GMAIL_INBOX_HEADERS_.length).getValues();

  var executedCount = 0;
  var failedCount = 0;
  var skippedCount = 0;
  var targetRowSet = null;
  if (Array.isArray(targetRowIndex)) {
    targetRowSet = {};
    targetRowIndex.forEach(function(rn) {
      var parsedRn = parseInt(rn, 10);
      if (parsedRn > 0) targetRowSet[parsedRn] = true;
    });
  } else if (targetRowIndex) {
    targetRowSet = {};
    targetRowSet[parseInt(targetRowIndex, 10)] = true;
  }

  for (var i = 0; i < allValues.length; i++) {
    var rowNum = i + 2;
    if (targetRowSet && !targetRowSet[rowNum]) continue;

    var row = allValues[i];
    var isApproved = isCellApprovedTrue_(row[12]);
    var execStatus = String(row[13] || "待審核").trim();
    if (!isApproved || execStatus === "已執行" || execStatus === "已忽略") {
      skippedCount++;
      continue;
    }

    var senderEmail = String(row[2] || "").trim().toLowerCase();
    var studentName = String(row[3] || "").trim();
    var aiType = String(row[6] || "").trim();
    var aiCourse = String(row[7] || "").trim();
    var aiSlotsStr = String(row[8] || "").trim();
    var aiReason = String(row[9] || "").trim() || "Email 申請（教師核准）";

    if (!studentName || studentName.indexOf("待AI辨識") === 0) {
      sheet.getRange(rowNum, 14, 1, 2).setValues([["執行失敗", "無法識別學生ID，請先執行 AI 解析或手動填入 (" + nowStr + ")"]]);
      failedCount++;
      continue;
    }

    var slots = aiSlotsStr.split("|").map(function(s) { return s.trim(); }).filter(Boolean);
    if (!studentName || !aiCourse || slots.length === 0) {
      sheet.getRange(rowNum, 14, 1, 2).setValues([["執行失敗", "缺少學生ID、課程或有效時段，請先解析或手動補齊 (" + nowStr + ")"]]);
      failedCount++;
      continue;
    }

    if (aiType === "請假" || aiType.toLowerCase() === "leave") {
      try {
        var leaveSheet = getSystemSheet_(ss, "Leaves");
        if (!leaveSheet) {
          leaveSheet = ss.insertSheet("Leaves");
          leaveSheet.appendRow(["提交時間", "學生姓名", "信箱", "請假日期時段", "請假課程", "請假原因", "審核狀態"]);
        }
        var transMap = getDynamicCourseTranslationMap_(ss);
        var existingSet = buildActiveLeaveSlotSet_(leaveSheet, studentName, aiCourse, transMap);
        var rowsToAdd = [];
        var dupCount = 0;

        slots.forEach(function(slotStr) {
          var normKey = normalizeSlotName(slotStr);
          if (existingSet && existingSet[normKey]) {
            dupCount++;
            return;
          }
          rowsToAdd.push([new Date(), studentName, senderEmail, slotStr, aiCourse, aiReason, "已核准"]);
        });

        if (rowsToAdd.length === 0 && dupCount > 0) {
          sheet.getRange(rowNum, 14, 1, 2).setValues([["已執行", "略過重複請假紀錄（原已存在）(" + nowStr + ")"]]);
          executedCount++;
        } else if (rowsToAdd.length > 0) {
          var lStart = leaveSheet.getLastRow() + 1;
          leaveSheet.getRange(lStart, 1, rowsToAdd.length, 7).setValues(rowsToAdd);
          var resMsg = "已核准請假 " + rowsToAdd.length + " 堂（" + aiCourse + "）";
          if (dupCount > 0) resMsg += "，略過重複 " + dupCount + " 堂";
          sheet.getRange(rowNum, 14, 1, 2).setValues([["已執行", resMsg + " (" + nowStr + ")"]]);
          executedCount++;
        } else {
          sheet.getRange(rowNum, 14, 1, 2).setValues([["執行失敗", "沒有可寫入的請假時段 (" + nowStr + ")"]]);
          failedCount++;
        }
      } catch (leaveErr) {
        sheet.getRange(rowNum, 14, 1, 2).setValues([["執行失敗", "請假寫入錯誤：" + leaveErr.toString() + " (" + nowStr + ")"]]);
        failedCount++;
      }
    } else if (aiType === "選課" || aiType.toLowerCase() === "signup") {
      try {
        var signupCourseStr = normalizeGmailCourseForSignup_(aiCourse, pricingData);
        var signupRes = submitSignupFromWeb({
          name: studentName,
          email: senderEmail,
          classType: signupCourseStr,
          slots: slots.join(" | "),
          isTeacherOverride: true,
          clientTime: new Date().toISOString()
        });
        if (signupRes && signupRes.status === "success") {
          var okCount = (signupRes.successfulSlots || []).length;
          var conflictCount = (signupRes.conflictedSlots || []).length;
          var msg = "已新增選課 " + okCount + " 堂（" + signupCourseStr + "）";
          if (conflictCount > 0) {
            msg += "；衝突略過 " + conflictCount + " 堂";
          }
          sheet.getRange(rowNum, 14, 1, 2).setValues([["已執行", msg + " (" + nowStr + ")"]]);
          executedCount++;
        } else {
          var failDetail = (signupRes && signupRes.conflictedSlots && signupRes.conflictedSlots.length > 0)
            ? signupRes.conflictedSlots.map(function(c) { return c.msgZh || c.slot; }).join("、")
            : ((signupRes && signupRes.message) || "時段衝突或無可選時段");
          sheet.getRange(rowNum, 14, 1, 2).setValues([["執行失敗", "選課失敗：" + failDetail + " (" + nowStr + ")"]]);
          failedCount++;
        }
      } catch (signupErr) {
        sheet.getRange(rowNum, 14, 1, 2).setValues([["執行失敗", "選課寫入錯誤：" + signupErr.toString() + " (" + nowStr + ")"]]);
        failedCount++;
      }
    } else {
      sheet.getRange(rowNum, 14, 1, 2).setValues([["執行失敗", "此信件類型為「" + aiType + "」，非請假或選課項目 (" + nowStr + ")"]]);
      failedCount++;
    }
  }

  var refreshed = false;
  if (executedCount > 0) {
    try {
      SpreadsheetApp.flush();
      if (fullCalendarSync === false) {
        syncWeeklyStatusCore_(false, ss);
      } else {
        syncWeeklyStatus(true);
      }
      refreshed = true;
    } catch (syncErr) {
      Logger.log("processApprovedGmailActionsCore_ 刷新失敗: " + syncErr.toString());
    }
  }

  return {
    success: true,
    executedCount: executedCount,
    failedCount: failedCount,
    skippedCount: skippedCount,
    refreshed: refreshed,
    items: getGmailInboxList_(ss)
  };
}

// --- 試算表上方選單入口 ---
function syncStudentEmailsFromGmailFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var res = syncStudentEmailsFromGmailCore_(SpreadsheetApp.getActiveSpreadsheet(), 40);
  if (!res.success) {
    ui.alert("⚠️ 抓取失敗", res.message || "未知錯誤", ui.ButtonSet.OK);
    return;
  }
  ui.alert(
    "📥 Gmail 學生信件抓取完成",
    "目標老師信箱：" + (res.teacherGmail || "—") +
    "\n目前執行帳號：" + (res.executingGmail || "—") +
    "\n讀取模式：" + (res.matchMode === "direct_match" ? "直接讀取老師 Gmail" : "僅篩選寄給／轉寄給老師 Gmail") +
    "\n\n新增匯入：" + res.fetchedCount + " 封\n略過重複：" + res.skippedDuplicateCount + " 封\n符合學生信箱數：" + res.matchedEmailCount + " 位" +
    (res.notice ? ("\n\nℹ️ 提醒：" + res.notice) : "") +
    "\n\n請查看「GmailInboxAI」工作表，接著可執行 AI 解析。",
    ui.ButtonSet.OK
  );
}

function analyzeGmailInboxWithAIFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var res = analyzeGmailInboxWithAICore_(SpreadsheetApp.getActiveSpreadsheet(), null);
  if (!res.success) {
    ui.alert("⚠️ AI 解析失敗", res.message || "未知錯誤", ui.ButtonSet.OK);
    return;
  }
  ui.alert(
    "🤖 AI 解析完成",
    "成功解析：" + res.analyzedCount + " 封\n解析失敗：" + res.errorCount + " 封\n\n確認內容後，請將「同意執行」欄位勾選或填入 \"true\"，再執行同步。",
    ui.ButtonSet.OK
  );
}

function processApprovedGmailActionsFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var res = processApprovedGmailActionsCore_(SpreadsheetApp.getActiveSpreadsheet(), null, true);
  if (!res.success) {
    ui.alert("⚠️ 執行失敗", res.message || "未知錯誤", ui.ButtonSet.OK);
    return;
  }
  ui.alert(
    "⚡ 同意(\"true\")項目執行完成",
    "成功執行：" + res.executedCount + " 筆\n執行失敗：" + res.failedCount + " 筆\n略過（未勾選或已完成）：" + res.skippedCount + " 筆\n試算表刷新：" + (res.refreshed ? "✅ 已完成全部同步與帳單重算" : "無須刷新"),
    ui.ButtonSet.OK
  );
}

// --- 網頁教師後台 RPC 入口 ---
function getGmailInboxDataFromAdmin(pwd) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return { success: true, items: getGmailInboxList_(ss) };
}

function syncStudentEmailsFromGmailFromAdmin(pwd, maxThreads) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };
  return syncStudentEmailsFromGmailCore_(SpreadsheetApp.getActiveSpreadsheet(), maxThreads);
}

function analyzeGmailInboxWithAIFromAdmin(pwd, rowIndex) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };
  return analyzeGmailInboxWithAICore_(SpreadsheetApp.getActiveSpreadsheet(), rowIndex || null);
}

function setGmailInboxApprovalFromAdmin(pwd, rowIndex, approved, ignoreRow) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureGmailInboxSheet_(ss);
  var rIdx = parseInt(rowIndex, 10);
  if (!rIdx || rIdx < 2 || rIdx > sheet.getLastRow()) {
    return { success: false, message: "找不到該筆信件資料。" };
  }

  if (ignoreRow === true) {
    sheet.getRange(rIdx, 13, 1, 2).setValues([[false, "已忽略"]]);
  } else {
    var flag = isCellApprovedTrue_(approved);
    sheet.getRange(rIdx, 13).setValue(flag);
    var curExec = String(sheet.getRange(rIdx, 14).getValue() || "").trim();
    if (curExec === "已忽略" || curExec === "執行失敗") {
      sheet.getRange(rIdx, 14).setValue("待審核");
    }
  }
  SpreadsheetApp.flush();
  return { success: true, items: getGmailInboxList_(ss) };
}

function processApprovedGmailActionsFromAdmin(pwd, rowIndex) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };
  return processApprovedGmailActionsCore_(SpreadsheetApp.getActiveSpreadsheet(), rowIndex || null, true);
}

// ==========================================
// ✨ AI 學生選課習慣統計（寫入 Registration Successful J/K 欄）
// 依 Config!B33（老師是否已開好課）開關執行，查詢 Signups + Gmail + 本季課表
// ==========================================
function normalizeWeekdayTag_(rawText) {
  var s = String(rawText || "").replace(/\s+/g, "").replace("星期", "週").replace("禮拜", "週").trim();
  if (/週一|Mon/i.test(s)) return "週一";
  if (/週二|Tue/i.test(s)) return "週二";
  if (/週三|Wed/i.test(s)) return "週三";
  if (/週四|Thu/i.test(s)) return "週四";
  if (/週五|Fri/i.test(s)) return "週五";
  if (/週六|Sat/i.test(s)) return "週六";
  if (/週日|週天|Sun/i.test(s)) return "週日";
  return "";
}

function normalizeTimeRangeKey_(rawTime) {
  return String(rawTime || "").replace(/[～~—–－]/g, "-").replace(/\s+/g, "").trim();
}

function buildOpenSlotsLookupForHabits_(timetableData, transMap) {
  var headers = (timetableData && timetableData.headers) || [];
  var timeSlots = (timetableData && timetableData.timeSlots) || [];
  var masterMatrix = (timetableData && timetableData.matrix) || [];
  var statusMatrix = (timetableData && timetableData.statusMatrix) || [];
  var openWeekdayTimesMap = {}; // weekday -> { timeNorm: displayTime }
  var openWeekdayTimes = {};    // weekday -> [ "16:00 - 17:00", ... ] (無日期、無報名狀態字)
  var slotEntries = [];         // 供程式依 AI 回傳的星期/時段精準篩選空檔
  var validSlotMap = {};

  for (var c = 0; c < headers.length; c++) {
    var dayLabel = String(headers[c] || "").replace("星期", "週").trim();
    var weekday = normalizeWeekdayTag_(dayLabel);
    for (var r = 0; r < timeSlots.length; r++) {
      var timeLabel = String(timeSlots[r] || "").trim();
      var mVal = (masterMatrix[r] && masterMatrix[r][c]) ? String(masterMatrix[r][c]).trim() : "不開放";
      var sVal = (statusMatrix[r] && statusMatrix[r][c]) ? String(statusMatrix[r][c]).trim() : "";
      var effective = sVal || ((mVal === "有空" || mVal === "1" || mVal === "true") ? "有空" : mVal);
      if (!effective || effective === "不開放" || effective === "客滿" || effective.indexOf("已額滿") === 0 || effective === "0" || effective === "false") continue;

      var timeNorm = normalizeTimeRangeKey_(timeLabel);
      var canonical = dayLabel + " " + timeLabel;
      var baseEffective = effective.replace(/\s*\(.*\)$/, "").trim();
      var isFree = (effective === "有空" || effective === "可選課" || baseEffective === "有空" || baseEffective === "可選課");
      var slotCourseNorm = isFree ? "" : normalizeCourseNameForRule(baseEffective, transMap);

      slotEntries.push({
        canonical: canonical,
        weekday: weekday,
        timeLabel: timeLabel,
        timeNorm: timeNorm,
        isFree: isFree,
        slotCourseNorm: slotCourseNorm
      });
      validSlotMap[normalizeSlotName(canonical)] = { canonical: canonical, effective: effective };

      if (weekday && timeNorm) {
        if (!openWeekdayTimesMap[weekday]) openWeekdayTimesMap[weekday] = {};
        if (!openWeekdayTimesMap[weekday][timeNorm]) openWeekdayTimesMap[weekday][timeNorm] = timeLabel;
      }
    }
  }

  var wdOrder = ["週一", "週二", "週三", "週四", "週五", "週六", "週日"];
  wdOrder.forEach(function(wd) {
    if (!openWeekdayTimesMap[wd]) return;
    openWeekdayTimes[wd] = Object.keys(openWeekdayTimesMap[wd]).sort().map(function(k) {
      return openWeekdayTimesMap[wd][k];
    });
  });

  return {
    openWeekdayTimes: openWeekdayTimes,
    slotEntries: slotEntries,
    validSlotMap: validSlotMap
  };
}

function matchOpenSlotsByHabit_(openInfo, validatedCourse, preferredWeekdays, preferredTimes, maxSlots, transMap) {
  var entries = (openInfo && openInfo.slotEntries) || [];
  if (!entries.length) return [];

  var wdSet = {};
  (Array.isArray(preferredWeekdays) ? preferredWeekdays : []).forEach(function(w) {
    var nw = normalizeWeekdayTag_(w);
    if (nw) wdSet[nw] = true;
  });
  var timeSet = {};
  (Array.isArray(preferredTimes) ? preferredTimes : []).forEach(function(t) {
    var nt = normalizeTimeRangeKey_(t);
    if (nt) timeSet[nt] = true;
  });

  var hasWdFilter = Object.keys(wdSet).length > 0;
  var hasTimeFilter = Object.keys(timeSet).length > 0;
  if (!hasWdFilter && !hasTimeFilter) return [];

  var courseNorm = validatedCourse ? normalizeCourseNameForRule(validatedCourse, transMap) : "";
  var limit = parseInt(maxSlots, 10);
  if (!limit || limit < 1) limit = 12;
  if (limit > 16) limit = 16;

  var matched = [];
  var seen = {};
  for (var i = 0; i < entries.length; i++) {
    var e = entries[i];
    if (hasWdFilter && !wdSet[e.weekday]) continue;
    if (hasTimeFilter && !timeSet[e.timeNorm]) continue;
    if (!e.isFree && (!courseNorm || e.slotCourseNorm !== courseNorm)) continue;
    if (seen[e.canonical]) continue;
    seen[e.canonical] = true;
    matched.push(e.canonical);
    if (matched.length >= limit) break;
  }
  return matched;
}

function getStudentHabitGmailSnippets_(studentName, studentEmail, gmailCtx, inboxByStudent, inboxByEmail) {
  var snippets = [];
  var seen = {};
  var addSnippet = function(text) {
    var clean = String(text || "").replace(/\s+/g, " ").trim();
    if (!clean) return;
    if (clean.length > 220) clean = clean.slice(0, 220) + "…";
    if (!seen[clean]) {
      seen[clean] = true;
      snippets.push(clean);
    }
  };

  var sKey = normalizeRegistrationName(studentName);
  var eKey = String(studentEmail || "").trim().toLowerCase();
  (inboxByStudent[sKey] || []).slice(-5).forEach(addSnippet);
  if (eKey && eKey !== "teacher") {
    (inboxByEmail[eKey] || []).slice(-3).forEach(addSnippet);
  }

  // 效能優化：若 GmailInboxAI 已有該學生信件紀錄，略過重複的 GmailApp.search() 網路查詢
  if (snippets.length === 0 && gmailCtx && gmailCtx.teacherGmail && eKey && eKey.indexOf("@") !== -1) {
    try {
      var q = gmailCtx.isDirectMatch
        ? ("(from:" + eKey + " OR to:" + eKey + ") -in:spam -in:trash")
        : ("(from:" + eKey + " OR to:" + eKey + ") (to:" + gmailCtx.teacherGmail + " OR deliveredto:" + gmailCtx.teacherGmail + " OR cc:" + gmailCtx.teacherGmail + ") -in:spam -in:trash");
      var threads = GmailApp.search(q, 0, 2);
      for (var t = 0; t < threads.length; t++) {
        var msgs = threads[t].getMessages();
        var msg = msgs[msgs.length - 1];
        if (!msg) continue;
        if (!isMessageDeliveredToTeacher_(msg, gmailCtx)) continue;
        var subj = String(msg.getSubject() || "").trim();
        var plain = String(msg.getPlainBody() || "").replace(/\r?\n/g, " ").trim();
        if (plain.length > 180) plain = plain.slice(0, 180) + "…";
        addSnippet("[Gmail] " + subj + "：" + plain);
      }
    } catch (gErr) {
      Logger.log("getStudentHabitGmailSnippets_ Gmail 查詢略過 (" + studentName + "): " + gErr.toString());
    }
  }

  return snippets.slice(0, 6);
}

function listApprovedStudentsForAdmin_(approvedSheet) {
  var list = [];
  if (!approvedSheet || approvedSheet.getLastRow() < 2) return list;
  var aData = approvedSheet.getDataRange().getValues();
  for (var ai = 1; ai < aData.length; ai++) {
    var sName = aData[ai][0] ? aData[ai][0].toString().trim() : "";
    if (!sName) continue;
    list.push({
      rowIndex: ai + 1,
      name: sName,
      email: aData[ai][1] ? aData[ai][1].toString().trim() : "",
      allowedCourses: aData[ai][7] ? aData[ai][7].toString().trim() : "",
      emailLang: aData[ai][8] ? aData[ai][8].toString().trim() : "中英文",
      habitNote: aData[ai][9] ? aData[ai][9].toString().trim() : "",
      habitSlots: aData[ai][10] ? aData[ai][10].toString().trim() : ""
    });
  }
  return list;
}

function analyzeStudentHabitsWithAICore_(targetSs, options) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  options = options || {};
  var targetStudentName = String(options.studentName || "").trim();
  var targetStudentKey = targetStudentName ? normalizeRegistrationName(targetStudentName) : "";
  var forceAll = options.forceAll === true;
  var maxBatch = parseInt(options.maxBatch, 10) || (targetStudentKey ? 1 : 12);

  var configSheet = getSystemSheet_(ss, "Config");
  if (!configSheet) { getYearAndMonth(ss); configSheet = getSystemSheet_(ss, "Config"); }
  ensureConfigRows_(configSheet);
  var rawCourseOpened = configSheet.getRange("B33").getValue();
  var courseOpened = (rawCourseOpened === true || String(rawCourseOpened).trim().toLowerCase() === "true");
  if (!courseOpened) {
    return {
      success: false,
      disabledByConfig: true,
      message: "Config!B33「老師是否已開好課」尚未設為 true。請先確認本季課表已開好課，並於系統設定開啟後再執行 AI 選課習慣統計。"
    };
  }

  var apiKey = String(configSheet.getRange("B21").getValue() || "").trim();
  if (!apiKey) {
    return { success: false, message: "後台尚未設定 Gemini API Key，請先至系統設定（Config!B21）填寫金鑰。" };
  }

  var sheets = ensureRegistrationSheets();
  var approvedSheet = sheets.approved;
  if (!approvedSheet || approvedSheet.getLastRow() < 2) {
    return { success: true, analyzedCount: 0, skippedCount: 0, errorCount: 0, approvedStudents: [] };
  }

  var pricingData = getPricingDataForJson() || [];
  var transMap = getDynamicCourseTranslationMap_(ss, pricingData);
  // 每門課僅保留單一代表名稱（優先英文，避免重複塞入中英文課名浪費 token）
  var availableCourses = [];
  var courseLookupByNorm = {};
  var seenCourseNorm = {};
  if (pricingData.length > 1) {
    for (var pi = 1; pi < pricingData.length; pi++) {
      var en = String(pricingData[pi][0] || "").trim();
      var zh = String(pricingData[pi][1] || "").trim();
      var canonicalCourse = en || zh;
      if (!canonicalCourse) continue;
      var cNorm = normalizeCourseNameForRule(canonicalCourse, transMap);
      if (!seenCourseNorm[cNorm]) {
        seenCourseNorm[cNorm] = true;
        availableCourses.push(canonicalCourse);
      }
      if (en) courseLookupByNorm[normalizeCourseNameForRule(en, transMap)] = canonicalCourse;
      if (zh) courseLookupByNorm[normalizeCourseNameForRule(zh, transMap)] = canonicalCourse;
    }
  }

  var timetableData = getTimetableDataForJson() || {};
  var openInfo = buildOpenSlotsLookupForHabits_(timetableData, transMap);

  // 彙整 Signups 歷史
  var signupByStudent = {};
  var signupSheet = getSystemSheet_(ss, "Signups");
  if (signupSheet && signupSheet.getLastRow() > 1) {
    var sData = signupSheet.getDataRange().getValues();
    for (var si = 1; si < sData.length; si++) {
      var sTime = sData[si][0] instanceof Date ? Utilities.formatDate(sData[si][0], Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd") : String(sData[si][0] || "").trim();
      var sName = String(sData[si][1] || "").trim();
      var sCourse = String(sData[si][3] || "").trim().replace(/\s*\(\$[^)]*\)$/, "");
      var sSlots = String(sData[si][4] || "").trim();
      if (!sName || !sSlots) continue;
      var sKey = normalizeRegistrationName(sName);
      if (!signupByStudent[sKey]) signupByStudent[sKey] = [];
      signupByStudent[sKey].push((sTime ? ("[" + sTime + "] ") : "") + sCourse + ": " + sSlots);
    }
  }

  // 彙整 GmailInboxAI 信件摘要（優先使用，免重複打 Gmail API）
  var inboxByStudent = {};
  var inboxByEmail = {};
  var inboxSheet = getSystemSheet_(ss, "GmailInboxAI");
  if (inboxSheet && inboxSheet.getLastRow() > 1) {
    var gData = inboxSheet.getRange(2, 1, inboxSheet.getLastRow() - 1, GMAIL_INBOX_HEADERS_.length).getValues();
    for (var gi = 0; gi < gData.length; gi++) {
      var gEmail = String(gData[gi][2] || "").trim().toLowerCase();
      var gStu = String(gData[gi][3] || "").trim();
      var gSubj = String(gData[gi][4] || "").trim();
      var gBody = String(gData[gi][5] || "").trim();
      var gType = String(gData[gi][6] || "").trim();
      var gSlots = String(gData[gi][8] || "").trim();
      var snippet = "[" + (gType || "信件") + "] " + gSubj + (gSlots ? (" (" + gSlots + ")") : "") + "：" + gBody.slice(0, 140);
      if (gStu && gStu.indexOf("待AI辨識") !== 0) {
        var gk = normalizeRegistrationName(gStu);
        if (!inboxByStudent[gk]) inboxByStudent[gk] = [];
        inboxByStudent[gk].push(snippet);
      }
      if (gEmail) {
        if (!inboxByEmail[gEmail]) inboxByEmail[gEmail] = [];
        inboxByEmail[gEmail].push(snippet);
      }
    }
  }

  var gmailCtx = getGmailExecutionContext_(ss);
  var lastRow = approvedSheet.getLastRow();
  var aData = approvedSheet.getRange(2, 1, lastRow - 1, 11).getValues();
  var jkValues = aData.map(function(r) { return [r[9], r[10]]; });
  var dirtyJK = false;

  var analyzedCount = 0;
  var skippedCount = 0;
  var errorCount = 0;
  var batchTargets = [];
  var batchTargetByKey = {};

  for (var i = 0; i < aData.length; i++) {
    if (batchTargets.length >= maxBatch) break;
    var stuName = String(aData[i][0] || "").trim();
    if (!stuName) continue;
    var stuKey = normalizeRegistrationName(stuName);
    if (targetStudentKey && stuKey !== targetStudentKey) continue;

    var existingHabitJson = String(aData[i][10] || "").trim();
    if (!targetStudentKey && !forceAll && existingHabitJson) {
      skippedCount++;
      continue;
    }

    var allowedRaw = String(aData[i][7] || "").trim();
    var isBlockedAll = (allowedRaw.toUpperCase() === "NONE" || allowedRaw === "禁止選課");
    if (isBlockedAll) {
      jkValues[i] = ["此學生目前設為禁止選課，略過預選。", ""];
      dirtyJK = true;
      skippedCount++;
      continue;
    }

    var stuEmail = String(aData[i][1] || "").trim().toLowerCase();
    var rawExistingHabitNote = String(aData[i][9] || "").trim();
    var existingHabitNote = (rawExistingHabitNote.indexOf("AI 統計失敗") === 0 || rawExistingHabitNote.indexOf("此學生目前設為禁止選課") === 0)
      ? ""
      : rawExistingHabitNote;

    var allowedList = allowedRaw ? allowedRaw.split(",").map(function(x) { return x.trim(); }).filter(Boolean) : [];
    var stuAllowedCanonical = [];
    var seenStuAllowed = {};
    allowedList.forEach(function(cn) {
      var norm = normalizeCourseNameForRule(cn, transMap);
      var canon = courseLookupByNorm[norm] || cn;
      if (!seenStuAllowed[canon]) {
        seenStuAllowed[canon] = true;
        stuAllowedCanonical.push(canon);
      }
    });

    var stuSignups = (signupByStudent[stuKey] || []).slice(-8);
    var stuGmails = getStudentHabitGmailSnippets_(stuName, stuEmail, gmailCtx, inboxByStudent, inboxByEmail);

    // 若完全沒有既有文字說明、Signups、Gmail，直接免叫 AI 寫入空結果
    if (!existingHabitNote && stuSignups.length === 0 && stuGmails.length === 0) {
      jkValues[i] = [
        "尚無足夠選課紀錄與信件可供統計。",
        JSON.stringify({ course: "", slots: [], noteEn: "Not enough past signups or emails to analyze yet." })
      ];
      dirtyJK = true;
      skippedCount++;
      continue;
    }

    var entryObj = {
      idx: i,
      stuName: stuName,
      stuKey: stuKey,
      hasAllowedRestriction: allowedList.length > 0,
      stuAllowedCanonical: stuAllowedCanonical,
      promptPayload: { id: stuName }
    };
    if (stuAllowedCanonical.length > 0) entryObj.promptPayload.allowed = stuAllowedCanonical;
    if (existingHabitNote) entryObj.promptPayload.prevNote = existingHabitNote;
    if (stuSignups.length > 0) entryObj.promptPayload.signups = stuSignups;
    if (stuGmails.length > 0) entryObj.promptPayload.gmail = stuGmails;

    batchTargets.push(entryObj);
    batchTargetByKey[stuKey] = entryObj;
  }

  if (batchTargets.length > 0) {
    var promptStudents = batchTargets.map(function(t) { return t.promptPayload; });
    var prompt =
      "你是補習班智慧排課系統的 AI 助理。老師已完成本季開課，請「一次批次」綜合分析下列每位學生的既有選課習慣(prevNote)、Signups 紀錄與 Gmail 摘要，整理每位學生的選課習慣（後續由程式依星期與時段自動配對實際空檔，你不用列出日期）。\n\n" +
      "=== 全域可選課程（單一名稱）===\n" +
      JSON.stringify(availableCourses) + "\n\n" +
      "=== 本季開放之星期與時段範圍（不含日期與報名人數）===\n" +
      JSON.stringify(openInfo.openWeekdayTimes) + "\n\n" +
      "=== 待分析學生資料（若含 allowed 則僅限於 allowed 內選課，否則使用全域課程）===\n" +
      JSON.stringify(promptStudents) + "\n\n" +
      "=== 輸出規則 ===\n" +
      "1. 必須保留並處理每一位輸入的學生，id 原樣回傳。\n" +
      "2. habitNote：繁體中文 1～2 句簡潔說明該學生習慣（課程、星期、時段與限制／偏好）。\n" +
      "3. habitNoteEn：簡潔英文 1～2 句對應說明（不可含中文）。\n" +
      "4. course：從該學生可選課程挑出最常上／最適合的 1 門精準名稱，無法判斷回傳 \"\"。\n" +
      "5. preferredWeekdays：慣選星期陣列，例如 [\"週一\",\"週三\"]，只用 週一~週日；無法判斷回傳 []。\n" +
      "6. preferredTimes：慣選時段陣列（需對應上方開放時段格式，如 [\"16:00 - 17:00\"]）；無法判斷回傳 []。\n" +
      "7. maxSlots：若紀錄或信件明確限制總堂數填數字，否則填 0（代表符合習慣之當季空檔皆可預選）。\n" +
      "8. 僅輸出純 JSON（勿加 markdown 區塊）：\n" +
      "{\"students\":[{\"id\":\"...\",\"habitNote\":\"...\",\"habitNoteEn\":\"...\",\"course\":\"...\",\"preferredWeekdays\":[\"週一\"],\"preferredTimes\":[\"16:00 - 17:00\"],\"maxSlots\":0}]}";

    var aiRes = callGeminiJson_(apiKey, prompt, 0.1, { disableThinking: true });
    if (!aiRes.success || !aiRes.data) {
      errorCount += batchTargets.length;
      var failMsg = "AI 批次統計失敗：" + (aiRes.message || "無法連線");
      batchTargets.forEach(function(t) {
        jkValues[t.idx][0] = failMsg;
      });
      dirtyJK = true;
    } else {
      var modelSuffix = aiRes.modelUsed ? (" [" + aiRes.modelUsed + "]") : "";
      var outArr = Array.isArray(aiRes.data.students)
        ? aiRes.data.students
        : (Array.isArray(aiRes.data) ? aiRes.data : [aiRes.data]);
      var resultByKey = {};
      outArr.forEach(function(item) {
        if (!item || typeof item !== "object") return;
        var rawId = String(item.id || item.studentId || item.name || "").trim();
        var k = rawId ? normalizeRegistrationName(rawId) : "";
        if (k) resultByKey[k] = item;
        else if (batchTargets.length === 1) resultByKey[batchTargets[0].stuKey] = item;
      });

      batchTargets.forEach(function(t) {
        var d = resultByKey[t.stuKey];
        if (!d) {
          errorCount++;
          jkValues[t.idx][0] = "AI 統計失敗：批次結果未包含此學生" + modelSuffix;
          dirtyJK = true;
          return;
        }

        var rawCourse = String(d.course || "").trim();
        var validatedCourse = "";
        if (rawCourse) {
          var normC = normalizeCourseNameForRule(rawCourse, transMap);
          var allowedNormSet = {};
          if (t.hasAllowedRestriction) {
            t.stuAllowedCanonical.forEach(function(cn) { allowedNormSet[normalizeCourseNameForRule(cn, transMap)] = cn; });
            if (allowedNormSet[normC]) validatedCourse = allowedNormSet[normC];
          } else if (courseLookupByNorm[normC]) {
            validatedCourse = courseLookupByNorm[normC];
          }
        }

        var validSlots = [];
        if (Array.isArray(d.preferredWeekdays) || Array.isArray(d.preferredTimes)) {
          validSlots = matchOpenSlotsByHabit_(openInfo, validatedCourse, d.preferredWeekdays, d.preferredTimes, d.maxSlots, transMap);
        } else if (Array.isArray(d.slots)) {
          // 相容舊格式
          var seenS = {};
          d.slots.forEach(function(s) {
            var nk = normalizeSlotName(String(s || "").trim());
            var m = openInfo.validSlotMap && openInfo.validSlotMap[nk];
            if (m && !seenS[nk]) { seenS[nk] = true; validSlots.push(m.canonical); }
          });
        }

        var rawHabitNote = String(d.habitNote || "").trim();
        var rawHabitNoteEn = String(d.habitNoteEn || "").trim();
        var courseEnLabel = validatedCourse ? ((transMap.zhToEn && transMap.zhToEn[validatedCourse]) || validatedCourse) : "";
        var finalNote = (rawHabitNote || (validSlots.length > 0 ? ("建議預選 " + (validatedCourse || "課程") + " 共 " + validSlots.length + " 堂。") : "尚無足夠資料可預選。")) + modelSuffix;
        var finalNoteEn = (rawHabitNoteEn || (validSlots.length > 0 ? ("Recommended " + validSlots.length + " open slot(s)" + (courseEnLabel ? (" for " + courseEnLabel) : "") + ".") : "Not enough data to pre-select yet.")) + modelSuffix;
        var habitJsonStr = (validatedCourse || validSlots.length > 0 || finalNoteEn)
          ? JSON.stringify({ course: validatedCourse, slots: validSlots, noteEn: finalNoteEn })
          : "";

        jkValues[t.idx] = [finalNote, habitJsonStr];
        dirtyJK = true;
        analyzedCount++;
      });
    }
  }

  if (dirtyJK && jkValues.length > 0) {
    approvedSheet.getRange(2, 10, jkValues.length, 2).setValues(jkValues);
  }

  SpreadsheetApp.flush();
  return {
    success: true,
    analyzedCount: analyzedCount,
    skippedCount: skippedCount,
    errorCount: errorCount,
    approvedStudents: listApprovedStudentsForAdmin_(approvedSheet)
  };
}

function analyzeStudentHabitsWithAIFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var res = analyzeStudentHabitsWithAICore_(SpreadsheetApp.getActiveSpreadsheet(), { forceAll: false, maxBatch: 12 });
  if (!res.success) {
    ui.alert("⚠️ 選課習慣統計未執行", res.message || "未知錯誤", ui.ButtonSet.OK);
    return;
  }
  ui.alert(
    "✨ AI 選課習慣統計完成",
    "本次批次分析：" + res.analyzedCount + " 位\n略過（已有資料／無紀錄／禁止選課）：" + res.skippedCount + " 位\n失敗：" + res.errorCount + " 位\n\n已寫入「Registration Successful」J 欄（選課習慣文字說明）與 K 欄（選課習慣）。",
    ui.ButtonSet.OK
  );
}

function analyzeStudentHabitsWithAIFromAdmin(pwd, opts) {
  var auth = verifyAdminAuth_(pwd);
  if (!auth.success) return { success: false, message: auth.message };
  return analyzeStudentHabitsWithAICore_(SpreadsheetApp.getActiveSpreadsheet(), opts || {});
}

// ==========================================
// 📖 閱讀與注音練習 (AI 故事 + 注音 + Google 語音朗讀/辨識)
// ==========================================

var PRACTICE_TW_CHAR_MAP_ = {"着":"著","为":"為","发":"發","门":"門","们":"們","这":"這","个":"個","么":"麼","来":"來","说":"說","对":"對","开":"開","关":"關","进":"進","还":"還","风":"風","飞":"飛","鸟":"鳥","鱼":"魚","马":"馬","车":"車","书":"書","学":"學","长":"長","见":"見","点":"點","电":"電","东":"東","红":"紅","绿":"綠","蓝":"藍","叶":"葉","树":"樹","园":"園","儿":"兒","头":"頭","边":"邊","欢":"歡","乐":"樂","声":"聲","响":"響","轻":"輕","热":"熱","觉":"覺","众":"眾","复":"復","历":"歷","愿":"願","画":"畫","变":"變","没":"沒","会":"會","样":"樣","经":"經","过":"過","让":"讓","认":"認","语":"語","话":"話","读":"讀","听":"聽","写":"寫","爱":"愛","亲":"親","师":"師","宝":"寶","贝":"貝","猫":"貓","鸡":"雞","鸭":"鴨","猪":"豬","虾":"蝦","龟":"龜","蚂":"螞","蚁":"蟻","桥":"橋","灯":"燈","墙":"牆","阳":"陽","阴":"陰","雾":"霧","闪":"閃","圆":"圓","国":"國","图":"圖","场":"場","块":"塊","坏":"壞","净":"淨","凉":"涼","准":"準","动":"動","劳":"勞","区":"區","医":"醫","双":"雙","丛":"叢","时":"時","间":"間","实":"實","现":"現","网":"網","线":"線","给":"給","统":"統","结":"結","约":"約","纸":"紙","练":"練","习":"習","笔":"筆","记":"記","岁":"歲","岛":"島","带":"帶","帮":"幫","广":"廣","庄":"莊","庆":"慶","应":"應","废":"廢","张":"張","弹":"彈","归":"歸","当":"當","录":"錄","总":"總","惊":"驚","态":"態","怀":"懷","怜":"憐","恋":"戀","耻":"恥","悦":"悅","悬":"懸","恼":"惱","恶":"惡","愤":"憤","懒":"懶","战":"戰","戏":"戲","户":"戶","扑":"撲","执":"執","扩":"擴","扫":"掃","扬":"揚","扰":"擾","抚":"撫","抛":"拋","抢":"搶","护":"護","报":"報","担":"擔","拟":"擬","拥":"擁","拨":"撥","择":"擇","挡":"擋","挣":"掙","挤":"擠","挥":"揮","损":"損","换":"換","据":"據","摆":"擺","摇":"搖","撑":"撐","攒":"攢","敌":"敵","数":"數","断":"斷","无":"無","旧":"舊","显":"顯","晓":"曉","晕":"暈","暂":"暫","术":"術","机":"機","杀":"殺","杂":"雜","权":"權","条":"條","杨":"楊","极":"極","构":"構","枪":"槍","标":"標","栋":"棟","栏":"欄","栖":"棲","梦":"夢","检":"檢","楼":"樓","横":"橫","樱":"櫻","欧":"歐","气":"氣","汇":"匯","汉":"漢","汤":"湯","泽":"澤","洁":"潔","浅":"淺","测":"測","济":"濟","浑":"渾","浓":"濃","润":"潤","涨":"漲","温":"溫","湿":"溼","滚":"滾","满":"滿","滤":"濾","滥":"濫","滨":"濱","滩":"灘","灭":"滅","灵":"靈","灾":"災","灿":"燦","炉":"爐","炼":"煉","烂":"爛","烧":"燒","爷":"爺","牵":"牽","独":"獨","狭":"狹","猎":"獵","献":"獻","环":"環","疗":"療","疯":"瘋","盖":"蓋","盘":"盤","盗":"盜","监":"監","矿":"礦","码":"碼","确":"確","礼":"禮","离":"離","种":"種","积":"積","称":"稱","稳":"穩","穷":"窮","窝":"窩","竖":"豎","竞":"競","笼":"籠","简":"簡","篮":"籃","紧":"緊","纠":"糾","纤":"纖","级":"級","纪":"紀","纬":"緯","纯":"純","纱":"紗","纲":"綱","纳":"納","纵":"縱","纷":"紛","纹":"紋","纺":"紡","纽":"紐","组":"組","细":"細","织":"織","终":"終","绑":"綁","绕":"繞","绘":"繪","络":"絡","绝":"絕","绞":"絞","绪":"緒","续":"續","维":"維","绵":"綿","综":"綜","绽":"綻","缀":"綴","缆":"纜","缘":"緣","编":"編","缓":"緩","缝":"縫","缠":"纏","缩":"縮","缴":"繳","罗":"羅","罚":"罰","罢":"罷","耸":"聳","联":"聯","聪":"聰","职":"職","肃":"肅","胆":"膽","胜":"勝","脏":"髒","脑":"腦","脚":"腳","脱":"脫","脸":"臉","肠":"腸","腾":"騰","舰":"艦","艰":"艱","艳":"豔","艺":"藝","节":"節","苍":"蒼","苏":"蘇","苹":"蘋","荣":"榮","药":"藥","获":"獲","营":"營","萧":"蕭","葱":"蔥","虽":"雖","蚕":"蠶","补":"補","衬":"襯","裤":"褲","览":"覽","触":"觸","订":"訂","计":"計","讨":"討","训":"訓","议":"議","讯":"訊","讲":"講","讳":"諱","讶":"訝","许":"許","论":"論","讽":"諷","设":"設","访":"訪","证":"證","评":"評","识":"識","诉":"訴","词":"詞","译":"譯","试":"試","诗":"詩","诚":"誠","诞":"誕","询":"詢","该":"該","详":"詳","误":"誤","诱":"誘","请":"請","诸":"諸","课":"課","谁":"誰","调":"調","谅":"諒","谈":"談","谊":"誼","谋":"謀","谓":"謂","谜":"謎","谢":"謝","谣":"謠","谦":"謙","谨":"謹","谱":"譜","丰":"豐","负":"負","财":"財","责":"責","贤":"賢","败":"敗","账":"賬","货":"貨","质":"質","贩":"販","贪":"貪","贫":"貧","购":"購","贯":"貫","贴":"貼","贵":"貴","费":"費","贺":"賀","贼":"賊","资":"資","赋":"賦","赌":"賭","赏":"賞","赐":"賜","赔":"賠","赖":"賴","赚":"賺","赛":"賽","赞":"贊","赠":"贈","赢":"贏","赶":"趕","趋":"趨","躯":"軀","轨":"軌","转":"轉","轮":"輪","软":"軟","载":"載","轿":"轎","较":"較","辅":"輔","辆":"輛","辈":"輩","辉":"輝","辑":"輯","输":"輸","辞":"辭","辟":"闢","辩":"辯","达":"達","迁":"遷","迈":"邁","运":"運","远":"遠","违":"違","连":"連","迟":"遲","选":"選","逊":"遜","遗":"遺","遥":"遙","邓":"鄧","邮":"郵","邻":"鄰","郑":"鄭","钢":"鋼","钥":"鑰","钦":"欽","钱":"錢","铁":"鐵","铃":"鈴","铅":"鉛","铜":"銅","银":"銀","铺":"鋪","链":"鏈","销":"銷","锁":"鎖","锅":"鍋","锋":"鋒","锐":"銳","错":"錯","锡":"錫","键":"鍵","锦":"錦","镜":"鏡","镇":"鎮","闭":"閉","问":"問","闯":"闖","闲":"閒","闷":"悶","闹":"鬧","闻":"聞","阀":"閥","阁":"閣","阅":"閱","阐":"闡","阔":"闊","队":"隊","阵":"陣","阶":"階","际":"際","陆":"陸","陈":"陳","险":"險","随":"隨","隐":"隱","难":"難","雏":"雛","霉":"黴","静":"靜","页":"頁","顶":"頂","项":"項","顺":"順","须":"須","顽":"頑","顾":"顧","顿":"頓","颁":"頒","颂":"頌","预":"預","领":"領","颇":"頗","频":"頻","颗":"顆","题":"題","颜":"顏","额":"額","飘":"飄","饭":"飯","饮":"飲","饰":"飾","饱":"飽","饼":"餅","饿":"餓","馆":"館","驰":"馳","驱":"驅","驳":"駁","驴":"驢","驶":"駛","驻":"駐","驾":"駕","驼":"駝","骂":"罵","骄":"驕","验":"驗","骑":"騎","骗":"騙","鲜":"鮮","鸣":"鳴","鸽":"鴿","鹅":"鵝","鹰":"鷹","麦":"麥","黄":"黃","齐":"齊","齿":"齒","龄":"齡","龙":"龍"};

function normalizePracticeTw_(text) {
  var s = String(text || "");
  if (!s) return "";
  var out = "";
  for (var i = 0; i < s.length; i++) {
    var ch = s.charAt(i);
    out += PRACTICE_TW_CHAR_MAP_[ch] || ch;
  }
  return out;
}

function getPracticeGeminiApiKey_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = getSystemSheet_(ss, "Config");
  var apiKey = configSheet ? String(configSheet.getRange("B21").getValue() || "").trim() : "";
  if (!apiKey) {
    try {
      apiKey = String(PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY") || "").trim();
    } catch (e) {}
  }
  return apiKey;
}

/**
 * 依主題與難度請 Gemini 生成繁體中文短篇故事並逐字標註台灣教育部注音符號
 */
function generatePracticeStoryForStudent(topic, level) {
  var apiKey = getPracticeGeminiApiKey_();
  if (!apiKey) {
    return {
      success: false,
      message: "後台尚未設定 Gemini API Key，請至「老師管理後台 → Config 設定」或試算表 Config!B21 填入。"
    };
  }

  var cleanTopic = String(topic || "").trim().slice(0, 60) || "春天的小花園與動物朋友";
  var levelMap = {
    easy: { label: "低年級", charRange: "50 到 72 個字（含標點）", style: "用詞簡單可愛、句子短、畫面溫暖，適合國小一二年級朗讀。" },
    medium: { label: "中年級", charRange: "68 到 92 個字（含標點）", style: "生動有趣、帶有一點小情節與溫馨結尾，適合國小三四年級朗讀。" },
    hard: { label: "高年級", charRange: "82 到 104 個字（含標點）", style: "用詞優美、富想像力與短篇寓意，適合國小高年級或國中生練習。" }
  };
  var cfg = levelMap[level] || levelMap.medium;

  var prompt = [
    "你是台灣國語文小學老師，專門為學生撰寫溫暖、適合直書注音格朗讀的繁體中文短篇故事，並標註標準中華民國教育部注音符號（ㄅㄆㄇㄈ）。",
    "務必嚴格遵守以下規則：",
    "1. 一律使用臺灣繁體中文正體字與標準全形標點符號（，。、？！）。絕對禁止出現任何簡體字或異體字，例如：必須寫「著」不可寫「着」、必須寫「裡」不可寫「里」、必須寫「為」不可寫「为」、必須寫「發」不可寫「发」。",
    "2. 每個 tokens 元素只能包含「單一個字元」或「單一個全形標點符號」。",
    "3. 標點符號的 zhuyin 欄位必須是空字串 \"\"。",
    "4. 每個中文字的 zhuyin 必須使用標準注音符號（韻母「一」請用 ㄧ U+3127，不要用國字一 U+4E00）。",
    "5. 聲調規則：一聲不標；二聲 ˊ、三聲 ˇ、四聲 ˋ 放在注音最後面；輕聲 ˙ 放在注音最前面（例：著 -> ˙ㄓㄜ、們 -> ˙ㄇㄣ）。",
    "6. 總字數請控制在單頁 12x9=108 格以內，不要換行或放空白字元。",
    "7. 只輸出符合以下格式的純 JSON 物件：",
    '{"title":"短標題","tokens":[{"char":"清","zhuyin":"ㄑㄧㄥ"},{"char":"，","zhuyin":""}]}',
    "",
    "主題：「" + cleanTopic + "」",
    "難度：" + cfg.label,
    "字數建議：" + cfg.charRange,
    "風格：" + cfg.style
  ].join("\n");

  var aiRes = callGeminiJson_(apiKey, prompt, 0.65, { disableThinking: true, maxOutputTokens: 2800 });
  if (!aiRes || !aiRes.success || !aiRes.data) {
    return {
      success: false,
      message: (aiRes && aiRes.message) ? aiRes.message : "AI 生成故事失敗，請稍後再試。"
    };
  }

  var rawTokens = Array.isArray(aiRes.data.tokens) ? aiRes.data.tokens : [];
  var tokens = [];
  for (var i = 0; i < rawTokens.length && tokens.length < 216; i++) {
    var t = rawTokens[i];
    if (!t || typeof t !== "object" || typeof t.char !== "string") continue;
    var ch = t.char.trim();
    if (!ch) continue;
    tokens.push({
      char: normalizePracticeTw_(ch.charAt(0)),
      zhuyin: typeof t.zhuyin === "string" ? t.zhuyin : ""
    });
  }

  if (tokens.length === 0) {
    return { success: false, message: "AI 回傳的故事格式不完整，請再生成一次。" };
  }

  var title = (typeof aiRes.data.title === "string" && aiRes.data.title.trim())
    ? aiRes.data.title.trim().slice(0, 20)
    : cleanTopic.slice(0, 12);

  return {
    success: true,
    title: normalizePracticeTw_(title),
    topic: cleanTopic,
    level: levelMap[level] ? level : "medium",
    tokens: tokens,
    modelUsed: aiRes.modelUsed || ""
  };
}
