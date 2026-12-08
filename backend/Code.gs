/**
 * نظام إشعارات المعهد - Google Apps Script Backend
 * يدعم: تسجيل الأهالي وتفعيل الإشعارات، إرسال التبليغات عبر OneSignal، وتسجيل القراءة (Read Receipts)
 *
 * تنبيه: ضع القيم الحقيقية داخل محرر Apps Script فقط، ولا ترفعها إلى GitHub.
 */

const CONFIG = {
  ONESIGNAL_APP_ID: "xxxx",
  ONESIGNAL_REST_API_KEY: "xxxx",
  ADMIN_PASSWORD: "xxxx" // كلمة مرور لوحة الإرسال
};

// أقصى عدد للرسائل المعروضة لولي الأمر
const MAX_MESSAGES = 100;
// عدد الأجهزة في كل طلب إلى OneSignal
const ONESIGNAL_BATCH_SIZE = 2000;

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const sheetsConfig = [
    { name: "Parents", headers: ["Student_ID", "Parent_Name", "Grade", "Push_Token", "Notifications_Enabled", "Registered_At", "Last_Active"] },
    { name: "Announcements", headers: ["Msg_ID", "Title", "Body", "Target_Group", "Sent_At", "Total_Sent"] },
    { name: "Read_Logs", headers: ["Log_ID", "Msg_ID", "Student_ID", "Parent_Name", "Read_Timestamp"] }
  ];

  sheetsConfig.forEach(cfg => {
    let sheet = ss.getSheetByName(cfg.name);
    if (!sheet) {
      sheet = ss.insertSheet(cfg.name);
      sheet.appendRow(cfg.headers);
      sheet.getRange(1, 1, 1, cfg.headers.length).setFontWeight("bold").setBackground("#1e3a8a").setFontColor("#ffffff");
      sheet.setFrozenRows(1);
    }
  });
}

function doGet(e) {
  const action = e.parameter.action;
  if (action === "getMessages") {
    return jsonResponse(getMessagesList(e.parameter.studentId));
  }
  // ملاحظة: getStats أصبح عبر POST فقط حتى لا تظهر كلمة المرور في الرابط
  return jsonResponse({ status: "ok", message: "Institute Notification API Running" });
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;

    if (action === "register") {
      return jsonResponse(withLock(() => registerParent(data)));
    } else if (action === "markRead") {
      return jsonResponse(withLock(() => markMessageAsRead(data)));
    } else if (action === "sendBroadcast") {
      return jsonResponse(withLock(() => sendBroadcastNotification(data)));
    } else if (action === "getStats") {
      return jsonResponse(getAdminStats(data.password));
    }

    return jsonResponse({ success: false, error: "Invalid action" });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  }
}

// ================= أدوات مساعدة =================

// منع تداخل الطلبات المتزامنة (تكرار الصفوف عند وصول عدة طلبات معاً)
function withLock(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return { success: false, error: "الخادم مشغول، حاول مجدداً بعد لحظات" };
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// توحيد الكود للمقارنة: جوجل شيت يحذف الأصفار من بداية الأرقام (مثل أرقام الهواتف)
function normalizeId(value) {
  return String(value == null ? "" : value).trim().replace(/^0+(?=.)/, "");
}

// حفظ القيمة كنص في الجدول: يمنع حذف الأصفار، ويمنع تنفيذ نص يبدأ بـ = كمعادلة
function asText(value) {
  return "'" + String(value == null ? "" : value);
}

function nowText() {
  return new Date().toLocaleString("ar-LB");
}

function findParentRow(parentsRows, studentId) {
  const key = normalizeId(studentId);
  for (let i = 1; i < parentsRows.length; i++) {
    if (normalizeId(parentsRows[i][0]) === key) return i;
  }
  return -1;
}

// ================= الوظائف =================

// تسجيل ولي الأمر وحفظ معرف الإشعارات
function registerParent(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Parents");
  const rows = sheet.getDataRange().getValues();
  const now = nowText();

  const studentId = String(data.studentId || "").trim();
  const parentName = String(data.parentName || "").trim();
  const grade = String(data.grade || "الكل").trim();
  let pushToken = String(data.pushToken || "").trim();

  if (!studentId || !parentName) {
    return { success: false, error: "كود الطالب واسم ولي الأمر مطلوبان" };
  }

  const i = findParentRow(rows, studentId);

  if (i > 0) {
    // لا نمسح رمز الإشعارات المحفوظ إذا وصل الطلب بدون رمز (مثلاً قبل جاهزية OneSignal)
    if (!pushToken) pushToken = String(rows[i][3] || "").trim();
    const isEnabled = pushToken ? "نعم ✅" : "لا ❌";
    sheet.getRange(i + 1, 2, 1, 6).setValues([[asText(parentName), asText(grade), asText(pushToken), isEnabled, rows[i][5], now]]);
  } else {
    const isEnabled = pushToken ? "نعم ✅" : "لا ❌";
    sheet.appendRow([asText(studentId), asText(parentName), asText(grade), asText(pushToken), isEnabled, now, now]);
  }

  return { success: true, enabled: !!pushToken };
}

// تسجيل قراءة الرسالة
function markMessageAsRead(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("Read_Logs");
  const parentsSheet = ss.getSheetByName("Parents");

  const msgId = String(data.msgId || "").trim();
  const studentId = String(data.studentId || "").trim();
  if (!msgId || !studentId) {
    return { success: false, error: "بيانات ناقصة" };
  }
  const key = normalizeId(studentId);
  const now = nowText();

  // منع التكرار لنفس الطالب ونفس الرسالة
  const logs = logSheet.getDataRange().getValues();
  for (let i = 1; i < logs.length; i++) {
    if (String(logs[i][1]) === msgId && normalizeId(logs[i][2]) === key) {
      return { success: true, alreadyRead: true };
    }
  }

  // جلب اسم ولي الأمر
  let parentName = "غير معروف";
  const parents = parentsSheet.getDataRange().getValues();
  const p = findParentRow(parents, studentId);
  if (p > 0) {
    parentName = parents[p][1];
    parentsSheet.getRange(p + 1, 7).setValue(now); // تحديث آخر نشاط
  }

  const logId = "LOG-" + new Date().getTime() + "-" + Math.floor(Math.random() * 1000);
  logSheet.appendRow([logId, msgId, asText(studentId), asText(parentName), now]);

  return { success: true, recorded: true };
}

// إرسال الإشعار إلى OneSignal على دفعات
function pushToOneSignal(tokens, title, body, msgId) {
  const key = String(CONFIG.ONESIGNAL_REST_API_KEY || "");
  // المفاتيح الجديدة تبدأ بـ os_v2_ وتستخدم "Key"، والقديمة تستخدم "Basic"
  const isNewKey = key.indexOf("os_v2_") === 0;
  const url = isNewKey ? "https://api.onesignal.com/notifications" : "https://onesignal.com/api/v1/notifications";
  const authHeader = (isNewKey ? "Key " : "Basic ") + key;

  const results = [];
  const errors = [];

  for (let start = 0; start < tokens.length; start += ONESIGNAL_BATCH_SIZE) {
    const batch = tokens.slice(start, start + ONESIGNAL_BATCH_SIZE);
    const payload = {
      app_id: CONFIG.ONESIGNAL_APP_ID,
      target_channel: "push",
      include_subscription_ids: batch,
      headings: { ar: title, en: title },
      contents: { ar: body, en: body },
      data: { msgId: msgId }
    };

    try {
      const response = UrlFetchApp.fetch(url, {
        method: "post",
        contentType: "application/json",
        headers: { Authorization: authHeader },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
      const code = response.getResponseCode();
      let parsed;
      try { parsed = JSON.parse(response.getContentText()); } catch (e) { parsed = { raw: response.getContentText() }; }
      results.push(parsed);
      // عند النجاح يعيد OneSignal معرّف الإشعار (id)، وإلا فهناك خطأ
      if (code >= 300 || !parsed.id) {
        errors.push("OneSignal (" + code + "): " + JSON.stringify(parsed.errors || parsed));
      }
    } catch (err) {
      errors.push(err.toString());
    }
  }

  return { results: results, errors: errors };
}

// إرسال تبليغ جماعي عبر OneSignal وحفظه
function sendBroadcastNotification(data) {
  if (!CONFIG.ADMIN_PASSWORD || data.password !== CONFIG.ADMIN_PASSWORD) {
    return { success: false, error: "كلمة مرور الإدارة غير صحيحة" };
  }

  const title = String(data.title || "").trim();
  const body = String(data.body || "").trim();
  if (!title || !body) {
    return { success: false, error: "عنوان ونص التبليغ مطلوبان" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const msgSheet = ss.getSheetByName("Announcements");
  const parentsSheet = ss.getSheetByName("Parents");

  const msgId = "MSG-" + new Date().getTime();
  const targetGroup = String(data.targetGroup || "الكل");
  const now = nowText();

  // استخراج الـ Tokens المستهدفة (بدون تكرار)
  const parents = parentsSheet.getDataRange().getValues();
  const tokenSet = new Set();
  for (let i = 1; i < parents.length; i++) {
    const grade = String(parents[i][2]).trim();
    const token = String(parents[i][3]).trim();
    if (token && (targetGroup === "الكل" || grade === targetGroup)) {
      tokenSet.add(token);
    }
  }
  const tokens = Array.from(tokenSet);

  // إرسال الإشعار عبر OneSignal API
  let pushResult = { status: "No active tokens", errors: [] };
  const configured = CONFIG.ONESIGNAL_APP_ID && CONFIG.ONESIGNAL_APP_ID !== "xxxx" &&
                     CONFIG.ONESIGNAL_REST_API_KEY && CONFIG.ONESIGNAL_REST_API_KEY !== "xxxx";
  if (!configured) {
    pushResult = { status: "OneSignal not configured", errors: ["لم يتم ضبط مفاتيح OneSignal في كود الخادم"] };
  } else if (tokens.length > 0) {
    pushResult = pushToOneSignal(tokens, title, body, msgId);
  }

  msgSheet.appendRow([msgId, asText(title), asText(body), asText(targetGroup), now, tokens.length]);

  return {
    success: true,
    msgId: msgId,
    recipientsCount: tokens.length,
    pushErrors: pushResult.errors || [],
    pushResult: pushResult
  };
}

// جلب الرسائل لولي الأمر (فقط الرسائل العامة ورسائل صفه)
function getMessagesList(studentId) {
  const key = normalizeId(studentId);
  if (!key) return { success: false, error: "كود الطالب مطلوب", messages: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const msgs = ss.getSheetByName("Announcements").getDataRange().getValues();
  const logs = ss.getSheetByName("Read_Logs").getDataRange().getValues();
  const parents = ss.getSheetByName("Parents").getDataRange().getValues();

  const p = findParentRow(parents, studentId);
  const studentGrade = p > 0 ? String(parents[p][2]).trim() : "";

  const readSet = new Set();
  for (let i = 1; i < logs.length; i++) {
    if (normalizeId(logs[i][2]) === key) {
      readSet.add(String(logs[i][1]));
    }
  }

  const result = [];
  for (let i = msgs.length - 1; i >= 1 && result.length < MAX_MESSAGES; i--) {
    const target = String(msgs[i][3]).trim();
    if (target !== "الكل" && target !== studentGrade) continue;
    result.push({
      msgId: msgs[i][0],
      title: msgs[i][1],
      body: msgs[i][2],
      targetGroup: target,
      sentAt: msgs[i][4],
      isRead: readSet.has(String(msgs[i][0]))
    });
  }

  return { success: true, messages: result };
}

// جلب الإحصائيات للإدارة (من فعّل الإشعارات ومن قرأ الرسائل)
function getAdminStats(password) {
  if (!CONFIG.ADMIN_PASSWORD || password !== CONFIG.ADMIN_PASSWORD) {
    return { success: false, error: "كلمة مرور الإدارة غير صحيحة" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const parents = ss.getSheetByName("Parents").getDataRange().getValues().slice(1);
  const msgs = ss.getSheetByName("Announcements").getDataRange().getValues().slice(1);
  const logs = ss.getSheetByName("Read_Logs").getDataRange().getValues().slice(1);

  // تجميع سجلات القراءة حسب الرسالة (بدون تكرار نفس الطالب)
  const readersByMsg = {};
  logs.forEach(l => {
    const msgId = String(l[1]);
    const sid = normalizeId(l[2]);
    if (!readersByMsg[msgId]) readersByMsg[msgId] = {};
    if (!readersByMsg[msgId][sid]) {
      readersByMsg[msgId][sid] = { studentId: String(l[2]), parentName: l[3], readAt: l[4] };
    }
  });

  return {
    success: true,
    parents: parents.map(r => ({
      studentId: String(r[0]),
      parentName: r[1],
      grade: r[2],
      enabled: r[4],
      lastActive: r[6]
    })),
    messages: msgs.reverse().map(m => {
      const readers = Object.values(readersByMsg[String(m[0])] || {});
      return {
        msgId: m[0],
        title: m[1],
        body: m[2],
        targetGroup: m[3],
        sentAt: m[4],
        sentCount: m[5],
        readCount: readers.length,
        readers: readers
      };
    })
  };
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
