function doGet() {
  return HtmlService.createHtmlOutputFromFile('page')
    .setTitle('QR Attendance System');
}

/* =========================
   MAIN ATTENDANCE FUNCTION
========================= */
function processAttendance(scannedData) {

  // FORCE FIX (even if frontend fails)
  if (!scannedData || scannedData === "undefined") {
    scannedData = "101"; // fallback default 
  }

  var userId;

  // handle JSON OR normal input
  try {
  var parsed = JSON.parse(scannedData);
  // Only treat as JSON object if it actually has an 'id' field
  if (typeof parsed === 'object' && parsed !== null && parsed.id) {
    userId = String(parsed.id).trim();
    var lat = parsed.lat || "";
    var lng = parsed.lng || "";
  } else {
    // It parsed but wasn't an object (e.g. plain number "101")
    userId = String(scannedData).trim();
    var lat = "";
    var lng = "";
  }
} catch (e) {
  // Totally non-JSON input
  userId = String(scannedData).trim();
  var lat = "";
  var lng = "";
}
  var ss = SpreadsheetApp.openById("1UsyLTGoeHT9aib8YAbM_TA1Yz5Du7qWt2dPTkZd57Yc");

  var usersSheet = ss.getSheetByName("Users");
  var logsSheet = ss.getSheetByName("Logs");

  var users = usersSheet.getDataRange().getValues();

  var user = null;

  for (var i = 1; i < users.length; i++) {
    if (String(users[i][0]).trim() == userId) {
      user = users[i];
      break;
    }
  }

  if (!user) {
    return JSON.stringify({ error: "Invalid User ❌" });
  }

  var name = user[1];

  var logs = logsSheet.getDataRange().getValues();
  var lastStatus = "OUT";
  var lastTime = null;

  for (var i = logs.length - 1; i > 0; i--) {
    if (String(logs[i][0]).trim() == userId) {
      lastStatus = logs[i][3];
      lastTime = logs[i][2];
      break;
    }
  }

  var now = new Date();
  var newStatus = (lastStatus === "IN") ? "OUT" : "IN";

  var duration = "";

  if (lastStatus === "IN" && lastTime) {
    var diff = now - new Date(lastTime);
    var mins = Math.floor(diff / 60000);
    var hrs = Math.floor(mins / 60);
    mins = mins % 60;
    duration = hrs + "h " + mins + "m";
  }

  logsSheet.appendRow([userId, name, now, newStatus, lat, lng]);

  return JSON.stringify({
    id: userId,
    name: name,
    status: newStatus,
    time: now.toLocaleTimeString(),
    duration: duration
  });
}
/* =========================
   DASHBOARD
========================= */
function getDashboardData() {

  var ss = SpreadsheetApp.openById("1UsyLTGoeHT9aib8YAbM_TA1Yz5Du7qWt2dPTkZd57Yc");
  var logsSheet = ss.getSheetByName("Logs");

  var logs = logsSheet.getDataRange().getValues();

  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

  var active = {};
  var sessions = [];

  for (var i = 1; i < logs.length; i++) {

    var id = String(logs[i][0]).trim();
    var name = logs[i][1];
    var time = new Date(logs[i][2]);
    var status = logs[i][3];

    var logDate = Utilities.formatDate(time, Session.getScriptTimeZone(), "yyyy-MM-dd");
    if (logDate !== today) continue;

    if (status === "IN") {
      active[id] = { name: name, in: time };
    } else if (status === "OUT" && active[id]) {

      var diff = time - active[id].in;

      var mins = Math.floor(diff / 60000);
      var hrs = Math.floor(mins / 60);
      mins = mins % 60;

      sessions.push({
        name: name,
        in: active[id].in.toLocaleTimeString('en-IN'),
        out: time.toLocaleTimeString('en-IN'),
        duration: hrs + "h " + mins + "m"
      });

      delete active[id];
    }
  }

  return JSON.stringify({
    active: Object.values(active),
    sessions: sessions
  });
}

/* =========================
   TODAY REPORT
========================= */
function getTodayReport() {

  var ss = SpreadsheetApp.openById("1UsyLTGoeHT9aib8YAbM_TA1Yz5Du7qWt2dPTkZd57Yc");
  var sheet = ss.getSheetByName("Logs");

  var data = sheet.getDataRange().getValues();
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

  var report = [];

  for (var i = 1; i < data.length; i++) {
    var time = new Date(data[i][2]);
    var date = Utilities.formatDate(time, Session.getScriptTimeZone(), "yyyy-MM-dd");

    if (date === today) {
      report.push({
        name: data[i][1],
        time: time.toLocaleTimeString('en-IN'),
        status: data[i][3]
      });
    }
  }

  return JSON.stringify(report);
}

/* =========================
   WEEKLY REPORT
========================= */
function getWeeklyReport() {

  var ss = SpreadsheetApp.openById("1UsyLTGoeHT9aib8YAbM_TA1Yz5Du7qWt2dPTkZd57Yc");
  var sheet = ss.getSheetByName("Logs");

  var data = sheet.getDataRange().getValues();

  var now = new Date();
  var weekAgo = new Date();
  weekAgo.setDate(now.getDate() - 7);

  var report = [];

  for (var i = 1; i < data.length; i++) {

    var time = new Date(data[i][2]);

    if (time >= weekAgo && time <= now) {
      report.push({
        name: data[i][1],
        time: time.toLocaleString(),
        status: data[i][3]
      });
    }
  }

  return JSON.stringify(report);
}