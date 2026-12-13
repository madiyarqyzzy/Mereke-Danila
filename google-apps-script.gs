var SHEET_NAME = "Мереке Данила — қонақтар";
var HEADERS = ["Күні", "Аты-жөні", "Жауабы", "Адам саны", "Пікір", "Құрылғы"];
var LABELS = { yes: "ИӘ, КЕЛЕДІ", with_partner: "ЖҰБАЙЫМЕН КЕЛЕДІ", no: "КЕЛЕ АЛМАЙДЫ" };

function getBook() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("SHEET_ID");
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var book = SpreadsheetApp.create(SHEET_NAME);
  props.setProperty("SHEET_ID", book.getId());
  var sh = book.getSheets()[0];
  sh.appendRow(HEADERS);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#EEDCC6");
  return book;
}

// Бір рет іске қосыңыз: кестені жасап, сілтемесін журналға шығарады
function setup() {
  var book = getBook();
  Logger.log("Кесте: " + book.getUrl());
  return book.getUrl();
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = {};
    if (e && e.postData && e.postData.contents) data = JSON.parse(e.postData.contents);
    var sh = getBook().getSheets()[0];
    sh.appendRow([
      Utilities.formatDate(new Date(), "Asia/Almaty", "dd.MM.yyyy HH:mm"),
      data.name || "",
      LABELS[data.attendance] || data.attendance || "",
      data.attendance === "no" ? "0" : (data.guests || "1"),
      data.comment || "",
      data.userAgent || ""
    ]);
    return out({ status: "success" });
  } catch (err) {
    return out({ status: "error", message: String(err) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput("RSVP жұмыс істеп тұр").setMimeType(ContentService.MimeType.TEXT);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
