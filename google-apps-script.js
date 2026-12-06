/**
 * Серғазы · 60 жас — ответы гостей → Google Таблица + ссылки-напоминания в WhatsApp
 *
 * Установка (один раз):
 * 1. Откройте таблицу → Расширения → Apps Script. Удалите всё, вставьте этот код, сохраните.
 * 2. Начать развертывание → Новое развертывание → «Веб-приложение».
 *    Запуск от имени: «Я». У кого есть доступ: «Все». → Развернуть → разрешить доступ.
 * 3. Скопируйте URL веб-приложения → в index.html впишите его в CONFIG.sheetUrl.
 *
 * Напоминания: в таблице появится меню «🔔 Той». В последней колонке у каждого гостя
 * будет ссылка «Еске салу» — нажмите на телефоне, откроется WhatsApp с готовым текстом
 * от вашего номера, останется нажать «Отправить». Гость отвечает «Иә» прямо в чате.
 */
const INVITE_URL = "https://miraskokebaev8-code.github.io/sergazy-60/";
const REMINDER =
  "Құрметті {name}!\n\n" +
  "Сізді 23 қаңтар күні сағат 14:00-де «Dostyk Palace» той сарайында " +
  "Серғазының 60 жас мерейтойы мен Бинараның зейнет тойында күтеміз.\n\n" +
  "Келетініңізді растау үшін «Иә» деп жауап беріңізші 🙏\n\n" +
  "Шақыру: {link}";

const HEADERS = ["Уақыты", "Аты-жөні", "WhatsApp", "Жауабы", "Қонақ саны", "Тілегі", "Жеке сілтеме", "Еске салу"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    const sheet = getSheet_();
    const d = JSON.parse(e.postData.contents);
    const clean = v => String(v == null ? "" : v).slice(0, 500).replace(/^[=+\-@]/, "'$&");
    const phone = String(d.phone || "").replace(/\D/g, "");
    sheet.appendRow([d.time, d.name, phone ? "+" + phone : "", d.attendance, d.guests, d.wishes, d.link].map(clean));
    const row = sheet.getLastRow();
    sheet.getRange(row, 3).setNumberFormat("@");
    setReminder_(sheet, row, String(d.name || ""), phone, String(d.attendance || ""));
    return json_({ status: "ok" });
  } catch (err) {
    return json_({ status: "error", message: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_({ status: "ok", message: "RSVP жұмыс істеп тұр" }); }

/** Меню в таблице */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("🔔 Той")
    .addItem("Еске салу сілтемелерін жаңарту", "rebuildReminders")
    .addItem("Қорытынды: қанша адам келеді", "showSummary")
    .addToUi();
}

/** Пересоздать ссылки-напоминания (если поменяли текст REMINDER или INVITE_URL) */
function rebuildReminders() {
  const sheet = getSheet_(), last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, 4).getValues();
  rows.forEach((r, i) => setReminder_(sheet, i + 2, String(r[1]), String(r[2]).replace(/\D/g, ""), String(r[3])));
}

function showSummary() {
  const sheet = getSheet_(), last = sheet.getLastRow();
  if (last < 2) { SpreadsheetApp.getUi().alert("Әзірге жауап жоқ"); return; }
  const rows = sheet.getRange(2, 1, last - 1, 5).getValues();
  let yes = 0, people = 0, no = 0;
  rows.forEach(r => { if (Number(r[4]) > 0) { yes++; people += Number(r[4]); } else no++; });
  SpreadsheetApp.getUi().alert(`Келеді: ${yes} жауап, барлығы ${people} адам\nКеле алмайды: ${no}`);
}

function setReminder_(sheet, row, name, phone, attendance) {
  const cell = sheet.getRange(row, 8);
  const declined = /келе алмаймын|не смогу/i.test(attendance);
  if (!phone || declined) { cell.setValue(declined ? "—" : ""); return; }
  const first = name.trim().split(/\s+/).slice(0, 2).join(" ");
  const link = INVITE_URL + "?g=" + encodeURIComponent(first);
  const text = REMINDER.replace("{name}", first).replace("{link}", link);
  const url = "https://wa.me/" + phone + "?text=" + encodeURIComponent(text);
  cell.setFormula('=HYPERLINK("' + url.replace(/"/g, '""') + '","📲 Еске салу")');
}

function getSheet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e8dcc0");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
