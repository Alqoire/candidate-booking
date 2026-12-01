/************************************************************
 * STROY PODRYAD — CRM кандидатов
 * Google Apps Script
 *
 * Рабочая таблица: Кандидаты — Светский лес
 * Лист: Кандидаты
 * Часовой пояс: Europe/Moscow
 ************************************************************/

const CALENDAR_ID = "fa4f2d45502f74f4e23d8cadcc234a0c2e1daed5293e3c7858433b2d1e08a97f@group.calendar.google.com";

const MOSCOW_TZ = "Europe/Moscow";
const SHEET_ID_PROPERTY = "CANDIDATE_SHEET_ID";
const SHEET_NAME = "Кандидаты";

// Короткий серверный кэш только для справочников и производственных списков.
// Персональные данные сотрудников/кандидатов в общий кэш не помещаются.
function spCacheGetJson_(key) {
  try {
    var raw = CacheService.getScriptCache().get(String(key || ""));
    return raw ? JSON.parse(raw) : null;
  } catch (e) { return null; }
}
function spCachePutJson_(key, value, ttlSeconds) {
  try {
    var raw = JSON.stringify(value);
    // Ограничение CacheService на один элемент около 100 КБ.
    if (raw.length > 90000) return false;
    CacheService.getScriptCache().put(String(key || ""), raw, Math.max(10, Math.min(Number(ttlSeconds) || 30, 600)));
    return true;
  } catch (e) { return false; }
}
function spCacheRemove_(key) {
  try { CacheService.getScriptCache().remove(String(key || "")); } catch (e) {}
}
function spInvalidateReferenceCaches_() {
  spCacheRemove_("sp:objects:v1");
  spCacheRemove_("sp:objects-page:v1");
  spCacheRemove_("sp:objects-catalog:v2");
}
function spInvalidateOperationsCache_(key) {
  spCacheRemove_("sp:ops-list:v1:" + String(key || ""));
}


function spObjectDateCacheKey_(prefix, objectName, dateStr) {
  var raw = String(objectName || "") + "|" + String(dateStr || "");
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return String(prefix || "sp:data:") + Utilities.base64EncodeWebSafe(digest).replace(/=+$/g, "");
}
function spInvalidateTimesheetPageCache_(objectName, dateStr) {
  spCacheRemove_(spObjectDateCacheKey_("sp:timesheet-page:v2:", objectName, dateStr));
}

const CANDIDATE_STATUSES = [
  "Новый",
  "Записан",
  "Приехал на объект",
  "На испытательном сроке",
  "Работает",
  "Отказ",
  "Не приехал",
  "Не прошёл испытательный срок"
];


/************************************************************
 * 1. ОТКРЫТИЕ ВЕБ-ПРИЛОЖЕНИЯ
 ************************************************************/


function doGet(e) {
  const page = e && e.parameter ? e.parameter.page : "";

  if (page === "mobile") {
    return HtmlService
      .createHtmlOutputFromFile("Mobile")
      .setTitle("STROY PODRYAD — Mobile")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (page === "foreman") {
    return HtmlService
      .createHtmlOutputFromFile("Foreman")
      .setTitle("STROY PODRYAD — Прораб")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService
    .createHtmlOutputFromFile("Index")
    .setTitle("STROY PODRYAD")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/************************************************************
 * 2. ВНЕШНИЙ API
 ************************************************************/

function doPost(e) {
  let event = null;

  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("Не получены данные запроса.");
    }

    const data = JSON.parse(e.postData.contents);

    const MOBILE_ACTIONS = [
  "auth.login", "auth.me", "auth.logout", "dashboard.get",
  "candidates.list", "candidates.get", "candidates.create",
  "candidates.update", "candidates.status",
  "objects.list", "objects.create",
  "meetings.list", "meetings.reschedule", "meetings.cancel",
  "meetings.result", "history.list",
  "candidates.note", "analytics.get"
];

if (
  data &&
  typeof data.action === "string" &&
  MOBILE_ACTIONS.indexOf(data.action.trim()) !== -1
) {
  return jsonResponse_(mobileApiDispatch_(data));
}

    const name = String(data.name || "").trim();
    const phone = String(data.phone || "").trim();
    const specialty = String(data.specialty || "").trim();
    const date = String(data.date || "").trim();
    const time = String(data.time || "").trim();

    const objectName = String(
      data.object || "ЖК «Светский лес»"
    ).trim();

    if (!name || !phone || !specialty) {
      throw new Error("Заполнены не все обязательные поля.");
    }

    const start = parseMoscowDateTime_(date, time);
    const end = new Date(start.getTime() + 30 * 60 * 1000);

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);

    if (!calendar) {
      throw new Error("Календарь не найден или нет доступа.");
    }

    event = calendar.createEvent(
      "Встреча с кандидатом: " + name,
      start,
      end,
      {
        description:
          "Кандидат: " + name +
          "\nТелефон: " + phone +
          "\nСпециальность: " + specialty +
          "\nОбъект: " + objectName
      }
    );

    event.removeAllReminders();
    event.addPopupReminder(60);

    return jsonResponse_({
      success: true,
      message: "Встреча добавлена в календарь!"
    });

  } catch (error) {
    if (event) {
      try {
        event.deleteEvent();
      } catch (deleteError) {
        Logger.log("Не удалось удалить событие: " + deleteError);
      }
    }

    return jsonResponse_({
      success: false,
      message: error.message || String(error)
    });
  }
}


/************************************************************
 * 3. ДОБАВЛЕНИЕ КАНДИДАТА
 ************************************************************/

function createCandidate_(data) {
  const lock = LockService.getScriptLock();

  let event = null;
  let sheet = null;
  let historySheet = null;
  let meetingsSheet = null;

  let writtenRow = null;
  let writtenHistoryRow = null;
  let writtenMeetingRow = null;

  try {
    lock.waitLock(30000);

    if (!data || typeof data !== "object") {
      throw new Error("Не получены данные кандидата.");
    }

    const name = String(data.name || "").trim();
    const phone = String(data.phone || "").trim();
    const specialty = String(data.specialty || "").trim();
    const date = String(data.date || "").trim();
    const time = String(data.time || "").trim();
    const comment = String(data.comment || "").trim();
    const source = String(data.source || "Не указан").trim();
    const objectName = String(data.object || "").trim();

    if (!name) throw new Error("Укажи ФИО кандидата.");
    if (!phone) throw new Error("Укажи номер телефона.");
    if (!specialty) throw new Error("Выбери специальность.");
    if (!objectName) throw new Error("Выбери строительный объект.");

    const phoneDigits = phone.replace(/\D/g, "");

    if (phoneDigits.length < 7 || phoneDigits.length > 15) {
      throw new Error("Проверь номер телефона.");
    }

    const start = parseMoscowDateTime_(date, time);
    const end = new Date(start.getTime() + 30 * 60 * 1000);

    const properties = PropertiesService.getScriptProperties();
    const spreadsheetId = properties.getProperty(SHEET_ID_PROPERTY);

    if (!spreadsheetId) {
      throw new Error("Не указан ID рабочей таблицы в Script Properties.");
    }

    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);

    sheet = spreadsheet.getSheetByName(SHEET_NAME);
    historySheet = spreadsheet.getSheetByName("История");
    meetingsSheet = spreadsheet.getSheetByName("Встречи");

    if (!sheet) throw new Error('Лист "Кандидаты" не найден.');
    if (!historySheet) throw new Error('Лист "История" не найден.');
    if (!meetingsSheet) throw new Error('Лист "Встречи" не найден.');

    if (sheet.getRange("I1").getValue() !== "ID кандидата") {
      throw new Error("Не найден заголовок ID кандидата в столбце I.");
    }

    if (sheet.getRange("J1").getValue() !== "Объект") {
      throw new Error("В ячейке J1 должен быть заголовок «Объект».");
    }

    // Проверка дубликата по телефону (сравниваем последние 10 цифр).
    const phoneKey = phoneDigits.length >= 10
      ? phoneDigits.slice(-10)
      : phoneDigits;

    const lastCandidateRow = sheet.getLastRow();

    if (lastCandidateRow >= 2 && phoneKey) {
      const phoneColumn = sheet
        .getRange(2, 3, lastCandidateRow - 1, 1)
        .getValues();

      for (let i = 0; i < phoneColumn.length; i++) {
        const existingDigits = String(phoneColumn[i][0] || "").replace(/\D/g, "");
        const existingKey = existingDigits.length >= 10
          ? existingDigits.slice(-10)
          : existingDigits;

        if (existingKey && existingKey === phoneKey) {
          const rowIndex = i + 2;
          const existingName = String(sheet.getRange(rowIndex, 2).getValue() || "").trim();
          const existingStatus = String(sheet.getRange(rowIndex, 7).getValue() || "").trim();
          const existingId = String(sheet.getRange(rowIndex, 9).getValue() || "").trim();

          return {
            success: false,
            duplicate: true,
            message:
              "Кандидат с таким телефоном уже есть в базе.\n" +
              "ФИО: " + (existingName || "не указано") + "\n" +
              "Статус: " + (existingStatus || "не указан") + "\n" +
              "ID: " + (existingId || "—") + "\n\n" +
              "Новая запись не создана. Открой существующего кандидата или измени номер.",
            existing: {
              row: rowIndex,
              name: existingName,
              status: existingStatus,
              candidateId: existingId,
              phone: String(phoneColumn[i][0] || "")
            }
          };
        }
      }
    }

    const candidateId = "CAND-" +
      Utilities.getUuid().substring(0, 8).toUpperCase();

    const meetingId = "MEET-" +
      Utilities.getUuid().substring(0, 8).toUpperCase();

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);

    if (!calendar) {
      throw new Error("Календарь не найден или нет доступа.");
    }

    event = calendar.createEvent(
      "Встреча с кандидатом: " + name,
      start,
      end,
      {
        description:
          "ID кандидата: " + candidateId +
          "\nКандидат: " + name +
          "\nТелефон: " + phone +
          "\nСпециальность: " + specialty +
          "\nОбъект: " + objectName +
          "\nИсточник: " + source +
          "\nКомментарий: " + (comment || "Нет")
      }
    );

    event.removeAllReminders();
    event.addPopupReminder(60);

    const now = new Date();

    // Запись кандидата в A:J.
    writtenRow = Math.max(sheet.getLastRow() + 1, 2);

    sheet.getRange(writtenRow, 1, 1, 10).setValues([[
      now,
      name,
      phone,
      specialty,
      start,
      comment || "Нет",
      "Записан",
      source,
      candidateId,
      objectName
    ]]);

    // Форматирование записи.
    try {
      sheet.getRange(writtenRow, 1)
        .setNumberFormat("dd.MM.yyyy HH:mm");

      sheet.getRange(writtenRow, 3)
        .setNumberFormat("@");

      sheet.getRange(writtenRow, 5)
        .setNumberFormat("dd.MM.yyyy HH:mm");

      sheet.getRange(writtenRow, 9)
        .setHorizontalAlignment("center");

    } catch (formatError) {
      Logger.log("Ошибка форматирования: " + formatError);
    }

    // Запись встречи.
    writtenMeetingRow = Math.max(
      meetingsSheet.getLastRow() + 1, 2
    );

    meetingsSheet.getRange(writtenMeetingRow, 1, 1, 10)
      .setValues([[
        meetingId,
        candidateId,
        name,
        phone,
        specialty,
        start,
        "Запланирована",
        event.getId(),
        now,
        ""
      ]]);

    // Запись действия в историю.
    writtenHistoryRow = Math.max(
      historySheet.getLastRow() + 1, 2
    );

    historySheet.getRange(writtenHistoryRow, 1, 1, 8)
      .setValues([[
        "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
        candidateId,
        now,
        "Создание кандидата",
        "",
        "Записан",
        "Кандидат добавлен и назначена встреча",
        "CRM"
      ]]);

    SpreadsheetApp.flush();

    // Сортировка встреч.
    try {
      sortMeetingsByDate_();
    } catch (sortError) {
      Logger.log("Ошибка автоматической сортировки: " + sortError);
    }

// Уведомление в MAX через GitHub Actions.
let notificationSent = false;
let notificationSkipped = false;
let notificationMessage = "";

const hasNotificationOption =
  data.notifyMaxOption === "form";

const sendMaxNotification =
  hasNotificationOption
    ? data.notifyMax === "true"
    : true;

if (!sendMaxNotification) {
  notificationSkipped = true;
  notificationMessage =
    " Уведомление в MAX отключено для этого кандидата.";

} else {
  try {
    sendCandidateToGitHub_({
      candidateId: candidateId,
      name: name,
      phone: phone,
      specialty: specialty,
      meeting: Utilities.formatDate(
        start,
        MOSCOW_TZ,
        "dd.MM.yyyy HH:mm"
      ),
      source: source,
      comment: comment || "Нет",
      object: objectName
    });

    notificationSent = true;
    notificationMessage =
      " GitHub принял запрос на отправку уведомления в MAX.";

  } catch (notificationError) {
    Logger.log(
      "Ошибка уведомления MAX: " + notificationError
    );

    notificationMessage =
      " Кандидат записан, но запрос на уведомление MAX не удалось отправить.";
  }
}

return {
  success: true,
  notificationSent: notificationSent,
  notificationSkipped: notificationSkipped,
  candidateId: candidateId,
  meetingId: meetingId,
  message:
    "Кандидат успешно добавлен!" +
    notificationMessage
};
  } catch (error) {

    // Откат записей при критической ошибке.
    if (historySheet && writtenHistoryRow) {
      try {
        historySheet.deleteRow(writtenHistoryRow);
      } catch (e) {
        Logger.log("Ошибка отката истории: " + e);
      }
    }

    if (meetingsSheet && writtenMeetingRow) {
      try {
        meetingsSheet.deleteRow(writtenMeetingRow);
      } catch (e) {
        Logger.log("Ошибка отката встречи: " + e);
      }
    }

    if (sheet && writtenRow) {
      try {
        sheet.deleteRow(writtenRow);
      } catch (e) {
        Logger.log("Ошибка отката кандидата: " + e);
      }
    }

    if (event) {
      try {
        event.deleteEvent();
      } catch (e) {
        Logger.log("Ошибка удаления события календаря: " + e);
      }
    }

    Logger.log("createCandidate_ error: " + error.stack);

    return {
      success: false,
      notificationSent: false,
      message: error.message || "Не удалось добавить кандидата."
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


/************************************************************
 * 4. ПОЛУЧЕНИЕ СПИСКА КАНДИДАТОВ И СТАТИСТИКИ
 ************************************************************/

function getCandidates_() {
  try {
    const properties = PropertiesService.getScriptProperties();
    const spreadsheetId = properties.getProperty(SHEET_ID_PROPERTY);

    if (!spreadsheetId) {
      throw new Error("Не указан ID рабочей таблицы.");
    }

    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    const meetingsSheet = spreadsheet.getSheetByName("Встречи");

    if (!sheet) {
      throw new Error('Лист "' + SHEET_NAME + '" не найден.');
    }

    if (!meetingsSheet) {
      throw new Error('Лист "Встречи" не найден.');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return {
        success: true,
        candidates: [],
        stats: {
          total: 0,
          newCount: 0,
          today: 0,
          started: 0
        }
      };
    }

    const values = sheet
      .getRange(2, 1, lastRow - 1, 10)
      .getValues();

    const meetingsLastRow = meetingsSheet.getLastRow();

    const meetings = meetingsLastRow >= 2
      ? meetingsSheet.getRange(2, 1, meetingsLastRow - 1, 10).getValues()
      : [];

    // Последняя актуальная встреча каждого кандидата.
    const meetingsMap = {};

    meetings.forEach(function(row) {
      const meetingId = String(row[0] || "");
      const candidateId = String(row[1] || "");
      const meetingStatus = String(row[6] || "").trim();

      if (!candidateId || !meetingId || meetingStatus === "Отменена") {
        return;
      }

      const createdAt = row[8] instanceof Date
        ? row[8].getTime()
        : 0;

      const existing = meetingsMap[candidateId];

      if (!existing || createdAt >= existing.createdAt) {
        meetingsMap[candidateId] = {
          meetingId: meetingId,
          createdAt: createdAt
        };
      }
    });

    const today = Utilities.formatDate(
      new Date(),
      MOSCOW_TZ,
      "yyyy-MM-dd"
    );

    let newCount = 0;
    let todayCount = 0;
    let startedCount = 0;

    const candidates = values.map(function(row, index) {
      const addedDate = row[0];
      const meetingDate = row[4];
      const candidateId = String(row[8] || "");
      const status = String(row[6] || "").trim();
      const object = String(row[9] || "Не указан");

      if (status === "Новый") newCount++;
      if (status === "Работает") startedCount++;

      if (
        meetingDate instanceof Date &&
        !isNaN(meetingDate.getTime())
      ) {
        const meetingDay = Utilities.formatDate(
          meetingDate,
          MOSCOW_TZ,
          "yyyy-MM-dd"
        );

        if (meetingDay === today) todayCount++;
      }

      return {
        row: index + 2,
        candidateId: candidateId,

        meetingId: meetingsMap[candidateId]
          ? meetingsMap[candidateId].meetingId
          : "",

        name: String(row[1] || ""),
        phone: String(row[2] || ""),
        specialty: String(row[3] || ""),

        added: formatDate_(addedDate),
        meeting: formatDate_(meetingDate),

        comment: String(row[5] || ""),
        status: status,
        source: String(row[7] || "Не указан"),
        object: object
      };
    });

    // Новые кандидаты сверху.
    candidates.reverse();

    return {
      success: true,
      candidates: candidates,
      stats: {
        total: values.length,
        newCount: newCount,
        today: todayCount,
        started: startedCount
      }
    };

  } catch (error) {
    Logger.log("getCandidates_ error: " + error.stack);

    return {
      success: false,
      message: error.message || "Не удалось загрузить кандидатов.",
      candidates: [],
      stats: {
        total: 0,
        newCount: 0,
        today: 0,
        started: 0
      }
    };
  }
}


/************************************************************
 * 5. ИЗМЕНЕНИЕ СТАТУСА КАНДИДАТА
 ************************************************************/

function updateCandidateStatus_(row, status) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const rowNumber = Number(row);
    const newStatus = String(status || "").trim();

    if (!Number.isInteger(rowNumber) || rowNumber < 2) {
      throw new Error("Некорректный номер строки.");
    }

    if (CANDIDATE_STATUSES.indexOf(newStatus) === -1) {
      throw new Error("Недопустимый статус кандидата.");
    }

    const spreadsheetId = PropertiesService
      .getScriptProperties()
      .getProperty(SHEET_ID_PROPERTY);

    if (!spreadsheetId) {
      throw new Error("Не указан ID рабочей таблицы.");
    }

    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    const historySheet = spreadsheet.getSheetByName("История");

    if (!sheet) {
      throw new Error('Лист "Кандидаты" не найден.');
    }

    if (!historySheet) {
      throw new Error('Лист "История" не найден.');
    }

    if (rowNumber > sheet.getLastRow()) {
      throw new Error("Кандидат не найден.");
    }

    const candidate = sheet.getRange(rowNumber, 1, 1, 9)
      .getValues()[0];

    const candidateId = candidate[8];
    const name = candidate[1];
    const oldStatus = String(candidate[6] || "");

    if (!candidateId) {
      throw new Error("У кандидата отсутствует ID.");
    }

    if (oldStatus === newStatus) {
      return {
        success: true,
        message: "Статус не изменился."
      };
    }

    const now = new Date();

    sheet.getRange(rowNumber, 7).setValue(newStatus);

    const historyRow = Math.max(
      historySheet.getLastRow() + 1, 2
    );

    historySheet.getRange(historyRow, 1, 1, 8).setValues([[
      "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
      candidateId,
      now,
      "Изменение статуса",
      oldStatus,
      newStatus,
      "Изменён статус кандидата: " + name,
      "CRM"
    ]]);

    SpreadsheetApp.flush();

    return {
      success: true,
      message: "Статус обновлён, изменение сохранено в истории."
    };

  } catch (error) {
    Logger.log("updateCandidateStatus_ error: " + error.stack);

    return {
      success: false,
      message: error.message || "Не удалось обновить статус."
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


/************************************************************
 * 6. ПРОВЕРКА ДОСТУПА К GOOGLE CALENDAR
 ************************************************************/

function testCalendarAccess_() {
  const calendar = CalendarApp.getCalendarById(CALENDAR_ID);

  if (!calendar) {
    throw new Error("Календарь не найден или нет доступа.");
  }

  Logger.log("Календарь подключен: " + calendar.getName());

  return calendar.getName();
}


/************************************************************
 * 7. ТЕСТОВОЕ СОЗДАНИЕ СОБЫТИЯ
 ************************************************************/

function testCreateEvent_() {
  const calendar = CalendarApp.getCalendarById(CALENDAR_ID);

  if (!calendar) {
    throw new Error("Календарь не найден.");
  }

  const start = new Date(Date.now() + 24 * 60 * 60 * 1000);
  const end = new Date(start.getTime() + 30 * 60 * 1000);

  const event = calendar.createEvent(
    "ТЕСТ — CRM STROY PODRYAD",
    start,
    end,
    {
      description: "Тестовое событие. Можно удалить."
    }
  );

  Logger.log("Тестовая встреча создана: " + event.getId());

  return event.getId();
}


/************************************************************
 * 8. ЗАЩИТА ОТ СОЗДАНИЯ НОВОЙ ТАБЛИЦЫ
 ************************************************************/

function setupCandidateSheet_() {
  throw new Error(
    "Функция отключена для защиты рабочей таблицы. " +
    "Не создавай новую таблицу поверх действующей CRM."
  );
}


/************************************************************
 * 9. ЗАЩИТА ОТ ПОВТОРНОГО ИМПОРТА
 ************************************************************/

function importOldCandidates_() {
  throw new Error(
    "Импорт отключён, чтобы не создавать дубликаты " +
    "в рабочей таблице. Для импорта нужна отдельная проверка."
  );
}


/************************************************************
 * 10. ПРОВЕРКА СОБЫТИЙ КАЛЕНДАРЯ
 ************************************************************/

function checkCalendarEvents_() {
  const calendar = CalendarApp.getCalendarById(CALENDAR_ID);

  if (!calendar) {
    throw new Error("Календарь не найден.");
  }

  const start = parseMoscowDateTime_("2026-11-23", "00:00");
  const end = parseMoscowDateTime_("2026-11-24", "00:00");

  const events = calendar.getEvents(start, end);

  Logger.log("Найдено событий: " + events.length);

  events.forEach(function(event) {
    Logger.log(
      event.getTitle() +
      " | " +
      Utilities.formatDate(
        event.getStartTime(),
        MOSCOW_TZ,
        "dd.MM.yyyy HH:mm"
      )
    );
  });

  return events.length;
}


/************************************************************
 * 11. СЛУЖЕБНЫЕ ФУНКЦИИ
 ************************************************************/

function parseMoscowDateTime_(date, time) {
  const dateMatch = /^(\d{4})-(\d{2})-(\d{2})$/.exec(date);
  const timeMatch = /^(\d{2}):(\d{2})$/.exec(time);

  if (!dateMatch) {
    throw new Error("Некорректный формат даты.");
  }

  if (!timeMatch) {
    throw new Error("Некорректный формат времени.");
  }

  const year = Number(dateMatch[1]);
  const month = Number(dateMatch[2]);
  const day = Number(dateMatch[3]);

  const hours = Number(timeMatch[1]);
  const minutes = Number(timeMatch[2]);

  const checkDate = new Date(Date.UTC(year, month - 1, day));

  if (
    checkDate.getUTCFullYear() !== year ||
    checkDate.getUTCMonth() !== month - 1 ||
    checkDate.getUTCDate() !== day
  ) {
    throw new Error("Указана несуществующая дата.");
  }

  if (
    hours < 0 ||
    hours > 23 ||
    minutes < 0 ||
    minutes > 59
  ) {
    throw new Error("Указано некорректное время.");
  }

  if (
    hours < 8 ||
    hours > 19 ||
    (minutes !== 0 && minutes !== 30) ||
    (hours === 19 && minutes !== 0)
  ) {
    throw new Error("Выбери время встречи с 08:00 до 19:00.");
  }

  return new Date(
    date + "T" + time + ":00+03:00"
  );
}


function formatDate_(value) {
  if (
    !(value instanceof Date) ||
    isNaN(value.getTime())
  ) {
    return "";
  }

  return Utilities.formatDate(
    value,
    MOSCOW_TZ,
    "dd.MM.yyyy HH:mm"
  );
}


function jsonResponse_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}


function testMaxGetUpdates_() {
  const token = PropertiesService
    .getScriptProperties()
    .getProperty("MAX_BOT_TOKEN");

  if (!token) {
    throw new Error("Не найден MAX_BOT_TOKEN");
  }

  const response = UrlFetchApp.fetch(
    "https://platform-api2.max.ru/updates?limit=100&timeout=0",
    {
      method: "get",
      headers: {
        Authorization: token
      },
      muteHttpExceptions: true
    }
  );

  Logger.log("HTTP: " + response.getResponseCode());
  Logger.log(response.getContentText());
}


/************************************************************
 * 12. ОТПРАВКА НОВОГО КАНДИДАТА В GITHUB ACTIONS / MAX
 ************************************************************/

function sendCandidateToGitHub_(candidate) {
  const properties = PropertiesService.getScriptProperties();

  const token = properties.getProperty("GITHUB_ACTIONS_TOKEN");

  if (!token) {
    throw new Error("Не найден GITHUB_ACTIONS_TOKEN.");
  }

  const url =
    "https://api.github.com/repos/Alqoire/candidate-booking/actions/workflows/notify-max.yml/dispatches";

  const payload = {
    ref: "main",
    inputs: {
      event_type: "new_candidate",
      full_name: candidate.name,
      phone: candidate.phone,
      specialty: candidate.specialty,
      meeting: candidate.meeting,
      source: candidate.source,
      comment: candidate.comment,
      site_name: String(candidate.object || "Не указан")
    }
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + token,
      Accept: "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28"
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();

  if (status !== 204) {
    throw new Error(
      "GitHub вернул HTTP " + status + ": " +
      response.getContentText()
    );
  }

  Logger.log("Уведомление о кандидате отправлено в GitHub Actions.");
}


/************************************************************
 * 13. НАСТРОЙКА ДОПОЛНИТЕЛЬНЫХ ЛИСТОВ CRM
 ************************************************************/

function setupCrmStructure_() {
  const properties = PropertiesService.getScriptProperties();
  const spreadsheetId = properties.getProperty(SHEET_ID_PROPERTY);

  if (!spreadsheetId) {
    throw new Error("Не указан ID рабочей таблицы.");
  }

  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);

  const structures = {
    "История": [
      "ID записи",
      "ID кандидата",
      "Дата и время",
      "Действие",
      "Старое значение",
      "Новое значение",
      "Комментарий",
      "Автор"
    ],

    "Встречи": [
      "ID встречи",
      "ID кандидата",
      "ФИО кандидата",
      "Телефон",
      "Специальность",
      "Дата и время встречи",
      "Статус встречи",
      "ID события Google Calendar",
      "Дата создания",
      "Причина изменения"
    ]
  };

  const result = [];

  Object.keys(structures).forEach(function(sheetName) {
    let sheet = spreadsheet.getSheetByName(sheetName);

    if (!sheet) {
      sheet = spreadsheet.insertSheet(sheetName);
    }

    const headers = structures[sheetName];

    const firstRow = sheet
      .getRange(1, 1, 1, headers.length)
      .getValues()[0];

    const isEmpty = firstRow.every(function(value) {
      return value === "" || value === null;
    });

    if (isEmpty) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold");

      sheet.setFrozenRows(1);

      result.push(sheetName + ": заголовки созданы");
    } else {
      result.push(sheetName + ": данные уже есть, лист не изменён");
    }
  });

  SpreadsheetApp.flush();

  Logger.log(result.join("\n"));

  return result.join("\n");
}


/************************************************************
 * 14. ФОРМАТИРОВАНИЕ ТАБЛИЦ CRM
 ************************************************************/

function formatCrmSheets_() {
  const ssId = PropertiesService.getScriptProperties()
    .getProperty(SHEET_ID_PROPERTY);

  if (!ssId) {
    throw new Error("Не найден ID таблицы.");
  }

  const ss = SpreadsheetApp.openById(ssId);

  const navy = "#17243A";
  const gold = "#D6AE59";
  const darkText = "#263449";

  function styleSheet(name, columns, widths, tabColor) {
    const sheet = ss.getSheetByName(name);

    if (!sheet) {
      throw new Error('Не найден лист "' + name + '".');
    }

    sheet.setFrozenRows(1);
    sheet.getBandings().forEach(b => b.remove());

    const range = sheet.getRange(1, 1, 1000, columns);

    const banding = range.applyRowBanding(
      SpreadsheetApp.BandingTheme.LIGHT_GREY
    );

    banding.setHeaderRowColor(navy);
    banding.setFirstRowColor("#FFFFFF");
    banding.setSecondRowColor("#F1F4F8");

    sheet.getRange(1, 1, 1, columns)
      .setBackground(navy)
      .setFontColor(gold)
      .setFontFamily("Arial")
      .setFontSize(10)
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setWrap(true);

    sheet.setRowHeight(1, 44);

    sheet.getRange(2, 1, 999, columns)
      .setFontFamily("Arial")
      .setFontSize(10)
      .setFontColor(darkText)
      .setVerticalAlignment("middle");

    sheet.setTabColor(tabColor);

    widths.forEach((width, index) => {
      sheet.setColumnWidth(index + 1, width);
    });

    if (!sheet.getFilter()) {
      sheet.getRange(1, 1, 1000, columns).createFilter();
    }
  }

  // ИСТОРИЯ
  styleSheet(
    "История",
    8,
    [125, 150, 165, 160, 180, 180, 280, 130],
    "#8B9AAF"
  );

  const history = ss.getSheetByName("История");

  history.getRange("C2:C1000")
    .setNumberFormat("dd.MM.yyyy HH:mm");

  history.getRange("A2:B1000")
    .setHorizontalAlignment("center");

  // ВСТРЕЧИ
  styleSheet(
    "Встречи",
    10,
    [130, 150, 200, 145, 190, 180, 165, 230, 165, 260],
    gold
  );

  const meetings = ss.getSheetByName("Встречи");

  meetings.getRange("F2:F1000")
    .setNumberFormat("dd.MM.yyyy HH:mm");

  meetings.getRange("I2:I1000")
    .setNumberFormat("dd.MM.yyyy HH:mm");

  meetings.getRange("A2:B1000")
    .setHorizontalAlignment("center");

  const statuses = [
    "Запланирована",
    "Состоялась",
    "Перенесена",
    "Отменена",
    "Не явился"
  ];

  meetings.getRange("G2:G1000")
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(statuses, true)
        .setAllowInvalid(false)
        .build()
    );

  const statusColors = [
    ["Запланирована", "#DCEAFE", "#1D4ED8"],
    ["Состоялась", "#DCFCE7", "#166534"],
    ["Перенесена", "#FEF3C7", "#92400E"],
    ["Отменена", "#FEE2E2", "#991B1B"],
    ["Не явился", "#F3E8FF", "#6B21A8"]
  ];

  const statusRange = meetings.getRange("G2:G1000");

  const statusRules = statusColors.map(item =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(item[0])
      .setBackground(item[1])
      .setFontColor(item[2])
      .setRanges([statusRange])
      .build()
  );

  const meetingRange = meetings.getRange("A2:J1000");

  const meetingDateRules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        '=И($F2<>"";ЦЕЛОЕ($F2)=СЕГОДНЯ())'
      )
      .setBackground("#FEE2E2")
      .setFontColor("#991B1B")
      .setRanges([meetingRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        '=И($F2<>"";ЦЕЛОЕ($F2)=СЕГОДНЯ()+1)'
      )
      .setBackground("#DCFCE7")
      .setFontColor("#166534")
      .setRanges([meetingRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        '=И($F2<>"";ЦЕЛОЕ($F2)<СЕГОДНЯ())'
      )
      .setBackground("#E5E7EB")
      .setFontColor("#6B7280")
      .setRanges([meetingRange])
      .build()
  ];

  meetings.setConditionalFormatRules([
    ...meetingDateRules,
    ...statusRules
  ]);

  // КАНДИДАТЫ
  const candidates = ss.getSheetByName("Кандидаты");

  if (!candidates) {
    throw new Error('Не найден лист "Кандидаты".');
  }

  const candidateRange = candidates.getRange("A2:J1000");

  const candidateDateRules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        '=И($E2<>"";ЦЕЛОЕ($E2)=СЕГОДНЯ())'
      )
      .setBackground("#FEE2E2")
      .setFontColor("#991B1B")
      .setRanges([candidateRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        '=И($E2<>"";ЦЕЛОЕ($E2)=СЕГОДНЯ()+1)'
      )
      .setBackground("#DCFCE7")
      .setFontColor("#166534")
      .setRanges([candidateRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        '=И($E2<>"";ЦЕЛОЕ($E2)<СЕГОДНЯ())'
      )
      .setBackground("#E5E7EB")
      .setFontColor("#6B7280")
      .setRanges([candidateRange])
      .build()
  ];

  candidates.setConditionalFormatRules(candidateDateRules);

  SpreadsheetApp.flush();

  Logger.log("Оформление CRM успешно применено!");
}


/************************************************************
 * 15. МИГРАЦИЯ ID КАНДИДАТОВ
 ************************************************************/

function migrateCandidateIds_() {
  const ssId = PropertiesService.getScriptProperties()
    .getProperty(SHEET_ID_PROPERTY);

  if (!ssId) {
    throw new Error("Не найден ID рабочей таблицы.");
  }

  const ss = SpreadsheetApp.openById(ssId);
  const sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    throw new Error("Лист Кандидаты не найден.");
  }

  const header = sheet.getRange("I1").getValue();

  if (header && header !== "ID кандидата") {
    throw new Error(
      "Столбец I уже занят другим заголовком. Ничего не изменено."
    );
  }

  sheet.getRange("I1").setValue("ID кандидата");

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    SpreadsheetApp.flush();
    Logger.log("Столбец ID создан. Кандидатов пока нет.");
    return;
  }

  const idRange = sheet.getRange(2, 9, lastRow - 1, 1);
  const ids = idRange.getValues();

  let created = 0;

  for (let i = 0; i < ids.length; i++) {
    if (!ids[i][0]) {
      ids[i][0] = "CAND-" + Utilities.getUuid()
        .substring(0, 8).toUpperCase();

      created++;
    }
  }

  idRange.setValues(ids);

  sheet.setColumnWidth(9, 155);

  sheet.getRange(1, 9)
    .setBackground("#17243A")
    .setFontColor("#D6AE59")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  idRange.setFontFamily("Arial")
    .setFontSize(10)
    .setHorizontalAlignment("center");

  SpreadsheetApp.flush();

  Logger.log("Готово! Создано ID: " + created);
}


/************************************************************
 * 16. СОРТИРОВКА ВСТРЕЧ
 ************************************************************/

function sortMeetingsByDate_() {
  const ssId = PropertiesService.getScriptProperties()
    .getProperty(SHEET_ID_PROPERTY);

  if (!ssId) {
    throw new Error("Не найден ID таблицы.");
  }

  const ss = SpreadsheetApp.openById(ssId);
  const sheet = ss.getSheetByName("Встречи");

  if (!sheet) {
    throw new Error('Не найден лист "Встречи".');
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 3) {
    Logger.log("Недостаточно встреч для сортировки.");
    return;
  }

  sheet.getRange(2, 1, lastRow - 1, 10)
    .sort([
      { column: 6, ascending: true }
    ]);

  SpreadsheetApp.flush();

  Logger.log("Встречи отсортированы по дате!");
}


/************************************************************
 * 17. ПЕРЕНОС СТАРЫХ КАНДИДАТОВ В РЕЕСТР ВСТРЕЧ
 ************************************************************/

function migrateOldCandidatesToMeetings_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    migrateCandidateIds_();

    const ssId = PropertiesService.getScriptProperties()
      .getProperty(SHEET_ID_PROPERTY);

    if (!ssId) {
      throw new Error("Не найден ID таблицы.");
    }

    const ss = SpreadsheetApp.openById(ssId);
    const candidates = ss.getSheetByName(SHEET_NAME);
    const meetings = ss.getSheetByName("Встречи");
    const history = ss.getSheetByName("История");

    if (!candidates || !meetings || !history) {
      throw new Error("Не найден один из необходимых листов.");
    }

    const lastRow = candidates.getLastRow();

    if (lastRow < 2) {
      Logger.log("Старых кандидатов для переноса нет.");
      return;
    }

    const data = candidates.getRange(2, 1, lastRow - 1, 9)
      .getValues();

    const meetingLastRow = meetings.getLastRow();

    const existingIds = new Set();

    if (meetingLastRow >= 2) {
      meetings.getRange(2, 2, meetingLastRow - 1, 1)
        .getValues()
        .forEach(row => {
          if (row[0]) {
            existingIds.add(String(row[0]).trim());
          }
        });
    }

    const meetingRows = [];
    const historyRows = [];
    const idUpdates = [];

    let skipped = 0;

    function parseOldMeetingDate(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return value;
      }

      if (!value) return "";

      const str = String(value).trim();

      const match = str.match(
        /^(\d{2})\.(\d{2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2}))?$/
      );

      if (match) {
        return new Date(
          Number(match[3]),
          Number(match[2]) - 1,
          Number(match[1]),
          Number(match[4] || 0),
          Number(match[5] || 0)
        );
      }

      const parsed = new Date(str);

      return isNaN(parsed.getTime()) ? "" : parsed;
    }

    data.forEach((row, index) => {
      const [
        createdAt,
        name,
        phone,
        specialty,
        meetingDate,
        comment,
        candidateStatus,
        source,
        candidateIdValue
      ] = row;

      if (!name && !phone && !specialty) return;

      let candidateId = String(candidateIdValue || "").trim();

      if (!candidateId) {
        candidateId = "CAND-" +
          Utilities.getUuid().substring(0, 8).toUpperCase();

        idUpdates.push({
          row: index + 2,
          id: candidateId
        });
      }

      if (existingIds.has(candidateId)) {
        skipped++;
        return;
      }

      const meetingId = "MEET-" +
        Utilities.getUuid().substring(0, 8).toUpperCase();

      const parsedDate = parseOldMeetingDate(meetingDate);

      const meetingStatus = parsedDate
        ? "Запланирована"
        : "Не назначена";

      const now = new Date();

      meetingRows.push([
        meetingId,
        candidateId,
        name || "",
        phone || "",
        specialty || "",
        parsedDate,
        meetingStatus,
        "",
        createdAt instanceof Date ? createdAt : now,
        "Перенос старого кандидата"
      ]);

      historyRows.push([
        "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
        candidateId,
        now,
        "Перенос в реестр встреч",
        "",
        meetingStatus,
        "Старая запись перенесена в новый реестр",
        "CRM"
      ]);

      existingIds.add(candidateId);
    });

    idUpdates.forEach(item => {
      candidates.getRange(item.row, 9).setValue(item.id);
    });

    if (meetingRows.length) {
      const startRow = Math.max(meetings.getLastRow() + 1, 2);

      meetings.getRange(startRow, 1, meetingRows.length, 10)
        .setValues(meetingRows);

      meetings.getRange(startRow, 6, meetingRows.length, 1)
        .setNumberFormat("dd.MM.yyyy HH:mm");

      meetings.getRange(startRow, 9, meetingRows.length, 1)
        .setNumberFormat("dd.MM.yyyy HH:mm");

      const historyStart = Math.max(history.getLastRow() + 1, 2);

      history.getRange(historyStart, 1, historyRows.length, 8)
        .setValues(historyRows);
    }

    SpreadsheetApp.flush();

    sortMeetingsByDate_();

    Logger.log("МИГРАЦИЯ ЗАВЕРШЕНА!");
    Logger.log("Перенесено кандидатов: " + meetingRows.length);
    Logger.log("Пропущено дублей: " + skipped);
    Logger.log("Создано недостающих ID: " + idUpdates.length);

  } finally {
    lock.releaseLock();
  }
}


/************************************************************
 * 18. ПЕРЕНОС ВСТРЕЧИ
 ************************************************************/


function rescheduleMeeting_(meetingId, newDate, newTime, reason) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    meetingId = String(meetingId || "").trim();
    reason = String(reason || "").trim();

    if (!meetingId) {
      throw new Error("Не указан ID встречи.");
    }

    if (!reason) {
      throw new Error("Укажи причину переноса.");
    }

    const start = parseMoscowDateTime_(newDate, newTime);
    const end = new Date(start.getTime() + 30 * 60 * 1000);

    const ssId = PropertiesService.getScriptProperties()
      .getProperty(SHEET_ID_PROPERTY);

    if (!ssId) {
      throw new Error("Не найдена рабочая таблица.");
    }

    const ss = SpreadsheetApp.openById(ssId);
    const meetings = ss.getSheetByName("Встречи");
    const candidates = ss.getSheetByName(SHEET_NAME);
    const history = ss.getSheetByName("История");

    if (!meetings || !candidates || !history) {
      throw new Error("Не найдены необходимые листы.");
    }

    const lastRow = meetings.getLastRow();

    if (lastRow < 2) {
      throw new Error("Встречи не найдены.");
    }

    const rows = meetings.getRange(2, 1, lastRow - 1, 10)
      .getValues();

    const index = rows.findIndex(row =>
      String(row[0]).trim() === meetingId
    );

    if (index === -1) {
      throw new Error("Встреча не найдена.");
    }

    const rowNumber = index + 2;
    const meeting = rows[index];

    const candidateId = String(meeting[1]).trim();
    const name = meeting[2];
    const oldDate = meeting[5];
    const eventId = String(meeting[7] || "").trim();

    if (meeting[6] === "Отменена") {
      throw new Error("Нельзя перенести отменённую встречу.");
    }

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);

    if (!calendar) {
      throw new Error("Календарь недоступен.");
    }

    let event = eventId
      ? calendar.getEventById(eventId)
      : null;

    if (!event) {
      event = calendar.createEvent(
        "Встреча с кандидатом: " + name,
        start,
        end,
        {
          description:
            "ID кандидата: " + candidateId +
            "\nID встречи: " + meetingId
        }
      );

      event.removeAllReminders();
      event.addPopupReminder(60);

    } else {
      event.setTime(start, end);
    }

    const now = new Date();

    // Обновляем реестр встреч.
    meetings.getRange(rowNumber, 6).setValue(start);
    meetings.getRange(rowNumber, 7).setValue("Перенесена");
    meetings.getRange(rowNumber, 8).setValue(event.getId());
    meetings.getRange(rowNumber, 9).setValue(now);
    meetings.getRange(rowNumber, 10).setValue(reason);

    // Обновляем дату кандидата.
    const candidateLastRow = candidates.getLastRow();

    let candidateData = {};

    if (candidateLastRow >= 2) {
      const candidateRows = candidates
        .getRange(2, 1, candidateLastRow - 1, 10)
        .getValues();

      const candidateIndex = candidateRows.findIndex(row =>
        String(row[8]).trim() === candidateId
      );

      if (candidateIndex !== -1) {
        const candidateRow = candidateRows[candidateIndex];

        candidates.getRange(candidateIndex + 2, 5).setValue(start);

        candidateData = {
          name: candidateRow[1],
          phone: candidateRow[2],
          specialty: candidateRow[3],
          source: candidateRow[7],
          comment: candidateRow[5],
          object: candidateRow[9] || "Не указан"
        };
      }
    }

    // Записываем действие в историю.
    history.appendRow([
      "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
      candidateId,
      now,
      "Перенос встречи",
      oldDate,
      start,
      reason,
      "CRM"
    ]);

    SpreadsheetApp.flush();

    sortMeetingsByDate_();

    // Отправляем уведомление о переносе в MAX через GitHub Actions.
    let notificationSent = false;
    let notificationErrorMessage = "";

    try {
      const notificationData = {
        name: candidateData.name || name,
        phone: candidateData.phone || meeting[3],
        specialty: candidateData.specialty || meeting[4],
        source: candidateData.source || "",
        comment: candidateData.comment || "",
        object: candidateData.object || "Не указан",

        oldMeeting: oldDate instanceof Date
          ? Utilities.formatDate(
              oldDate,
              MOSCOW_TZ,
              "dd.MM.yyyy HH:mm"
            )
          : String(oldDate || "Не указано"),

        meeting: Utilities.formatDate(
          start,
          MOSCOW_TZ,
          "dd.MM.yyyy HH:mm"
        ),

        reason: reason
      };

      Logger.log("Начинаем отправку уведомления о переносе.");
      Logger.log("Тип события: rescheduled");
      Logger.log("Данные уведомления: " + JSON.stringify(notificationData));

      sendMeetingNotificationToGitHub_(
        "rescheduled",
        notificationData
      );

      notificationSent = true;

      Logger.log("GitHub принял запрос на уведомление о переносе.");

    } catch (notificationError) {
      notificationErrorMessage =
        notificationError.message || String(notificationError);

      Logger.log("ОШИБКА ОТПРАВКИ MAX: " + notificationErrorMessage);
      Logger.log(notificationError.stack || "Stack отсутствует");
    }

    return {
      success: true,
      notificationSent: notificationSent,
      message: notificationSent
        ? "Встреча перенесена. GitHub принял запрос на уведомление."
        : "Встреча перенесена, но уведомление не отправлено: " +
          notificationErrorMessage,
      meetingId: meetingId,
      notificationError: notificationErrorMessage
    };

  } catch (error) {
    Logger.log("rescheduleMeeting_ error: " + error.stack);

    return {
      success: false,
      notificationSent: false,
      message: error.message || "Не удалось перенести встречу."
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}



/************************************************************
 * 19. УВЕДОМЛЕНИЯ О ПЕРЕНОСЕ И ДРУГИХ СОБЫТИЯХ
 ************************************************************/

/**
 * GitHub workflow_dispatch не принимает пустые строки в inputs → HTTP 422.
 * Все значения нормализуем: trim + fallback, без "".
 */

function sanitizeWorkflowInput_(value, fallback, maxLength) {
  const text = String(value == null ? "" : value).trim();
  if (!text) return fallback || "-";

  const limit = Number(maxLength) || 500;
  return text.length > limit
    ? text.substring(0, limit)
    : text;
}


function sendMeetingNotificationToGitHub_(eventType, candidate) {
  const token = PropertiesService.getScriptProperties()
    .getProperty("GITHUB_ACTIONS_TOKEN");

  if (!token) {
    throw new Error("Не найден GITHUB_ACTIONS_TOKEN.");
  }

  candidate = candidate || {};

  const url =
    "https://api.github.com/repos/Alqoire/candidate-booking/actions/workflows/notify-max.yml/dispatches";

  const payload = {
    ref: "main",
    inputs: {
      event_type: sanitizeWorkflowInput_(eventType, "unknown"),
      full_name: sanitizeWorkflowInput_(candidate.name, "Без ФИО"),
      phone: sanitizeWorkflowInput_(candidate.phone, "-"),
      specialty: sanitizeWorkflowInput_(candidate.specialty, "-"),
      meeting: sanitizeWorkflowInput_(candidate.meeting, "-"),
      old_meeting: sanitizeWorkflowInput_(candidate.oldMeeting, "-"),
      reason: sanitizeWorkflowInput_(candidate.reason, "-"),
      source: sanitizeWorkflowInput_(candidate.source, "-"),
      comment: sanitizeWorkflowInput_(candidate.comment, "-", 4000),
      site_name: sanitizeWorkflowInput_(candidate.object, "Не указан")
    }
  };

  Logger.log("Отправка уведомления в GitHub.");
  Logger.log("Тип события: " + eventType);
  Logger.log("Кандидат: " + candidate.name);
  Logger.log("Новая встреча: " + candidate.meeting);
  Logger.log("Старая встреча: " + candidate.oldMeeting);

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + token,
      Accept: "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28"
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();
  const responseText = response.getContentText();

  Logger.log("GitHub HTTP: " + status);
  Logger.log("Ответ GitHub: " + responseText);

  if (status !== 204) {
    throw new Error(
      "GitHub вернул HTTP " + status + ": " + responseText
    );
  }

  Logger.log("GitHub принял запрос на уведомление.");

  return true;
}


/************************************************************
 * 20. ПОЛУЧЕНИЕ СПИСКА ОБЪЕКТОВ
 ************************************************************/

function getGoogleSpreadsheetUrl_() {
  var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!spreadsheetId) throw new Error("Не указан ID основной Google Таблицы в свойствах скрипта.");
  var spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  return { success: true, url: spreadsheet.getUrl(), name: spreadsheet.getName() };
}

function getObjects_() {
  var cached = spCacheGetJson_("sp:objects:v1");
  if (Array.isArray(cached)) return cached.slice();
  var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!ssId) throw new Error("Не найден ID рабочей таблицы.");
  var ss = SpreadsheetApp.openById(ssId);
  var sheet = ss.getSheetByName("Объекты");
  if (!sheet) throw new Error("Лист «Объекты» не найден.");
  var lastRow = sheet.getLastRow();
  var objects = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues()
    .map(function(row) { return String(row[0] || "").trim(); }).filter(Boolean);
  spCachePutJson_("sp:objects:v1", objects, 120);
  return objects.slice();
}

/** Пакет данных для карточек объектов. Читаем нужные листы по одному разу. */
/** Быстрый справочник объектов: только названия. Тяжёлые данные загружаются после выбора объекта. */
function getObjectsPageData_(allowedObjects) {
  var objects = spCacheGetJson_("sp:objects-catalog:v2");
  if (!Array.isArray(objects)) {
    var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!ssId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(ssId);
    var sheet = ss.getSheetByName("Объекты");
    if (!sheet) throw new Error("Лист «Объекты» не найден.");
    var last = sheet.getLastRow();
    objects = last < 2 ? [] : sheet.getRange(2, 1, last - 1, 1).getDisplayValues()
      .map(function(r) { return String(r[0] || "").trim(); })
      .filter(Boolean);
    spCachePutJson_("sp:objects-catalog:v2", objects, 600);
    spCachePutJson_("sp:objects:v1", objects, 600);
  }
  var visible = objects.slice();
  if (Array.isArray(allowedObjects)) {
    var allow = {};
    allowedObjects.forEach(function(v) { allow[String(v || "").trim()] = true; });
    visible = visible.filter(function(name) { return !!allow[name]; });
  }
  return { success: true, objects: visible, summaries: {}, generatedAt: new Date().toISOString(), lightweight: true };
}


/************************************************************
 * 21. ДОБАВЛЕНИЕ НОВОГО ОБЪЕКТА
 ************************************************************/

function addObject_(objectName) {
  objectName = String(objectName || "").trim();
  if (!objectName) throw new Error("Введите название объекта.");
  if (objectName.length > 160) throw new Error("Название объекта слишком длинное.");
  var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!ssId) throw new Error("Не найден ID рабочей таблицы.");
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(ssId);
    var sheet = ss.getSheetByName("Объекты");
    if (!sheet) throw new Error("Лист «Объекты» не найден.");
    var last = sheet.getLastRow();
    var existing = last < 2 ? [] : sheet.getRange(2,1,last-1,1).getDisplayValues().map(function(r){return String(r[0]||"").trim();});
    if (existing.some(function(name){return name.toLowerCase()===objectName.toLowerCase();})) {
      return {success:false,message:"Такой объект уже существует."};
    }
    sheet.appendRow([objectName,new Date()]);
    spInvalidateReferenceCaches_();
    return {success:true,message:"Объект добавлен.",objects:existing.concat([objectName])};
  } finally { if(lock.hasLock()) lock.releaseLock(); }
}

function cancelMeeting_(meetingId, reason) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    meetingId = String(meetingId || "").trim();
    reason = String(reason || "").trim();

    if (!meetingId) {
      throw new Error("Не указан ID встречи.");
    }

    if (!reason) {
      throw new Error("Укажи причину отмены.");
    }

    const ssId = PropertiesService.getScriptProperties()
      .getProperty(SHEET_ID_PROPERTY);

    if (!ssId) {
      throw new Error("Не найдена рабочая таблица.");
    }

    const ss = SpreadsheetApp.openById(ssId);
    const meetings = ss.getSheetByName("Встречи");
    const candidates = ss.getSheetByName(SHEET_NAME);
    const history = ss.getSheetByName("История");

    if (!meetings || !candidates || !history) {
      throw new Error("Не найдены необходимые листы.");
    }

    const lastRow = meetings.getLastRow();

    if (lastRow < 2) {
      throw new Error("Встречи не найдены.");
    }

    const rows = meetings
      .getRange(2, 1, lastRow - 1, 10)
      .getValues();

    const index = rows.findIndex(row =>
      String(row[0]).trim() === meetingId
    );

    if (index === -1) {
      throw new Error("Встреча не найдена.");
    }

    const rowNumber = index + 2;
    const meeting = rows[index];

    const candidateId = String(meeting[1] || "").trim();
    const name = meeting[2];
    const oldDate = meeting[5];
    const eventId = String(meeting[7] || "").trim();
    const status = String(meeting[6] || "").trim();

    if (status === "Отменена") {
      throw new Error("Эта встреча уже отменена.");
    }

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);

    if (!calendar) {
      throw new Error("Календарь недоступен.");
    }

    // Удаляем событие из Google Calendar.
    if (eventId) {
      const event = calendar.getEventById(eventId);

      if (event) {
        event.deleteEvent();
      }
    }

    const now = new Date();

    // Обновляем статус встречи.
    meetings.getRange(rowNumber, 7).setValue("Отменена");
    meetings.getRange(rowNumber, 9).setValue(now);
    meetings.getRange(rowNumber, 10).setValue(reason);

    // Находим кандидата и очищаем дату его встречи.
    const candidateLastRow = candidates.getLastRow();
    let candidateData = {};

    if (candidateLastRow >= 2) {
      const candidateRows = candidates
        .getRange(2, 1, candidateLastRow - 1, 10)
        .getValues();

      const candidateIndex = candidateRows.findIndex(row =>
        String(row[8] || "").trim() === candidateId
      );

      if (candidateIndex !== -1) {
        const candidateRow = candidateRows[candidateIndex];

        candidateData = {
          name: candidateRow[1],
          phone: candidateRow[2],
          specialty: candidateRow[3],
          source: candidateRow[7],
          comment: candidateRow[5],
          object: candidateRow[9] || "Не указан"
        };

        candidates
          .getRange(candidateIndex + 2, 5)
          .clearContent();
      }
    }

    // Записываем отмену в историю.
    history.appendRow([
      "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
      candidateId,
      now,
      "Отмена встречи",
      oldDate,
      "",
      reason,
      "CRM"
    ]);

    SpreadsheetApp.flush();

    sortMeetingsByDate_();

    // Отправляем уведомление в MAX.
    let notificationSent = false;
    let notificationErrorMessage = "";

    try {
      const notificationData = {
        name: candidateData.name || name,
        phone: candidateData.phone || meeting[3],
        specialty: candidateData.specialty || meeting[4],
        source: candidateData.source || "",
        comment: candidateData.comment || "",
        object: candidateData.object || "Не указан",

        oldMeeting: oldDate instanceof Date
          ? Utilities.formatDate(
              oldDate,
              MOSCOW_TZ,
              "dd.MM.yyyy HH:mm"
            )
          : String(oldDate || "Не указано"),

        meeting: "",
        reason: reason
      };

      sendMeetingNotificationToGitHub_(
        "cancelled",
        notificationData
      );

      notificationSent = true;

      Logger.log("Уведомление об отмене принято GitHub.");

    } catch (notificationError) {
      notificationErrorMessage =
        notificationError.message || String(notificationError);

      Logger.log(
        "ОШИБКА ОТПРАВКИ MAX: " + notificationErrorMessage
      );
    }

    return {
      success: true,
      notificationSent: notificationSent,
      message: notificationSent
        ? "Встреча отменена. Уведомление отправлено."
        : "Встреча отменена, но уведомление не отправлено: " +
          notificationErrorMessage,
      meetingId: meetingId,
      notificationError: notificationErrorMessage
    };

  } catch (error) {
    Logger.log("cancelMeeting_ error: " + error.stack);

    return {
      success: false,
      notificationSent: false,
      message: error.message || "Не удалось отменить встречу."
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


/**
 * АВТОМАТИЧЕСКИЕ НАПОМИНАНИЯ В MAX ЗА 2 ЧАСА
 * Проверка встреч каждые 5 минут.
 */



/**
 * АВТОМАТИЧЕСКИЕ ГРУППОВЫЕ НАПОМИНАНИЯ В MAX ЗА 2 ЧАСА
 * Проверка встреч каждые 5 минут.
 * Все кандидаты с одинаковой датой и временем — в одном сообщении.
 */

function crmIsTrustedReminderTrigger_(e) {
  const triggerUid = String(e && e.triggerUid || '');
  if (!triggerUid) return false;
  return ScriptApp.getProjectTriggers().some(function(trigger) {
    return trigger.getHandlerFunction() === 'sendTwoHourReminders' &&
      String(trigger.getUniqueId()) === triggerUid;
  });
}

function sendTwoHourReminders(e, adminToken) {
  // Time-driven triggers supply triggerUid. Browser callers must have an admin session.
  if (!crmIsTrustedReminderTrigger_(e)) crmAdminRequire_(adminToken);
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(1000)) return;

  try {
    const properties = PropertiesService.getScriptProperties();
    const spreadsheetId = properties.getProperty("CANDIDATE_SHEET_ID");

    if (!spreadsheetId) {
      throw new Error("Не найден ID рабочей таблицы.");
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const meetingsSheet = ss.getSheetByName("Встречи");
    const candidatesSheet = ss.getSheetByName("Кандидаты");

    if (!meetingsSheet || !candidatesSheet) {
      throw new Error("Не найден лист Встречи или Кандидаты.");
    }

    const meetings = meetingsSheet.getDataRange().getValues();
    const candidates = candidatesSheet.getDataRange().getValues();

    if (meetings.length < 2 || candidates.length < 2) return;

    const now = Date.now();
    const twoHours = 2 * 60 * 60 * 1000;

    // Индекс кандидатов по ID из колонки I.
    const candidatesById = {};

    for (let i = 1; i < candidates.length; i++) {
      const candidateId = String(candidates[i][8] || "").trim();

      if (candidateId) {
        candidatesById[candidateId] = candidates[i];
      }
    }

    // Статусы, для которых напоминания не отправляются.
    const skippedStatuses = [
      "Приехал на объект",
      "На испытательном сроке",
      "Работает",
      "Отказ",
      "Не приехал",
      "Не прошёл испытательный срок"
    ];

    // Группировка по точной дате и времени встречи.
    const groups = {};

    for (let i = 1; i < meetings.length; i++) {
      const row = meetings[i];

      const meetingId = String(row[0] || "").trim();
      const candidateId = String(row[1] || "").trim();
      const meetingDate = row[5];
      const meetingStatus = String(row[6] || "").trim();

      if (!meetingId || !candidateId || !meetingDate) continue;

      if (!["Запланирована", "Перенесена"].includes(meetingStatus)) {
        continue;
      }

      const candidateRow = candidatesById[candidateId];

      if (!candidateRow) continue;

      const candidateStatus = String(candidateRow[6] || "").trim();

      if (skippedStatuses.includes(candidateStatus)) continue;

      let meetingTime;

      if (meetingDate instanceof Date) {
        meetingTime = meetingDate.getTime();
      } else {
        meetingTime = parseReminderDate_(meetingDate);
      }

      if (!meetingTime) continue;

      const timeLeft = meetingTime - now;

      // Берём только встречи в ближайшие два часа.
      if (timeLeft <= 0 || timeLeft > twoHours) continue;

      // Уникальный ключ каждой встречи для защиты от повторов.
      const reminderKey =
        "REMINDER_2H_" + meetingId + "_" + meetingTime;

      if (properties.getProperty(reminderKey)) continue;

      // Все встречи с одинаковым timestamp попадают в одну группу.
      const groupKey = String(meetingTime);

      if (!groups[groupKey]) {
        groups[groupKey] = {
          meetingTime: meetingTime,
          candidates: []
        };
      }

      groups[groupKey].candidates.push({
        meetingId: meetingId,
        reminderKey: reminderKey,
        name: String(candidateRow[1] || "Без имени"),
        phone: String(candidateRow[2] || "-"),
        specialty: String(candidateRow[3] || "-"),
        object: String(candidateRow[9] || "Не указан")
      });
    }

    // Отправляем одно уведомление на каждое время встречи.
    const groupKeys = Object.keys(groups).sort(
      (a, b) => Number(a) - Number(b)
    );

    groupKeys.forEach(function(groupKey) {
      const group = groups[groupKey];

      const meetingText = Utilities.formatDate(
        new Date(group.meetingTime),
        MOSCOW_TZ,
        "dd.MM.yyyy HH:mm"
      );

      const candidateList = group.candidates.map(
        function(candidate, index) {
          return (
            (index + 1) + ". " + candidate.name +
            "\n   Специальность: " + candidate.specialty +
            "\n   Телефон: " + candidate.phone 
          );
        }
      ).join("\n\n");

      try {
        // Отправляем одну общую заявку в GitHub.
        sendMeetingNotificationToGitHub_("reminder_group", {
          name: "Групповое напоминание",
          phone: "-",
          specialty: "Несколько кандидатов",
          meeting: meetingText,
          source: "",
          comment: candidateList,
          object: "Несколько кандидатов"
        });

        // Отмечаем каждую встречу только после успешной отправки.
        group.candidates.forEach(function(candidate) {
          properties.setProperty(
            candidate.reminderKey,
            new Date().toISOString()
          );
        });

        Logger.log(
          "Групповое напоминание отправлено. " +
          "Кандидатов: " + group.candidates.length +
          ". Время: " + meetingText
        );

      } catch (error) {
        Logger.log(
          "Ошибка группового напоминания на " +
          meetingText + ": " + error.message
        );
      }
    });

  } finally {
    lock.releaseLock();
  }
}


/**
 * Преобразование даты из таблицы, если она хранится текстом.
 * Поддерживает формат dd.MM.yyyy HH:mm
 */
function parseReminderDate_(value) {
  if (value instanceof Date) return value.getTime();

  const match = String(value).match(
    /^(\d{2})\.(\d{2})\.(\d{4})\s+(\d{2}):(\d{2})$/
  );

  if (!match) return null;

  const day = Number(match[1]);
  const month = Number(match[2]) - 1;
  const year = Number(match[3]);
  const hours = Number(match[4]);
  const minutes = Number(match[5]);

  // Формируем дату в московском часовом поясе
  const iso =
    Utilities.formatString(
      "%04d-%02d-%02dT%02d:%02d:00+03:00",
      year, month + 1, day, hours, minutes
    );

  const timestamp = new Date(iso).getTime();

  return isNaN(timestamp) ? null : timestamp;
}

/**
 * Установка автоматической проверки каждые 5 минут.
 * Повторный запуск не создаёт дублирующих триггеров.
 */
function setupTwoHourReminderTrigger_() {
  const handler = "sendTwoHourReminders";

  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === handler) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(handler)
    .timeBased()
    .everyMinutes(5)
    .create();

  Logger.log("Триггер напоминаний установлен: каждые 5 минут.");
}


/************************************************************
 * 22. ПОЛУЧЕНИЕ ВСТРЕЧ ДЛЯ КАЛЕНДАРЯ CRM
 ************************************************************/

function getCalendarMeetings_(startDate, endDate) {
  try {
    startDate = String(startDate || "").trim();
    endDate = String(endDate || "").trim();

    // Проверяем формат дат.
    const datePattern = /^\d{4}-\d{2}-\d{2}$/;

    if (!datePattern.test(startDate) || !datePattern.test(endDate)) {
      throw new Error("Некорректный формат периода календаря.");
    }

    // Границы периода по московскому времени.
    const start = new Date(startDate + "T00:00:00+03:00");
    const end = new Date(endDate + "T00:00:00+03:00");

    if (
      isNaN(start.getTime()) ||
      isNaN(end.getTime()) ||
      end <= start
    ) {
      throw new Error("Некорректный период календаря.");
    }

    const ssId = PropertiesService
      .getScriptProperties()
      .getProperty(SHEET_ID_PROPERTY);

    if (!ssId) {
      throw new Error("Не найдена рабочая таблица.");
    }

    const ss = SpreadsheetApp.openById(ssId);

    const meetingsSheet = ss.getSheetByName("Встречи");
    const candidatesSheet = ss.getSheetByName(SHEET_NAME);

    if (!meetingsSheet || !candidatesSheet) {
      throw new Error("Не найдены листы встреч или кандидатов.");
    }

    const meetingsLastRow = meetingsSheet.getLastRow();
    const candidatesLastRow = candidatesSheet.getLastRow();

    if (meetingsLastRow < 2) {
      return {
        success: true,
        meetings: []
      };
    }

    const meetings = meetingsSheet
      .getRange(2, 1, meetingsLastRow - 1, 10)
      .getValues();

    const candidates = candidatesLastRow >= 2
      ? candidatesSheet
          .getRange(2, 1, candidatesLastRow - 1, 10)
          .getValues()
      : [];

    // Индекс кандидатов по ID.
    const candidatesById = {};

    candidates.forEach(function(row) {
      const candidateId = String(row[8] || "").trim();

      if (!candidateId) return;

      candidatesById[candidateId] = row;
    });

    const result = [];

    meetings.forEach(function(row) {
      const meetingId = String(row[0] || "").trim();
      const candidateId = String(row[1] || "").trim();
      const meetingDate = row[5];

      if (!meetingId || !candidateId || !meetingDate) {
        return;
      }

      const meetingTime = meetingDate instanceof Date
        ? meetingDate.getTime()
        : parseReminderDate_(meetingDate);

      if (!meetingTime) return;

      // Конец периода не включается.
      if (
        meetingTime < start.getTime() ||
        meetingTime >= end.getTime()
      ) {
        return;
      }

      const candidate = candidatesById[candidateId] || [];

      const dateObject = new Date(meetingTime);

      result.push({
        meetingId: meetingId,
        candidateId: candidateId,

        name: String(candidate[1] || row[2] || ""),
        phone: String(candidate[2] || row[3] || ""),
        specialty: String(candidate[3] || row[4] || ""),

        date: Utilities.formatDate(
          dateObject,
          MOSCOW_TZ,
          "yyyy-MM-dd"
        ),

        time: Utilities.formatDate(
          dateObject,
          MOSCOW_TZ,
          "HH:mm"
        ),

        meeting: Utilities.formatDate(
          dateObject,
          MOSCOW_TZ,
          "dd.MM.yyyy HH:mm"
        ),

        status: String(row[6] || ""),
        object: String(candidate[9] || "Не указан"),
        comment: String(candidate[5] || ""),
        source: String(candidate[7] || ""),
        calendarEventId: String(row[7] || "")
      });
    });

    // Сортировка по времени встречи.
    result.sort(function(a, b) {
      return a.date.localeCompare(b.date) ||
        a.time.localeCompare(b.time);
    });

    return {
      success: true,
      meetings: result
    };

  } catch (error) {
    Logger.log("getCalendarMeetings_ error: " + error.stack);

    return {
      success: false,
      message: error.message || "Не удалось загрузить календарь.",
      meetings: []
    };
  }
}

function testGetCalendarMeetings_() {
  const result = getCalendarMeetings_(
    "2026-11-23",
    "2026-11-25"
  );

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}


/************************************************************
 * 24. ПРОФИЛЬ КАНДИДАТА И ИСТОРИЯ
 ************************************************************/

/**
 * Преобразование значений таблицы в безопасный текст.
 */
function profileValueToText_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(
      value,
      MOSCOW_TZ,
      "dd.MM.yyyy HH:mm"
    );
  }

  return String(value == null ? "" : value);
}

/**
 * Получение полного профиля кандидата.
 * Включает данные, встречи и историю.
 */
function getCandidateProfile_(candidateId) {
  try {
    candidateId = String(candidateId || "").trim();

    if (!candidateId) {
      throw new Error("Не указан ID кандидата.");
    }

    const spreadsheetId = PropertiesService
      .getScriptProperties()
      .getProperty(SHEET_ID_PROPERTY);

    if (!spreadsheetId) {
      throw new Error("Не найдена рабочая таблица.");
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);

    const candidates = ss.getSheetByName(SHEET_NAME);
    const meetings = ss.getSheetByName("Встречи");
    const history = ss.getSheetByName("История");

    if (!candidates || !meetings || !history) {
      throw new Error("Не найдены необходимые листы.");
    }

    const candidateLastRow = candidates.getLastRow();

    if (candidateLastRow < 2) {
      throw new Error("Кандидат не найден.");
    }

    const candidateRows = candidates
      .getRange(2, 1, candidateLastRow - 1, 10)
      .getValues();

    const candidateIndex = candidateRows.findIndex(row =>
      String(row[8] || "").trim() === candidateId
    );

    if (candidateIndex === -1) {
      throw new Error("Кандидат не найден.");
    }

    const row = candidateRows[candidateIndex];

    const candidate = {
      candidateId: candidateId,
      row: candidateIndex + 2,
      added: profileValueToText_(row[0]),
      name: String(row[1] || ""),
      phone: String(row[2] || ""),
      specialty: String(row[3] || ""),
      meeting: profileValueToText_(row[4]),
      comment: String(row[5] || ""),
      status: String(row[6] || ""),
      source: String(row[7] || "Не указан"),
      object: String(row[9] || "Не указан")
    };

    // Получаем все встречи кандидата.
    const meetingsLastRow = meetings.getLastRow();

    const meetingRows = meetingsLastRow >= 2
      ? meetings.getRange(2, 1, meetingsLastRow - 1, 10)
          .getValues()
      : [];

    const candidateMeetings = meetingRows
      .filter(item =>
        String(item[1] || "").trim() === candidateId
      )
      .map(item => ({
        meetingId: String(item[0] || ""),
        date: profileValueToText_(item[5]),
        status: String(item[6] || ""),
        reason: String(item[9] || ""),
        created: profileValueToText_(item[8])
      }))
      .sort((a, b) => {
        const da = a.created || a.date;
        const db = b.created || b.date;
        return db.localeCompare(da);
      });

    // Получаем историю взаимодействий.
    const historyLastRow = history.getLastRow();

    const historyRows = historyLastRow >= 2
      ? history.getRange(2, 1, historyLastRow - 1, 8)
          .getValues()
      : [];

    const candidateHistory = historyRows
      .filter(item =>
        String(item[1] || "").trim() === candidateId
      )
      .map(item => ({
        id: String(item[0] || ""),
        date: profileValueToText_(item[2]),
        action: String(item[3] || ""),
        oldValue: profileValueToText_(item[4]),
        newValue: profileValueToText_(item[5]),
        comment: String(item[6] || ""),
        author: String(item[7] || "CRM"),
        sortTime: item[2] instanceof Date
          ? item[2].getTime()
          : 0
      }))
      .sort((a, b) => b.sortTime - a.sortTime)
      .map(item => {
        delete item.sortTime;
        return item;
      });

    return {
      success: true,
      candidate: candidate,
      meetings: candidateMeetings,
      history: candidateHistory
    };

  } catch (error) {
    Logger.log("getCandidateProfile_ error: " + error.stack);

    return {
      success: false,
      message: error.message || "Не удалось загрузить профиль."
    };
  }
}

/**
 * Добавление заметки в историю кандидата.
 */
function addCandidateNote_(candidateId, note) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    candidateId = String(candidateId || "").trim();
    note = String(note || "").trim();

    if (!candidateId) {
      throw new Error("Не указан ID кандидата.");
    }

    if (!note) {
      throw new Error("Напиши текст заметки.");
    }

    if (note.length > 2000) {
      throw new Error("Заметка не должна превышать 2000 символов.");
    }

    const spreadsheetId = PropertiesService
      .getScriptProperties()
      .getProperty(SHEET_ID_PROPERTY);

    if (!spreadsheetId) {
      throw new Error("Не найдена рабочая таблица.");
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);

    const candidates = ss.getSheetByName(SHEET_NAME);
    const history = ss.getSheetByName("История");

    if (!candidates || !history) {
      throw new Error("Не найдены необходимые листы.");
    }

    const lastRow = candidates.getLastRow();

    if (lastRow < 2) {
      throw new Error("Кандидат не найден.");
    }

    const ids = candidates
      .getRange(2, 9, lastRow - 1, 1)
      .getValues();

    const exists = ids.some(row =>
      String(row[0] || "").trim() === candidateId
    );

    if (!exists) {
      throw new Error("Кандидат не найден.");
    }

    const now = new Date();

    history.appendRow([
      "HIST-" + Utilities.getUuid()
        .substring(0, 8).toUpperCase(),
      candidateId,
      now,
      "Заметка рекрутера",
      "",
      "",
      note,
      "CRM"
    ]);

    SpreadsheetApp.flush();

    return {
      success: true,
      message: "Заметка сохранена."
    };

  } catch (error) {
    Logger.log("addCandidateNote_ error: " + error.stack);

    return {
      success: false,
      message: error.message || "Не удалось сохранить заметку."
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


/**
 * АНАЛИТИКА STROY PODRYAD CRM
 * Периоды: today, week, month, lastMonth, all, custom
 */
function getRecruitmentAnalytics_(filters) {
  try {
    filters = filters || {};

    const properties = PropertiesService.getScriptProperties();
    const spreadsheetId = properties.getProperty(SHEET_ID_PROPERTY);

    if (!spreadsheetId) {
      throw new Error("Не указан ID рабочей таблицы.");
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const candidatesSheet = ss.getSheetByName(SHEET_NAME);
    const meetingsSheet = ss.getSheetByName("Встречи");
    const historySheet = ss.getSheetByName("История");

    if (!candidatesSheet || !meetingsSheet || !historySheet) {
      throw new Error("Не найдены необходимые листы CRM.");
    }

    const now = new Date();
    const period = filters.period || "month";

    let startDate = null;
    let endDate = new Date(now);
    endDate.setHours(23, 59, 59, 999);

    if (period === "today") {
      startDate = new Date(now);
      startDate.setHours(0, 0, 0, 0);

    } else if (period === "week") {
      startDate = new Date(now);
      startDate.setDate(startDate.getDate() - 6);
      startDate.setHours(0, 0, 0, 0);

    } else if (period === "month") {
      startDate = new Date(now.getFullYear(), now.getMonth(), 1);

    } else if (period === "lastMonth") {
      startDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
      endDate = new Date(now.getFullYear(), now.getMonth(), 0);
      endDate.setHours(23, 59, 59, 999);

    } else if (period === "custom") {
      startDate = parseAnalyticsDate_(filters.startDate);
      endDate = parseAnalyticsDate_(filters.endDate);

      if (!startDate || !endDate) {
        throw new Error("Укажите корректные даты периода.");
      }

      startDate.setHours(0, 0, 0, 0);
      endDate.setHours(23, 59, 59, 999);

      if (startDate > endDate) {
        throw new Error("Начало периода позже его окончания.");
      }

    } else if (period !== "all") {
      throw new Error("Неизвестный период аналитики.");
    }

    function isInPeriod(date) {
      if (period === "all") return true;
      if (!date) return false;

      return date >= startDate && date <= endDate;
    }

    function countBy(items, getter) {
      const result = {};

      items.forEach(function(item) {
        const value = String(getter(item) || "Не указан");
        result[value] = (result[value] || 0) + 1;
      });

      return Object.keys(result)
        .map(function(name) {
          return { name: name, count: result[name] };
        })
        .sort(function(a, b) {
          return b.count - a.count;
        });
    }

    // Кандидаты: A — дата, D — специальность,
    // G — статус, H — источник, I — ID, J — объект.
    const lastCandidateRow = candidatesSheet.getLastRow();

    const candidateRows = lastCandidateRow >= 2
      ? candidatesSheet
          .getRange(2, 1, lastCandidateRow - 1, 10)
          .getValues()
      : [];

    let allCandidates = candidateRows.map(function(row) {
      return {
        added: parseAnalyticsDate_(row[0]),
        name: String(row[1] || ""),
        specialty: String(row[3] || "Не указана"),
        status: String(row[6] || "Не указан").trim(),
        source: String(row[7] || "Не указан"),
        id: String(row[8] || ""),
        object: String(row[9] || "Не указан")
      };
    });

    // Object scoping is applied before aggregation so totals and conversion rates
    // cannot leak information from another user's construction sites.
    if (Array.isArray(filters.allowedObjects)) {
      const allowed = filters.allowedObjects.map(function(value) { return String(value || "").trim().toLowerCase(); }).filter(Boolean);
      if (allowed.indexOf("*") === -1) {
        allCandidates = allCandidates.filter(function(candidate) {
          return allowed.indexOf(String(candidate.object || "").trim().toLowerCase()) !== -1;
        });
      }
    }
    const allowedCandidateIds = {};
    allCandidates.forEach(function(candidate) { if (candidate.id) allowedCandidateIds[candidate.id] = true; });

    // Кандидаты, добавленные в выбранный период.
    const candidates = allCandidates.filter(function(candidate) {
      return isInPeriod(candidate.added);
    });

    // История взаимодействий.
    const lastHistoryRow = historySheet.getLastRow();

    const historyRows = lastHistoryRow >= 2
      ? historySheet.getRange(2, 1, lastHistoryRow - 1, 8).getValues()
      : [];

    const historyByCandidate = {};

    historyRows.forEach(function(row) {
      const candidateId = String(row[1] || "");
      if (!candidateId) return;

      const item = {
        date: parseAnalyticsDate_(row[2]),
        action: String(row[3] || ""),
        newValue: String(row[5] || "").trim()
      };

      if (!historyByCandidate[candidateId]) {
        historyByCandidate[candidateId] = [];
      }

      historyByCandidate[candidateId].push(item);
    });

    let arrivedCount = 0;
    let startedCount = 0;

    const arrivedStatuses = [
      "Приехал на объект",
      "На испытательном сроке",
      "Работает",
      "Не прошёл испытательный срок"
    ];

    candidates.forEach(function(candidate) {
      const history = historyByCandidate[candidate.id] || [];

      const hasArrived = arrivedStatuses.indexOf(candidate.status) !== -1 ||
        history.some(function(item) {
          return item.newValue === "Приехал на объект" ||
                 item.newValue === "На испытательном сроке" ||
                 item.newValue === "Работает" ||
                 item.newValue === "Не прошёл испытательный срок";
        });

      const hasStarted = candidate.status === "Работает" ||
        history.some(function(item) {
          return item.newValue === "Работает";
        });

      if (hasArrived) arrivedCount++;
      if (hasStarted) startedCount++;
    });

    // Встречи, назначенные в выбранный период.
    const lastMeetingRow = meetingsSheet.getLastRow();

    const meetingRows = lastMeetingRow >= 2
      ? meetingsSheet.getRange(2, 1, lastMeetingRow - 1, 10).getValues()
      : [];

    const meetingsInPeriod = meetingRows.filter(function(row) {
      var candidateId = String(row[1] || "");
      if (Array.isArray(filters.allowedObjects) && !allowedCandidateIds[candidateId]) return false;
      return isInPeriod(parseAnalyticsDate_(row[5]));
    });

    const total = candidates.length;

    function percentage(value) {
      return total ? Math.round(value / total * 100) : 0;
    }

    return {
      success: true,
      period: period,

      dates: {
        start: startDate
          ? Utilities.formatDate(startDate, MOSCOW_TZ, "dd.MM.yyyy")
          : "За всё время",
        end: period === "all"
          ? "По сегодняшний день"
          : Utilities.formatDate(endDate, MOSCOW_TZ, "dd.MM.yyyy")
      },

      summary: {
        total: total,
        arrived: arrivedCount,
        started: startedCount,
        meetings: meetingsInPeriod.length,
        arrivalConversion: percentage(arrivedCount),
        startConversion: percentage(startedCount)
      },

      statuses: countBy(candidates, function(c) {
        return c.status;
      }),

      specialties: countBy(candidates, function(c) {
        return c.specialty;
      }),

      sources: countBy(candidates, function(c) {
        return c.source;
      }),

      objects: countBy(candidates, function(c) {
        return c.object;
      })

    };

  } catch (error) {
    Logger.log("getRecruitmentAnalytics_ error: " + error.stack);

    return {
      success: false,
      message: error.message || "Ошибка получения аналитики."
    };
  }
}


/**
 * Приведение даты к объекту Date.
 */
function parseAnalyticsDate_(value) {
  if (!value) return null;

  if (value instanceof Date && !isNaN(value.getTime())) {
    return new Date(value.getTime());
  }

  if (typeof value === "string") {
    const text = value.trim();
    if (!text) return null;

    // Формат dd.MM.yyyy или dd.MM.yyyy HH:mm
    const ru = text.match(
      /^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2}))?$/
    );

    if (ru) {
      return new Date(
        Number(ru[3]),
        Number(ru[2]) - 1,
        Number(ru[1]),
        Number(ru[4] || 0),
        Number(ru[5] || 0)
      );
    }

    const parsed = new Date(text);

    if (!isNaN(parsed.getTime())) {
      return parsed;
    }
  }

  return null;
}

function testRecruitmentAnalytics_() {
  const result = getRecruitmentAnalytics_({
    period: "month"
  });

  Logger.log(JSON.stringify(result, null, 2));
}


/**
 * Расписание для прораба.
 * Только чтение листа «Встречи».
 */

function getForemanSchedule_(dateIso) {
  const props = PropertiesService.getScriptProperties();
  const spreadsheetId = props.getProperty(SHEET_ID_PROPERTY);
  const candidateSheetName = SHEET_NAME;

  if (!spreadsheetId) {
    throw new Error("Не найден ID таблицы");
  }

  const ss = SpreadsheetApp.openById(spreadsheetId);
  const meetingSheet = ss.getSheetByName("Встречи");
  const candidateSheet = ss.getSheetByName(candidateSheetName);

  if (!meetingSheet) {
    throw new Error('Не найден лист «Встречи»');
  }

  if (!candidateSheet) {
    throw new Error('Не найден лист «Кандидаты»');
  }

  const timezone = ss.getSpreadsheetTimeZone();
  const selectedDate = dateIso || Utilities.formatDate(
    new Date(), timezone, "yyyy-MM-dd"
  );

  // Собираем комментарии кандидатов по их ID
  const candidateRows = candidateSheet.getDataRange().getValues();
  const commentsById = {};

  for (let i = 1; i < candidateRows.length; i++) {
    const candidateId = String(candidateRows[i][8] || "").trim();
    const comment = String(candidateRows[i][5] || "").trim();

    if (candidateId) {
      commentsById[candidateId] = comment;
    }
  }

  // Получаем встречи
  const rows = meetingSheet.getDataRange().getValues();
  const meetings = [];

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];

    const meetingId = String(row[1] || "").trim();
    const name = String(row[2] || "").trim();
    const phone = String(row[3] || "").trim();
    const specialty = String(row[4] || "").trim();
    const meetingDate = row[5];
    const meetingStatus = String(row[6] || "").trim();

    if (!(meetingDate instanceof Date)) continue;

    const meetingDay = Utilities.formatDate(
      meetingDate, timezone, "yyyy-MM-dd"
    );

    if (meetingDay !== selectedDate) continue;
    if (/отмен|cancel/i.test(meetingStatus)) continue;
    if (!name && !phone) continue;

    meetings.push({
      name: name,
      phone: phone,
      specialty: specialty,
      comment: commentsById[meetingId] || "",
      time: Utilities.formatDate(
        meetingDate, timezone, "HH:mm"
      )
    });
  }

  meetings.sort((a, b) => a.time.localeCompare(b.time));

  return {
    success: true,
    date: selectedDate,
    count: meetings.length,
    meetings: meetings
  };
}

function testForemanSchedule_() {
  const result = getForemanSchedule_("");
  Logger.log(JSON.stringify(result, null, 2));
}

function testSheetNames_() {
  const id = PropertiesService.getScriptProperties()
    .getProperty(SHEET_ID_PROPERTY);

  const ss = SpreadsheetApp.openById(id);

  Logger.log("Листы таблицы:");

  ss.getSheets().forEach(sheet => {
    Logger.log(sheet.getName());
  });

  Logger.log("SHEET_NAME = " + SHEET_NAME);
}

/************************************************************
 * MOBILE API V2.1 — integrated module
 ************************************************************/

/************************************************************
 * STROY PODRYAD — Mobile API V2 (SECURITY PATCH INTEGRATED)
 * V2.1 — consolidated replacement for the existing MobileApi.gs file. Install in the same GAS project; do not deploy until verified.
 ************************************************************/
/************************************************************
 * STROY PODRYAD — Mobile API (draft, not deployed)
 * Add this file to the EXISTING Apps Script project.
 *
 * Required sheet: "Мобильные пользователи" (created by mobileSecuritySetupV2_)
 * Columns A:H:
 * Логин | ФИО | Роль | Salt | PBKDF2 Hash | Активен | Объекты | Итерации
 * Roles: admin, manager, recruiter, foreman, pto, worker
 ************************************************************/


/** SHA-256 helper required by mobile security V2 (token and login-key hashing). */
function mobileSha256_(value) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8);
  return digest.map(byte => (byte < 0 ? byte + 256 : byte).toString(16).padStart(2, "0")).join("");
}

const MOBILE_API_VERSION = "2.1.0";
const MOBILE_USERS_SHEET = "Мобильные пользователи";



/** Dispatches mobile actions. Call from doPost only when request contains action. */
function mobileApiDispatch_(request) {
  const action = String(request && request.action || "").trim();
  const payload = request && request.payload && typeof request.payload === "object"
    ? request.payload : {};
  const token = String(request && request.token || "").trim();

  try {
    if (action === "auth.login") return mobileLoginSecureV2_(payload);
    if (action === "auth.me") return { success: true, user: mobilePublicUser_(mobileRequireSessionSecureV2_(token)) };
    if (action === "auth.logout") return mobileLogoutSecureV2_(token);

    const session = mobileRequireSessionSecureV2_(token);
    const mobilePermissionByAction = {
      "auth.me":"mobile_access",
      "candidates.list":"candidates_view", "candidates.get":"candidates_view",
      "candidates.create":"candidates_create", "candidates.update":"candidates_edit",
      "candidates.status":"candidates_status", "candidates.note":"candidates_edit",
      "analytics.get":"analytics_view", "objects.create":"objects_create",
      "meetings.list":"meetings_view", "meetings.reschedule":"meetings_reschedule",
      "meetings.cancel":"meetings_cancel", "meetings.result":"meetings_result",
      "history.list":"candidates_history"
    };
    var requiredMobilePermission = mobilePermissionByAction[action];
    if (action === "dashboard.get") requiredMobilePermission = session.role === "worker" ? "mobile_access" : "analytics_view";
    if (action === "objects.list") requiredMobilePermission = session.role === "worker" ? "mobile_access" : "objects_view";
    if (requiredMobilePermission && session.role !== 'admin' && !(session.permissions && session.permissions[requiredMobilePermission])) {
      throw new Error('Недостаточно прав для этого действия. Обратитесь к администратору.');
    }
    if (action === "dashboard.get") return mobileDashboard_(session);
    if (action === "candidates.list") return mobileCandidatesList_(session, payload);
    if (action === "candidates.get") return mobileCandidateGet_(session, payload);
    if (action === "candidates.create") return mobileCandidateCreate_(session, payload);
    if (action === "candidates.update") return mobileCandidateUpdate_(session, payload);
    if (action === "candidates.status") return mobileCandidateStatus_(session, payload);
    if (action === "candidates.note") return mobileCandidateNote_(session, payload);
    if (action === "analytics.get") return mobileAnalytics_(session, payload);
    if (action === "objects.list") return mobileObjectsList_(session);
    if (action === "objects.create") return mobileObjectCreate_(session, payload);
    if (action === "meetings.list") return mobileMeetingsList_(session, payload);
    if (action === "meetings.reschedule") return mobileMeetingReschedule_(session, payload);
    if (action === "meetings.cancel") return mobileMeetingCancel_(session, payload);
    if (action === "meetings.result") return mobileMeetingResult_(session, payload);
    if (action === "history.list") return mobileHistoryList_(session, payload);

    throw new Error("Неизвестное действие API: " + action);
  } catch (err) {
    return {
      success: false,
      code: err && err.code ? String(err.code) : "MOBILE_API_ERROR",
      message: err && err.message ? err.message : String(err)
    };
  }
}


function mobilePublicUser_(session) {
  return { id: session.userId, name: session.name, role: session.role, objects: session.objects || [] };
}

function mobileCanViewCandidateContacts_(session) {
  return !!session && (session.role === "admin" || !!(session.permissions && session.permissions.candidates_contacts));
}
function mobileStripCandidateContacts_(items, session) {
  var canViewContacts = mobileCanViewCandidateContacts_(session);
  var canViewNotes = !!(session && session.permissions && session.permissions.candidates_edit);
  return (items || []).map(function(item) {
    return Object.assign({}, item, {
      phone: canViewContacts ? item.phone : "",
      comment: canViewNotes ? item.comment : ""
    });
  });
}

function mobileDashboard_(session) {
  if (session && session.role === "worker") {
    return { success: true, version: MOBILE_API_VERSION, user: mobilePublicUser_(session), worker: true, objects: (session.objects || []).slice() };
  }
  const result = getCandidates_();
  if (!result || result.success !== true) throw new Error(result && result.message || "Не удалось получить данные CRM.");
  const candidates = mobileFilterByObjects_(result.candidates || [], session);
  const visibleCandidates = mobileStripCandidateContacts_(candidates, session);
  const canViewCandidateList = session.role === "admin" || !!(session.permissions && session.permissions.candidates_view);
  return {
    success: true, version: MOBILE_API_VERSION, user: mobilePublicUser_(session),
    stats: mobileCalculateStats_(candidates),
    recentCandidates: canViewCandidateList ? visibleCandidates.slice(0, 10) : []
  };
}


function mobileCandidatesList_(session, payload) {
  const result = getCandidates_();
  if (!result || result.success !== true) throw new Error(result && result.message || "Не удалось получить кандидатов.");
  let candidates = mobileStripCandidateContacts_(mobileFilterByObjects_(result.candidates || [], session), session);
  const q = String(payload.search || "").trim().toLowerCase();
  const status = String(payload.status || "").trim();
  if (q) candidates = candidates.filter(c => [c.name, c.phone, c.specialty, c.source, c.object].some(v => String(v || "").toLowerCase().includes(q)));
  if (status) candidates = candidates.filter(c => String(c.status || "") === status);
  return { success: true, candidates: candidates, stats: mobileCalculateStats_(candidates) };
}


function mobileAnalytics_(session, payload) {
  payload = payload || {};
  var allowedObjects = mobileObjectScopeFilter_(session);
  var result = getRecruitmentAnalytics_({
    period: String(payload.period || "month"),
    startDate: payload.startDate,
    endDate: payload.endDate,
    allowedObjects: allowedObjects
  });
  if (!result || result.success !== true) throw new Error(result && result.message || "Не удалось получить аналитику.");
  return result;
}


function mobileObjectsList_(session) {
  const all = getObjects_();
  if (!Array.isArray(all)) throw new Error("Не удалось получить справочник объектов.");
  const objects = all.filter(name => mobileHasObjectAccess_(session, name));
  return { success: true, objects: objects };
}


function mobileObjectCreate_(session, payload) {
  const objectName = String(payload.objectName || payload.name || "").trim();
  if (!objectName || objectName.length > 160) throw new Error("Введите корректное название объекта (до 160 символов).");
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return addObject_(objectName);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}


function mobileMeetingsList_(session, payload) {
  const result = getCandidates_();
  if (!result || result.success !== true) throw new Error(result && result.message || "Не удалось получить кандидатов.");
  const candidates = mobileFilterByObjects_(result.candidates || [], session);
  const filterRaw = String(payload.date || "").trim();
  const filter = /^\d{4}-\d{2}-\d{2}$/.test(filterRaw)
    ? filterRaw.slice(8, 10) + "." + filterRaw.slice(5, 7) + "." + filterRaw.slice(0, 4)
    : filterRaw;

  // Read the Meetings sheet once for the whole list (not once per candidate).
  const resultMap = mobileMeetingResultsMap_();
  const emptyResult = { result: "", comment: "", date: "", author: "" };
  const meetings = candidates.filter(c => c.meeting).map(c => {
    const resultData = resultMap[String(c.meetingId || "")] || emptyResult;
    return {
      meetingId: c.meetingId || "", candidateId: c.candidateId || "", name: c.name,
      phone: mobileCanViewCandidateContacts_(session) ? c.phone : "", specialty: c.specialty, object: c.object,
      meeting: c.meeting, status: c.status,
      result: session.role === "admin" || session.permissions && session.permissions.meetings_result ? resultData.result : "",
      resultComment: session.role === "admin" || session.permissions && session.permissions.meetings_result ? resultData.comment : "",
      resultDate: session.role === "admin" || session.permissions && session.permissions.meetings_result ? resultData.date : "",
      resultAuthor: session.role === "admin" || session.permissions && session.permissions.meetings_result ? resultData.author : ""
    };
  });
  return {
    success: true,
    meetings: filter ? meetings.filter(m => String(m.meeting || "").indexOf(filter) === 0) : meetings
  };
}


function mobileMeetingResultsMap_() {
  const ss = mobileSecuritySpreadsheetV2_();
  const sheet = ss.getSheetByName("Встречи");
  if (!sheet || sheet.getLastRow() < 2) return {};
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const resultCol = headers.indexOf("Результат встречи");
  const commentCol = headers.indexOf("Комментарий прораба");
  const dateCol = headers.indexOf("Дата результата");
  const authorCol = headers.indexOf("Автор результата");
  if (resultCol < 0 && commentCol < 0 && dateCol < 0 && authorCol < 0) return {};
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
  const map = {};
  rows.forEach(row => {
    const id = String(row[0] || "").trim();
    if (!id) return;
    const dateValue = dateCol >= 0 ? row[dateCol] : "";
    map[id] = {
      result: resultCol >= 0 ? String(row[resultCol] || "") : "",
      comment: commentCol >= 0 ? String(row[commentCol] || "") : "",
      date: dateValue instanceof Date ? Utilities.formatDate(dateValue, MOSCOW_TZ, "yyyy-MM-dd'T'HH:mm:ss") : String(dateValue || ""),
      author: authorCol >= 0 ? String(row[authorCol] || "") : ""
    };
  });
  return map;
}


function mobileMeetingResultData_(meetingId) {
  const id = String(meetingId || "").trim();
  if (!id) return { result: "", comment: "", date: "", author: "" };
  const map = mobileMeetingResultsMap_();
  return map[id] || { result: "", comment: "", date: "", author: "" };
}


function mobileHistoryList_(session, payload) {
  payload = payload || {};
  const candidateResult = getCandidates_();
  if (!candidateResult || candidateResult.success !== true) {
    throw new Error(candidateResult && candidateResult.message || "Не удалось получить кандидатов для истории.");
  }
  const allowedCandidates = mobileFilterByObjects_(candidateResult.candidates || [], session);
  const allowedIds = new Set(allowedCandidates.map(c => String(c.candidateId || "")).filter(Boolean));
  const requestedCandidateId = String(payload.candidateId || "").trim();
  if (requestedCandidateId && !allowedIds.has(requestedCandidateId)) {
    return { success: true, history: [], total: 0, page: 1, pageSize: 50 };
  }

  const ss = mobileSecuritySpreadsheetV2_();
  const sheet = ss.getSheetByName("История");
  if (!sheet) throw new Error('Лист "История" не найден.');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: true, history: [], total: 0, page: 1, pageSize: 50 };

  const rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  const history = rows.map((r, i) => ({
    row: i + 2,
    id: String(r[0] || ""),
    candidateId: String(r[1] || ""),
    date: r[2] instanceof Date ? Utilities.formatDate(r[2], MOSCOW_TZ, "yyyy-MM-dd'T'HH:mm:ss") : String(r[2] || ""),
    action: String(r[3] || ""),
    oldValue: String(r[4] == null ? "" : r[4]),
    newValue: String(r[5] == null ? "" : r[5]),
    comment: String(r[6] || ""),
    author: String(r[7] || "")
  })).filter(h => allowedIds.has(h.candidateId) && (!requestedCandidateId || h.candidateId === requestedCandidateId));

  history.sort((a, b) => String(b.date).localeCompare(String(a.date)) || b.row - a.row);
  const total = history.length;
  const pageSize = Math.max(1, Math.min(100, Number(payload.pageSize) || 50));
  const page = Math.max(1, Math.floor(Number(payload.page) || 1));
  const start = (page - 1) * pageSize;
  return { success: true, history: history.slice(start, start + pageSize), total: total, page: page, pageSize: pageSize };
}


function mobileHasObjectAccess_(session, objectName) {
  if (!session) return false;
  if (session.role === "admin") return true;
  const target = String(objectName || "").trim().toLowerCase();
  if (!target) return false;
  const assigned = Array.isArray(session.objects) ? session.objects : [];
  if (assigned.some(value => String(value).trim() === "*")) return true;
  return assigned.some(value => String(value || "").trim().toLowerCase() === target);
}

function mobileFilterByObjects_(candidates, session) {
  return (candidates || []).filter(candidate => mobileHasObjectAccess_(session, candidate.object));
}


function mobileCalculateStats_(candidates) {
  const today = Utilities.formatDate(new Date(), MOSCOW_TZ, "dd.MM.yyyy");
  return {
    total: candidates.length,
    newCount: candidates.filter(c => c.status === "Новый").length,
    today: candidates.filter(c => String(c.meeting || "").indexOf(today) === 0).length,
    started: candidates.filter(c => c.status === "Работает").length
  };
}


function mobileTestApiScaffold_() {
  return { success: true, version: MOBILE_API_VERSION, message: "Mobile API scaffold is installed in source only; do not deploy until doPost routing is patched and tested." };
}


/************************************************************
 * STROY PODRYAD — Mobile API Security V2 (INTEGRATED SECURITY MODULE)
 * Included in this consolidated MobileApi.gs module.
 * Do NOT deploy until installed with the router tested against the existing MAX doPost.
 ************************************************************/
const MOBILE_SESSION_SHEET_V2 = 'Мобильные сессии';
const MOBILE_LOGIN_LOCK_PREFIX_V2 = 'MOBILE_LOGIN_LOCK_';
const MOBILE_LOGIN_ATTEMPT_PREFIX_V2 = 'MOBILE_LOGIN_ATTEMPTS_';
const MOBILE_PBKDF2_ITERATIONS_V2 = 12000; // GAS runtime compromise; verify latency before production
const MOBILE_SESSION_TTL_V2 = 12 * 60 * 60;


function mobileSecuritySetupV2_() {
  const ss = mobileSecuritySpreadsheetV2_();
  const users = ss.getSheetByName(MOBILE_USERS_SHEET) || ss.insertSheet(MOBILE_USERS_SHEET);
  if (users.getLastRow() === 0) {
    users.appendRow(["Логин", "ФИО", "Роль", "Salt", "PBKDF2 Hash", "Активен", "Объекты", "Итерации"]);
    users.setFrozenRows(1);
  } else {
    const headers = users.getRange(1, 1, 1, Math.max(7, users.getLastColumn())).getDisplayValues()[0];
    if (headers.indexOf("Итерации") === -1 && headers.indexOf("Iterations") === -1) users.getRange(1, 8).setValue("Итерации");
    const hashHeader = String(users.getRange(1, 5).getDisplayValue() || "");
    if (/sha256/i.test(hashHeader)) {
      users.getRange(1, 5).setValue("PBKDF2 Hash (старые SHA-256 хеши требуют сброса пароля)");
    }
    users.setFrozenRows(1);
  }
  // Additive migration: preserve every existing user/password/session column.
  accessEnsurePermissionColumns_(users);
  accessMigrateLegacyManagerScopes_(users);
  const sessions = ss.getSheetByName(MOBILE_SESSION_SHEET_V2) || ss.insertSheet(MOBILE_SESSION_SHEET_V2);
  const expectedHeaders = ["Хеш токена", "Логин", "Создан", "Истекает", "Отозвана"];
  if (sessions.getLastRow() === 0) {
    sessions.appendRow(expectedHeaders);
    sessions.setFrozenRows(1);
  } else {
    const actual = sessions.getRange(1, 1, 1, Math.max(5, sessions.getLastColumn())).getDisplayValues()[0];
    for (let i = 0; i < expectedHeaders.length; i++) {
      if (String(actual[i] || "").trim() !== expectedHeaders[i]) {
        throw new Error('Структура листа "Мобильные сессии" не совпадает с ожидаемой. Не изменяйте его вручную.');
      }
    }
  }
  return {
    success: true,
    message: 'Листы мобильных пользователей и сессий проверены/созданы. Пользователи и пароли не изменялись.',
    usersSheet: MOBILE_USERS_SHEET,
    sessionsSheet: MOBILE_SESSION_SHEET_V2
  };
}
function mobileSecuritySpreadsheetV2_() {
  const id = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!id) throw new Error('Не настроена таблица CRM.');
  return SpreadsheetApp.openById(id);
}
function mobileLoginSecureV2_(payload) {
  const login = String(payload && payload.login || '').trim().toLowerCase();
  const password = String(payload && payload.password || '');
  if (!login || !password || login.length > 120 || password.length > 256) throw new Error('Введите корректные логин и пароль.');
  const cache = CacheService.getScriptCache();
  const lockKey = MOBILE_LOGIN_LOCK_PREFIX_V2 + mobileSha256_(login);
  if (cache.get(lockKey)) throw new Error('Слишком много попыток входа. Попробуйте позже.');
  const attemptKey = MOBILE_LOGIN_ATTEMPT_PREFIX_V2 + mobileSha256_(login);
  const ss = mobileSecuritySpreadsheetV2_();
  const sheet = ss.getSheetByName(MOBILE_USERS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) throw new Error('Учётные записи мобильного приложения не настроены.');
  accessEnsurePermissionColumns_(sheet);
  accessMigrateLegacyManagerScopes_(sheet);
  const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0];
  const idx = mobileUserColumnIndexesV2_(headers);
  const rows = sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues();
  const row = rows.find(r => String(r[idx.login] || '').trim().toLowerCase() === login);
  // Perform a dummy derivation for unknown accounts to reduce timing differences.
  const storedIterations = row ? Number(row[idx.iterations] || 0) : 0;
  const requiresPasswordReset = !!row && storedIterations !== MOBILE_PBKDF2_ITERATIONS_V2;
  // Legacy SHA-256 accounts must not authenticate with the obsolete hash.
  // Use the same external failure message as a bad password to avoid exposing account state.
  const salt = row && !requiresPasswordReset ? String(row[idx.salt] || '') : 'STROY-PODRYAD-DUMMY-SALT';
  const actual = mobilePbkdf2HexV2_(password, salt, MOBILE_PBKDF2_ITERATIONS_V2);
  const validUser = !!row && mobileUserActiveV2_(row[idx.active]);
  const validHash = !!row && !requiresPasswordReset && String(row[idx.hash] || '') === actual;
  if (!validUser || !validHash) {
    const n = Number(cache.get(attemptKey) || 0) + 1;
    cache.put(attemptKey, String(n), 600);
    if (n >= 5) cache.put(lockKey, '1', 900);
    throw new Error('Неверный логин или пароль. Для учётных записей старой версии администратору нужно переустановить пароль.');
  }
  cache.remove(attemptKey);
  const role = String(row[idx.role] || '').trim().toLowerCase();
  if (['admin','manager','recruiter','foreman','pto','worker'].indexOf(role) === -1) throw new Error('Для пользователя не задана допустимая роль.');
  const effectivePermissions = accessPermissionsForUserRow_(row, idx, role);
  if (role !== 'admin' && !effectivePermissions.mobile_access) throw new Error('Для вашей учётной записи отключён доступ к мобильному приложению.');
  const token = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
  const now = new Date();
  const expires = new Date(now.getTime() + MOBILE_SESSION_TTL_V2 * 1000);
  const sessionSheet = mobileSecuritySessionsSheetV2_(ss);
  mobilePruneSessionsV2_(sessionSheet, now);
  sessionSheet.appendRow([mobileSha256_(token), login, now, expires, '']);
  return {success:true, token:token, expiresIn:MOBILE_SESSION_TTL_V2, user:{id:login,name:String(row[idx.name] || login),role:role,objects:mobileParseObjectsV2_(row[idx.objects])}};
}
function mobileRequireSessionSecureV2_(token) {
  if (!token || String(token).length > 256) { const e = new Error('Требуется авторизация.'); e.code = 'AUTH_REQUIRED'; throw e; }
  const ss = mobileSecuritySpreadsheetV2_();
  const sessionSheet = ss.getSheetByName(MOBILE_SESSION_SHEET_V2);
  if (!sessionSheet || sessionSheet.getLastRow() < 2) { const e = new Error('Сессия недействительна. Войдите заново.'); e.code = 'AUTH_INVALID'; throw e; }
  const tokenHash = mobileSha256_(String(token));
  const rows = sessionSheet.getRange(2,1,sessionSheet.getLastRow()-1,5).getValues();
  let sessionRow = -1, session = null;
  for (let i=rows.length-1; i>=0; i--) {
    if (String(rows[i][0]) === tokenHash) { sessionRow = i+2; session = rows[i]; break; }
  }
  if (!session || session[4]) { const e = new Error('Сессия недействительна. Войдите заново.'); e.code = 'AUTH_INVALID'; throw e; }
  const expires = session[3] instanceof Date ? session[3].getTime() : new Date(session[3]).getTime();
  if (!expires || Date.now() > expires) {
    sessionSheet.getRange(sessionRow,5).setValue(new Date());
    const e = new Error('Сессия истекла. Войдите заново.'); e.code = 'AUTH_INVALID'; throw e;
  }
  // Reload user row every request: role/active/object changes apply immediately.
  const userSheet = ss.getSheetByName(MOBILE_USERS_SHEET);
  if (!userSheet || userSheet.getLastRow() < 2) { const e = new Error('Учётная запись отключена.'); e.code = 'AUTH_DISABLED'; throw e; }
  accessEnsurePermissionColumns_(userSheet);
  accessMigrateLegacyManagerScopes_(userSheet);
  const headers = userSheet.getRange(1,1,1,userSheet.getLastColumn()).getDisplayValues()[0];
  const idx = mobileUserColumnIndexesV2_(headers);
  const userRows = userSheet.getRange(2,1,userSheet.getLastRow()-1,userSheet.getLastColumn()).getValues();
  const user = userRows.find(r => String(r[idx.login] || '').trim().toLowerCase() === String(session[1]).toLowerCase());
  if (!user || !mobileUserActiveV2_(user[idx.active])) { const e = new Error('Учётная запись отключена.'); e.code = 'AUTH_DISABLED'; throw e; }
  const role = String(user[idx.role] || '').trim().toLowerCase();
  if (['admin','manager','recruiter','foreman','pto','worker'].indexOf(role) === -1) { const e = new Error('Недопустимая роль пользователя.'); e.code = 'AUTH_DISABLED'; throw e; }
  const effectivePermissions = accessPermissionsForUserRow_(user, idx, role);
  if (role !== 'admin' && !effectivePermissions.mobile_access) { const e = new Error('Для вашей учётной записи отключён доступ к мобильному приложению.'); e.code = 'AUTH_DISABLED'; throw e; }
  return {userId:String(user[idx.login]),name:String(user[idx.name] || user[idx.login]),role:role,objects:mobileParseObjectsV2_(user[idx.objects]),permissions:effectivePermissions,createdAt:session[2],expiresAt:expires};
}
function mobileLogoutSecureV2_(token) {
  if (!token) return {success:true};
  const ss = mobileSecuritySpreadsheetV2_();
  const sheet = ss.getSheetByName(MOBILE_SESSION_SHEET_V2);
  if (!sheet || sheet.getLastRow() < 2) return {success:true};
  const hash = mobileSha256_(String(token));
  const rows = sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
  for (let i=rows.length-1; i>=0; i--) if (String(rows[i][0]) === hash && !rows[i][4]) { sheet.getRange(i+2,5).setValue(new Date()); break; }
  return {success:true};
}
function mobilePruneSessionsV2_(sheet, now) {
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2,1,last-1,5).getValues();
  const cutoff = now.getTime() - 30*24*60*60*1000;
  const deleteRows = [];
  rows.forEach((r,i) => { const exp = r[3] instanceof Date ? r[3].getTime() : new Date(r[3]).getTime(); if (!exp || exp < cutoff) deleteRows.push(i+2); });
  for (let i=deleteRows.length-1; i>=0; i--) sheet.deleteRow(deleteRows[i]);
}
function mobileSecuritySessionsSheetV2_(ss) {
  let sheet = ss.getSheetByName(MOBILE_SESSION_SHEET_V2);
  if (!sheet) { sheet = ss.insertSheet(MOBILE_SESSION_SHEET_V2); sheet.appendRow(['Хеш токена','Логин','Создан','Истекает','Отозвана']); sheet.setFrozenRows(1); }
  return sheet;
}
function mobileUserColumnIndexesV2_(headers) {
  const norm = headers.map(h => String(h || '').trim().toLowerCase());
  const find = (names, fallback) => { for (const name of names) { const i=norm.indexOf(name.toLowerCase()); if (i>=0) return i; } return fallback; };
  const idx = {login:find(['логин'],0),name:find(['фио','имя'],1),role:find(['роль'],2),salt:find(['salt'],3),hash:find(['pbkdf2 hash','pbkdf2 hash (старые sha-256 хеши требуют сброса пароля)','pbkdf2 hash (старые хеши требуют сброса пароля)','sha256 пароль','hash'],4),active:find(['активен'],5),objects:find(['объекты'],6),iterations:find(['итерации','iterations'],7),permissions:find(['разрешения','permissions_json'],-1),permissionMode:find(['режим прав','permissions_mode'],-1)};
  if (idx.login < 0 || idx.role < 0 || idx.salt < 0 || idx.hash < 0 || idx.active < 0) throw new Error('Неизвестная структура листа мобильных пользователей.');
  return idx;
}
function mobileUserActiveV2_(value) { const s=String(value).toLowerCase().trim(); return value===true || s==='true' || s==='да' || s==='1'; }
function mobileParseObjectsV2_(value) { return String(value || '').split(/[;,]/).map(s=>s.trim()).filter(Boolean); }
function mobilePbkdf2HexV2_(password, salt, iterations) {
  const key = Utilities.newBlob(String(password), 'text/plain').getBytes();
  const saltBytes = Utilities.newBlob(String(salt), 'text/plain').getBytes();
  const block = saltBytes.concat([0,0,0,1]);
  let u = Utilities.computeHmacSha256Signature(block, key);
  let t = u.slice();
  for (let i=1; i<iterations; i++) { u=Utilities.computeHmacSha256Signature(u,key); for(let j=0;j<t.length;j++) t[j]=(t[j]^u[j]); }
  return t.map(b=>(b<0?b+256:b).toString(16).padStart(2,'0')).join('');
}
function mobileCreatePasswordHashSecureV2_(password) {
  if (String(password || '').length < 8) throw new Error('Пароль должен быть не короче 8 символов.');
  const salt = Utilities.getUuid() + Utilities.getUuid();
  return {salt:salt,hash:mobilePbkdf2HexV2_(String(password),salt,MOBILE_PBKDF2_ITERATIONS_V2),iterations:MOBILE_PBKDF2_ITERATIONS_V2};
}
function mobileCreateUserSecureV2_(login,name,role,password,objects) {
  const cleanLogin=String(login||'').trim().toLowerCase(), cleanName=String(name||'').trim(), cleanRole=String(role||'').trim().toLowerCase();
  if(!/^[a-z0-9._-]{3,40}$/.test(cleanLogin) || !cleanName || ['admin','manager','recruiter','foreman','pto','worker'].indexOf(cleanRole)<0) throw new Error('Проверь логин, ФИО и роль.');
  const p=mobileCreatePasswordHashSecureV2_(password);
  const lock=LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss=mobileSecuritySpreadsheetV2_(), sheet=ss.getSheetByName(MOBILE_USERS_SHEET);
    if(!sheet) throw new Error('Сначала выполните mobileSecuritySetup_().');
    const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0], idx=mobileUserColumnIndexesV2_(headers);
    const rows=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues():[];
    if(rows.some(r=>String(r[idx.login]||'').trim().toLowerCase()===cleanLogin)) throw new Error('Такой логин уже существует. Для смены пароля используйте mobileResetUserPassword_().');
    var assignedObjects = mobileParseObjectsV2_(objects).join(',');
    if (cleanRole === 'manager' && !assignedObjects) assignedObjects = '*';
    sheet.appendRow([cleanLogin,cleanName,cleanRole,p.salt,p.hash,true,assignedObjects,p.iterations]);
    return {success:true,login:cleanLogin,role:cleanRole};
  } finally {
    if(lock.hasLock()) lock.releaseLock();
  }
}


function mobileResetUserPasswordSecureV2_(login,password) {
  const cleanLogin=String(login||'').trim().toLowerCase();
  if(!/^[a-z0-9._-]{3,40}$/.test(cleanLogin)) throw new Error('Проверь логин пользователя.');
  const p=mobileCreatePasswordHashSecureV2_(password);
  const lock=LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss=mobileSecuritySpreadsheetV2_(), sheet=ss.getSheetByName(MOBILE_USERS_SHEET);
    if(!sheet || sheet.getLastRow()<2) throw new Error('Лист мобильных пользователей пуст.');
    const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0], idx=mobileUserColumnIndexesV2_(headers);
    const rows=sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues();
    const rowIndex=rows.findIndex(r=>String(r[idx.login]||'').trim().toLowerCase()===cleanLogin);
    if(rowIndex<0) throw new Error('Пользователь не найден.');
    const rowNumber=rowIndex+2;
    sheet.getRange(rowNumber,idx.salt+1).setValue(p.salt);
    sheet.getRange(rowNumber,idx.hash+1).setValue(p.hash);
    sheet.getRange(rowNumber,idx.iterations+1).setValue(p.iterations);
    SpreadsheetApp.flush();
    return {success:true,login:cleanLogin,message:'Пароль обновлён. Роль, список объектов и активность учётной записи сохранены.'};
  } finally {
    if(lock.hasLock()) lock.releaseLock();
  }
}
function mobileSecurityHealthCheckV2_() {
  return {success:true,version:2,iterations:MOBILE_PBKDF2_ITERATIONS_V2,sessionStorage:'hash-only in spreadsheet',passwordStorage:'PBKDF2-HMAC-SHA256',note:'Source check only. Does not authenticate against or mutate production users.'};
}


/************************************************************
 * Mobile API — CRUD/meeting actions batch (source integration)
 * Existing desktop CRM functions are reused; doPost/MAX unchanged.
 ************************************************************/
function mobileCandidateGet_(session, payload) {
  const id = String(payload.candidateId || '').trim();
  if (!id) throw new Error('Не указан ID кандидата.');
  const res = getCandidates_();
  if (!res || res.success !== true) throw new Error(res && res.message || 'Не удалось получить кандидатов.');
  const candidate = mobileFilterByObjects_(res.candidates || [], session).find(c => String(c.candidateId || '') === id);
  if (!candidate) return {success:false, message:'Кандидат не найден или нет доступа.'};
  var meetingResult = mobileMeetingResultData_(candidate.meetingId || "");
  var canViewMeetingResult = session.role === "admin" || !!(session.permissions && session.permissions.meetings_result);
  candidate.meetingResult = canViewMeetingResult ? meetingResult : {result:"",comment:"",date:"",author:""};
  candidate = mobileStripCandidateContacts_([candidate], session)[0];
  return {success:true, candidate:candidate};
}

function mobileCandidateCreate_(session, payload) {
  const data = payload.candidate && typeof payload.candidate === "object" ? payload.candidate : payload;
  if (!mobileCanViewCandidateContacts_(session)) throw new Error("Недостаточно прав для добавления контактных данных кандидата.");
  const objectName = String(data.object || "").trim();
  if (!objectName) throw new Error("Не выбран строительный объект.");
  if (!mobileHasObjectAccess_(session, objectName)) throw new Error("У вас нет доступа к выбранному объекту.");
  const allowedObjects = getObjects_();
  if (allowedObjects.indexOf(objectName) === -1) throw new Error("Выбранный объект отсутствует в справочнике CRM.");
  return createCandidate_({
    name: data.name, phone: data.phone, specialty: data.specialty,
    date: data.date, time: data.time, comment: data.comment,
    source: data.source, object: objectName
  });
}

function mobileCandidateNote_(session, payload) {
  const id = String(payload.candidateId || "").trim();
  const note = String(payload.note || payload.text || "").trim();
  if (!id) throw new Error("Не указан ID кандидата.");
  if (!note || note.length > 2000) throw new Error("Заметка должна содержать от 1 до 2000 символов.");
  const result = getCandidates_();
  if (!result || result.success !== true) throw new Error(result && result.message || "Не удалось получить кандидатов.");
  const candidate = (result.candidates || []).find(function(item) { return String(item.candidateId || "") === id; });
  if (!candidate || !mobileHasObjectAccess_(session, candidate.object)) throw new Error("Кандидат не найден или нет доступа к объекту.");
  return addCandidateNote_(id, note);
}

function mobileCandidateStatus_(session, payload) {
  const id = String(payload.candidateId || "").trim();
  const status = String(payload.status || "").trim();
  if (!id || !status) throw new Error("Укажите кандидата и новый статус.");
  if (typeof CANDIDATE_STATUSES === "undefined" || CANDIDATE_STATUSES.indexOf(status) === -1) throw new Error("Недопустимый статус кандидата.");
  const res = getCandidates_();
  if (!res || res.success !== true) throw new Error(res && res.message || "Не удалось получить кандидатов.");
  const candidate = (res.candidates || []).find(c => String(c.candidateId || "") === id);
  if (!candidate) throw new Error("Кандидат не найден.");
  if (!mobileHasObjectAccess_(session, candidate.object)) throw new Error("Нет доступа к объекту кандидата.");
  return updateCandidateStatus_(Number(candidate.row), status);
}

function mobileMeetingReschedule_(session, payload) {
  const meetingId = String(payload.meetingId || "").trim();
  if (!meetingId) throw new Error("Не указан ID встречи.");
  const res = getCandidates_();
  if (!res || res.success !== true) throw new Error(res && res.message || "Не удалось получить кандидатов.");
  const candidate = (res.candidates || []).find(c => String(c.meetingId || "") === meetingId);
  if (!candidate || !mobileHasObjectAccess_(session, candidate.object)) throw new Error("Встреча не найдена или нет доступа.");
  const date = String(payload.date || "").trim();
  const time = String(payload.time || "").trim();
  if (!date || !time) throw new Error("Укажите новую дату и время встречи.");
  return rescheduleMeeting_(meetingId, date, time, String(payload.reason || "Перенос из мобильного приложения").trim());
}

function mobileMeetingCancel_(session, payload) {
  const meetingId = String(payload.meetingId || "").trim();
  if (!meetingId) throw new Error("Не указан ID встречи.");
  const res = getCandidates_();
  if (!res || res.success !== true) throw new Error(res && res.message || "Не удалось получить кандидатов.");
  const candidate = (res.candidates || []).find(c => String(c.meetingId || "") === meetingId);
  if (!candidate || !mobileHasObjectAccess_(session, candidate.object)) throw new Error("Встреча не найдена или нет доступа.");
  return cancelMeeting_(meetingId, String(payload.reason || "Отмена из мобильного приложения").trim());
}


function mobileMeetingResult_(session, payload) {
  const meetingId = String(payload.meetingId || "").trim();
  const resultText = String(payload.result || "").trim();
  const comment = String(payload.comment || "").trim();
  const allowedResults = [
    "Приехал, готов работать", "Приехал, думает", "Приехал, отказался",
    "Не приехал", "Попросил перенести"
  ];
  if (!meetingId || allowedResults.indexOf(resultText) === -1) throw new Error("Укажите встречу и корректный результат.");
  if (comment.length > 4000) throw new Error("Комментарий слишком длинный (максимум 4000 символов).");

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const candidatesResult = getCandidates_();
    if (!candidatesResult || candidatesResult.success !== true) throw new Error(candidatesResult && candidatesResult.message || "Не удалось получить кандидатов.");
    const candidate = (candidatesResult.candidates || []).find(c => String(c.meetingId || "") === meetingId);
    if (!candidate || !mobileHasObjectAccess_(session, candidate.object)) throw new Error("Встреча не найдена или нет доступа.");

    const ss = mobileSecuritySpreadsheetV2_();
    const meetings = ss.getSheetByName("Встречи");
    const history = ss.getSheetByName("История");
    if (!meetings || !history) throw new Error("Не найдены листы встреч/истории.");
    const lastRow = meetings.getLastRow();
    if (lastRow < 2) throw new Error("Встречи отсутствуют.");
    const lastCol = Math.max(10, meetings.getLastColumn());
    const values = meetings.getRange(2, 1, lastRow - 1, lastCol).getValues();
    const rowIndex = values.findIndex(row => String(row[0] || "").trim() === meetingId);
    if (rowIndex < 0) throw new Error("Встреча не найдена в таблице.");
    const rowNumber = rowIndex + 2;

    const headers = meetings.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    const fields = ["Результат встречи", "Комментарий прораба", "Дата результата", "Автор результата"];
    fields.forEach(header => {
      if (headers.indexOf(header) === -1) {
        const nextCol = meetings.getLastColumn() + 1;
        meetings.getRange(1, nextCol).setValue(header);
        headers[nextCol - 1] = header;
      }
    });
    const cols = fields.map(header => headers.indexOf(header) + 1);
    const oldResult = meetings.getRange(rowNumber, cols[0]).getValue();
    const now = new Date();
    meetings.getRange(rowNumber, cols[0]).setValue(resultText);
    meetings.getRange(rowNumber, cols[1]).setValue(comment);
    meetings.getRange(rowNumber, cols[2]).setValue(now);
    meetings.getRange(rowNumber, cols[3]).setValue(session.name || session.userId);
    history.appendRow([
      "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
      candidate.candidateId, now, "Результат встречи", String(oldResult || ""), resultText,
      comment, session.name || session.userId
    ]);
    SpreadsheetApp.flush();
    return {
      success: true, message: "Результат встречи сохранён.", meetingId: meetingId,
      result: resultText, comment: comment, author: session.name || session.userId,
      updatedAt: Utilities.formatDate(now, MOSCOW_TZ, "yyyy-MM-dd'T'HH:mm:ss")
    };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}


/** Update candidate profile fields only; meeting/calendar fields are deliberately excluded. */
function mobileCandidateUpdate_(session, payload) {
  const id = String(payload.candidateId || "").trim();
  const data = payload.candidate && typeof payload.candidate === "object" ? payload.candidate : payload;
  if (!id) throw new Error("Не указан ID кандидата.");
  const name = String(data.name || "").trim();
  const phone = String(data.phone || "").trim();
  const specialty = String(data.specialty || "").trim();
  const comment = String(data.comment == null ? "" : data.comment).trim();
  const source = String(data.source || "Не указан").trim();
  const objectName = String(data.object || "").trim();
  const canEditContact = mobileCanViewCandidateContacts_(session);
  if (!name || !specialty || !objectName || (canEditContact && !phone)) throw new Error("ФИО, специальность, объект и доступные контактные данные обязательны.");
  const digits = canEditContact ? phone.replace(/\D/g, "") : "";
  if (canEditContact && (digits.length < 7 || digits.length > 15)) throw new Error("Проверь номер телефона.");
  if (!mobileHasObjectAccess_(session, objectName)) throw new Error("Нет доступа к выбранному объекту.");
  if (getObjects_().indexOf(objectName) === -1) throw new Error("Выбранный объект отсутствует в справочнике CRM.");

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = mobileSecuritySpreadsheetV2_();
    const sheet = ss.getSheetByName(SHEET_NAME);
    const history = ss.getSheetByName("История");
    if (!sheet || !history) throw new Error("Не найдены листы кандидатов/истории.");
    const last = sheet.getLastRow();
    if (last < 2) throw new Error("Кандидаты отсутствуют.");
    const rows = sheet.getRange(2, 1, last - 1, 10).getValues();
    let target = -1;
    let targetRow = null;
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][8] || "").trim() === id) { target = i + 2; targetRow = rows[i]; break; }
    }
    if (target < 0) throw new Error("Кандидат не найден.");
    if (!mobileHasObjectAccess_(session, String(targetRow[9] || ""))) throw new Error("Нет доступа к текущему объекту кандидата.");
    const old = rows[target - 2];
    const nextPhone = canEditContact ? phone : String(old[2] || "");
    if (String(old[9] || "").trim().toLowerCase() !== objectName.toLowerCase() && session.role !== "admin" && !(session.permissions && session.permissions.candidates_assign)) {
      throw new Error("Недостаточно прав для переназначения кандидата на другой объект.");
    }
    if (!mobileHasObjectAccess_(session, String(old[9] || ""))) throw new Error("Нет доступа к кандидату.");

    if (canEditContact) {
      const phoneKey = digits.length >= 10 ? digits.slice(-10) : digits;
      for (let i = 0; i < rows.length; i++) {
        if (i + 2 === target) continue;
        const existingDigits = String(rows[i][2] || "").replace(/\D/g, "");
        const existingKey = existingDigits.length >= 10 ? existingDigits.slice(-10) : existingDigits;
        if (existingKey && existingKey === phoneKey) throw new Error("Этот телефон уже принадлежит другому кандидату.");
      }
    }

    const changes = [
      {col: 2, label: "ФИО", old: old[1], value: name},
      {col: 3, label: "Телефон", old: old[2], value: nextPhone},
      {col: 4, label: "Специальность", old: old[3], value: specialty},
      {col: 6, label: "Комментарий", old: old[5], value: comment || "Нет"},
      {col: 8, label: "Источник", old: old[7], value: source},
      {col: 10, label: "Объект", old: old[9], value: objectName}
    ];
    const changed = changes.filter(change => String(change.old == null ? "" : change.old) !== String(change.value));
    if (!changed.length) return {success: true, message: "Изменений нет.", candidateId: id};
    changed.forEach(change => sheet.getRange(target, change.col).setValue(change.value));
    const now = new Date();
    changed.forEach(change => history.appendRow([
      "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(), id, now,
      change.label === "Объект" ? "Перевод" : ("Изменение кандидата: " + change.label),
      String(change.old == null ? "" : change.old), String(change.value),
      change.label === "Объект" ? "Перевод кандидата на другой объект из мобильного приложения" : "Изменено из мобильного приложения", session.name || session.userId
    ]));
    SpreadsheetApp.flush();
    return {success: true, message: "Кандидат обновлён.", candidateId: id, changed: changed.map(change => change.label)};
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}


/************************************************************
 * PUBLIC SETUP HELPERS — run manually from Apps Script editor
 ************************************************************/
function mobileSecuritySetup_() {
  return mobileSecuritySetupV2_();
}

function mobileSecurityHealthCheck_() {
  return mobileSecurityHealthCheckV2_();
}

function mobileCreateUser_(login, name, role, password, objects) {
  return mobileCreateUserSecureV2_(login, name, role, password, objects);
}

function mobileResetUserPassword_(login, password) {
  return mobileResetUserPasswordSecureV2_(login, password);
}


/************************************************************
 * STROY PODRYAD — SINGLE ADMIN GATE FOR DESKTOP CRM
 * Public web-app access is retained for the read-only Foreman page and
 * authenticated doPost integrations. All legacy CRM RPCs go through this gate.
 ************************************************************/
const CRM_ADMIN_SESSION_TTL_SECONDS_ = 30 * 24 * 60 * 60; // 30 days; persistent Script Properties are used because CacheService is limited to 6 hours

function crmAdminHash_(value) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value || ''),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function(b) {
    return (b < 0 ? b + 256 : b).toString(16).padStart(2, '0');
  }).join('');
}

function crmAdminConstantTimeEqual_(a, b) {
  a = String(a || '');
  b = String(b || '');
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function crmAdminSessionKey_(token) {
  const props = PropertiesService.getScriptProperties();
  const epoch = props.getProperty('CRM_ADMIN_SESSION_EPOCH') || '';
  return 'CRM_ADMIN_SESSION_' + crmAdminHash_(epoch + ':' + String(token || ''));
}

function crmAdminPersistentSessionKey_(token) { return crmAdminSessionKey_(token) + '_EXP'; }
function crmAdminPersistentRoleKey_(token) { return crmRoleSessionKey_(token) + '_DATA'; }
function crmAdminIsSessionValid_(token) {
  if (!token || String(token).length < 32) return false;
  var cache = CacheService.getScriptCache();
  if (cache.get(crmAdminSessionKey_(token)) === '1') return true;
  var props = PropertiesService.getScriptProperties();
  var expiry = Number(props.getProperty(crmAdminPersistentSessionKey_(token)) || 0);
  if (!expiry || Date.now() > expiry) {
    props.deleteProperty(crmAdminPersistentSessionKey_(token));
    props.deleteProperty(crmAdminPersistentRoleKey_(token));
    return false;
  }
  var remaining = Math.max(1, Math.floor((expiry - Date.now()) / 1000));
  cache.put(crmAdminSessionKey_(token), '1', Math.min(21600, remaining));
  var roleData = props.getProperty(crmAdminPersistentRoleKey_(token));
  if (roleData) cache.put(crmRoleSessionKey_(token), roleData, Math.min(21600, remaining));
  return true;
}
function crmAdminCreateSession_(token, rolePayload) {
  var expiry = Date.now() + CRM_ADMIN_SESSION_TTL_SECONDS_ * 1000;
  var props = PropertiesService.getScriptProperties();
  props.setProperty(crmAdminPersistentSessionKey_(token), String(expiry));
  if (rolePayload) props.setProperty(crmAdminPersistentRoleKey_(token), String(rolePayload));
  var cache = CacheService.getScriptCache();
  cache.put(crmAdminSessionKey_(token), '1', 21600);
  if (rolePayload) cache.put(crmRoleSessionKey_(token), String(rolePayload), 21600);
  return expiry;
}

function crmAdminRequire_(token) {
  if (!crmAdminIsSessionValid_(token)) {
    const error = new Error('Сессия администратора истекла. Войди снова.');
    error.code = 'CRM_ADMIN_AUTH_REQUIRED';
    throw error;
  }
}


/**
 * Server-side role context. Old password-only administrator sessions remain admin.
 * Role sessions also carry their assigned object list (comma-separated).
 */
function crmAdminGetSessionContext_(token) {
  var raw = CacheService.getScriptCache().get(crmRoleSessionKey_(token));
  if (!raw) raw = PropertiesService.getScriptProperties().getProperty(crmAdminPersistentRoleKey_(token));
  if (!raw) {
    return { role: "admin", login: "", name: "Администратор", objects: [], legacyAdmin: true };
  }

  var parts = String(raw).split("|");
  var role = String(parts[0] || "").trim().toLowerCase();
  var login = String(parts[1] || "").trim().toLowerCase();
  var name = String(parts[2] || "").trim();
  var objectText = parts.slice(3).join("|").trim();

  // Backward compatibility for already-issued role sessions created before object scopes.
  if (!objectText && login && role !== "admin") {
    objectText = crmAdminLoadUserObjects_(login);
  }

  var context = {
    role: role, login: login, name: name,
    objects: objectText.split(/[;,]/).map(function(value) { return String(value || "").trim(); }).filter(Boolean),
    legacyAdmin: false
  };
  // Read current role, object scope and permission overrides on every request.
  // This makes access revocation/editing effective without waiting for session expiry.
  if (login) {
    var live = accessLoadUserRow_(login);
    if (live) {
      accessEnsurePermissionColumns_(live.sheet);
      accessMigrateLegacyManagerScopes_(live.sheet);
      live = accessLoadUserRow_(login);
    }
    if (!live || !mobileUserActiveV2_(live.row[live.idx.active])) {
      var disabled = new Error("Учётная запись отключена или удалена."); disabled.code = "CRM_ADMIN_AUTH_REQUIRED"; throw disabled;
    }
    context.role = String(live.row[live.idx.role] || context.role).trim().toLowerCase();
    context.name = String(live.row[live.idx.name] || context.name);
    context.objects = mobileParseObjectsV2_(live.row[live.idx.objects]);
    context.permissions = accessPermissionsForUserRow_(live.row, live.idx, context.role);
  } else {
    context.permissions = accessPermissionPresets_()[context.role] || {};
  }
  return context;
}

function crmAdminLoadUserObjects_(login) {
  try {
    var ss = mobileSecuritySpreadsheetV2_();
    var sheet = ss.getSheetByName(MOBILE_USERS_SHEET);
    if (!sheet || sheet.getLastRow() < 2) return "";
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
    var idx = mobileUserColumnIndexesV2_(headers);
    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    var row = rows.find(function(item) {
      return String(item[idx.login] || "").trim().toLowerCase() === String(login || "").toLowerCase();
    });
    return row ? String(row[idx.objects] || "").trim() : "";
  } catch (error) {
    Logger.log("crmAdminLoadUserObjects_: " + (error.message || error));
    return "";
  }
}

function crmAdminHasObjectAccess_(context, objectName) {
  if (!context) return false;
  if (crmAdminHasGlobalObjectAccess_(context)) return true;
  var target = String(objectName || "").trim().toLowerCase();
  if (!target) return false;
  return (context.objects || []).some(function(name) {
    var assigned = String(name || "").trim().toLowerCase();
    return assigned === "*" || assigned === target;
  });
}

function crmAdminAssertObjectAccess_(context, objectName) {
  if (!crmAdminHasObjectAccess_(context, objectName)) {
    var error = new Error("Нет доступа к этому объекту. Проверь назначенные пользователю объекты.");
    error.code = "CRM_ADMIN_OBJECT_FORBIDDEN";
    throw error;
  }
}

function crmAdminGetMeetingObject_(meetingId) {
  var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var sheet = ss.getSheetByName("Встречи");
  if (!sheet || sheet.getLastRow() < 2) throw new Error("Встреча не найдена.");
  var rows = sheet.getRange(2,1,sheet.getLastRow()-1,2).getValues();
  var row = rows.find(function(item) { return String(item[0] || "").trim() === String(meetingId || "").trim(); });
  if (!row) throw new Error("Встреча не найдена.");
  return crmAdminGetCandidateObject_(String(row[1] || "").trim());
}

function crmAdminGetEmployeeObject_(employeeId) {
  var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var sheet = ensureEmployeesSheet_(ss);
  if (sheet.getLastRow() < 2) throw new Error("Сотрудник не найден.");
  var rows = sheet.getRange(2,1,sheet.getLastRow()-1,12).getValues();
  var row = rows.find(function(item) { return String(item[0] || "").trim() === String(employeeId || "").trim(); });
  if (!row) throw new Error("Сотрудник не найден.");
  return String(row[5] || "").trim();
}

function crmAdminGetCandidateObject_(candidateId) {
  var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) throw new Error("Кандидат не найден.");
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).getValues();
  var row = rows.find(function(item) { return String(item[8] || "").trim() === String(candidateId || "").trim(); });
  if (!row) throw new Error("Кандидат не найден.");
  return String(row[9] || "").trim();
}

/** Server-side permission check. Unknown actions are denied for every non-admin role. */
function crmAdminIsActionAllowed_(context, action) {
  if (!context) return false;
  if (context.role === "admin" || context.legacyAdmin) return true;
  var required = ACCESS_ACTION_PERMISSIONS_[String(action || "")];
  if (!required) return false;
  // Payroll/rate endpoints contain cross-object personal data and stay global.
  // Finance dashboard and budgets receive an assigned-object filter below.
  if (/^(getPayRates|savePayRate|generatePayroll|getPayroll|markPayrollPaid|updatePayrollAdjustments|getPayrollTaxSettings|savePayrollTaxSettings|recordPayrollAdvance)$/.test(String(action))) {
    if (context.role !== "manager" || !crmAdminHasGlobalObjectAccess_(context)) return false;
  }
  var permissions = context.permissions || accessPermissionPresets_()[context.role] || {};
  if (String(action) === "exportTimesheet" && !(permissions.schedule_view === true && permissions.data_export === true)) return false;
  if (Array.isArray(required)) return required.some(function(key) { return permissions[key] === true; });
  return permissions[required] === true;
}

function crmAdminRequireActionPermission_(context, action, args) {
  if (!context || context.role === "admin" || context.legacyAdmin) return true;
  args = Array.isArray(args) ? args : [];
  var data = args[0] && typeof args[0] === "object" ? args[0] : {};
  var updateCreateRules = {
    saveProductionTask: {create:"production_create", update:"production_edit"},
    savePtoCalculation: {create:"pto_create", update:"pto_edit"},
    saveWorkJournal: {create:"pto_create", update:"pto_edit"},
    savePtoDoc: {create:"pto_create", update:"pto_edit"},
    saveGeneralJournal: {create:"pto_create", update:"pto_edit"},
    saveJournalStaff: {create:"pto_create", update:"pto_edit"},
    saveJournalSpecial: {create:"pto_create", update:"pto_edit"},
    saveJournalControl: {create:"pto_create", update:"pto_edit"},
    saveJournalState: {create:"pto_create", update:"pto_edit"},
    saveAosr: {create:"pto_create", update:"pto_edit"},
    saveGeodesy: {create:"pto_create", update:"pto_edit"},
    savePurchaseRequest: {create:"procurement_create", update:"procurement_edit"}
  };
  var rule = updateCreateRules[action];
  if (rule) crmAdminRequirePermission_(context, data.id ? rule.update : rule.create);
  // Creating a candidate stores contact information; a scheduled visit also creates a meeting.
  if (action === "createCandidate") crmAdminRequirePermission_(context, "candidates_contacts");
  if (action === "createCandidate" && data.date && data.time) crmAdminRequirePermission_(context, "meetings_create");
  // Exporting attendance requires both viewing the schedule and explicit export permission.
  if (action === "exportTimesheet") {
    crmAdminRequirePermission_(context, "schedule_view");
    crmAdminRequirePermission_(context, "data_export");
  }
  return true;
}

function crmAdminRequirePermission_(context, permission) {
  if (context && (context.role === 'admin' || context.legacyAdmin)) return true;
  if (!context || !context.permissions || context.permissions[permission] !== true) {
    var error = new Error('Недостаточно прав: ' + (accessPermissionLabels_()[permission] || permission) + '.');
    error.code = 'CRM_ADMIN_FORBIDDEN';
    throw error;
  }
  return true;
}

/** Check object ownership before reads and writes for scoped roles. */
function crmAdminAssertActionScope_(context, action, args) {
  if (!context || crmAdminHasGlobalObjectAccess_(context)) return;
  args = Array.isArray(args) ? args : [];
  var data = args[0] && typeof args[0] === "object" ? args[0] : {};
  var objectName = "";

  var readObjectActions = [
    "getObjectDetail", "getObjectDocs", "getObjectSummary", "getObjectHistory",
    "getProductionTasks", "getTaskCalendarData", "getObjectPageData", "getObjectSectionData", "getTimesheetPageData", "getPtoCalculations", "getWorkJournal", "getPtoDocs", "getGeneralJournal", "getAosr", "getGeodesy", "getMaterialMovements",
    "getPurchaseRequests", "getEquipment"
  ];
  var writeObjectActions = [
    "markTimesheet", "markAllPresent", "saveTimesheetBatch", "saveObjectDoc", "saveProductionTask", "moveTaskEmployee", "savePtoCalculation",
    "saveWorkJournal", "savePtoDoc", "saveGeneralJournal", "saveJournalStaff", "saveJournalSpecial", "saveJournalControl", "saveJournalState", "saveAosr", "saveGeodesy", "saveMaterialMovement", "savePurchaseRequest", "saveEquipment",
    "saveFinanceOperation", "saveBudget", "createEmployee"
  ];

  if (action === "saveTimesheetBatch") {
    var batchItems = Array.isArray(args[0]) ? args[0] : [];
    if (!batchItems.length) return;
    batchItems.forEach(function(item) { crmAdminAssertObjectAccess_(context, item && item.object || ""); });
    return;
  } else if (readObjectActions.indexOf(action) !== -1) {
    objectName = args[0] || "";
  } else if (action === "sendDailyPlanToMax" || action === "getTaskPlanSendState") {
    objectName = args[1] || "";
  } else if (action === "getTimesheet") {
    objectName = args[1] || "";
  } else if (action === "getObjectPageData" || action === "getTimesheetPageData") {
    objectName = args[0] || "";
  } else if (writeObjectActions.indexOf(action) !== -1) {
    objectName = data.object || "";
    if (action === "saveMaterialMovement" && String(data.type || "") === "Перемещение") {
      crmAdminAssertObjectAccess_(context, data.destinationObject || "");
    }
  } else if (action === "getCandidateProfile") {
    objectName = crmAdminGetCandidateObject_(args[0]);
  } else if (action === "updateProductionTaskStatus") {
    objectName = spOpsFindObjectById_("tasks", args[0]);
  } else if (action === "updatePurchaseRequestStatus") {
    objectName = spOpsFindObjectById_("requests", args[0]);
  } else if (action === "updateEmployeeStatus") {
    objectName = crmAdminGetEmployeeObject_(args[0]);
  } else if (action === "transferEmployee") {
    objectName = crmAdminGetEmployeeObject_(data.employeeId);
    crmAdminAssertObjectAccess_(context, objectName);
    crmAdminAssertObjectAccess_(context, data.object || "");
  } else if (action === "assignCandidateObject") {
    objectName = crmAdminGetCandidateObject_(data.candidateId);
    crmAdminAssertObjectAccess_(context, objectName);
    crmAdminAssertObjectAccess_(context, data.object || "");
  } else if (action === "rescheduleMeeting" || action === "cancelMeeting") {
    objectName = crmAdminGetMeetingObject_(args[0]);
  }

  // Candidate mutations are scoped to the candidate's current construction site.
  if (["updateCandidateStatus", "addCandidateNote", "convertCandidateToEmployee"].indexOf(action) !== -1) {
    objectName = crmAdminGetCandidateObject_(args[0]);
  } else if (action === "createCandidate") {
    objectName = String(data.object || "").trim();
  }
  var scopedActions = readObjectActions.concat(writeObjectActions).concat([
    "getTimesheet", "getObjectPageData", "getTimesheetPageData", "getCandidateProfile", "sendDailyPlanToMax", "getTaskPlanSendState", "updateProductionTaskStatus", "updatePurchaseRequestStatus",
    "updateCandidateStatus", "addCandidateNote", "convertCandidateToEmployee", "createCandidate",
    "updateEmployeeStatus", "rescheduleMeeting", "cancelMeeting", "transferEmployee", "assignCandidateObject"
  ]);
  if (objectName !== "") crmAdminAssertObjectAccess_(context, objectName);
  else if (scopedActions.indexOf(action) !== -1 && ["getProductionTasks", "getTaskCalendarData", "sendDailyPlanToMax", "getTaskPlanSendState", "getPtoCalculations", "getWorkJournal", "getPtoDocs", "getGeneralJournal", "getAosr", "getGeodesy", "getMaterialMovements", "getPurchaseRequests", "getEquipment"].indexOf(action) === -1) {
    crmAdminAssertObjectAccess_(context, "");
  }
}

/** Reduce list responses to the projects assigned to the current scoped user. */
function crmAdminFilterScopedResult_(context, action, result) {
  // Owners may return complete data. A manager with explicit "*" still needs
  // object-wide access, but must not bypass personal-data/history redaction.
  if (!context || context.role === "admin" || context.legacyAdmin || !result) return result;

  if (action === "getObjects" && Array.isArray(result)) {
    return result.filter(function(name) { return crmAdminHasObjectAccess_(context, name); });
  }

  if (action === "getEmployees" && result.success && Array.isArray(result.employees)) {
    result.employees = result.employees.filter(function(employee) {
      return crmAdminHasObjectAccess_(context, employee.object);
    });
    if (!(context.permissions && context.permissions.employees_personal === true)) {
      result.employees = result.employees.map(function(employee) {
        return Object.assign({}, employee, {phone:"", candidateId:"", comment:"", source:"", createdBy:""});
      });
    }
    result.total = result.employees.length;
    result.working = result.employees.filter(function(employee) { return employee.status === "Работает"; }).length;
  }

  if (action === "getCandidates" && result.success && Array.isArray(result.candidates)) {
    result.candidates = result.candidates.filter(function(candidate) {
      return crmAdminHasObjectAccess_(context, candidate.object);
    });
    if (!(context.permissions && context.permissions.candidates_contacts === true) || !(context.permissions && context.permissions.candidates_edit === true)) {
      result.candidates = result.candidates.map(function(candidate) {
        return Object.assign({}, candidate, {
          phone: context.permissions && context.permissions.candidates_contacts === true ? candidate.phone : "",
          comment: context.permissions && context.permissions.candidates_edit === true ? candidate.comment : ""
        });
      });
    }
    var today = Utilities.formatDate(new Date(), MOSCOW_TZ, "dd.MM.yyyy");
    result.stats = {
      total: result.candidates.length,
      newCount: result.candidates.filter(function(candidate) { return candidate.status === "Новый"; }).length,
      today: result.candidates.filter(function(candidate) { return String(candidate.meeting || "").substring(0, 10) === today; }).length,
      started: result.candidates.filter(function(candidate) { return candidate.status === "Работает"; }).length
    };
  }
  if (action === "getCalendarMeetings" && result.success && Array.isArray(result.meetings)) {
    result.meetings = result.meetings.filter(function(meeting) { return crmAdminHasObjectAccess_(context, meeting.object); });
    result.meetings = result.meetings.map(function(meeting) {
      return Object.assign({}, meeting, {
        phone: context.permissions && context.permissions.candidates_contacts === true ? meeting.phone : "",
        comment: context.permissions && context.permissions.candidates_edit === true ? meeting.comment : ""
      });
    });
  }
  if (action === "getCandidateProfile" && result.success && result.candidate) {
    if (!(context.permissions && context.permissions.candidates_contacts === true)) result.candidate.phone = "";
    if (!(context.permissions && context.permissions.candidates_edit === true)) result.candidate.comment = "";
    if (!(context.permissions && context.permissions.candidates_history === true)) result.history = [];
    if (!(context.permissions && context.permissions.meetings_view === true)) result.meetings = [];
  }
  if (action === "getObjectDetail" && result.success && Array.isArray(result.employees)) {
    if (!(context.permissions && context.permissions.employees_personal === true)) {
      result.employees = result.employees.map(function(employee) {
        return Object.assign({}, employee, {phone:"", candidateId:"", comment:"", source:"", createdBy:""});
      });
    }
  }
  if (action === "getFinanceDashboard" && result.success) {
    result.items = (result.items || []).filter(function(row){return crmAdminHasObjectAccess_(context, row["Объект"]);});
    result.byObject = (result.byObject || []).filter(function(row){return crmAdminHasObjectAccess_(context, row.object);});
    // Totals are calculated over every permitted row in spOpsGetFinanceDashboard_;
    // result.items is intentionally capped to 300 for display and must not drive KPI totals.
  }
  if (action === "getBudgets" && result.success && Array.isArray(result.items)) {
    result.items = result.items.filter(function(row){return crmAdminHasObjectAccess_(context, row["Объект"]);});
    result.count = result.items.length;
  }
  if (action === "getMaterials" && result.success && Array.isArray(result.items)) {
    result.items = result.items.map(function(material) {
      var locations = Array.isArray(material.locations) ? material.locations.filter(function(location) {
        return crmAdminHasObjectAccess_(context, location.object);
      }) : [];
      var stock = locations.reduce(function(sum, location) { return sum + Number(location.quantity || 0); }, 0);
      return Object.assign({}, material, { locations: locations, stock: stock, low: stock < Number(material.minStock || 0) });
    });
    result.count = result.items.length;
  }
  var scopedListActions = ["getProductionTasks", "getTaskCalendarData", "getPtoCalculations", "getWorkJournal", "getPtoDocs", "getMaterialMovements", "getPurchaseRequests", "getEquipment"];
  if (scopedListActions.indexOf(action) !== -1 && result.success && Array.isArray(result.items)) {
    result.items = result.items.filter(function(item) {
      var rowObject = item && (item.object || item["Объект"] || item.objectName) || "";
      if (!crmAdminHasObjectAccess_(context, rowObject)) return false;
      if (action === "getMaterialMovements" && String(item["Тип"] || "") === "Перемещение") {
        return crmAdminHasObjectAccess_(context, item["Объект-получатель"] || "");
      }
      return true;
    });
    result.count = result.items.length;
  }
  if (action === "getTaskCalendarData" && result.success) {
    result.objects = (result.objects || []).filter(function(name){return crmAdminHasObjectAccess_(context,name);});
      }
  if (action === "getObjectPageData" && result.success) {
    if (!context.permissions || context.permissions.employees_personal !== true) {
      result.employees=(result.employees||[]).map(function(e){return Object.assign({},e,{phone:""});});
    }
  }
  if (action === "getOperationalOverview" && result.success && Array.isArray(result.objects)) {
    result.objects = result.objects.filter(function(item) { return crmAdminHasObjectAccess_(context, item.object); });
  }
  return result;
}

/** Worker landing page receives only that worker's assigned objects, never the full staff list. */
function crmAdminGetMyWorkerObjects_(context) {
  if (!context || context.role !== "worker") {
    return { success: false, message: "Действие доступно только рабочему." };
  }
  var assigned = context.objects || [];
  if (!context.name || !assigned.length) return { success: true, objects: [] };

  var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var sheet = ensureEmployeesSheet_(ss);
  var last = sheet.getLastRow();
  if (last < 2) return { success: true, objects: [] };

  var nameKey = String(context.name).trim().toLowerCase();
  var allowed = assigned.map(function(value) { return String(value).trim().toLowerCase(); });
  var rows = sheet.getRange(2, 1, last - 1, 12).getValues();
  var objects = [];
  rows.forEach(function(row) {
    var employeeName = String(row[2] || "").trim().toLowerCase();
    var objectName = String(row[5] || "").trim();
    var status = String(row[6] || "Работает").trim();
    if (employeeName === nameKey && status === "Работает" && allowed.indexOf(objectName.toLowerCase()) !== -1 && objectName && objects.indexOf(objectName) === -1) {
      objects.push(objectName);
    }
  });
  return { success: true, objects: objects };
}

/** Run manually from the Apps Script editor ONCE. It generates a strong one-time password. */
function crmAdminSetPassword_() {
  const props = PropertiesService.getScriptProperties();
  const password = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const salt = Utilities.getUuid() + Utilities.getUuid();
  props.setProperty('CRM_ADMIN_PASSWORD_SALT', salt);
  props.setProperty('CRM_ADMIN_PASSWORD_HASH', crmAdminHash_(salt + ':' + password));
  // Changing the epoch instantly invalidates every existing desktop session.
  props.setProperty('CRM_ADMIN_SESSION_EPOCH', Utilities.getUuid());
  Logger.log('НОВЫЙ ПАРОЛЬ CRM (скопируй и сохрани в менеджере паролей): ' + password);
  return 'Пароль создан. Скопируй его из журнала выполнения. Старые сессии аннулированы.';
}

function crmAdminLogin(password) {
  const cache = CacheService.getScriptCache();
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty('CRM_ADMIN_PASSWORD_SALT');
  const expected = props.getProperty('CRM_ADMIN_PASSWORD_HASH');
  if (!salt || !expected) {
    return { success: false, code: 'CRM_ADMIN_NOT_CONFIGURED', message: 'Пароль ещё не настроен. Сначала выполни crmAdminSetPassword_ в редакторе Apps Script.' };
  }

  const suppliedPassword = String(password || '');
  if (!suppliedPassword || suppliedPassword.length > 256) {
    Utilities.sleep(500);
    return { success: false, code: 'CRM_ADMIN_BAD_PASSWORD', message: 'Неверный пароль.' };
  }
  const supplied = crmAdminHash_(salt + ':' + suppliedPassword);
  if (!crmAdminConstantTimeEqual_(supplied, expected)) {
    // The generated administrator password has 256 bits of entropy. A short delay
    // slows automated guessing without a global lock that could be abused for DoS.
    Utilities.sleep(500);
    return { success: false, code: 'CRM_ADMIN_BAD_PASSWORD', message: 'Неверный пароль.' };
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  crmAdminCreateSession_(token, 'admin|||');
  return { success: true, token: token, expiresIn: CRM_ADMIN_SESSION_TTL_SECONDS_ };
}

function crmAdminValidate(token) {
  return { success: crmAdminIsSessionValid_(token) };
}

/** Проверка сессии и загрузка роли/разрешений одним запросом при повторном входе. */
function crmAdminBootstrap(token) {
  if (!crmAdminIsSessionValid_(token)) return {success:false,message:"Сессия истекла."};
  var context=crmAdminGetSessionContext_(token);
  return {
    success:true,
    role:context.role||"admin",
    login:context.login||"",
    name:context.name||"",
    objects:(context.objects||[]).join(","),
    permissions:context.permissions||accessPermissionPresets_().admin
  };
}

/** One allowlisted RPC entrypoint for the password-protected desktop CRM. */
/** STROY PODRYAD AI — Groq free-tier chat endpoint. Store GROQ_API_KEY in Script Properties. */
function spAiGroqChat_(messages) {
  var key = String(PropertiesService.getScriptProperties().getProperty("GROQ_API_KEY") || "").trim();
  if (!key) return { success:false, code:"AI_KEY_MISSING", message:"AI пока не подключён: добавь GROQ_API_KEY в свойства проекта Apps Script (Настройки проекта → Свойства скрипта). Получить ключ можно в консоли Groq. После добавления обнови веб-приложение." };
  if (!Array.isArray(messages)) throw new Error("Передана некорректная история диалога.");
  var safe = messages.slice(-16).map(function(m){
    var role = m && m.role === "assistant" ? "assistant" : "user";
    var content = String(m && m.content || "").slice(0,6000);
    return {role:role,content:content};
  }).filter(function(m){return m.content.trim();});
  if (!safe.length) return {success:false,message:"Напиши вопрос, чтобы начать диалог."};
  var system = "Ты STROY PODRYAD AI — практичный строительный помощник пользователя. Отвечай на русском, конкретно, структурировано и без воды. Специализация: строительство в РФ, ПТО, исполнительная документация, журналы работ, расчёт объёмов и материалов, организация строительного производства, персонал, снабжение, сметы и деловая переписка. Не выдумывай нормативные пункты, цены, исходные данные или результаты расчётов; если данных недостаточно, обозначь допущения и спроси только самое необходимое. Для нормативных и юридически значимых вопросов рекомендуй сверку с актуальным первоисточником. Ты не имеешь доступа к данным CRM, объектам, сотрудникам или файлам STROY PODRYAD, если они не переданы прямо в сообщениях. Не проси и не обрабатывай лишние персональные или секретные данные. Для расчётов показывай формулу и единицы измерения. Пользователь предпочитает практические решения и краткие ответы.";
  var payload = {model:"openai/gpt-oss-20b",messages:[{role:"system",content:system}].concat(safe),temperature:0.35,max_completion_tokens:1200};
  var response;
  try {
    response = UrlFetchApp.fetch("https://api.groq.com/openai/v1/chat/completions", {method:"post",contentType:"application/json",headers:{Authorization:"Bearer "+key},payload:JSON.stringify(payload),muteHttpExceptions:true});
  } catch(err) { return {success:false,message:"Не удалось соединиться с AI-сервисом. Проверь интернет-доступ Apps Script и попробуй позже."}; }
  var code=response.getResponseCode(), body=response.getContentText();
  if (code < 200 || code >= 300) {
    var message="AI-сервис вернул ошибку ("+code+").";
    try { var parsed=JSON.parse(body); if(parsed && parsed.error && parsed.error.message) message=String(parsed.error.message).slice(0,300); } catch(e){}
    if(code===401) message="Ключ Groq недействителен. Проверь GROQ_API_KEY в свойствах скрипта.";
    else if(code===429) message="Бесплатный лимит AI временно исчерпан. Попробуй позже, когда квота обновится.";
    return {success:false,code:"GROQ_API_ERROR",message:message};
  }
  try {
    var data=JSON.parse(body), text=data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content;
    if(!text) return {success:false,message:"AI вернул пустой ответ. Попробуй сформулировать вопрос иначе."};
    return {success:true,text:String(text).trim()};
  } catch(e) { return {success:false,message:"Не удалось прочитать ответ AI-сервиса."}; }
}


function crmAdminAssertWorkerTaskAssignment_(context, taskId, nextStatus) {
  var taskRows=spOpsRead_("tasks").items;
  var task=taskRows.find(function(r){return String(r.ID||"")===String(taskId||"");});
  if(!task) throw new Error("Задача не найдена.");
  var userName=String(context&&context.name||"").trim().toLowerCase();
  if(!userName) throw new Error("В профиле рабочего не указано ФИО.");
  var members=spOpsTaskParseMembers_(task["Назначения JSON"]||"[]");
  var assigned=members.some(function(m){return String(m.name||"").trim().toLowerCase()===userName;})
    || String(task["Ответственный"]||"").trim().toLowerCase()===userName;
  if(!assigned) throw new Error("Рабочий может менять статус только задачи, на которую назначен лично.");
  if(["В работе","На проверке","Готово"].indexOf(String(nextStatus||""))===-1) throw new Error("Рабочему доступны только статусы «В работе», «На проверке» и «Готово».");
}

function crmAdminCall(token, action, args) {
  try {
    crmAdminRequire_(token);
    const actionName = String(action || "");
    const context = crmAdminGetSessionContext_(token);
    if (!crmAdminIsActionAllowed_(context, actionName)) {
      return { success: false, code: "CRM_ADMIN_FORBIDDEN", message: "У вашей роли нет прав на это действие." };
    }
    const safeArgs = Array.isArray(args) ? args.slice(0, 10) : [];
    crmAdminRequireActionPermission_(context, actionName, safeArgs);
    crmAdminAssertActionScope_(context, actionName, safeArgs);
    if (actionName === "updateProductionTaskStatus" && context.role === "worker") {
      crmAdminAssertWorkerTaskAssignment_(context, safeArgs[0], safeArgs[1]);
    }
    // Scoped users receive aggregates only for their assigned objects.
    var scopedObjects = crmAdminObjectScopeFilter_(context);
    if (scopedObjects !== null) {
      if (actionName === "getRecruitmentAnalytics") {
        var analyticsFilters = safeArgs[0] && typeof safeArgs[0] === "object" ? Object.assign({}, safeArgs[0]) : {};
        analyticsFilters.allowedObjects = scopedObjects;
        safeArgs[0] = analyticsFilters;
      }
      if (actionName === "getHoursSummary" || actionName === "exportTimesheet") safeArgs[1] = scopedObjects;
      if (actionName === "getOperationalOverview" || actionName === "getAiBriefing") safeArgs[0] = scopedObjects;
      if (actionName === "getFinanceDashboard") safeArgs[1] = scopedObjects;
      if (actionName === "getBudgets") safeArgs[1] = scopedObjects;
    }
    if (actionName === "getMyWorkerObjects") {
      return crmAdminGetMyWorkerObjects_(context);
    }
    const handlers = {
      getCandidates: getCandidates_,
      sendGroqChat: spAiGroqChat_,
      updateCandidateStatus: updateCandidateStatus_,
      getObjects: getObjects_,
      getGoogleSpreadsheetUrl: getGoogleSpreadsheetUrl_,
      addObject: addObject_,
      getCandidateProfile: getCandidateProfile_,
      addCandidateNote: addCandidateNote_,
      getRecruitmentAnalytics: getRecruitmentAnalytics_,
      getCalendarMeetings: getCalendarMeetings_,
      rescheduleMeeting: rescheduleMeeting_,
      cancelMeeting: cancelMeeting_,
      createCandidate: createCandidate_,
      convertCandidateToEmployee: convertCandidateToEmployee_,
      getEmployees: getEmployees_,
      createEmployee: createEmployee_,
      assignCandidateObject: function (data) { data = Object.assign({}, data || {}, {actor: context.name || context.login || "CRM"}); return assignCandidateObject_(data); },
      transferEmployee: function (data) { data = Object.assign({}, data || {}, {actor: context.name || context.login || "CRM"}); return transferEmployee_(data); },
      listAccessUsers: function () { return crmListAccessUsers_(context); },
      updateEmployeeStatus: updateEmployeeStatus_,
      getObjectDetail: getObjectDetail_,
      getTimesheet: getTimesheet_,
      markTimesheet: markTimesheet_,
      markAllPresent: markAllPresent_,
      getHoursSummary: getHoursSummary_,
      getObjectDocs: getObjectDocs_,
      saveObjectDoc: saveObjectDoc_,
      getTenders: getTenders_,
      searchTenders: searchTenders_,
      testEisConnectivity: testEisConnectivity_,
      getTenderDetails: getTenderDetails_,
      updateTenderStatus: updateTenderStatus_,
      getProductionTasks: spOpsGetProductionTasks_,
      getTaskCalendarData: function(){ return spOpsGetTaskCalendarData_(context); },
      sendDailyPlanToMax: function(dateIso, objectName, groupId, expectedHash){ return sendDailyPlanToMax_(dateIso, objectName, groupId, expectedHash, context); },
      getTaskPlanSendState: function(dateIso, objectName, groupId){ return getTaskPlanSendState_(dateIso, objectName, groupId, context); },
      setupTaskPlanAutomation: function(){
        if (!(context && (context.role === "admin" || context.legacyAdmin))) throw new Error("Настроить автоматическую отправку может только администратор.");
        return setupTaskPlanAutomation_();
      },
      moveTaskEmployee: function(data){ data = Object.assign({}, data || {}, {actor: context.name || context.login || "CRM"}); return moveTaskEmployee_(data, context); },
      getObjectsPageData: function(){ return getObjectsPageData_(scopedObjects); },
      getObjectSectionData: function(objectName, section, dateStr){ return getObjectSectionData_(objectName, section, dateStr, context); },
      saveTimesheetBatch: function(items){ return saveTimesheetBatch_(items, context); },
      getObjectPageData: function(objectName,dateStr){ return getObjectPageData_(objectName,dateStr,context); },
      getTimesheetPageData: function(objectName,dateStr){ return getTimesheetPageData_(objectName,dateStr,context); },
      saveProductionTask: spOpsSaveProductionTask_,
      deleteProductionTask: function(id){ return spOpsDeleteProductionTask_(id,context); },
      getPtoCalculations: spOpsGetPtoCalculations_,
      savePtoCalculation: spOpsSavePtoCalculation_,
      updateProductionTaskStatus: spOpsUpdateProductionTaskStatus_,
      getWorkJournal: spOpsGetWorkJournal_,
      saveWorkJournal: spOpsSaveWorkJournal_,
      getPtoDocs: spOpsGetPtoDocs_,
      savePtoDoc: spOpsSavePtoDoc_,
      getGeneralJournal: spOpsGetGeneralJournal_,
      saveGeneralJournal: spOpsSaveGeneralJournal_,
      saveJournalStaff: spOpsSaveJournalStaff_,
      saveJournalSpecial: spOpsSaveJournalSpecial_,
      saveJournalControl: spOpsSaveJournalControl_,
      saveJournalState: spOpsSaveJournalState_,
      getAosr: spOpsGetAosr_,
      saveAosr: spOpsSaveAosr_,
      getGeodesy: spOpsGetGeodesy_,
      saveGeodesy: spOpsSaveGeodesy_,
      getContractors: spOpsGetContractors_,
      saveContractor: spOpsSaveContractor_,
      getMaterials: spOpsGetMaterials_,
      saveMaterial: spOpsSaveMaterial_,
      getMaterialMovements: spOpsGetMaterialMovements_,
      saveMaterialMovement: spOpsSaveMaterialMovement_,
      getPurchaseRequests: spOpsGetPurchaseRequests_,
      savePurchaseRequest: spOpsSavePurchaseRequest_,
      updatePurchaseRequestStatus: spOpsUpdatePurchaseRequestStatus_,
      getEquipment: spOpsGetEquipment_,
      saveEquipment: spOpsSaveEquipment_,
      getFinanceDashboard: spOpsGetFinanceDashboard_,
      saveFinanceOperation: spOpsSaveFinanceOperation_,
      getBudgets: spOpsGetBudgets_,
      saveBudget: spOpsSaveBudget_,
      getPayRates: spOpsGetPayRates_,
      savePayRate: spOpsSavePayRate_,
      generatePayroll: spOpsGeneratePayroll_,
      getPayroll: spOpsGetPayroll_,
      markPayrollPaid: spOpsMarkPayrollPaid_,
      updatePayrollAdjustments: spOpsUpdatePayrollAdjustments_,
      getPayrollTaxSettings: spPayrollGetSettings_,
      savePayrollTaxSettings: spPayrollSaveSettings_,
      recordPayrollAdvance: spOpsRecordPayrollAdvance_,
      getOperationalOverview: spOpsGetOperationalOverview_,
      getAiBriefing: spOpsGetAiBriefing_,
      getObjectSummary: getObjectSummary_,
      getObjectHistory: getObjectHistory_,
      exportTimesheet: exportTimesheet_,
      saveTender: saveTender_,
      createAccessUser: function (data) { return crmCreateAccessUser_(data, context); },
      updateAccessUser: function (data) { return crmUpdateAccessUser_(data, context); }
    };
    const handler = handlers[actionName];
    if (typeof handler !== 'function') {
      return { success: false, code: 'CRM_ADMIN_ACTION_DENIED', message: 'Действие CRM не разрешено.' };
    }
    const result = handler.apply(null, safeArgs);
    return crmAdminFilterScopedResult_(context, actionName, result);
  } catch (error) {
    return {
      success: false,
      code: error && error.code ? String(error.code) : 'CRM_ADMIN_CALL_ERROR',
      message: error && error.message ? error.message : String(error)
    };
  }
}
function TEMP_runCrmAdminPasswordSetup() {
  return crmAdminSetPassword_();
}
function TEST_MOBILE_SECURITY() {
  const result = mobileSecurityHealthCheckV2_();
  Logger.log(JSON.stringify(result, null, 2));
}
function TEST_MOBILE_USER() {
  const ss = mobileSecuritySpreadsheetV2_();
  const sheet = ss.getSheetByName(MOBILE_USERS_SHEET);

  if (!sheet) {
    Logger.log("ОШИБКА: лист мобильных пользователей не найден");
    return;
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  const idx = mobileUserColumnIndexesV2_(headers);

  const rows = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 0), sheet.getLastColumn()).getValues();
  const login = "stroyadmin";

  const rowIndex = rows.findIndex(r =>
    String(r[idx.login] || "").trim().toLowerCase() === login
  );

  if (rowIndex === -1) {
    Logger.log("ПОЛЬЗОВАТЕЛЬ НЕ НАЙДЕН: " + login);
    Logger.log("Заголовки: " + JSON.stringify(headers));
    Logger.log("Индексы: " + JSON.stringify(idx));
    return;
  }

  const row = rows[rowIndex];

  Logger.log(JSON.stringify({
    sheet: sheet.getName(),
    userFound: true,
    rowNumber: rowIndex + 2,
    login: String(row[idx.login]),
    role: String(row[idx.role]),
    active: row[idx.active],
    activeRecognized: mobileUserActiveV2_(row[idx.active]),
    saltExists: !!String(row[idx.salt] || ""),
    saltLength: String(row[idx.salt] || "").length,
    hashExists: !!String(row[idx.hash] || ""),
    hashLength: String(row[idx.hash] || "").length,
    iterationsInSheet: Number(row[idx.iterations] || 0),
    iterationsInCode: MOBILE_PBKDF2_ITERATIONS_V2,
    iterationsMatch: Number(row[idx.iterations] || 0) === MOBILE_PBKDF2_ITERATIONS_V2,
    indexes: idx,
    headers: headers
  }, null, 2));
}
function SET_MY_CRM_PASSWORD() {
  // Совместимое имя старой служебной функции, но только безопасная генерация пароля.
  return crmAdminSetPassword_();
}

var EMPLOYEES_SHEET_NAME = "Сотрудники";
var EMPLOYEE_STATUSES = ["Работает", "Уволен"];

function ensureEmployeesSheet_(ss) {
  var sheet = ss.getSheetByName(EMPLOYEES_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(EMPLOYEES_SHEET_NAME);
  }

  var headers = [
    "ID сотрудника",
    "ID кандидата",
    "ФИО",
    "Телефон",
    "Специальность",
    "Объект",
    "Статус",
    "Дата приёма",
    "Комментарий",
    "Источник",
    "Дата создания",
    "Создал"
  ];

  if (sheet.getLastRow() < 1) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    // Если лист пустой по данным, но без шапки — допишем шапку
    var first = sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
    var emptyHeader = first.every(function (cell) {
      return !String(cell || "").trim();
    });
    if (emptyHeader) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  }

  return sheet;
}

function ensureEmployeeTransferHistorySheet_(ss) {
  var sheet = ss.getSheetByName("История сотрудников");
  if (!sheet) sheet = ss.insertSheet("История сотрудников");
  var headers = ["ID записи", "ID сотрудника", "Дата", "Автор", "Действие", "Старый объект", "Новый объект", "Примечание"];
  if (sheet.getLastRow() < 1 || sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0].every(function(v) { return !String(v || "").trim(); })) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function normalizePhoneDigits_(value) {
  return String(value || "").replace(/\D/g, "");
}

/**
 * Конвертация кандидата в сотрудника.
 * Вариант A: статус кандидата → «Работает».
 * Кандидат НЕ удаляется.
 *
 * @param {string} candidateId
 */
function convertCandidateToEmployee_(candidateId) {
  var lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    candidateId = String(candidateId || "").trim();
    if (!candidateId) {
      throw new Error("Не указан ID кандидата.");
    }

    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) {
      throw new Error("Не указан ID рабочей таблицы.");
    }

    var ss = SpreadsheetApp.openById(spreadsheetId);
    var candidatesSheet = ss.getSheetByName(SHEET_NAME);
    var historySheet = ss.getSheetByName("История");
    var employeesSheet = ensureEmployeesSheet_(ss);

    if (!candidatesSheet) throw new Error('Лист "Кандидаты" не найден.');
    if (!historySheet) throw new Error('Лист "История" не найден.');

    var lastRow = candidatesSheet.getLastRow();
    if (lastRow < 2) throw new Error("Кандидаты не найдены.");

    var values = candidatesSheet.getRange(2, 1, lastRow - 1, 10).getValues();
    var rowIndex = -1;
    var row = null;

    for (var i = 0; i < values.length; i++) {
      if (String(values[i][8] || "").trim() === candidateId) {
        rowIndex = i;
        row = values[i];
        break;
      }
    }

    if (!row) throw new Error("Кандидат не найден.");

    var sheetRow = rowIndex + 2;
    var name = String(row[1] || "").trim();
    var phone = String(row[2] || "").trim();
    var specialty = String(row[3] || "").trim();
    var comment = String(row[5] || "").trim();
    var oldStatus = String(row[6] || "").trim();
    var source = String(row[7] || "").trim();
    var objectName = String(row[9] || "").trim();
    var phoneDigits = normalizePhoneDigits_(phone);

    // Антидубль: по candidateId или телефону
    var empLast = employeesSheet.getLastRow();
    if (empLast >= 2) {
      var empRows = employeesSheet.getRange(2, 1, empLast - 1, 12).getValues();
      for (var e = 0; e < empRows.length; e++) {
        var existingCandidateId = String(empRows[e][1] || "").trim();
        var existingPhone = normalizePhoneDigits_(empRows[e][3]);
        if (existingCandidateId && existingCandidateId === candidateId) {
          return {
            success: false,
            duplicate: true,
            message: "Этот кандидат уже является сотрудником.",
            employeeId: String(empRows[e][0] || "")
          };
        }
        if (phoneDigits && existingPhone && existingPhone === phoneDigits) {
          return {
            success: false,
            duplicate: true,
            message: "Сотрудник с таким телефоном уже есть: " + String(empRows[e][2] || ""),
            employeeId: String(empRows[e][0] || "")
          };
        }
      }
    }

    var now = new Date();
    var employeeId = "EMP-" + Utilities.getUuid().substring(0, 8).toUpperCase();

    employeesSheet.appendRow([
      employeeId,
      candidateId,
      name || "Без ФИО",
      phone,
      specialty,
      objectName || "Не указан",
      "Работает",
      now,
      comment,
      source || "Не указан",
      now,
      "CRM"
    ]);
    spCacheRemove_("sp:objects-page:v1");

    // Вариант A: статус кандидата → Работает
    if (oldStatus !== "Работает") {
      candidatesSheet.getRange(sheetRow, 7).setValue("Работает");
    }

    var historyRow = Math.max(historySheet.getLastRow() + 1, 2);
    historySheet.getRange(historyRow, 1, 1, 8).setValues([[
      "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
      candidateId,
      now,
      "CRM",
      "Конвертация в сотрудника",
      oldStatus || "",
      "Работает",
      "Создан сотрудник " + employeeId
    ]]);

    return {
      success: true,
      message: "Кандидат стал сотрудником.",
      employeeId: employeeId,
      candidateId: candidateId,
      name: name
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

/**
 * Список сотрудников для ПК CRM.
 */
function getEmployees_() {
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");

    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureEmployeesSheet_(ss);
    var lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return { success: true, employees: [], total: 0, working: 0 };
    }

    var rows = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
    var working = 0;
    var transferMap = {};
    var transferSheet = ss.getSheetByName("История сотрудников");
    if (transferSheet && transferSheet.getLastRow() >= 2) {
      var transferRows = transferSheet.getRange(2, 1, transferSheet.getLastRow() - 1, 8).getValues();
      transferRows.forEach(function (tr) {
        var transferEmployeeId = String(tr[1] || "").trim();
        if (!transferEmployeeId) return;
        if (!transferMap[transferEmployeeId]) transferMap[transferEmployeeId] = [];
        transferMap[transferEmployeeId].push({
          id: String(tr[0] || ""),
          date: tr[2] instanceof Date ? Utilities.formatDate(tr[2], MOSCOW_TZ, "dd.MM.yyyy HH:mm") : String(tr[2] || ""),
          sortTime: tr[2] instanceof Date ? tr[2].getTime() : 0,
          author: String(tr[3] || "CRM"),
          action: String(tr[4] || "Перевод"),
          oldObject: String(tr[5] || ""),
          newObject: String(tr[6] || ""),
          note: String(tr[7] || "")
        });
      });
      Object.keys(transferMap).forEach(function (id) {
        transferMap[id].sort(function (a, b) { return b.sortTime - a.sortTime; });
        transferMap[id].forEach(function (entry) { delete entry.sortTime; });
      });
    }

    var employees = rows.map(function (row, index) {
      var status = String(row[6] || "").trim() || "Работает";
      if (status === "Работает") working++;

      return {
        row: index + 2,
        employeeId: String(row[0] || ""),
        candidateId: String(row[1] || ""),
        name: String(row[2] || ""),
        phone: String(row[3] || ""),
        specialty: String(row[4] || ""),
        object: String(row[5] || ""),
        status: status,
        hiredAt: row[7] instanceof Date
          ? Utilities.formatDate(row[7], MOSCOW_TZ, "dd.MM.yyyy")
          : String(row[7] || ""),
        comment: String(row[8] || ""),
        source: String(row[9] || ""),
        createdAt: row[10] instanceof Date
          ? Utilities.formatDate(row[10], MOSCOW_TZ, "dd.MM.yyyy HH:mm")
          : String(row[10] || ""),
        createdBy: String(row[11] || ""),
        transfers: transferMap[String(row[0] || "")] || []
      };
    });

    // Новые сверху
    employees.reverse();

    return {
      success: true,
      employees: employees,
      total: employees.length,
      working: working
    };
  } catch (error) {
    return {
      success: false,
      message: error && error.message ? error.message : String(error)
    };
  }
}

/**
 * Ручное добавление сотрудника напрямую в базу персонала.
 * Кандидат не создаётся; employeeId и история формируются сервером.
 */
function createEmployee_(data) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    data = data && typeof data === "object" ? data : {};
    var name = String(data.name || "").replace(/\s+/g, " ").trim();
    if (!name || name.length < 3 || name.length > 160) throw new Error("Укажи полное ФИО сотрудника (от 3 до 160 символов).");
    var phone = String(data.phone || "").trim();
    var phoneDigits = normalizePhoneDigits_(phone);
    if (phone && (phoneDigits.length < 10 || phoneDigits.length > 15)) throw new Error("Проверь номер телефона: нужно от 10 до 15 цифр.");
    var specialty = String(data.specialty || "").trim().substring(0,120);
    var objectName = spOpsValidateObject_(data.object, false);
    var hiredAtRaw = String(data.hiredAt || "").trim();
    var hiredAt = hiredAtRaw ? new Date(spOpsIsoDate_(hiredAtRaw, "Дата приёма", false) + "T12:00:00") : new Date();
    var comment = String(data.comment || "").trim().substring(0,1000);
    var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!ssId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(ssId);
    var sheet = ensureEmployeesSheet_(ss);
    var last = sheet.getLastRow();
    if (last >= 2 && phoneDigits) {
      var rows = sheet.getRange(2,1,last-1,12).getValues();
      for (var i=0;i<rows.length;i++) {
        var existingPhone = normalizePhoneDigits_(rows[i][3]);
        if (existingPhone && existingPhone === phoneDigits) {
          throw new Error("Сотрудник с таким номером уже есть в базе: " + String(rows[i][2] || "Без ФИО") + ". Проверь карточку, чтобы не создать дубль.");
        }
      }
    }
    var now = new Date();
    var employeeId = "EMP-" + Utilities.getUuid().substring(0,8).toUpperCase();
    var creator = "CRM";
    sheet.appendRow([employeeId,"",name,phone,specialty,objectName,"Работает",hiredAt,comment,"Ручное добавление",now,creator]);
    spCacheRemove_("sp:objects-page:v1");
    var history = ss.getSheetByName("История");
    if (history) {
      var historyRow = Math.max(history.getLastRow()+1,2);
      history.getRange(historyRow,1,1,8).setValues([["HIST-"+Utilities.getUuid().substring(0,8).toUpperCase(),"",now,creator,"Добавление сотрудника","","Работает","Создан сотрудник "+employeeId+" · "+objectName]]);
    }
    return {success:true,employeeId:employeeId,name:name,object:objectName,message:"Сотрудник добавлен."};
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}


/** Перевод кандидата на другой объект с фиксацией события в общей истории кандидата. */
function assignCandidateObject_(data) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    data = data && typeof data === "object" ? data : {};
    var candidateId = String(data.candidateId || "").trim();
    var newObject = spOpsValidateObject_(data.object, false);
    if (!candidateId) throw new Error("Не указан ID кандидата.");
    var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!ssId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(ssId);
    var candidates = ss.getSheetByName(SHEET_NAME);
    var history = ss.getSheetByName("История");
    if (!candidates || !history) throw new Error("Не найдены листы кандидатов/истории.");
    if (candidates.getLastRow() < 2) throw new Error("Кандидаты не найдены.");
    var rows = candidates.getRange(2, 1, candidates.getLastRow() - 1, 10).getValues();
    var index = rows.findIndex(function (r) { return String(r[8] || "").trim() === candidateId; });
    if (index < 0) throw new Error("Кандидат не найден.");
    var row = rows[index];
    var oldObject = String(row[9] || "").trim();
    var name = String(row[1] || "Без ФИО").trim();
    if (oldObject.toLowerCase() === newObject.toLowerCase()) {
      return { success: true, changed: false, candidateId: candidateId, object: oldObject, message: "Кандидат уже закреплён за этим объектом." };
    }
    var now = new Date();
    candidates.getRange(index + 2, 10).setValue(newObject);
    history.appendRow([
      "HIST-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
      candidateId,
      now,
      "Перевод",
      oldObject,
      newObject,
      "Перевод кандидата «" + name + "» на новый объект.",
      String(data.actor || "CRM")
    ]);
    SpreadsheetApp.flush();
    return { success: true, changed: true, candidateId: candidateId, name: name, oldObject: oldObject, object: newObject, message: "Перевод кандидата зарегистрирован в истории." };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/** Перевод сотрудника на другой объект. Старые табельные строки не изменяются. */
function transferEmployee_(data) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    data = data && typeof data === "object" ? data : {};
    var employeeId = String(data.employeeId || "").trim();
    var newObject = spOpsValidateObject_(data.object, false);
    if (!employeeId) throw new Error("Не указан ID сотрудника.");
    var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!ssId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(ssId);
    var employees = ensureEmployeesSheet_(ss);
    if (employees.getLastRow() < 2) throw new Error("Сотрудники не найдены.");
    var rows = employees.getRange(2, 1, employees.getLastRow() - 1, 12).getValues();
    var index = rows.findIndex(function (r) { return String(r[0] || "").trim() === employeeId; });
    if (index < 0) throw new Error("Сотрудник не найден.");
    var row = rows[index];
    var oldObject = String(row[5] || "").trim();
    var name = String(row[2] || "Без ФИО").trim();
    if (oldObject.toLowerCase() === newObject.toLowerCase()) {
      return { success: true, changed: false, employeeId: employeeId, object: oldObject, message: "Сотрудник уже закреплён за этим объектом." };
    }
    var now = new Date();
    employees.getRange(index + 2, 6).setValue(newObject);
    var history = ensureEmployeeTransferHistorySheet_(ss);
    history.appendRow([
      "TR-" + Utilities.getUuid().substring(0, 8).toUpperCase(),
      employeeId,
      now,
      String(data.actor || "CRM"),
      "Перевод",
      oldObject,
      newObject,
      "Перевод сотрудника «" + name + "» на новый объект. Предыдущие записи табеля сохранены без изменений."
    ]);
    SpreadsheetApp.flush();
    spCacheRemove_("sp:objects-page:v1");
    return { success: true, changed: true, employeeId: employeeId, name: name, oldObject: oldObject, object: newObject, message: "Сотрудник переведён. История перевода сохранена, старые часы не изменены." };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/************************************************************
 * Доступ к системе: админ / рекрутер / прораб / рабочий
 * Вставить в Code.gs + handlers в crmAdminCall:
 *   listAccessUsers: crmListAccessUsers_,
 *   createAccessUser: crmCreateAccessUser_
 ************************************************************/

var ACCESS_ROLES = ["admin", "manager", "recruiter", "foreman", "pto", "worker"];

/** Permissions are stored per user in the existing "Мобильные пользователи" sheet. */
function accessPermissionGroups_() {
  return [
    {title:"Мобильный доступ и AI",items:[
      ["mobile_access","Вход в мобильное приложение"],["ai_use","Использование STROY PODRYAD AI"]]},
    {title:"Кандидаты",items:[
      ["candidates_view","Просмотр кандидатов"],["candidates_contacts","Просмотр и изменение контактных данных кандидатов"],["candidates_create","Создание кандидатов"],["candidates_edit","Редактирование кандидатов и заметок"],
      ["candidates_delete","Удаление кандидатов"],["candidates_status","Изменение статуса кандидата"],["candidates_assign","Назначение кандидата на объект"],["candidates_history","Просмотр истории кандидата"]]},
    {title:"Встречи",items:[
      ["meetings_view","Просмотр встреч"],["meetings_create","Создание встреч"],["meetings_reschedule","Перенос встреч"],["meetings_cancel","Отмена встреч"],["meetings_result","Просмотр и фиксация результата встречи"]]},
    {title:"Объекты",items:[
      ["objects_view","Просмотр объектов"],["objects_create","Создание объектов"],["objects_edit","Редактирование объектов"],["objects_archive","Архивирование объектов"],["objects_assign_users","Назначение пользователей на объекты"]]},
    {title:"Сотрудники",items:[
      ["employees_view","Просмотр сотрудников"],["employees_create","Добавление сотрудников"],["employees_edit","Изменение статуса сотрудника"],["employees_convert","Перевод кандидата в сотрудника"],["employees_transfer","Перевод сотрудника между объектами"],["employees_archive","Увольнение / архивирование сотрудника"],["employees_personal","Просмотр персональных данных"]]},
    {title:"Пользователи и роли",items:[
      ["users_view","Просмотр пользователей"],["users_create","Создание пользователей"],["users_edit","Редактирование пользователей"],["users_disable","Блокировка / отключение пользователей"],["roles_manage","Назначение ролей и настройка прав"]]},
    {title:"Аналитика и графики",items:[
      ["analytics_view","Аналитика и сводные показатели"],["schedule_view","Просмотр расписания и выходов"],["schedule_create","Создание графика"],["schedule_edit","Редактирование графика"],["schedule_attendance","Отметка выхода / отсутствия"],["schedule_correct","Корректировка табеля"],["data_export","Экспорт табеля и выходов"]]},
    {title:"Производственные задачи",items:[
      ["production_view","Просмотр производственных задач"],["production_create","Создание задач"],["production_edit","Редактирование задач"],["production_status","Изменение статуса задач"]]},
    {title:"ПТО и документация",items:[
      ["pto_view","Просмотр документов и журналов ПТО"],["pto_create","Создание документов и записей ПТО"],["pto_edit","Редактирование документов и записей ПТО"],["pto_delete","Удаление документов ПТО"],["pto_export","Экспорт документов ПТО"]]},
    {title:"Материалы, снабжение и техника",items:[
      ["materials_view","Просмотр материалов"],["materials_manage","Создание и изменение номенклатуры"],["inventory_view","Просмотр складских движений и остатков"],["inventory_manage","Оформление перемещений и списаний"],
      ["procurement_view","Просмотр заявок на закупку"],["procurement_create","Создание заявок на закупку"],["procurement_edit","Редактирование заявок"],["procurement_approve","Согласование закупок"],
      ["equipment_view","Просмотр техники и оборудования"],["equipment_manage","Управление техникой и оборудованием"]]},
    {title:"Подрядчики и тендеры",items:[
      ["contractors_view","Просмотр подрядчиков и поставщиков"],["contractors_manage","Управление подрядчиками и поставщиками"],["tenders_view","Просмотр и поиск тендеров"],["tenders_create","Добавление тендеров"],["tenders_edit","Редактирование тендеров"],["tenders_status","Изменение статуса тендера"]]},
    {title:"Финансы и зарплата",items:[
      ["finance_view","Просмотр финансов и затрат"],["finance_manage","Создание и изменение финансовых операций"],["budgets_manage","Управление бюджетами"],["payroll_view","Просмотр расчёта зарплаты"],["payroll_generate","Формирование ведомостей"],["payroll_manage","Изменение начислений и отметка выплат"],["payroll_export","Экспорт зарплатных данных"]]}
  ];
}

function accessPermissionLabels_() {
  var labels = {};
  accessPermissionGroups_().forEach(function(group) {
    group.items.forEach(function(item) { labels[item[0]] = item[1]; });
  });
  return labels;
}

function accessPermissionKeys_() { return Object.keys(accessPermissionLabels_()); }

/** Permissions with a real server-side action or active data-redaction rule in this build. */
function accessImplementedPermissionKeys_() {
  return [
    "mobile_access","ai_use",
    "candidates_view","candidates_contacts","candidates_create","candidates_edit","candidates_status","candidates_assign","candidates_history",
    "meetings_view","meetings_create","meetings_reschedule","meetings_cancel","meetings_result",
    "objects_view","objects_create","objects_assign_users",
    "employees_view","employees_create","employees_edit","employees_convert","employees_transfer","employees_personal",
    "users_view","users_create","users_edit","users_disable","roles_manage",
    "analytics_view","schedule_view","schedule_attendance","data_export",
    "production_view","production_create","production_edit","production_status",
    "pto_view","pto_create","pto_edit",
    "materials_view","materials_manage","inventory_view","inventory_manage",
    "procurement_view","procurement_create","procurement_edit","procurement_approve",
    "equipment_view","equipment_manage",
    "contractors_view","contractors_manage",
    "tenders_view","tenders_create","tenders_status",
    "finance_view","finance_manage","budgets_manage","payroll_view","payroll_generate","payroll_manage"
  ];
}

function accessPermissionIsImplemented_(key) {
  return accessImplementedPermissionKeys_().indexOf(String(key || "")) !== -1;
}

function accessPermissionPresets_() {
  var keys = accessPermissionKeys_();
  function blank() { var p = {}; keys.forEach(function(k) { p[k] = false; }); return p; }
  function grant(p, list) { list.forEach(function(k) { if (Object.prototype.hasOwnProperty.call(p,k)) p[k] = true; }); return p; }
  var all = blank(); keys.forEach(function(k) { all[k] = true; });
  var manager = grant(blank(), keys.filter(function(k) { return ["users_view","users_create","users_edit","users_disable","roles_manage"].indexOf(k) === -1; }));
  var foreman = grant(blank(), [
    "mobile_access","ai_use","candidates_view","candidates_contacts","candidates_history","meetings_view","meetings_result",
    "objects_view","employees_view","employees_create","schedule_view","schedule_create","schedule_edit","schedule_attendance",
    "production_view","production_create","production_edit","production_status",
    "pto_view","pto_create","pto_edit","materials_view","inventory_view","inventory_manage","procurement_view","procurement_create",
    "equipment_view","contractors_view"
  ]);
  var recruiter = grant(blank(), [
    "mobile_access","ai_use","candidates_view","candidates_contacts","candidates_create","candidates_edit","candidates_status","candidates_assign","candidates_history",
    "meetings_view","meetings_create","meetings_reschedule","meetings_cancel","meetings_result","objects_view","employees_view","employees_create","employees_convert","analytics_view","data_export"
  ]);
  var pto = grant(blank(), [
    "mobile_access","ai_use","objects_view","employees_view","analytics_view","schedule_view",
    "production_view","pto_view","pto_create","pto_edit","pto_export","materials_view","inventory_view",
    "procurement_view","equipment_view","contractors_view","tenders_view","tenders_create","tenders_edit","data_export"
  ]);
  // Рабочий видит производственный календарь по назначенным объектам.
  // Статус может менять только у своей задачи (проверка ниже на сервере).
  var worker = grant(blank(), ["mobile_access","production_view","production_status"]);
  var implemented = accessImplementedPermissionKeys_();
  [all, manager, recruiter, foreman, pto, worker].forEach(function(preset) {
    keys.forEach(function(key) { if (implemented.indexOf(key) === -1) preset[key] = false; });
  });
  return {admin:all,manager:manager,recruiter:recruiter,foreman:foreman,pto:pto,worker:worker};
}

function accessEnsurePermissionColumns_(sheet) {
  var headers = sheet.getLastColumn() ? sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0] : [];
  ["Разрешения","Режим прав"].forEach(function(name) {
    if (headers.indexOf(name) === -1) {
      var col = sheet.getLastColumn() + 1;
      sheet.getRange(1,col).setValue(name);
      headers[col-1] = name;
    }
  });
  return mobileUserColumnIndexesV2_(sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0]);
}

/** Preserve the old global access of existing managers exactly once. After migration, manager access is scoped like every other non-owner role. */
function accessMigrateLegacyManagerScopes_(sheet) {
  var props = PropertiesService.getScriptProperties();
  var marker = "STROY_RBAC_MANAGER_SCOPE_MIGRATED_V1";
  if (props.getProperty(marker) === "1" || !sheet || sheet.getLastRow() < 2) return;
  var headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0];
  var idx = mobileUserColumnIndexesV2_(headers);
  var rows = sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues();
  rows.forEach(function(row, i) {
    if (String(row[idx.role] || "").trim().toLowerCase() !== "manager") return;
    // Older manager accounts were global regardless of the Objects cell. Empty cells must retain that behavior.
    if (!String(row[idx.objects] || "").trim()) sheet.getRange(i + 2, idx.objects + 1).setValue("*");
  });
  props.setProperty(marker, "1");
}

function crmAdminHasGlobalObjectAccess_(context) {
  if (!context) return false;
  if (context.role === "admin" || context.legacyAdmin) return true;
  return (context.objects || []).some(function(name) { return String(name || "").trim() === "*"; });
}

/** null means unrestricted (owner or explicit *); [] means no assigned objects. */
function crmAdminObjectScopeFilter_(context) {
  if (crmAdminHasGlobalObjectAccess_(context)) return null;
  return (context && context.objects || []).slice();
}

function mobileObjectScopeFilter_(session) {
  if (session && session.role === "admin") return null;
  if ((session && session.objects || []).some(function(name) { return String(name || "").trim() === "*"; })) return null;
  return (session && session.objects || []).slice();
}

function accessPermissionsForUserRow_(row, idx, role) {
  var presets = accessPermissionPresets_();
  if (role === "admin") return presets.admin;
  var mode = idx && idx.permissionMode >= 0 ? String(row[idx.permissionMode] || "auto").toLowerCase() : "auto";
  var raw = idx && idx.permissions >= 0 ? String(row[idx.permissions] || "") : "";
  var permissions;
  if (mode !== "custom" || !raw) {
    permissions = Object.assign({}, presets[role] || presets.worker);
  } else {
    var stored = {};
    try { stored = JSON.parse(raw); } catch (e) { stored = {}; }
    permissions = {};
    var implemented = accessImplementedPermissionKeys_();
    accessPermissionKeys_().forEach(function(key) { permissions[key] = implemented.indexOf(key) !== -1 && stored[key] === true; });
  }
  // Finance operations and budgets are now scoped by assigned objects in the server.
  // Payroll/rates still return sensitive cross-object data and remain global-manager only.
  var payrollKeys = ["payroll_view","payroll_generate","payroll_manage"];
  var assignedObjects = idx && idx.objects >= 0 ? mobileParseObjectsV2_(row[idx.objects]) : [];
  var canUseGlobalPayroll = role === "manager" && assignedObjects.indexOf("*") !== -1;
  if (!canUseGlobalPayroll) payrollKeys.forEach(function(key) { permissions[key] = false; });
  return permissions;
}

var ACCESS_ACTION_PERMISSIONS_ = {
  // Recruitment and candidate history
  getCandidates:"candidates_view", getCandidateProfile:"candidates_view", createCandidate:"candidates_create",
  updateCandidateStatus:"candidates_status", addCandidateNote:"candidates_edit", getRecruitmentAnalytics:"analytics_view",
  // Meetings
  getCalendarMeetings:"meetings_view", rescheduleMeeting:"meetings_reschedule", cancelMeeting:"meetings_cancel",
  // Objects and people
  getObjects:"objects_view", getObjectsPageData:"objects_view", getObjectPageData:"objects_view", getObjectSectionData:"objects_view", getTimesheetPageData:"schedule_view", getGoogleSpreadsheetUrl:"objects_view", addObject:"objects_create", getObjectDetail:"objects_view", getObjectSummary:"objects_view", getObjectHistory:"objects_view",
  getEmployees:"employees_view", createEmployee:"employees_create", convertCandidateToEmployee:"employees_convert", updateEmployeeStatus:"employees_edit",
  assignCandidateObject:"candidates_assign", transferEmployee:"employees_transfer",
  // Access management
  listAccessUsers:"users_view", createAccessUser:"users_create", updateAccessUser:"users_edit",
  // Schedule and attendance
  getTimesheet:"schedule_view", getHoursSummary:"schedule_view", markTimesheet:"schedule_attendance",
  markAllPresent:"schedule_attendance", saveTimesheetBatch:"schedule_attendance", exportTimesheet:"data_export",
  // Object documents and PTO
  getObjectDocs:"pto_view", saveObjectDoc:"pto_create", getPtoCalculations:"pto_view",
  savePtoCalculation:["pto_create","pto_edit"], getWorkJournal:"pto_view", saveWorkJournal:["pto_create","pto_edit"],
  getPtoDocs:"pto_view", savePtoDoc:["pto_create","pto_edit"],
  getGeneralJournal:"pto_view", saveGeneralJournal:["pto_create","pto_edit"], saveJournalStaff:["pto_create","pto_edit"],
  saveJournalSpecial:["pto_create","pto_edit"], saveJournalControl:["pto_create","pto_edit"], saveJournalState:["pto_create","pto_edit"],
  getAosr:"pto_view", saveAosr:["pto_create","pto_edit"], getGeodesy:"pto_view", saveGeodesy:["pto_create","pto_edit"],
  // Production tasks
  getProductionTasks:"production_view", getTaskCalendarData:"production_view", sendDailyPlanToMax:"production_edit", getTaskPlanSendState:"production_view", setupTaskPlanAutomation:"production_edit", saveProductionTask:["production_create","production_edit"],
  moveTaskEmployee:"production_edit", updateProductionTaskStatus:"production_status", deleteProductionTask:"production_edit",
  // Tenders and counterparties
  getTenders:"tenders_view", searchTenders:"tenders_view", testEisConnectivity:"tenders_view", getTenderDetails:"tenders_view",
  saveTender:"tenders_create", updateTenderStatus:"tenders_status", getContractors:"contractors_view",
  saveContractor:"contractors_manage",
  // Materials, inventory, procurement and equipment
  getMaterials:"materials_view", saveMaterial:"materials_manage", getMaterialMovements:"inventory_view",
  saveMaterialMovement:"inventory_manage", getPurchaseRequests:"procurement_view",
  savePurchaseRequest:["procurement_create","procurement_edit"], updatePurchaseRequestStatus:"procurement_approve",
  getEquipment:"equipment_view", saveEquipment:"equipment_manage",
  // Finance and payroll
  getFinanceDashboard:"finance_view", saveFinanceOperation:"finance_manage", getBudgets:"finance_view",
  saveBudget:"budgets_manage", getPayRates:"payroll_view", savePayRate:"payroll_manage",
  generatePayroll:"payroll_generate", getPayroll:"payroll_view", markPayrollPaid:"payroll_manage",
  updatePayrollAdjustments:"payroll_manage", getPayrollTaxSettings:"payroll_view",
  savePayrollTaxSettings:"payroll_manage", recordPayrollAdvance:"payroll_manage",
  // System/AI
  getOperationalOverview:"analytics_view", getAiBriefing:"analytics_view", sendGroqChat:"ai_use",
  getMyWorkerObjects:"mobile_access"
};

function accessNormalizePermissions_(input, role) {
  if (role === "admin") return accessPermissionPresets_().admin;
  var source = input && typeof input === "object" ? input : {};
  var clean = {};
  var implemented = accessImplementedPermissionKeys_();
  accessPermissionKeys_().forEach(function(key) { clean[key] = implemented.indexOf(key) !== -1 && source[key] === true; });
  return clean;
}

function accessLoadUserRow_(login) {
  var ss = mobileSecuritySpreadsheetV2_();
  var sheet = ss.getSheetByName(MOBILE_USERS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return null;
  var idx = mobileUserColumnIndexesV2_(sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0]);
  var rows = sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues();
  var pos = rows.findIndex(function(row) { return String(row[idx.login] || "").trim().toLowerCase() === String(login || "").trim().toLowerCase(); });
  return pos < 0 ? null : {sheet:sheet,rowNumber:pos+2,row:rows[pos],idx:idx};
}

function crmListAccessUsers_(context) {
  try {
    var ss = mobileSecuritySpreadsheetV2_();
    var sheet = ss.getSheetByName(MOBILE_USERS_SHEET);
    if (!sheet) return { success: true, users: [], presets: accessPermissionPresets_(), labels: accessPermissionLabels_(), groups: accessPermissionGroups_(), implementedKeys: accessImplementedPermissionKeys_() };
    var idx = accessEnsurePermissionColumns_(sheet);
    accessMigrateLegacyManagerScopes_(sheet);
    var rows = sheet.getLastRow() > 1 ? sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues() : [];
    var presets = accessPermissionPresets_();
    var users = rows.map(function(row) {
      var role = String(row[idx.role] || "").trim().toLowerCase();
      return {
        login:String(row[idx.login] || ""), name:String(row[idx.name] || ""), role:role,
        active:mobileUserActiveV2_(row[idx.active]), objects:String(row[idx.objects] || ""),
        permissionMode:idx.permissionMode >= 0 ? String(row[idx.permissionMode] || "auto") : "auto",
        permissions:accessPermissionsForUserRow_(row,idx,role)
      };
    }).filter(function(user) { return !!user.login; });
    return { success:true, users:users, presets:presets, labels:accessPermissionLabels_(), groups:accessPermissionGroups_(), implementedKeys:accessImplementedPermissionKeys_() };
  } catch (error) {
    return { success:false, message:error && error.message ? error.message : String(error) };
  }
}

function crmCreateAccessUser_(data, context) {
  data = data || {};
  context = context || {};
  crmAdminRequirePermission_(context, "users_create");
  var login = String(data.login || "").trim().toLowerCase();
  var name = String(data.name || "").trim();
  var role = String(data.role || "").trim().toLowerCase();
  var password = String(data.password || "");
  var objects = data.objects;
  var mode = data.permissionMode === "custom" ? "custom" : "auto";
  if (!/^[a-z0-9._-]{3,40}$/.test(login)) throw new Error("Логин: 3–40 символов, латиница, цифры, . _ -");
  if (!name) throw new Error("Укажи ФИО.");
  if (ACCESS_ROLES.indexOf(role) === -1) throw new Error("Выбрана неизвестная роль.");
  if (!password || password.length < 8) throw new Error("Пароль не короче 8 символов.");
  if (["admin", "manager"].indexOf(role) !== -1 && context.role !== "admin" && !context.legacyAdmin) throw new Error("Назначать роли администратора и руководителя может только владелец системы.");
  // Creating an account always assigns a role; do not allow users_create alone to escalate privileges.
  if (context.role !== "admin" && !context.legacyAdmin) crmAdminRequirePermission_(context, "roles_manage");
  if (mode === "custom") crmAdminRequirePermission_(context, "roles_manage");
  var hashPack = mobileCreatePasswordHashSecureV2_(password);
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = mobileSecuritySpreadsheetV2_();
    var sheet = ss.getSheetByName(MOBILE_USERS_SHEET);
    if (!sheet) throw new Error("Сначала выполните настройку мобильной безопасности (лист пользователей).");
    var idx = accessEnsurePermissionColumns_(sheet);
    var rows = sheet.getLastRow() > 1 ? sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues() : [];
    if (rows.some(function(r) { return String(r[idx.login] || "").trim().toLowerCase() === login; })) throw new Error("Такой логин уже существует.");
    var permissionSet = mode === "custom" ? accessNormalizePermissions_(data.permissions,role) : accessPermissionPresets_()[role];
    var objectStr = mobileParseObjectsV2_(objects).join(",");
    if (role === "manager" && !objectStr) objectStr = "*";
    if (objectStr) crmAdminRequirePermission_(context, "objects_assign_users");
    var newRow = Array(sheet.getLastColumn()).fill("");
    newRow[idx.login]=login; newRow[idx.name]=name; newRow[idx.role]=role; newRow[idx.salt]=hashPack.salt;
    newRow[idx.hash]=hashPack.hash; newRow[idx.active]=true; newRow[idx.objects]=objectStr; newRow[idx.iterations]=hashPack.iterations;
    newRow[idx.permissions]=JSON.stringify(permissionSet); newRow[idx.permissionMode]=mode;
    sheet.appendRow(newRow);
    return {success:true,message:"Пользователь создан.",user:{login:login,name:name,role:role,objects:objectStr,permissionMode:mode,permissions:permissionSet}};
  } finally { if (lock.hasLock()) lock.releaseLock(); }
}

function crmUpdateAccessUser_(data, context) {
  data = data || {}; context = context || {};
  crmAdminRequirePermission_(context, "users_edit");
  var login = String(data.login || "").trim().toLowerCase();
  if (!login) throw new Error("Не указан логин пользователя.");
  if (login === String(context.login || "").toLowerCase() && (data.active === false || data.role && data.role !== context.role)) throw new Error("Нельзя отключить или изменить собственную роль в текущей сессии.");
  var record = accessLoadUserRow_(login);
  if (!record) throw new Error("Пользователь не найден.");
  var row = record.row, idx = accessEnsurePermissionColumns_(record.sheet);
  var currentRole = String(row[idx.role] || "").trim().toLowerCase();
  var nextRole = data.role ? String(data.role).trim().toLowerCase() : currentRole;
  var currentMode = idx.permissionMode >= 0 ? String(row[idx.permissionMode] || "auto").toLowerCase() : "auto";
  var mode = data.permissionMode == null ? currentMode : (data.permissionMode === "custom" ? "custom" : "auto");
  var hasPermissionChange = mode !== currentMode || (mode === "custom" && data.permissions && typeof data.permissions === "object");
  if (nextRole !== currentRole || hasPermissionChange) crmAdminRequirePermission_(context,"roles_manage");
  var currentActive = mobileUserActiveV2_(row[idx.active]);
  var activeChanged = Object.prototype.hasOwnProperty.call(data,"active") && !!data.active !== currentActive;
  if (activeChanged) crmAdminRequirePermission_(context,"users_disable");
  if (ACCESS_ROLES.indexOf(nextRole) === -1) throw new Error("Выбрана неизвестная роль.");
  if ((["admin", "manager"].indexOf(currentRole) !== -1 || ["admin", "manager"].indexOf(nextRole) !== -1) && context.role !== "admin" && !context.legacyAdmin) throw new Error("Изменять учётные записи администратора и руководителя может только владелец системы.");
  if (login === String(context.login || "").toLowerCase() && nextRole !== currentRole) throw new Error("Нельзя менять собственную роль.");
  var newName = data.name != null ? String(data.name).trim() : String(row[idx.name] || "");
  if (!newName) throw new Error("ФИО не может быть пустым.");
  var newObjects = data.objects != null ? mobileParseObjectsV2_(data.objects).join(",") : String(row[idx.objects] || "");
  var normalizeObjectSet = function(value) { return mobileParseObjectsV2_(value).map(function(item){return item.toLowerCase();}).sort().join("|"); };
  var objectsChanged = normalizeObjectSet(newObjects) !== normalizeObjectSet(row[idx.objects]);
  if (objectsChanged) crmAdminRequirePermission_(context, "objects_assign_users");
  var isSelf = login === String(context.login || "").toLowerCase();
  if (isSelf && (hasPermissionChange || nextRole !== currentRole || activeChanged || objectsChanged)) {
    throw new Error("Нельзя изменять собственные права, роль, активность или список объектов. Попроси владельца системы.");
  }
  var permissions = mode === "custom"
    ? (data.permissions && typeof data.permissions === "object" ? accessNormalizePermissions_(data.permissions, nextRole) : accessPermissionsForUserRow_(row, idx, currentRole))
    : accessPermissionPresets_()[nextRole];
  if (data.password) {
    var password = String(data.password);
    if (password.length < 8) throw new Error("Новый пароль должен быть не короче 8 символов.");
    var pack = mobileCreatePasswordHashSecureV2_(password);
    record.sheet.getRange(record.rowNumber,idx.salt+1).setValue(pack.salt);
    record.sheet.getRange(record.rowNumber,idx.hash+1).setValue(pack.hash);
    record.sheet.getRange(record.rowNumber,idx.iterations+1).setValue(pack.iterations);
  }
  record.sheet.getRange(record.rowNumber,idx.name+1).setValue(newName);
  record.sheet.getRange(record.rowNumber,idx.role+1).setValue(nextRole);
  record.sheet.getRange(record.rowNumber,idx.objects+1).setValue(newObjects);
  record.sheet.getRange(record.rowNumber,idx.active+1).setValue(data.active === false ? false : data.active === true ? true : mobileUserActiveV2_(row[idx.active]));
  record.sheet.getRange(record.rowNumber,idx.permissions+1).setValue(JSON.stringify(permissions));
  record.sheet.getRange(record.rowNumber,idx.permissionMode+1).setValue(mode);
  SpreadsheetApp.flush();
  return {success:true,message:"Настройки пользователя сохранены.",login:login,role:nextRole,permissionMode:mode,permissions:permissions,active:data.active === false ? false : data.active === true ? true : mobileUserActiveV2_(row[idx.active])};
}

var CRM_ROLE_KEY_PREFIX_ = "CRM_ROLE_";

function crmRoleSessionKey_(token) {
  return CRM_ROLE_KEY_PREFIX_ + crmAdminHash_(String(token || ""));
}

/**
 * Вход логином + паролем из листа «Мобильные пользователи».
 * Создаёт обычную CRM-сессию и сохраняет роль.
 */
function crmRoleLogin(login, password) {
  try {
    var cleanLogin = String(login || "").trim().toLowerCase();
    var cleanPassword = String(password || "");

    if (!cleanLogin || !cleanPassword) {
      return { success: false, message: "Введи логин и пароль." };
    }
    if (cleanLogin.length > 120 || cleanPassword.length > 256) {
      return { success: false, message: "Слишком длинные данные." };
    }

    var ss = mobileSecuritySpreadsheetV2_();
    var sheet = ss.getSheetByName(MOBILE_USERS_SHEET);
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: false, message: "Пользователи не настроены." };
    }
    accessEnsurePermissionColumns_(sheet);
    accessMigrateLegacyManagerScopes_(sheet);

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
    var idx = mobileUserColumnIndexesV2_(headers);
    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    var row = rows.find(function (r) {
      return String(r[idx.login] || "").trim().toLowerCase() === cleanLogin;
    });

    if (!row || !mobileUserActiveV2_(row[idx.active])) {
      Utilities.sleep(400);
      return { success: false, message: "Неверный логин или пароль." };
    }

    var role = String(row[idx.role] || "").trim().toLowerCase();
    if (["admin", "manager", "recruiter", "foreman", "pto", "worker"].indexOf(role) === -1) {
      return { success: false, message: "У пользователя не задана допустимая роль." };
    }

    var storedIterations = Number(row[idx.iterations] || 0);
    if (storedIterations !== MOBILE_PBKDF2_ITERATIONS_V2) {
      return { success: false, message: "Пароль нужно переустановить администратору." };
    }

    var salt = String(row[idx.salt] || "");
    var actual = mobilePbkdf2HexV2_(cleanPassword, salt, MOBILE_PBKDF2_ITERATIONS_V2);
    if (String(row[idx.hash] || "") !== actual) {
      Utilities.sleep(400);
      return { success: false, message: "Неверный логин или пароль." };
    }

    // Создаём обычную CRM-сессию (чтобы crmAdminRequire_ работал)
    var token = Utilities.getUuid() + Utilities.getUuid();
    var cache = CacheService.getScriptCache();
    // Сохраняем сессию на 30 дней и роль/объекты в постоянном хранилище.
    var name = String(row[idx.name] || cleanLogin);
    var assignedObjects = String(row[idx.objects] || "").trim();
    var rolePayload = role + "|" + cleanLogin + "|" + name + "|" + assignedObjects;
    crmAdminCreateSession_(token, rolePayload);

    return {
      success: true,
      token: token,
      role: role,
      login: cleanLogin,
      name: name,
      objects: assignedObjects,
      permissions: accessPermissionsForUserRow_(row, idx, role)
    };
  } catch (error) {
    return {
      success: false,
      message: error && error.message ? error.message : String(error)
    };
  }
}

/**
 * Получить роль текущей сессии.
 * Вызывать с клиента после успешного validate.
 */
function crmGetRole(token) {
  try {
    if (!crmAdminIsSessionValid_(token)) return { success:false, message:"Сессия истекла." };
    var context = crmAdminGetSessionContext_(token);
    return {
      success:true, role:context.role || "admin", login:context.login || "", name:context.name || "",
      objects:(context.objects || []).join(","), permissions:context.permissions || accessPermissionPresets_().admin
    };
  } catch (error) {
    return { success:false, message:error && error.message ? error.message : String(error) };
  }
}

/**
 * Смена статуса сотрудника (Работает / Уволен)
 */
function updateEmployeeStatus_(employeeId, newStatus) {
  var allowed = ["Работает", "Уволен"];
  if (allowed.indexOf(newStatus) === -1) throw new Error("Недопустимый статус.");
  if (!employeeId) throw new Error("Не указан ID сотрудника.");
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureEmployeesSheet_(ss);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error("Сотрудников нет.");
    var data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    var found = data.findIndex(function (r) { return String(r[0] || "").trim() === String(employeeId).trim(); });
    if (found === -1) throw new Error("Сотрудник не найден.");
    sheet.getRange(found + 2, 7).setValue(newStatus);
    spCacheRemove_("sp:objects-page:v1");
    return { success: true, employeeId: employeeId, status: newStatus };
  } finally { if (lock.hasLock()) lock.releaseLock(); }
}
/************************************************************
 * Объекты + Сотрудники + Табель
 * Вставить в Code.gs и добавить handlers в crmAdminCall:
 *   getObjectDetail: getObjectDetail_,
 *   getTimesheet: getTimesheet_,
 *   markTimesheet: markTimesheet_
 ************************************************************/

var TIMESHEET_SHEET = "Табель";

/**
 * Детали объекта: сотрудники на нём.
 */

/**
 * Список бригад (опционально по объекту).
 */

/**
 * Создать / обновить бригаду.
 * data: { id?, object, name, foreman, members }
 */

/**
 * Табель за дату (и опционально объект).
 */

/**
 * Отметить выход.
 * data: { employeeId, name, object, status, date? }
 * status: "Был" | "Не был"
 */
function setupAllSheets() {
  var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!spreadsheetId) {
    throw new Error("Не указан ID рабочей таблицы в свойствах скрипта.");
  }
  var ss = SpreadsheetApp.openById(spreadsheetId);

  // Сотрудники
  var employees = ss.getSheetByName("Сотрудники");
  if (!employees) {
    employees = ss.insertSheet("Сотрудники");
    employees.getRange(1, 1, 1, 12).setValues([[
      "ID сотрудника", "ID кандидата", "ФИО", "Телефон", "Специальность",
      "Объект", "Статус", "Дата приёма", "Комментарий", "Источник",
      "Дата создания", "Создал"
    ]]);
    employees.setFrozenRows(1);
    employees.getRange(1, 1, 1, 12).setFontWeight("bold");
  }

  // Табель
  var timesheet = ss.getSheetByName("Табель");
  if (!timesheet) {
    timesheet = ss.insertSheet("Табель");
    timesheet.getRange(1, 1, 1, 6).setValues([["Дата", "ID сотрудника", "ФИО", "Объект", "Статус", "Отметил"]]);
    timesheet.setFrozenRows(1);
    timesheet.getRange(1, 1, 1, 6).setFontWeight("bold");
  }

  Logger.log("Готово: Сотрудники, Табель.");
  return "OK";
}
/************************************************************
 * Объекты + Сотрудники + Табель
 * Вставить в Code.gs и добавить handlers в crmAdminCall:
 *   getObjectDetail: getObjectDetail_,
 *   getTimesheet: getTimesheet_,
 *   markTimesheet: markTimesheet_
 ************************************************************/

var TIMESHEET_SHEET = "Табель";

/**
 * Детали объекта: сотрудники на нём.
 */

/**
 * Список бригад (опционально по объекту).
 */

/**
 * Создать / обновить бригаду.
 * data: { id?, object, name, foreman, members }
 */

/**
 * Табель за дату (и опционально объект).
 */

/**
 * Отметить выход.
 * data: { employeeId, name, object, status, date? }
 * status: "Был" | "Не был"
 */


/**
 * Отметить всех активных сотрудников объекта за указанную дату (или сегодня).
 */
function markAllPresent_(data) {
  data=data||{};
  var objectName=String(data.object||"").trim();
  if(!objectName) throw new Error("Не указан объект.");
  var ssId=PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if(!ssId) throw new Error("Не указан ID рабочей таблицы.");
  var ss=SpreadsheetApp.openById(ssId), empSheet=ensureEmployeesSheet_(ss), last=empSheet.getLastRow();
  if(last<2) return {success:true,marked:0,message:"На объекте нет активных сотрудников."};
  var employees=empSheet.getRange(2,1,last-1,12).getValues().filter(function(r){return String(r[5]||"").trim()===objectName&&String(r[6]||"").trim()==="Работает";});
  var dateStr=String(data.date||Utilities.formatDate(new Date(),MOSCOW_TZ,"dd.MM.yyyy")).trim();
  var hours=data.hours==null||data.hours===""?8:Number(data.hours);
  if(!isFinite(hours)||hours<0||hours>15) throw new Error("Укажи от 0 до 15 часов.");
  var payloads=employees.map(function(r){return {employeeId:String(r[0]||""),name:String(r[2]||""),object:objectName,hours:hours,date:dateStr,markedBy:String(data.markedBy||"ПК")};});
  var result=markTimesheetBatch_(payloads);
  result.message=hours===0?"Отмечено «Не был / 0 часов»: "+result.marked:"Отмечено сотрудников: "+result.marked;
  return result;
}

/** Сохранение одной или нескольких отметок под общей блокировкой. */
function markTimesheetBatch_(items) {
  items = Array.isArray(items) ? items : [];
  if (!items.length) return { success: true, marked: 0, updated: 0, created: 0 };
  var clean = items.map(function(data) {
    data = data || {};
    var employeeId = String(data.employeeId || "").trim(), name = String(data.name || "").trim(), objectName = String(data.object || "").trim();
    var requireCurrentAssignment = data._requireCurrentAssignment === true;
    var requireActiveEmployee = data._requireActiveEmployee === true;
    var checkVersion = data._checkVersion === true;
    if (!employeeId || (!name && !requireCurrentAssignment) || !objectName) throw new Error("Не указаны сотрудник или объект.");
    var hours = Number(data.hours), status = String(data.status || "").trim();
    if (!isFinite(hours) || hours < 0 || hours > 15) {
      if (status === "Не был") hours = 0;
      else if (status === "Был") hours = 8;
      else throw new Error("Укажи часы от 0 до 15.");
    }
    var date = String(data.date || Utilities.formatDate(new Date(), MOSCOW_TZ, "dd.MM.yyyy")).trim();
    if (!/^\d{2}\.\d{2}\.\d{4}$/.test(date)) throw new Error("Некорректная дата табеля.");
    var p = date.split(".").map(Number), check = new Date(p[2], p[1] - 1, p[0]);
    if (check.getFullYear() !== p[2] || check.getMonth() !== p[1] - 1 || check.getDate() !== p[0]) throw new Error("Некорректная дата табеля.");
    return { date: date, employeeId: employeeId, name: name, object: objectName, status: hours === 0 ? "Не был" : (hours + " ч"), markedBy: String(data.markedBy || "ПК").trim(), requireCurrentAssignment: requireCurrentAssignment, requireActiveEmployee: requireActiveEmployee, checkVersion: checkVersion, baseStatus: String(data.baseStatus || "").trim() };
  });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!ssId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(ssId);
    var requiresEmployeeCheck = clean.some(function(x) { return x.requireCurrentAssignment || x.requireActiveEmployee; });
    if (requiresEmployeeCheck) {
      // Transfers and attendance writes share ScriptLock, so assignment is validated
      // atomically with the save. A concurrent transfer cannot race this check.
      var employeeSheet = ensureEmployeesSheet_(ss), employeeLast = employeeSheet.getLastRow();
      var employeeRows = employeeLast < 2 ? [] : employeeSheet.getRange(2, 1, employeeLast - 1, 7).getValues();
      var activeEmployees = {};
      employeeRows.forEach(function(r) {
        if (String(r[6] || "").trim() === "Работает") activeEmployees[String(r[0] || "").trim()] = { name: String(r[2] || "").trim(), object: String(r[5] || "").trim() };
      });
      clean.forEach(function(x) {
        if (!x.requireCurrentAssignment && !x.requireActiveEmployee) return;
        var employee = activeEmployees[x.employeeId];
        if (!employee) throw new Error("Сотрудник «" + (x.name || x.employeeId) + "» не найден или уже не работает. Обнови табель.");
        if (x.requireCurrentAssignment && employee.object !== x.object) throw new Error("Сотрудник «" + (x.name || x.employeeId) + "» не числится на выбранном объекте. Его можно добавить через назначение на задачу или доступный список сотрудников.");
        x.name = employee.name;
      });
    }
    var sheet = ensureTimesheetSheet_(ss), last = sheet.getLastRow();
    var rows = last < 2 ? [] : sheet.getRange(2, 1, last - 1, 5).getValues();
    var index = {};
    rows.forEach(function(r, i) {
      var d = r[0] instanceof Date ? Utilities.formatDate(r[0], MOSCOW_TZ, "dd.MM.yyyy") : String(r[0] || "").trim();
      index[d + "|" + String(r[1] || "").trim() + "|" + String(r[3] || "").trim().toLowerCase()] = i;
    });
    // Optimistic concurrency: reject stale edits instead of silently overwriting
    // another user's newer attendance mark for the same employee/date/object.
    clean.forEach(function(x) {
      if (!x.checkVersion) return;
      var key = x.date + "|" + x.employeeId + "|" + x.object.toLowerCase();
      var rowIndex = Object.prototype.hasOwnProperty.call(index, key) ? index[key] : -1;
      var exists = rowIndex >= 0 && rowIndex < rows.length;
      var currentStatus = exists ? String(rows[rowIndex][4] || "").trim() : "";
      if (exists !== !!x.baseStatus || (exists && currentStatus !== x.baseStatus)) {
        throw new Error("Табель уже изменил другой пользователь для сотрудника «" + (x.name || x.employeeId) + "». Обнови данные и внеси изменение заново.");
      }
    });
    var append = [], changedRows = {}, updated = 0, created = 0;
    clean.forEach(function(x) {
      var key = x.date + "|" + x.employeeId + "|" + x.object.toLowerCase();
      if (Object.prototype.hasOwnProperty.call(index, key)) {
        var rowIndex = index[key];
        changedRows[rowIndex] = x;
        updated++;
      } else {
        index[key] = rows.length + append.length;
        append.push([x.date, x.employeeId, x.name, x.object, x.status, x.markedBy]);
        created++;
      }
    });
    // Update only changed contiguous blocks, not all historical rows.
    var changedIndexes = Object.keys(changedRows).map(Number).sort(function(a, b) { return a - b; });
    var cursor = 0;
    while (cursor < changedIndexes.length) {
      var start = changedIndexes[cursor], block = [changedRows[start]], prev = start;
      cursor++;
      while (cursor < changedIndexes.length && changedIndexes[cursor] === prev + 1) {
        prev = changedIndexes[cursor]; block.push(changedRows[prev]); cursor++;
      }
      var values = block.map(function(r) { return [r.name, r.object, r.status, r.markedBy]; });
      sheet.getRange(start + 2, 3, values.length, 4).setValues(values);
    }
    if (append.length) sheet.getRange(sheet.getLastRow() + 1, 1, append.length, 6).setValues(append);
    var cacheDates = {};
    clean.forEach(function(x) { cacheDates[x.object + "|" + x.date] = { object: x.object, date: x.date }; });
    Object.keys(cacheDates).forEach(function(k) {
      var entry = cacheDates[k];
      spInvalidateTimesheetPageCache_(entry.object, entry.date);
      spCacheRemove_(spObjectDateCacheKey_("sp:object-section:v2:timesheet:", entry.object, entry.date));
    });
    spCacheRemove_("sp:timesheet:v1");
    return { success: true, marked: clean.length, updated: updated, created: created };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/************************************************************
 * Объекты + Сотрудники + Табель
 * Вставить в Code.gs и добавить handlers в crmAdminCall:
 *   getObjectDetail: getObjectDetail_,
 *   getTimesheet: getTimesheet_,
 *   markTimesheet: markTimesheet_
 ************************************************************/

var TIMESHEET_SHEET = "Табель";

function ensureTimesheetSheet_(ss) {
  var sheet = ss.getSheetByName(TIMESHEET_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(TIMESHEET_SHEET);
    sheet.getRange(1, 1, 1, 6).setValues([["Дата", "ID сотрудника", "ФИО", "Объект", "Статус", "Отметил"]]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Детали объекта: сотрудники на нём.
 */
/** Лениво загружает только выбранную вкладку карточки объекта. */
function getObjectSectionData_(objectName, section, dateStr, context) {
  var object = String(objectName || "").trim();
  var tab = String(section || "").trim().toLowerCase();
  if (!object) throw new Error("Не указан объект.");
  var permissions = context && context.permissions || {};
  var required = { employees: "employees_view", timesheet: "schedule_view", docs: "pto_view" };
  if (!required[tab]) throw new Error("Неизвестная вкладка объекта.");
  if (permissions[required[tab]] !== true) throw new Error("У вашей роли нет доступа к этому разделу.");
  if (tab === "timesheet" && permissions.employees_view !== true) throw new Error("Для просмотра табеля требуется право просмотра сотрудников.");
  var date = String(dateStr || Utilities.formatDate(new Date(), MOSCOW_TZ, "dd.MM.yyyy")).trim();
  if (tab === "timesheet" && !/^\d{2}\.\d{2}\.\d{4}$/.test(date)) throw new Error("Некорректная дата табеля.");
  var cachePrefix = "sp:object-section:v2:" + tab + ":";
  if (tab === "employees") cachePrefix += permissions.employees_personal === true ? "personal:" : "basic:";
  var cacheKey = spObjectDateCacheKey_(cachePrefix, object, tab === "timesheet" ? date : "");
  var cached = spCacheGetJson_(cacheKey);
  if (cached) return cached;

  var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!ssId) throw new Error("Не указан ID рабочей таблицы.");
  var result = { success: true, object: object, section: tab };
  if (tab === "timesheet") {
    // The compact object overview needs only marks for one object/date.
    // Keep this view lightweight: load only data required for the selected tab.
    var timeSheet = ensureTimesheetSheet_(SpreadsheetApp.openById(ssId));
    var timeLast = timeSheet.getLastRow();
    var markRows = timeLast < 2 ? [] : timeSheet.getRange(2, 1, timeLast - 1, 5).getValues();
    result.date = date;
    result.marks = markRows.filter(function(r) {
      var d = r[0] instanceof Date ? Utilities.formatDate(r[0], MOSCOW_TZ, "dd.MM.yyyy") : String(r[0] || "").trim();
      return d === date && String(r[3] || "").trim() === object;
    }).map(function(r) {
      return { date: date, employeeId: String(r[1] || ""), name: String(r[2] || ""), object: object, status: String(r[4] || "") };
    });
    result.summary = { marked: result.marks.length, hours: result.marks.reduce(function(sum, m) { var x = String(m.status || "").match(/(\d+(?:[.,]\d+)?)/); return sum + (x ? Number(String(x[1]).replace(",", ".")) : 0); }, 0) };
    spCachePutJson_(cacheKey, result, 10);
    return result;
  }
  var ss = SpreadsheetApp.openById(ssId);

  if (tab === "employees") {
    var emp = ensureEmployeesSheet_(ss), empLast = emp.getLastRow();
    var rows = empLast < 2 ? [] : emp.getRange(2, 1, empLast - 1, 7).getValues();
    result.employees = rows.filter(function(r) {
      return String(r[5] || "").trim() === object && String(r[6] || "").trim() === "Работает";
    }).map(function(r) {
      var item = { employeeId: String(r[0] || ""), name: String(r[2] || ""), specialty: String(r[4] || ""), object: String(r[5] || ""), status: String(r[6] || "") };
      if (permissions.employees_personal === true) item.phone = String(r[3] || "");
      return item;
    });
    result.count = result.employees.length;
    spCachePutJson_(cacheKey, result, 15);
  } else if (tab === "docs") {
    var doc = ensureDocsSheet_(ss), dLast = doc.getLastRow();
    var dRows = dLast < 2 ? [] : doc.getRange(2, 1, dLast - 1, 5).getValues();
    result.docs = dRows.filter(function(r) { return String(r[1] || "").trim() === object; }).map(function(r) {
      return { id: String(r[0] || ""), name: String(r[2] || ""), link: String(r[3] || ""), date: r[4] ? Utilities.formatDate(new Date(r[4]), MOSCOW_TZ, "dd.MM.yyyy") : "" };
    });
    result.count = result.docs.length;
    spCachePutJson_(cacheKey, result, 30);
  }
  return result;
}

/** Пакетная загрузка карточки объекта: один RPC и одно открытие книги. */
function getObjectPageData_(objectName, dateStr, context) {
  var targetObject=String(objectName||"").trim();
  if(!targetObject) throw new Error("Не указан объект.");
  var ssId=PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if(!ssId) throw new Error("Не указан ID рабочей таблицы.");
  var ss=SpreadsheetApp.openById(ssId);
  var permissions=context&&context.permissions||{};
  var canSeeSchedule=permissions.schedule_view===true;
  var empSheet=ensureEmployeesSheet_(ss), tsSheet=canSeeSchedule?ensureTimesheetSheet_(ss):null, docsSheet=permissions.pto_view===true?ensureDocsSheet_(ss):null;
  var employeeRows=empSheet.getLastRow()<2?[]:empSheet.getRange(2,1,empSheet.getLastRow()-1,12).getValues();
  var timesheetRows=!tsSheet||tsSheet.getLastRow()<2?[]:tsSheet.getRange(2,1,tsSheet.getLastRow()-1,6).getValues();
  var docRows=!docsSheet||docsSheet.getLastRow()<2?[]:docsSheet.getRange(2,1,docsSheet.getLastRow()-1,5).getValues();
  var today=String(dateStr||Utilities.formatDate(new Date(),MOSCOW_TZ,"dd.MM.yyyy"));
  var employeeById={}, employees=[];
  employeeRows.forEach(function(r){
    var id=String(r[0]||"").trim(); if(id) employeeById[id]=r;
    if(String(r[5]||"").trim()!==targetObject||String(r[6]||"").trim()!=="Работает") return;
    if(permissions.employees_view!==true) return;
    var item={employeeId:String(r[0]||""),name:String(r[2]||""),specialty:String(r[4]||""),status:String(r[6]||"Работает"),historical:false};
    if(permissions.employees_personal===true) item.phone=String(r[3]||"");
    employees.push(item);
  });
  var marks=[]; var seen={};
  employees.forEach(function(e){seen[e.employeeId]=true;});
  timesheetRows.forEach(function(r){
    var d=r[0] instanceof Date?Utilities.formatDate(r[0],MOSCOW_TZ,"dd.MM.yyyy"):String(r[0]||"").trim();
    var obj=String(r[3]||"").trim();
    if(d!==today||obj!==targetObject) return;
    var id=String(r[1]||"").trim();
    marks.push({date:today,employeeId:id,name:String(r[2]||""),object:obj,status:String(r[4]||""),markedBy:String(r[5]||"")});
    if(id&&!seen[id]&&permissions.employees_view===true){
      var old=employeeById[id]||[];
      var historic={employeeId:id,name:String(r[2]||(old[2])||""),specialty:String(old[4]||""),status:String(old[6]||"Историческая запись"),historical:true};
      if(permissions.employees_personal===true) historic.phone=String(old[3]||"");
      employees.push(historic);seen[id]=true;
    }
  });
  var docs=permissions.pto_view===true?docRows.filter(function(r){return String(r[1]||"").trim()===targetObject;}).map(function(r){return {id:String(r[0]||""),object:String(r[1]||""),name:String(r[2]||""),link:String(r[3]||""),date:r[4]?Utilities.formatDate(new Date(r[4]),MOSCOW_TZ,"dd.MM.yyyy"):""};}):[];
  var hoursToday=0,markedToday=0;
  marks.forEach(function(m){var x=String(m.status||"").match(/(\d+(?:[.,]\d+)?)/);markedToday++;if(x)hoursToday+=Number(String(x[1]).replace(",","."));});
  if(permissions.employees_view!==true) marks=[];
  var employeeCount=employeeRows.filter(function(r){return String(r[5]||"").trim()===targetObject&&String(r[6]||"").trim()==="Работает";}).length;
  return {success:true,object:targetObject,date:today,summary:{employees:employeeCount,hoursToday:hoursToday,markedToday:markedToday},employees:employees,marks:marks,docs:docs};
}

/** Один RPC для ежедневного табеля: сотрудники, плановые назначения и фактические отметки. */
/** Один RPC для ежедневного табеля. Короткий серверный кэш сокращает повторные открытия листов. */
function getTimesheetPageData_(objectName, dateStr, context) {
  var targetObject = String(objectName || "").trim();
  if (!targetObject) throw new Error("Выбери строительный объект.");
  var permissions = context && context.permissions || {};
  if (permissions.employees_view !== true) return { success: true, object: targetObject, date: String(dateStr || ""), employees: [], availableEmployees: [], marks: [], planByEmployee: {}, restricted: true, message: "Для просмотра списка в табеле требуется право «Просмотр сотрудников»." };
  var date = String(dateStr || Utilities.formatDate(new Date(), MOSCOW_TZ, "dd.MM.yyyy")).trim();
  if (!/^\d{2}\.\d{2}\.\d{4}$/.test(date)) throw new Error("Некорректная дата табеля.");
  // No response cache here: task assignments can change during the day and must be reflected immediately.
  var ssId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!ssId) throw new Error("Не указан ID рабочей таблицы.");
  var ss = SpreadsheetApp.openById(ssId);
  var empSheet = ensureEmployeesSheet_(ss), tsSheet = ensureTimesheetSheet_(ss);
  var employeeRows = empSheet.getLastRow() < 2 ? [] : empSheet.getRange(2, 1, empSheet.getLastRow() - 1, 12).getValues();
  var markRows = tsSheet.getLastRow() < 2 ? [] : tsSheet.getRange(2, 1, tsSheet.getLastRow() - 1, 6).getValues();
  var dp = date.split(".").map(Number), dateIso = dp[2] + "-" + String(dp[1]).padStart(2,"0") + "-" + String(dp[0]).padStart(2,"0");
  var employeeById = {}, employeesById = {}, employees = [], availableEmployees = [], planByEmployee = {};
  employeeRows.forEach(function(r) {
    var id = String(r[0] || "").trim(), object = String(r[5] || "").trim(), status = String(r[6] || "Работает").trim();
    if (!id) return;
    employeeById[id] = r;
    if (status !== "Работает") return;
    var employee = { employeeId:id, name:String(r[2] || ""), specialty:String(r[4] || ""), object:object, status:status, historical:false };
    if (object === targetObject || crmAdminHasObjectAccess_(context, object)) availableEmployees.push(employee);
    if (object === targetObject) { employeesById[id] = employee; }
  });

  // Плановые назначения подставляются в табель, но не создают отметку о явке или часы.
  var taskRows = spOpsRead_("tasks").items;
  taskRows.forEach(function(task) {
    if (String(task["Объект"] || "").trim() !== targetObject) return;
    if (["Отменена","Отменено"].indexOf(String(task["Статус"] || "")) !== -1) return;
    var start = String(task["План начало"] || "").slice(0,10), end = String(task["План окончание"] || start).slice(0,10);
    if (!start || start > dateIso || (end && end < dateIso)) return;
    var part = String(task["Период дня"] || "all_day"), period = part === "first_half" ? "первая половина дня" : part === "second_half" ? "вторая половина дня" : part === "custom" ? String(task["Время с"] || "") + (task["Время до"] ? "–" + task["Время до"] : "") : "весь день";
    spOpsTaskParseMembers_(task["Назначения JSON"] || "[]").forEach(function(member) {
      var id = String(member.employeeId || "").trim();
      if (!id) return;
      if (!planByEmployee[id]) planByEmployee[id] = [];
      planByEmployee[id].push({ taskId:String(task.ID || ""), description:String(task["Описание"] || "Задача"), period:period, role:String(member.role || "") });
      if (!employeesById[id]) {
        var r = employeeById[id] || [];
        employeesById[id] = { employeeId:id, name:String(r[2] || member.name || ""), specialty:String(r[4] || ""), object:String(r[5] || ""), status:String(r[6] || "Работает"), historical:false, plannedOnObject:true };
      }
    });
  });
  employees = Object.keys(employeesById).map(function(id){ return employeesById[id]; });

  var marks = [], seen = {};
  employees.forEach(function(e) { if (e.employeeId) seen[e.employeeId] = true; });
  markRows.forEach(function(r) {
    var d = r[0] instanceof Date ? Utilities.formatDate(r[0], MOSCOW_TZ, "dd.MM.yyyy") : String(r[0] || "").trim();
    var obj = String(r[3] || "").trim();
    if (d !== date || obj !== targetObject) return;
    var id = String(r[1] || "").trim();
    marks.push({ date:date, employeeId:id, name:String(r[2] || ""), object:obj, status:String(r[4] || ""), markedBy:String(r[5] || "") });
    if (id && !seen[id]) {
      var old = employeeById[id] || [];
      employees.push({ employeeId:id, name:String(r[2] || old[2] || ""), specialty:String(old[4] || ""), object:String(old[5] || ""), status:String(old[6] || "Историческая запись"), historical:true });
      seen[id] = true;
    }
  });
  employees.sort(function(a,b){ return String(a.name || "").localeCompare(String(b.name || ""),"ru"); });
  availableEmployees.sort(function(a,b){ return String(a.name || "").localeCompare(String(b.name || ""),"ru"); });
  var result = { success:true, object:targetObject, date:date, employees:employees, availableEmployees:availableEmployees, marks:marks, planByEmployee:planByEmployee };
  return result;
}

function getObjectDetail_(objectName, dateStr) {
  try {
    var targetObject = String(objectName || "").trim();
    if (!targetObject) throw new Error("Не указан объект.");
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var empSheet = ensureEmployeesSheet_(ss);
    var employeeById = {};
    var employees = [];
    var last = empSheet.getLastRow();
    if (last >= 2) {
      var data = empSheet.getRange(2, 1, last - 1, 12).getValues();
      data.forEach(function(r) {
        employeeById[String(r[0] || "").trim()] = r;
        if (String(r[5] || "").trim() === targetObject && String(r[6] || "") === "Работает") {
          employees.push({employeeId:String(r[0] || ""),name:String(r[2] || ""),phone:String(r[3] || ""),specialty:String(r[4] || ""),status:String(r[6] || "Работает"),historical:false});
        }
      });
    }

    // When viewing a past date, also include workers who have a saved mark on this
    // object but have since been transferred or dismissed. Their historical hours
    // stay visible and editable for that object/date.
    if (dateStr) {
      var timesheet = ensureTimesheetSheet_(ss);
      if (timesheet.getLastRow() >= 2) {
        var targetDate = String(dateStr || "").trim();
        var marks = timesheet.getRange(2, 1, timesheet.getLastRow() - 1, 6).getValues();
        var seen = {};
        employees.forEach(function(e) { seen[e.employeeId] = true; });
        marks.forEach(function(mark) {
          var markDate = mark[0] instanceof Date ? Utilities.formatDate(mark[0], MOSCOW_TZ, "dd.MM.yyyy") : String(mark[0] || "").trim();
          var id = String(mark[1] || "").trim();
          if (markDate !== targetDate || String(mark[3] || "").trim() !== targetObject || !id || seen[id]) return;
          var r = employeeById[id];
          employees.push({
            employeeId:id,
            name:String(mark[2] || (r && r[2]) || ""),
            phone:r ? String(r[3] || "") : "",
            specialty:r ? String(r[4] || "") : "",
            status:r ? String(r[6] || "Переведён") : "Историческая запись",
            historical:true
          });
          seen[id] = true;
        });
      }
    }
    return { success: true, object: targetObject, date: String(dateStr || ""), employees: employees, count: employees.length };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/**
 * Табель за дату (и опционально объект).
 */
function getTimesheet_(dateStr, objectName) {
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureTimesheetSheet_(ss);
    var last = sheet.getLastRow();
    var marks = [];
    var targetDate = dateStr || Utilities.formatDate(new Date(), "Europe/Moscow", "dd.MM.yyyy");
    if (last >= 2) {
      var data = sheet.getRange(2, 1, last - 1, 6).getValues();
      marks = data.filter(function(r) {
        var d = r[0] instanceof Date ? Utilities.formatDate(r[0], "Europe/Moscow", "dd.MM.yyyy") : String(r[0] || "");
        var okDate = d === targetDate;
        var okObj = !objectName || String(r[3] || "").trim() === String(objectName).trim();
        return okDate && okObj;
      }).map(function(r) {
        return {
          date: targetDate,
          employeeId: String(r[1] || ""),
          name: String(r[2] || ""),
          object: String(r[3] || ""),
          status: String(r[4] || ""),
          markedBy: String(r[5] || "")
        };
      });
    }
    return { success: true, date: targetDate, marks: marks };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/**
 * Отметить выход.
 * data: { employeeId, name, object, status, date? }
 * status: "Был" | "Не был"
 */
/** Проверенная пакетная запись из интерфейса табеля: одна дата и один объект на пакет. */
function saveTimesheetBatch_(items, context) {
  items = Array.isArray(items) ? items : [];
  if (!items.length) return { success: true, marked: 0, updated: 0, created: 0 };
  if (items.length > 250) throw new Error("За один раз можно сохранить не более 250 отметок.");
  var objectName = String(items[0] && items[0].object || "").trim();
  var date = String(items[0] && items[0].date || "").trim();
  if (!objectName || !date) throw new Error("Не указан объект или дата.");
  var seen = {};
  var payload = items.map(function(item) {
    item = item || {};
    if (String(item.object || "").trim() !== objectName || String(item.date || "").trim() !== date) throw new Error("Один пакет может содержать только один объект и одну дату.");
    var id = String(item.employeeId || "").trim();
    if (!id || seen[id]) throw new Error("В пакете найден пустой или повторяющийся ID сотрудника.");
    seen[id] = true;
    var hours = Number(item.hours);
    if (!isFinite(hours) || hours < 0 || hours > 15) throw new Error("Часы должны быть от 0 до 15.");
    return { employeeId: id, name: String(item.name || ""), object: objectName, date: date, hours: hours, markedBy: String(item.markedBy || "ПК"), baseStatus: String(item.baseStatus || ""), _requireActiveEmployee: true, _checkVersion: true };
  });
  if (context && !crmAdminHasGlobalObjectAccess_(context)) {
    var taskRows = spOpsRead_("tasks").items;
    var employeeResult = getEmployees_();
    var employeeDirectory = employeeResult && employeeResult.employees ? employeeResult.employees : [];
    payload.forEach(function(item) {
      var employee = employeeDirectory.find(function(e){return String(e.employeeId||"")===item.employeeId;}) || null;
      if (!employee) throw new Error("Сотрудник не найден в справочнике: " + item.employeeId);
      if (!crmAdminHasObjectAccess_(context, employee.object)) {
        var assignedHere = taskRows.some(function(task){
          if (String(task["Объект"]||"").trim() !== objectName) return false;
          var start=String(task["План начало"]||"").slice(0,10),end=String(task["План окончание"]||start).slice(0,10);
          var p=date.split(".").map(Number),iso=p[2]+"-"+String(p[1]).padStart(2,"0")+"-"+String(p[0]).padStart(2,"0");
          return start && start<=iso && (!end||end>=iso) && spOpsTaskParseMembers_(task["Назначения JSON"]||"[]").some(function(m){return String(m.employeeId||"")===item.employeeId;});
        });
        if (!assignedHere) throw new Error("Нет доступа к карточке сотрудника «"+employee.name+"». Добавить его в этот объект можно после назначения на задачу.");
      }
    });
  }
  var result = markTimesheetBatch_(payload);
  result.message = "Сохранено отметок: " + Number(result.marked || 0);
  return result;
}

function markTimesheet_(data) {
  var result=markTimesheetBatch_([data||{}]);
  result.message=result.updated?"Отметка обновлена":"Отметка сохранена";
  return result;
}

/************************************************************
 * Часы за период + Документы + Тендеры
 * Добавить в crmAdminCall:
 *   getHoursSummary: getHoursSummary_,
 *   getObjectDocs: getObjectDocs_,
 *   saveObjectDoc: saveObjectDoc_,
 *   getTenders: getTenders_,
 *   saveTender: saveTender_
 ************************************************************/

var DOCS_SHEET = "Документы";
var TENDERS_SHEET = "Тендеры";
var TENDER_STATUSES_ = ["Новый", "Изучение", "Расчёт", "Подготовка заявки", "Подана", "Выигран", "Проигран", "Отказ"];
var GENTENDER_API_BASE_ = "https://gentender.ru";
var GENTENDER_MCP_URL_ = "https://gentender.ru/mcp";
var EIS_RSS_BASE_ = "https://zakupki.gov.ru/epz/order/extendedsearch/rss.html";
var EIS_SEARCH_BASE_ = "https://zakupki.gov.ru/epz/order/extendedsearch/results.html";
var TENDER_HTTP_TIMEOUT_SECONDS_ = 10; // hard cap per external HTTP request
var MAT_TENDER_URL_ = "https://mat-labs.ru/mat-tender";
var TENDER_HEADERS_ = [
  "ID", "Название", "Объект", "Статус", "Дедлайн", "Сумма", "Комментарий",
  "РегНомер", "ФЗ", "Заказчик", "Ссылка", "Дата публикации", "Регион",
  "ОКПД2", "Способ закупки", "Площадка", "Статус ЕИС", "Источники", "Ссылка GenTender",
  "Ссылка ЕИС", "Дата обновления", "Оценка", "Рекомендация", "Причины оценки", "Флаги риска"
];

function ensureDocsSheet_(ss) {
  var sheet = ss.getSheetByName(DOCS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(DOCS_SHEET);
    sheet.getRange(1, 1, 1, 5).setValues([["ID", "Объект", "Название", "Ссылка", "Дата"]]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}
function ensureTendersSheet_(ss) {
  var sheet = ss.getSheetByName(TENDERS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(TENDERS_SHEET);
    sheet.getRange(1, 1, 1, TENDER_HEADERS_.length).setValues([TENDER_HEADERS_]);
    sheet.setFrozenRows(1);
    return sheet;
  }

  // Backward-compatible migration: preserve the old A:G layout and append new fields.
  var lastColumn = Math.max(sheet.getLastColumn(), 7);
  var currentHeaders = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  var known = {};
  currentHeaders.forEach(function(value) { known[String(value || "").trim()] = true; });

  TENDER_HEADERS_.slice(7).forEach(function(header) {
    if (known[header]) return;
    var nextColumn = sheet.getLastColumn() + 1;
    sheet.getRange(1, nextColumn).setValue(header);
    known[header] = true;
  });
  if (sheet.getFrozenRows() < 1) sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Сводка часов по сотрудникам за период.
 * period: "week" | "2weeks" | "15days" | "month"
 */
function getHoursSummary_(period, allowedObjects) {
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureTimesheetSheet_(ss);
    var last = sheet.getLastRow();
    if (last < 2) return { success: true, period: period, rows: [] };

    var now = new Date();
    var start = new Date(now.getTime());
    if (period === "week") start.setDate(start.getDate() - 6);
    else if (period === "2weeks") start.setDate(start.getDate() - 13);
    else if (period === "15days") start.setDate(start.getDate() - 14);
    else start.setDate(1); // month
    start.setHours(0, 0, 0, 0);

    var data = sheet.getRange(2, 1, last - 1, 6).getValues();
    var totals = {};

    var allowedKeys = Array.isArray(allowedObjects) ? allowedObjects.map(function(value) { return String(value || "").trim().toLowerCase(); }) : null;
    if (allowedKeys && allowedKeys.indexOf("*") !== -1) allowedKeys = null;
    data.forEach(function(r) {
      var d;
      if (r[0] instanceof Date) {
        d = new Date(r[0].getFullYear(), r[0].getMonth(), r[0].getDate());
      } else {
        var dateText = String(r[0] || "").trim();
        var ruDate = dateText.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
        if (ruDate) d = new Date(Number(ruDate[3]), Number(ruDate[2])-1, Number(ruDate[1]));
        else d = new Date(dateText);
      }
      if (!d || isNaN(d.getTime()) || d < start) return;
      var objectName = String(r[3] || "").trim();
      if (allowedKeys && allowedKeys.indexOf(objectName.toLowerCase()) === -1) return;
      var employeeId = String(r[1] || "").trim();
      var name = String(r[2] || "").trim();
      var status = String(r[4] || "");
      var hours = 0;
      var m = status.match(/(\d+(?:[.,]\d+)?)/);
      if (m) hours = Number(String(m[1]).replace(",", "."));
      else if (status.trim() === "Был") hours = 8; // legacy attendance rows
      if (!name) return;
      var key = (employeeId || name) + "::" + objectName;
      if (!totals[key]) totals[key] = { employeeId: employeeId, name: name, object: objectName, hours: 0, days: 0 };
      totals[key].hours += hours;
      if (hours > 0) totals[key].days++;
    });

    var rows = Object.keys(totals).map(function(k) { return totals[k]; })
      .sort(function(a, b) { return a.object.localeCompare(b.object, "ru") || b.hours - a.hours || a.name.localeCompare(b.name, "ru"); });

    return { success: true, period: period || "month", rows: rows };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

function getObjectDocs_(objectName) {
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureDocsSheet_(ss);
    var last = sheet.getLastRow();
    var docs = [];
    if (last >= 2) {
      var data = sheet.getRange(2, 1, last - 1, 5).getValues();
      docs = data.filter(function(r) {
        return !objectName || String(r[1] || "").trim() === String(objectName).trim();
      }).map(function(r) {
        return {
          id: String(r[0] || ""),
          object: String(r[1] || ""),
          name: String(r[2] || ""),
          link: String(r[3] || ""),
          date: r[4] ? Utilities.formatDate(new Date(r[4]), "Europe/Moscow", "dd.MM.yyyy") : ""
        };
      });
    }
    return { success: true, docs: docs };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

function saveObjectDoc_(data) {
  data = data || {};
  var objectName = String(data.object || "").trim();
  var name = String(data.name || "").trim();
  var link = String(data.link || "").trim();
  if (!objectName || !name) throw new Error("Укажи объект и название.");

  var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var sheet = ensureDocsSheet_(ss);
  var id = "DOC-" + Date.now();
  sheet.appendRow([id, objectName, name, link, new Date()]);
  return { success: true, id: id };
}



function tenderHeaderIndexes_(sheet) {
  var lastColumn = Math.max(sheet.getLastColumn(), TENDER_HEADERS_.length);
  var headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  var indexes = {};
  headers.forEach(function(header, index) {
    var key = String(header || "").trim();
    if (key) indexes[key] = index;
  });
  return indexes;
}

function tenderSafeText_(value, maxLength) {
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number") {
    var text = String(value).trim();
    return maxLength && text.length > maxLength ? text.substring(0, maxLength) : text;
  }
  if (Array.isArray(value)) return tenderSafeText_(value[0], maxLength);
  if (typeof value === "object") {
    var keys = ["value", "name", "title", "text", "number", "regNumber", "Значение", "Название", "Наименование", "Номер"];
    for (var i = 0; i < keys.length; i++) {
      if (value[keys[i]] != null) return tenderSafeText_(value[keys[i]], maxLength);
    }
  }
  return "";
}

function tenderValidIsoDate_(value) {
  var text = String(value || "").trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) return "";
  var date = new Date(text + "T00:00:00Z");
  if (isNaN(date.getTime()) || date.toISOString().substring(0, 10) !== text) return "";
  return text;
}

function tenderRegionName_(code) {
  var names = {
    "77":"Москва", "50":"Московская область", "78":"Санкт-Петербург",
    "47":"Ленинградская область", "23":"Краснодарский край", "16":"Республика Татарстан",
    "89":"Ямало-Ненецкий автономный округ", "61":"Ростовская область", "36":"Воронежская область"
  };
  return names[String(code || "")] || String(code || "");
}

function tenderDateText_(value) {
  if (value == null || value === "") return "";
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, MOSCOW_TZ, "yyyy-MM-dd");
  var text = String(value).trim();
  var m = text.match(/^(\d{2})\.(\d{2})\.(\d{4})/);
  if (m) return m[3] + "-" + m[2] + "-" + m[1];
  m = text.match(/(\d{4}-\d{2}-\d{2})/);
  if (m) return m[1];
  var parsed = new Date(text);
  if (!isNaN(parsed.getTime())) return Utilities.formatDate(parsed, MOSCOW_TZ, "yyyy-MM-dd");
  return text.substring(0, 30);
}

function tenderMoneyNumber_(value) {
  if (value == null || value === "") return null;
  if (typeof value === "number" && isFinite(value)) return value;
  if (typeof value === "object") {
    var nested = value.amount != null ? value.amount : (value.value != null ? value.value : (value.sum != null ? value.sum : value.Сумма));
    return tenderMoneyNumber_(nested);
  }
  // Currency suffixes such as "руб." contain a dot. Remove all non-numeric
  // symbols first, then decide which separator is the decimal delimiter.
  var text = String(value).replace(/\u00a0/g, " ").replace(/\s+/g, "").replace(/[^0-9,.-]/g, "");
  // A trailing dot often comes from the Russian abbreviation "руб." rather than
  // from a decimal number (e.g. "12 500 000,00 руб.").
  text = text.replace(/[.,]+$/, "");
  if (!text || !/^-?[0-9.,]+$/.test(text)) return null;
  var negative = text.charAt(0) === "-";
  text = text.replace(/-/g, "");
  var comma = text.lastIndexOf(","), dot = text.lastIndexOf(".");
  var decimalAt = -1;
  if (comma !== -1 && dot !== -1) {
    // The last punctuation mark is decimal only when followed by 1–2 digits.
    var lastAt = Math.max(comma, dot);
    var tail = text.length - lastAt - 1;
    if (tail >= 1 && tail <= 2) decimalAt = lastAt;
  } else if (comma !== -1 || dot !== -1) {
    var onlyAt = Math.max(comma, dot);
    var onlyTail = text.length - onlyAt - 1;
    if (onlyTail >= 1 && onlyTail <= 2) decimalAt = onlyAt;
  }
  var integerPart = decimalAt >= 0 ? text.substring(0, decimalAt) : text;
  var fractionPart = decimalAt >= 0 ? text.substring(decimalAt + 1) : "";
  integerPart = integerPart.replace(/[.,]/g, "");
  var normalized = integerPart + (decimalAt >= 0 ? "." + fractionPart : "");
  var number = Number((negative ? "-" : "") + normalized);
  return isFinite(number) ? number : null;
}

function tenderFormatAmount_(value) {
  var amount = tenderMoneyNumber_(value);
  return amount == null ? tenderSafeText_(value, 50) : String(amount);
}

function tenderMakeEisLink_(regNumber) {
  var number = String(regNumber || "").trim();
  if (!number) return EIS_SEARCH_BASE_;
  return "https://zakupki.gov.ru/epz/order/notice/view/common-info.html?regNumber=" + encodeURIComponent(number);
}

function tenderNormalizeGenTender_(row) {
  if (!row || typeof row !== "object") return null;
  var regNumber = tenderSafeText_(row.regNumber || row.reg_number || row.purchaseNumber || row.purchase_number || row.eisNumber || row.eis_number || row.number || row.registrationNumber || row.РегНомер, 100);
  var title = tenderSafeText_(row.title || row.name || row.subject || row.purchaseObjectInfo || row.purchase_object_info || row.objectName || row.Наименование || row.Продукт, 1000);
  if (!title) return null;
  var lawRaw = tenderSafeText_(row.law || row.fz || row.lawName || row.fzName || row.ФЗ, 40);
  var law = lawRaw;
  if (/44/.test(lawRaw)) law = "44";
  else if (/223/.test(lawRaw)) law = "223";
  else if (/615/.test(lawRaw)) law = "615";
  else if (/zmo|мал/i.test(lawRaw)) law = "ЗМО";
  var region = tenderSafeText_(row.region || row.deliveryRegion || row.regionName || row.Регион, 200);
  var amount = tenderMoneyNumber_(row.price != null ? row.price : (row.amount != null ? row.amount : (row.nmck != null ? row.nmck : (row.initialPrice != null ? row.initialPrice : row.maxPrice))));
  // OpenAPI response field is deadline_date.
  var deadline = tenderDateText_(row.deadline || row.deadline_date || row.applicationDeadline || row.submissionDeadline || row.applicationEndDate || row.deadlineDate || row.ДатаОконч);
  var publishedAt = tenderDateText_(row.publishedAt || row.publishDate || row.publicationDate || row.datePublished || row.ДатаПубл || row.date);
  var url = tenderSafeText_(row.url || row.link || row.href || row.eisUrl || row.sourceUrl || row.cardUrl, 1200);
  if (!/^https:\/\//i.test(url)) url = "";
  var customer = tenderSafeText_(row.customer || row.customer_name || row.customerName || row.organization || row.organizer || row.Заказчик, 500);
  var okpd = tenderSafeText_(row.okpd2 || row.okpd || row.OKPD2 || row.ОКПД || row.okpdCode, 100);
  var procedure = tenderSafeText_(row.procedure || row.method || row.purchaseMethod || row.СпособРазм, 200);
  var platform = tenderSafeText_(row.etp_name || row.etpName || row.platform || row.ЭТП, 200);
  return {
    id: regNumber || "GT-" + crmAdminHash_(title + "|" + region).substring(0, 12),
    regNumber: regNumber,
    title: title,
    fz: law,
    region: region,
    amount: amount,
    deadline: deadline,
    publishedAt: publishedAt,
    customer: customer,
    okpd: okpd,
    procedure: procedure,
    platform: platform,
    eisStatus: tenderSafeText_(row.status || row.status_label || row.state || row.purchaseStatus, 200),
    link: url,
    sources: ["GenTender"],
    details: null
  };
}

/** Тендик REST API: ключ хранится в Script Properties. */
function tenderBuildTendikUrl_(filters) {
  var key = String(PropertiesService.getScriptProperties().getProperty("TENDIK_API_KEY") || "").trim();
  if (!key) return "";
  filters = filters || {};
  var params = { page: 1, size: 50 };
  var expandedTerms = Array.isArray(filters.expandedTerms) ? filters.expandedTerms : [];
  var seenTerms = {};
  expandedTerms = expandedTerms.map(function(term) {
    return String(term || "").replace(/\s+/g, " ").trim().substring(0, 80);
  }).filter(function(term) {
    var k = term.toLowerCase();
    if (!term || seenTerms[k]) return false;
    seenTerms[k] = true;
    return true;
  }).slice(0, 9);

  var exclude = String(filters.exclude || "").trim().substring(0, 80);
  if (exclude) params.q_not = exclude;
  var law = String(filters.fz || "all");
  if (["44", "223", "615"].indexOf(law) !== -1) params.law = law;
  var region = String(filters.region || "").trim();
  if (region) params.region = tenderRegionName_(region);
  var minPrice = filters.minPrice === "" || filters.minPrice == null ? null : tenderMoneyNumber_(filters.minPrice);
  var maxPrice = filters.maxPrice === "" || filters.maxPrice == null ? null : tenderMoneyNumber_(filters.maxPrice);
  if (minPrice != null) params.nmck_min = minPrice;
  if (maxPrice != null) params.nmck_max = maxPrice;

  function buildUrl_(value) {
    return "https://tendik.ru/api/v1/katalog?" + Object.keys(value).map(function(k) {
      return encodeURIComponent(k) + "=" + encodeURIComponent(String(value[k]));
    }).join("&");
  }

  // UrlFetchApp has a strict URL length ceiling. q_any is assembled one phrase at a
  // time and accepted only while the final percent-encoded URL stays below 1,700 chars.
  // This keeps the broad search useful without risking the URLFetchApp length error.
  var selectedTerms = [];
  for (var i = 0; i < expandedTerms.length; i++) {
    var candidateTerms = selectedTerms.concat([expandedTerms[i]]);
    var candidateParams = Object.assign({}, params, { q_any: candidateTerms.join(",") });
    if (buildUrl_(candidateParams).length <= 1700) selectedTerms.push(expandedTerms[i]);
  }
  if (selectedTerms.length) {
    params.q_any = selectedTerms.join(",");
  } else {
    params.q = String(filters.query || "").replace(/\s+/g, " ").trim().substring(0, 100);
  }

  var url = buildUrl_(params);
  if (url.length > 1800) {
    // Last-resort compact request: preserve main query and the most important filters.
    params = { page: 1, size: 50 };
    params.q = String(filters.query || "").replace(/\s+/g, " ").trim().substring(0, 70);
    if (["44", "223", "615"].indexOf(law) !== -1) params.law = law;
    url = buildUrl_(params);
  }
  if (url.length > 1900) throw new Error("Не удалось сформировать короткий URL для Тендика (" + url.length + " символов).");
  return url;
}

function tenderNormalizeTendik_(row) {
  if (!row || typeof row !== "object") return null;
  // row.id is Tendik's internal procedure ID, not necessarily the EIS registry number.
  var regNumber = tenderSafeText_(row.reg_num || row.regNumber || row.purchase_number || row.purchaseNumber, 100);
  var tendikId = tenderSafeText_(row.id || row.proc_id || row.procId, 120);
  var source = tenderSafeText_(row.source || row.source_code, 80);
  var title = tenderSafeText_(row.name || row.title || row.purchaseObjectInfo || row.object_name, 1000);
  if (!title) return null;
  var lawRaw = String(row.law || row.fz || "");
  var law = /44/.test(lawRaw) ? "44" : (/223/.test(lawRaw) ? "223" : (/615/.test(lawRaw) ? "615" : lawRaw));
  var url = tenderSafeText_(row.url || row.link, 1200);
  if (!/^https:\/\//i.test(url)) url = "";
  return {
    id: tendikId || regNumber || "TD-" + crmAdminHash_(title).substring(0, 12),
    regNumber: regNumber,
    tendikId: tendikId,
    tendikSource: source,
    title: title,
    fz: law,
    region: tenderSafeText_(row.region_name || row.region, 200),
    amount: tenderMoneyNumber_(row.nmck != null ? row.nmck : (row.amount != null ? row.amount : row.price)),
    deadline: tenderDateText_(row.offer_deadline || row.deadline || row.deadline_date),
    publishedAt: tenderDateText_(row.published || row.publishedAt || row.publishDate),
    customer: tenderSafeText_(row.customer || row.customer_name || row.customerName, 500),
    customerInn: tenderSafeText_(row.customer_inn || row.inn || row.inn_customer, 20),
    okpd: tenderSafeText_(row.okpd2 || row.okpd || row.OKPD2, 100),
    procedure: tenderSafeText_(row.deal || row.procedure || row.type, 200),
    platform: tenderSafeText_(row.etp_name || row.etpName || row.platform, 200),
    eisStatus: row.cancelled ? "Отменена" : (row.finished ? "Завершена" : ""),
    link: url,
    sources: ["Тендик"],
    details: null
  };
}

function tenderParseTendikResponse_(response) {
  var status = response.getResponseCode();
  var body = response.getContentText("UTF-8");
  if (status < 200 || status >= 300) throw new Error("Тендик HTTP " + status + (body ? ": " + tenderResponseExcerpt_(body) : ""));
  var parsed;
  try { parsed = JSON.parse(body); } catch (e) { throw new Error("Тендик вернул не JSON: " + tenderResponseExcerpt_(body)); }
  if (parsed && parsed.error) throw new Error("Тендик: " + tenderSafeText_(parsed.error.message || parsed.error, 400));
  if (!parsed || (typeof parsed !== "object" && !Array.isArray(parsed))) throw new Error("Тендик вернул пустой или некорректный ответ.");
  var rows = Array.isArray(parsed) ? parsed : (Array.isArray(parsed.items) ? parsed.items : (Array.isArray(parsed.tenders) ? parsed.tenders : (Array.isArray(parsed.data) ? parsed.data : [])));
  var total = parsed && parsed.total != null ? Number(parsed.total) : (parsed && parsed.pagination && parsed.pagination.total != null ? Number(parsed.pagination.total) : rows.length);
  return { tenders: rows.map(tenderNormalizeTendik_).filter(Boolean), total: isFinite(total) ? total : rows.length };
}


function tenderExtractGenTenderRows_(payload) {
  var found = [];
  var visited = [];
  function walk(node, depth) {
    if (!node || depth > 12 || typeof node !== "object" || visited.indexOf(node) !== -1) return;
    visited.push(node);
    if (Array.isArray(node)) {
      node.forEach(function(item) { walk(item, depth + 1); });
      return;
    }
    var candidates = ["tenders", "items", "results", "data", "rows", "purchases", "notifications", "records"];
    for (var i = 0; i < candidates.length; i++) {
      var value = node[candidates[i]];
      if (Array.isArray(value)) {
        value.forEach(function(item) {
          var normalized = tenderNormalizeGenTender_(item);
          if (normalized) found.push(normalized);
          else walk(item, depth + 1);
        });
      }
    }
    if (!found.length) {
      var direct = tenderNormalizeGenTender_(node);
      if (direct) found.push(direct);
    }
    Object.keys(node).forEach(function(key) {
      if (node[key] && typeof node[key] === "object") walk(node[key], depth + 1);
    });
  }
  walk(payload, 0);
  var dedup = {};
  return found.filter(function(item) {
    var key = item.regNumber || (item.title.toLowerCase() + "|" + item.region.toLowerCase() + "|" + String(item.amount || ""));
    if (dedup[key]) return false;
    dedup[key] = true;
    return true;
  });
}

function tenderResponseExcerpt_(body) {
  return tenderPlainText_(String(body || "")).substring(0, 260);
}

function tenderParseJsonResponse_(response) {
  var status = response.getResponseCode();
  var body = response.getContentText("UTF-8");
  var headers = response.getAllHeaders ? response.getAllHeaders() : response.getHeaders();
  var contentType = "";
  Object.keys(headers || {}).forEach(function(key) {
    if (String(key).toLowerCase() === "content-type") contentType = String(headers[key]);
  });
  if (status < 200 || status >= 300) {
    throw new Error("HTTP " + status + " от GenTender" + (contentType ? " (" + contentType + ")" : "") + (body ? ": " + tenderResponseExcerpt_(body) : ""));
  }
  var parsed;
  try { parsed = JSON.parse(body); }
  catch (e) { throw new Error("GenTender вернул не JSON: HTTP " + status + (contentType ? ", " + contentType : "") + (body ? "; ответ: " + tenderResponseExcerpt_(body) : "")); }
  if (parsed && !Array.isArray(parsed) && parsed.error) throw new Error("GenTender: " + tenderSafeText_(parsed.error, 400));
  return parsed;
}

function tenderFetchJson_(url) {
  var response = UrlFetchApp.fetch(url, {
    method: "get",
    headers: { Accept: "application/json", "User-Agent": "STROY-PODRYAD/1.0" },
    muteHttpExceptions: true,
    followRedirects: true,
    timeoutSeconds: TENDER_HTTP_TIMEOUT_SECONDS_
  });
  return tenderParseJsonResponse_(response);
}

function tenderBuildGenTenderUrl_(filters) {
  var query = String(filters.query || "").trim().substring(0, 250);
  var params = { q: query, limit: 50, offset: 0 };
  var region = tenderRegionName_(filters.region);
  if (region) params.region = region;
  var fz = String(filters.fz || "all");
  if (fz === "44" || fz === "223") params.law = fz;
  else if (fz === "all") params.law = "44,223,zmo";
  else if (fz === "615") return ""; // GenTender MCP/API documents 44, 223 and small-volume purchases, not 615-ПП.
  var minPrice = filters.minPrice === "" || filters.minPrice == null ? "" : tenderMoneyNumber_(filters.minPrice);
  var maxPrice = filters.maxPrice === "" || filters.maxPrice == null ? "" : tenderMoneyNumber_(filters.maxPrice);
  if (minPrice != null && minPrice !== "") params.price_min = minPrice;
  if (maxPrice != null && maxPrice !== "") params.price_max = maxPrice;
  var parts = [];
  Object.keys(params).forEach(function(key) {
    if (params[key] === "" || params[key] == null) return;
    parts.push(encodeURIComponent(key) + "=" + encodeURIComponent(String(params[key])));
  });
  return GENTENDER_API_BASE_ + "/api/tenders/search?" + parts.join("&");
}

function tenderPlainText_(value) {
  return String(value || "").replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ").replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ").replace(/&amp;/gi, "&").replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'").replace(/&lt;/gi, "<").replace(/&gt;/gi, ">")
    .replace(/\s+/g, " ").trim();
}

function tenderXmlChildText_(element, name) {
  if (!element || !element.getChildren) return "";
  var children = element.getChildren();
  for (var i = 0; i < children.length; i++) {
    if (children[i].getName() === name) {
      var text = children[i].getText();
      if (text) return text;
      var href = children[i].getAttribute("href");
      if (href) return href.getValue();
    }
  }
  return "";
}

function tenderEisLabelValue_(text, labels, maxLen) {
  var source = String(text || "");
  for (var i = 0; i < labels.length; i++) {
    var label = labels[i].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    var re = new RegExp("(?:^|[|;\\n]|\\s)" + label + "\\s*[:：]\\s*([^|;\\n]{2," + (maxLen || 300) + "})", "i");
    var m = source.match(re);
    if (m && m[1]) return tenderSafeText_(m[1], maxLen || 300);
  }
  return "";
}

function tenderParseEisItem_(element) {
  var title = tenderPlainText_(tenderXmlChildText_(element, "title"));
  var description = tenderPlainText_(tenderXmlChildText_(element, "description") || tenderXmlChildText_(element, "content"));
  var link = tenderXmlChildText_(element, "link");
  if (!link && element.getChildren) {
    var links = element.getChildren();
    for (var i = 0; i < links.length; i++) {
      if (links[i].getName() === "link") {
        var href = links[i].getAttribute("href");
        if (href) { link = href.getValue(); break; }
      }
    }
  }
  var date = tenderDateText_(tenderXmlChildText_(element, "pubDate") || tenderXmlChildText_(element, "published") || tenderXmlChildText_(element, "updated"));
  var allText = title + " | " + description;
  var regMatch = (allText + " " + String(link || "")).match(/\b\d{11,25}\b/);
  var regNumber = regMatch ? regMatch[0] : "";
  var lawMatch = allText.match(/(44\s*[-–]?\s*ФЗ|223\s*[-–]?\s*ФЗ|615\s*[-–]?\s*ПП)/i);
  var fz = lawMatch ? (lawMatch[1].replace(/\s/g, "").indexOf("44") === 0 ? "44" : (lawMatch[1].replace(/\s/g, "").indexOf("223") === 0 ? "223" : "615")) : "";
  var amountMatch = allText.match(/(?:начальн\w*\s+цен\w*|НМЦК|цена\s+контракт\w*)[^\d]{0,40}([\d\s\u00a0]+(?:[,.]\d{1,2})?)\s*(?:₽|руб\.?)/i);
  var amount = amountMatch ? tenderMoneyNumber_(amountMatch[1]) : null;
  var deadlineMatch = allText.match(/(?:окончан\w*\s+подач\w*\s+заяв\w*|подач\w*\s+заяв\w*\s+до)[^\d]{0,40}(\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})/i);
  var deadline = deadlineMatch ? tenderDateText_(deadlineMatch[1]) : "";
  var customer = tenderEisLabelValue_(description, ["Заказчик", "Наименование заказчика", "Организация заказчика"], 300);
  var customerInnMatch = allText.match(/ИНН(?:\s+заказчика)?\s*[:№]?\s*(\d{10}(?:\d{2})?)/i);
  var okpdMatch = allText.match(/ОКПД2?\s*[:№]?\s*((?:\d{2}(?:\.\d{2}){1,4})(?:\.\d{1,3})?)/i);
  var procedure = tenderEisLabelValue_(description, ["Способ определения поставщика", "Способ закупки", "Способ проведения закупки"], 200);
  var status = tenderEisLabelValue_(description, ["Статус закупки", "Статус"], 120);
  var region = tenderEisLabelValue_(description, ["Регион", "Регион поставки", "Место поставки"], 200);
  if (!region) {
    var regionNames = ["Республика Адыгея","Республика Алтай","Республика Башкортостан","Республика Бурятия","Республика Дагестан","Республика Ингушетия","Кабардино-Балкарская Республика","Республика Калмыкия","Карачаево-Черкесская Республика","Республика Карелия","Республика Коми","Республика Крым","Республика Марий Эл","Республика Мордовия","Республика Саха (Якутия)","Республика Северная Осетия — Алания","Республика Татарстан","Республика Тыва","Удмуртская Республика","Республика Хакасия","Чеченская Республика","Чувашская Республика","Алтайский край","Краснодарский край","Красноярский край","Приморский край","Ставропольский край","Хабаровский край","Амурская область","Архангельская область","Астраханская область","Белгородская область","Брянская область","Владимирская область","Волгоградская область","Вологодская область","Воронежская область","Ивановская область","Иркутская область","Калининградская область","Калужская область","Камчатский край","Кемеровская область","Кировская область","Костромская область","Курганская область","Курская область","Ленинградская область","Липецкая область","Магаданская область","Московская область","Мурманская область","Нижегородская область","Новгородская область","Новосибирская область","Омская область","Оренбургская область","Орловская область","Пензенская область","Пермский край","Псковская область","Ростовская область","Рязанская область","Самарская область","Саратовская область","Сахалинская область","Свердловская область","Смоленская область","Тамбовская область","Тверская область","Томская область","Тульская область","Тюменская область","Ульяновская область","Челябинская область","Забайкальский край","Ярославская область","Москва","Санкт-Петербург","Севастополь","Еврейская автономная область","Ненецкий автономный округ","Ханты-Мансийский автономный округ","Чукотский автономный округ","Ямало-Ненецкий автономный округ"];
    var lower = allText.toLowerCase();
    for (var r = 0; r < regionNames.length; r++) if (lower.indexOf(regionNames[r].toLowerCase()) !== -1) { region = regionNames[r]; break; }
  }
  if (!title && !regNumber) return null;
  return {
    id: regNumber || "EIS-" + crmAdminHash_(title + "|" + link).substring(0, 12),
    regNumber: regNumber,
    title: title || (regNumber ? "Закупка " + regNumber : "Закупка ЕИС"),
    fz: fz, region: region, amount: amount, deadline: deadline, publishedAt: date,
    customer: customer, customerInn: customerInnMatch ? customerInnMatch[1] : "",
    okpd: okpdMatch ? okpdMatch[1] : "", procedure: procedure, eisStatus: status,
    link: /^https:\/\//i.test(link) ? link : (regNumber ? tenderMakeEisLink_(regNumber) : EIS_SEARCH_BASE_),
    sources: ["ЕИС"],
    details: { description: description, customerInn: customerInnMatch ? customerInnMatch[1] : "" }
  };
}

function tenderParseEisRssResponse_(response, url) {
  var status = response.getResponseCode();
  var body = response.getContentText("UTF-8");
  var headers = response.getAllHeaders ? response.getAllHeaders() : response.getHeaders();
  var contentType = "";
  Object.keys(headers || {}).forEach(function(key) {
    if (String(key).toLowerCase() === "content-type") contentType = String(headers[key]);
  });
  if (status < 200 || status >= 300) {
    throw new Error("ЕИС RSS: HTTP " + status + (contentType ? " (" + contentType + ")" : "") + (body ? ": " + tenderResponseExcerpt_(body) : ""));
  }
  if (!/<(?:rss|feed|RDF)\b/i.test(body)) {
    throw new Error("ЕИС вернула не RSS/XML" + (contentType ? " (" + contentType + ")" : "") + (body ? ": " + tenderResponseExcerpt_(body) : ""));
  }
  var doc;
  try { doc = XmlService.parse(body); }
  catch (e) { throw new Error("Не удалось разобрать RSS ЕИС: " + e.message); }
  var root = doc.getRootElement();
  var items = [];
  function walk(el) {
    if (!el || !el.getName) return;
    var name = String(el.getName()).toLowerCase();
    if (name === "item" || name === "entry") { items.push(el); return; }
    var children = el.getChildren ? el.getChildren() : [];
    children.forEach(walk);
  }
  walk(root);
  var tenders = [];
  items.forEach(function(item) {
    var normalized = tenderParseEisItem_(item);
    if (normalized) tenders.push(normalized);
  });
  return { tenders: tenders, count: tenders.length, url: url };
}

function tenderFetchEisRssUrl_(url, timeoutSeconds) {
  var response = UrlFetchApp.fetch(url, {
    method: "get",
    headers: { Accept: "application/rss+xml, application/xml, text/xml, */*", "User-Agent": "Mozilla/5.0 STROY-PODRYAD" },
    muteHttpExceptions: true,
    followRedirects: true,
    timeoutSeconds: timeoutSeconds || TENDER_HTTP_TIMEOUT_SECONDS_
  });
  return tenderParseEisRssResponse_(response, url);
}

function tenderFindEisRssUrl_(html) {
  var text = String(html || "").replace(/&amp;/gi, "&");
  var matches = text.match(/href\s*=\s*["']([^"']*rss(?:\.html)?(?:\?[^"']*)?)["']/gi) || [];
  for (var i = 0; i < matches.length; i++) {
    var urlMatch = matches[i].match(/href\s*=\s*["']([^"']+)["']/i);
    if (!urlMatch) continue;
    var url = urlMatch[1];
    if (url.charAt(0) === "/") url = "https://zakupki.gov.ru" + url;
    if (/^https:\/\/zakupki\.gov\.ru\//i.test(url) && /rss/i.test(url)) return url;
  }
  return "";
}

function tenderFetchEisRssFallback_(query, fz) {
  // Called only after the direct RSS response was rejected quickly. Discover the
  // official generated feed from the matching EIS search page.
  var searchParams = ["searchString=" + encodeURIComponent(query), "morphology=on"];
  if (fz === "44") searchParams.push("fz44=on");
  else if (fz === "223") searchParams.push("fz223=on");
  else if (fz === "615") searchParams.push("fz615=on");
  else { searchParams.push("fz44=on", "fz223=on", "fz615=on"); }
  var searchUrl = EIS_SEARCH_BASE_ + "?" + searchParams.join("&");
  var pageResponse = UrlFetchApp.fetch(searchUrl, {
    method: "get",
    headers: { Accept: "text/html,application/xhtml+xml", "User-Agent": "Mozilla/5.0 STROY-PODRYAD" },
    muteHttpExceptions: true,
    followRedirects: true,
    timeoutSeconds: 6
  });
  if (pageResponse.getResponseCode() < 200 || pageResponse.getResponseCode() >= 300) {
    throw new Error("Страница поиска ЕИС: HTTP " + pageResponse.getResponseCode());
  }
  var discovered = tenderFindEisRssUrl_(pageResponse.getContentText("UTF-8"));
  if (!discovered) throw new Error("ЕИС не вернула ссылку на RSS-ленту.");
  return tenderFetchEisRssUrl_(discovered, 6);
}

function tenderMatchesFilters_(tender, filters) {
  var haystack = (String(tender.title || "") + " " + String(tender.customer || "") + " " + String(tender.region || "") + " " + String(tender.okpd || "")).toLowerCase();
  var excluded = String(filters.exclude || "").toLowerCase().split(/[;,]/).map(function(x) { return x.trim(); }).filter(Boolean);
  if (excluded.some(function(word) { return word && haystack.indexOf(word) !== -1; })) return false;
  var filterNotes = [];
  var wantedRegion = tenderRegionName_(filters.region).toLowerCase();
  if (wantedRegion) {
    if (!tender.region) filterNotes.push("Регион не распознан в RSS — проверь карточку ЕИС");
    else if (String(tender.region).toLowerCase().indexOf(wantedRegion) === -1) return false;
  }
  var requestedOkpd = String(filters.okpd || "").trim();
  if (requestedOkpd) {
    if (!tender.okpd) filterNotes.push("ОКПД2 отсутствует в источнике — проверь карточку ЕИС");
    else if (String(tender.okpd).indexOf(requestedOkpd) === -1) return false;
  }
  var requestedInn = String(filters.customerInn || "").replace(/\D/g, "");
  if (requestedInn) {
    if (!tender.customerInn) filterNotes.push("ИНН заказчика отсутствует в источнике — проверь карточку ЕИС");
    else if (String(tender.customerInn).replace(/\D/g, "") !== requestedInn) return false;
  }
  var requestedMethod = String(filters.placementMethod || "").trim().toLowerCase();
  if (requestedMethod) {
    if (!tender.procedure) filterNotes.push("Способ закупки не указан в источнике — проверь карточку ЕИС");
    else if (String(tender.procedure).toLowerCase().indexOf(requestedMethod) === -1) return false;
  }
  var fz = String(filters.fz || "all");
  if (fz !== "all") {
    if (tender.fz && String(tender.fz) !== fz) return false;
    if (!tender.fz) filterNotes.push("Закон не указан — проверь первоисточник");
  }
  var amount = tenderMoneyNumber_(tender.amount);
  var max = filters.maxPrice === "" || filters.maxPrice == null ? null : tenderMoneyNumber_(filters.maxPrice);
  var min = filters.minPrice === "" || filters.minPrice == null ? null : tenderMoneyNumber_(filters.minPrice);
  if (amount != null && max != null && amount > max) return false;
  if (amount != null && min != null && amount < min) return false;
  if (amount == null && (min != null || max != null)) filterNotes.push("Цена не указана — ценовой фильтр не подтверждён");
  if (filters.activeOnly !== false) {
    var activeDeadline = tenderDateText_(tender.deadline || "");
    if (activeDeadline && /^\d{4}-\d{2}-\d{2}$/.test(activeDeadline)) {
      var activeDue = new Date(activeDeadline + "T23:59:59");
      if (!isNaN(activeDue.getTime()) && activeDue.getTime() < Date.now()) return false;
    } else {
      filterNotes.push("Срок не распознан — активность закупки нужно подтвердить в ЕИС");
    }
    if (/(отмен|заверш|определен победител|контракт заключен|закупка не состоялась)/i.test(String(tender.eisStatus || ""))) return false;
  }
  var period = Number(filters.periodDays || 0);
  var published = tenderDateText_(tender.publishedAt);
  if (period > 0 && published) {
    var d = new Date(published + "T00:00:00");
    if (!isNaN(d.getTime())) {
      var cutoff = new Date(); cutoff.setDate(cutoff.getDate() - period); cutoff.setHours(0,0,0,0);
      if (d < cutoff) return false;
    }
  } else if (period > 0 && !published) {
    filterNotes.push("Дата публикации не указана — период не подтверждён");
  }
  tender.filterNotes = filterNotes;
  return true;
}

/**
 * Предварительная оценка соответствия тендера строительному подрядчику.
 * Это прозрачная эвристика по полям карточки, а не заключение о прибыльности,
 * юридическом допуске или гарантии победы. Все причины и риски возвращаются пользователю.
 */
function tenderEvaluate_(tender) {
  tender = tender || {};
  var title = String(tender.title || tender.name || "").toLowerCase();
  var body = tenderPlainText_((tender.details && tender.details.description) || tender.description || "").toLowerCase();
  var text = title + " " + body;
  var score = 28;
  var reasons = [];
  var risks = [];
  var relevant = /(строительств|капитальн.{0,18}ремонт|реконструкц|общестроительн|строительно-монтаж|монолит|кладк|бетонирован|арматур|фасад|кровл|отделочн.{0,12}работ|инженерн.{0,18}сет|водоснабжен|отоплени|электромонтаж|благоустройств|ремонт.{0,20}(здан|сооруж|помещ|дорог)|дорожн.{0,12}работ)/i.test(text);
  var specific = /(монолит|кладк|бетонирован|арматур|фасад|кровл|отделочн|инженерн.{0,18}сет|водоснабжен|отоплени|электромонтаж|благоустройств|капитальн.{0,18}ремонт)/i.test(text);
  var supplyOnly = /(поставк|приобретени|закупка товар|поставка материалов|канцеляр|продуктов питан|топлив|запасн.{0,8}част|оборудовани|мебел|медицинск.{0,10}издел)/i.test(title) && !/(выполнени.{0,20}работ|строительств|монтаж|ремонт|реконструкц)/i.test(title);
  var serviceOnly = /(охранн.{0,10}услуг|уборк|клининг|организац.{0,12}питан|техническ.{0,15}обслуживан|транспортн.{0,12}услуг|аренд.{0,10}техник)/i.test(title) && !relevant;

  if (relevant) { score += 32; reasons.push("Предмет закупки относится к строительству или ремонтным работам"); }
  else { score -= 18; risks.push("По названию не подтверждено, что это строительный подряд"); }
  if (specific) { score += 12; reasons.push("Есть конкретный вид строительных работ"); }
  if (supplyOnly) { score -= 38; risks.push("Похоже на поставку товаров, а не выполнение строительных работ"); }
  if (serviceOnly) { score -= 30; risks.push("Похоже на закупку услуг вне основного строительного профиля"); }

  var amount = tenderMoneyNumber_(tender.amount);
  if (amount != null && amount > 0) { score += 6; reasons.push("Начальная цена указана: " + Math.round(amount).toLocaleString("ru-RU") + " ₽"); }
  else { score -= 5; risks.push("Не удалось определить начальную цену"); }

  var region = String(tender.region || "").trim();
  if (region) { score += 6; reasons.push("Регион закупки указан: " + region); }
  else { score -= 3; risks.push("Регион нужно уточнить в ЕИС"); }

  var customer = String(tender.customer || "").trim();
  if (customer) { score += 4; reasons.push("Заказчик определён"); }
  else risks.push("Заказчик не распознан в краткой карточке");

  var law = String(tender.fz || "").trim();
  if (law) { score += 3; reasons.push("Тип закупки определён: " + (law === "615" ? "615-ПП" : (law === "ЗМО" ? "малая закупка" : law + "-ФЗ"))); }
  else risks.push("Правовое основание нужно проверить в первоисточнике");

  var link = String(tender.link || "");
  if (/^https:\/\//i.test(link)) score += 3;
  else risks.push("Нет подтверждённой прямой ссылки на карточку");

  var deadline = tenderDateText_(tender.deadline || "");
  var daysLeft = null;
  if (deadline && /^\d{4}-\d{2}-\d{2}$/.test(deadline)) {
    var due = new Date(deadline + "T23:59:59");
    var now = new Date();
    daysLeft = Math.ceil((due.getTime() - now.getTime()) / 86400000);
    if (daysLeft < 0) { score -= 45; risks.push("Срок подачи заявок, вероятно, уже истёк"); }
    else if (daysLeft <= 3) { score -= 18; risks.push("До окончания подачи заявок не более 3 дней"); }
    else if (daysLeft <= 7) { score -= 7; risks.push("На подготовку заявки осталось мало времени"); }
    else if (daysLeft <= 30) { score += 10; reasons.push("Есть время на подготовку заявки: " + daysLeft + " дн."); }
    else { score += 6; reasons.push("Срок подачи позволяет спокойно изучить закупку"); }
  } else {
    score -= 4;
    risks.push("Срок подачи заявок не подтверждён — проверь карточку ЕИС");
  }

  var status = String(tender.eisStatus || tender.status || "").toLowerCase();
  if (/(отмен|заверш|определен победител|контракт заключен|закупка не состоялась)/i.test(status)) {
    score -= 35;
    risks.push("В карточке есть признак завершённой или отменённой процедуры");
  }

  // Add practical review flags from the detailed notice. These flags do not
  // pretend to calculate profitability or make legal qualification decisions.
  var details = tender.details || {};
  var reqText = tenderPlainText_([details.requirements || "", details.restrictions || ""].join(" ")).toLowerCase();
  if (/сро|саморегулирующ/.test(reqText)) risks.push("В документации есть требования, связанные с СРО — проверь допуск и уровень ответственности");
  if (/опыт.{0,100}(аналогич|контракт|договор|исполнен)|исполненн.{0,80}контракт/.test(reqText)) risks.push("Проверь требования к подтверждённому опыту и аналогичным контрактам");
  if (/лицензи[яи]|разрешени[ея]/.test(reqText)) risks.push("Проверь наличие требуемых лицензий или разрешений");
  if (amount != null && amount > 0) {
    var appSecurity = tenderMoneyNumber_(details.securityApplication);
    var contractSecurity = tenderMoneyNumber_(details.securityContract);
    var warrantySecurity = tenderMoneyNumber_(details.securityGuarantee);
    if (appSecurity != null && appSecurity / amount >= 0.02) risks.push("Обеспечение заявки составляет заметную долю цены контракта — проверь нагрузку на деньги");
    if (contractSecurity != null && contractSecurity / amount >= 0.15) risks.push("Обеспечение исполнения контракта может потребовать существенного финансового ресурса");
    if (warrantySecurity != null && warrantySecurity / amount >= 0.05) risks.push("Проверь размер обеспечения гарантийных обязательств");
  }

  // A high score is not allowed when core commercial facts are missing.
  // This prevents a merely relevant title from looking like a confirmed "excellent" deal.
  var hasDeadline = !!(deadline && /^\d{4}-\d{2}-\d{2}$/.test(deadline));
  var hasAmount = amount != null && amount > 0;
  var hasRegion = !!region;
  var hasCustomer = !!customer;
  if (!hasDeadline) score = Math.min(score, 69);
  if (!hasAmount) score = Math.min(score, 59);
  if (!hasRegion || !hasCustomer) score = Math.min(score, 74);
  if (daysLeft != null && daysLeft < 0) score = Math.min(score, 24);
  if (supplyOnly || serviceOnly) score = Math.min(score, 39);
  score = Math.max(0, Math.min(100, Math.round(score)));
  var recommendation = score >= 76 ? "Отличный вариант" : (score >= 48 ? "Средний вариант" : "Не тратить время");
  var recommendationCode = score >= 76 ? "excellent" : (score >= 48 ? "medium" : "skip");
  var summary = recommendationCode === "excellent"
    ? "Хорошо совпадает со строительным профилем, основные сведения заполнены. Стоит внимательно проверить документацию и посчитать экономику."
    : (recommendationCode === "medium"
      ? "Есть потенциал, но перед решением нужно проверить цену, сроки, требования, обеспечение и объём работ."
      : "Слабое совпадение с профилем или есть существенные ограничения. Скорее всего, лучше сосредоточиться на других закупках.");
  risks.push("Это предварительная оценка по кратким данным. Документацию, СРО, опыт, обеспечение и фактическую прибыль нужно проверить отдельно.");
  return {
    score: score,
    recommendation: recommendation,
    recommendationCode: recommendationCode,
    recommendationSummary: summary,
    recommendationReasons: reasons.slice(0, 5),
    riskFlags: risks.slice(0, 8),
    daysLeft: daysLeft,
    evaluationBasis: "Предварительная автоматическая оценка релевантности, не оценка прибыли или допуска"
  };
}

function tenderApplyEvaluation_(tender) {
  var evaluation = tenderEvaluate_(tender);
  Object.keys(evaluation).forEach(function(key) { tender[key] = evaluation[key]; });
  return tender;
}

function tenderMergeSources_(primary, secondary) {
  var out = {};
  Object.keys(primary || {}).forEach(function(key) { out[key] = primary[key]; });
  Object.keys(secondary || {}).forEach(function(key) {
    var value = secondary[key];
    if ((out[key] == null || out[key] === "" || (Array.isArray(out[key]) && !out[key].length)) && value != null && value !== "") out[key] = value;
  });
  var detailOut = {};
  Object.keys((primary && primary.details) || {}).forEach(function(key){detailOut[key]=primary.details[key];});
  Object.keys((secondary && secondary.details) || {}).forEach(function(key){var value=secondary.details[key];if(detailOut[key]==null||detailOut[key]===""||(Array.isArray(detailOut[key])&&!detailOut[key].length))detailOut[key]=value;});
  if (Object.keys(detailOut).length) out.details=detailOut;
  var primaryLink = String(primary.link || "");
  var secondaryLink = String(secondary.link || "");
  if ((primaryLink.indexOf("/extendedsearch/results") !== -1 || !primaryLink) && secondaryLink && secondaryLink.indexOf("/extendedsearch/results") === -1) out.link = secondaryLink;
  var sources = (primary.sources || []).concat(secondary.sources || []);
  out.sources = sources.filter(function(value, index) { return sources.indexOf(value) === index; });
  return out;
}

function tenderMcpParse_(responseText) {
  var text = String(responseText || "").trim();
  if (!text) throw new Error("GenTender MCP вернул пустой ответ.");
  var candidates = [];
  try { return JSON.parse(text); } catch (e) {}
  text.split(/\r?\n/).forEach(function(line) {
    if (line.indexOf("data:") === 0) candidates.push(line.substring(5).trim());
  });
  for (var i = candidates.length - 1; i >= 0; i--) {
    try { return JSON.parse(candidates[i]); } catch (e) {}
  }
  throw new Error("Не удалось разобрать ответ GenTender MCP.");
}

function tenderMcpCall_(toolName, args) {
  var endpoint = GENTENDER_MCP_URL_;
  var headers = { "Content-Type": "application/json", Accept: "application/json, text/event-stream" };
  var timeout = 8;
  var initPayload = {
    jsonrpc: "2.0", id: 1, method: "initialize",
    params: {
      protocolVersion: "2025-06-18",
      capabilities: {},
      clientInfo: { name: "STROY-PODRYAD", version: "1.1" }
    }
  };
  var initResponse = UrlFetchApp.fetch(endpoint, {
    method: "post", contentType: "application/json", headers: headers,
    payload: JSON.stringify(initPayload), muteHttpExceptions: true, timeoutSeconds: timeout
  });
  if (initResponse.getResponseCode() < 200 || initResponse.getResponseCode() >= 300) {
    throw new Error("GenTender MCP initialize: HTTP " + initResponse.getResponseCode() + (initResponse.getContentText() ? "; " + tenderResponseExcerpt_(initResponse.getContentText()) : ""));
  }
  var initParsed = tenderMcpParse_(initResponse.getContentText("UTF-8"));
  if (initParsed.error) throw new Error("GenTender MCP initialize: " + tenderSafeText_(initParsed.error.message || initParsed.error, 400));
  var negotiatedVersion = initParsed.result && initParsed.result.protocolVersion ? String(initParsed.result.protocolVersion) : "2025-06-18";
  headers["MCP-Protocol-Version"] = negotiatedVersion;
  var responseHeaders = initResponse.getAllHeaders ? initResponse.getAllHeaders() : initResponse.getHeaders();
  var sessionId = "";
  Object.keys(responseHeaders || {}).forEach(function(key) {
    if (String(key).toLowerCase() === "mcp-session-id") sessionId = String(responseHeaders[key]);
  });
  if (sessionId) headers["Mcp-Session-Id"] = sessionId;

  var initialized = { jsonrpc: "2.0", method: "notifications/initialized" };
  var notificationResponse = UrlFetchApp.fetch(endpoint, {
    method: "post", contentType: "application/json", headers: headers,
    payload: JSON.stringify(initialized), muteHttpExceptions: true, timeoutSeconds: timeout
  });
  if (notificationResponse.getResponseCode() >= 400) {
    throw new Error("GenTender MCP не принял подтверждение соединения: HTTP " + notificationResponse.getResponseCode());
  }

  var callPayload = { jsonrpc: "2.0", id: 2, method: "tools/call", params: { name: toolName, arguments: args || {} } };
  var callResponse = UrlFetchApp.fetch(endpoint, {
    method: "post", contentType: "application/json", headers: headers,
    payload: JSON.stringify(callPayload), muteHttpExceptions: true, timeoutSeconds: timeout
  });
  if (callResponse.getResponseCode() < 200 || callResponse.getResponseCode() >= 300) {
    throw new Error("GenTender MCP " + toolName + ": HTTP " + callResponse.getResponseCode() + (callResponse.getContentText() ? "; " + tenderResponseExcerpt_(callResponse.getContentText()) : ""));
  }
  var parsed = tenderMcpParse_(callResponse.getContentText("UTF-8"));
  if (parsed.error) throw new Error("GenTender MCP: " + tenderSafeText_(parsed.error.message || parsed.error, 500));
  return parsed.result || parsed;
}

function genTenderMcpSearch_(filters) {
  var args = { query: String(filters.query || "").trim(), limit: 50 };
  var fz = String(filters.fz || "all");
  if (fz === "44" || fz === "223") args.law = fz;
  else if (fz === "all") args.law = "44,223,zmo";
  var region = tenderRegionName_(filters.region);
  if (region) args.region = region;
  var minPrice = filters.minPrice === "" || filters.minPrice == null ? null : tenderMoneyNumber_(filters.minPrice);
  var maxPrice = filters.maxPrice === "" || filters.maxPrice == null ? null : tenderMoneyNumber_(filters.maxPrice);
  if (minPrice != null) args.price_min = minPrice;
  if (maxPrice != null) args.price_max = maxPrice;
  var result = tenderMcpCall_("search_tenders", args);
  var rawText = tenderMcpText_(result);
  var payload = result;
  if (rawText) {
    try { payload = JSON.parse(rawText); } catch (e) {}
  }
  var rows = tenderExtractGenTenderRows_(payload);
  if (!rows.length && rawText) {
    // MCP providers may serialize a result as text containing JSON nested in a wrapper.
    var match = rawText.match(/\{[\s\S]*\}/);
    if (match) {
      try { rows = tenderExtractGenTenderRows_(JSON.parse(match[0])); } catch (e) {}
    }
  }
  if (!rows.length) throw new Error("GenTender MCP ответил, но в ответе не найден массив закупок. Фрагмент: " + tenderResponseExcerpt_(rawText || JSON.stringify(result)));
  return rows;
}

function tenderMcpText_(result) {
  if (!result) return "";
  if (typeof result === "string") return result;
  var content = result.content || (result.result && result.result.content) || [];
  var values = [];
  if (Array.isArray(content)) content.forEach(function(item) { if (item && item.text) values.push(String(item.text)); });
  if (values.length) return values.join("\n");
  return JSON.stringify(result);
}

function genTenderMcpDetails_(regNumber) {
  var result = tenderMcpCall_("get_tender", { number: regNumber });
  var rawText = tenderMcpText_(result);
  var data = null;
  try { data = JSON.parse(rawText); } catch (e) {}
  if (data && typeof data === "object") {
    var row = data.tender || data.data || data;
    return {
      regNumber: tenderSafeText_(row.regNumber || row.reg_number || row.number || row.purchaseNumber || regNumber, 100),
      name: tenderSafeText_(row.title || row.name || row.subject, 1000),
      title: tenderSafeText_(row.title || row.name || row.subject, 1000),
      fz: tenderSafeText_(row.law || row.fz, 40),
      region: tenderSafeText_(row.region, 200),
      customer: tenderSafeText_(row.customer || row.customer_name || row.customerName || row.organization, 500),
      amount: tenderMoneyNumber_(row.price != null ? row.price : (row.nmck != null ? row.nmck : row.amount)),
      deadline: tenderDateText_(row.deadline || row.deadline_date || row.submissionDeadline || row.applicationEndDate),
      publishedAt: tenderDateText_(row.publishedAt || row.publishDate),
      procedure: tenderSafeText_(row.procedure || row.method, 200),
      platform: tenderSafeText_(row.etp_name || row.etpName || row.platform, 200),
      eisStatus: tenderSafeText_(row.status || row.status_label, 200),
      okpd: tenderSafeText_(row.okpd2 || row.okpd, 100),
      securityApplication: tenderMoneyNumber_(row.securityApplication || row.applicationSecurity),
      link: tenderSafeText_(row.url || row.link, 1200) || tenderMakeEisLink_(regNumber)
    };
  }
  // If MCP responds in prose, preserve it for review rather than fabricating fields.
  return { regNumber: regNumber, description: tenderPlainText_(rawText).substring(0, 6000), link: tenderMakeEisLink_(regNumber) };
}

function testEisConnectivity_() {
  var started = Date.now();
  var token = String(PropertiesService.getScriptProperties().getProperty("ZAKUPKI_TOKEN") || "").trim();
  var query = encodeURIComponent("строительство");
  var probes = [
    {key:"search", name:"Публичная поисковая страница ЕИС", url:EIS_SEARCH_BASE_ + "?searchString=" + query + "&morphology=on&fz44=on", method:"get", accept:"text/html,application/xhtml+xml"},
    {key:"rss", name:"RSS ЕИС", url:EIS_RSS_BASE_ + "?searchString=" + query + "&morphology=on&fz44=on&pageNumber=1", method:"get", accept:"application/rss+xml,application/xml,text/xml"},
    {key:"soap", name:"Интеграционный шлюз ЕИС (SOAP POST)", url:"https://int44.zakupki.gov.ru/eis-integration/services/getDocsIP", method:"post", accept:"text/xml", contentType:"text/xml; charset=utf-8", payload:"<?xml version=\"1.0\" encoding=\"UTF-8\"?><soap:Envelope xmlns:soap=\"http://www.w3.org/2003/05/soap-envelope\"><soap:Header/><soap:Body/></soap:Envelope>"}
  ];
  var out = {success:true, checkedAt:new Date().toISOString(), elapsedMs:0, probes:{}, tokenConfigured:!!token, note:"Каждый endpoint проверяется отдельно. Таймаут/ошибка одного адреса не скрывает результаты остальных. SOAP проверяется POST-запросом; без токена авторизационная ошибка ожидаема и подтверждает доступность сервера."};
  probes.forEach(function(p) {
    var t=Date.now();
    try {
      var options={method:p.method,headers:{Accept:p.accept,"User-Agent":"Mozilla/5.0 (compatible; STROY-PODRYAD/2.0)"},muteHttpExceptions:true,followRedirects:true,timeoutSeconds:6};
      if(p.method==="post") { options.contentType=p.contentType; options.payload=p.payload; if(token) options.headers.individualPerson_token=token; }
      var r=UrlFetchApp.fetch(p.url,options);
      var code=r.getResponseCode(), body=r.getContentText("UTF-8")||"", headers=r.getHeaders()||{};
      var reachable=code>0;
      out.probes[p.key]={name:p.name,ok:code>=200&&code<400,reachable:reachable,httpCode:code,elapsedMs:Date.now()-t,contentLength:body.length,contentType:headers["Content-Type"]||headers["content-type"]||"",preview:body.substring(0,320).replace(/\s+/g," ")};
      if(p.key==="soap" && (code===400||code===401||code===403||code===405||code===500)) out.probes[p.key].reachable=true;
    } catch(e) {
      out.probes[p.key]={name:p.name,ok:false,reachable:false,error:String(e&&e.message||e),elapsedMs:Date.now()-t};
    }
  });
  out.elapsedMs=Date.now()-started;
  out.success=Object.keys(out.probes).some(function(k){return out.probes[k].reachable===true;});
  return out;
}

function searchTendersSingle_(filters) {
  var searchStartedAt = Date.now();
  filters = filters || {};
  var query = String(filters.query || "").trim().substring(0, 250);
  if (!query) throw new Error("Введи ключевые слова для поиска.");
  var normalizedFilters = {
    query: query,
    exclude: String(filters.exclude || "").substring(0, 500),
    region: String(filters.region || ""),
    fz: String(filters.fz || "all"),
    minPrice: filters.minPrice == null ? "" : filters.minPrice,
    maxPrice: filters.maxPrice == null ? "" : filters.maxPrice,
    periodDays: Number(filters.periodDays || 0),
    activeOnly: filters.activeOnly !== false,
    expandedTerms: Array.isArray(filters.expandedTerms) ? filters.expandedTerms : [],
    okpd: String(filters.okpd || ""),
    customerInn: String(filters.customerInn || ""),
    placing: String(filters.placing || ""),
    smp: String(filters.smp || ""),
  };
  var cacheInput = JSON.stringify(normalizedFilters);
  var cacheKey = "SP_MULTI_TENDER_SEARCH_V4_" + crmAdminHash_(cacheInput);
  var cache = CacheService.getScriptCache();
  var cached = cache.get(cacheKey);
  if (cached) {
    try { var cachedResult = JSON.parse(cached); cachedResult.cached = true; cachedResult.elapsedMs = Date.now() - searchStartedAt; return cachedResult; }
    catch (e) { cache.remove(cacheKey); }
  }

  var results = [];
  var sources = {
    gentender: { name: "GenTender", ok: false, count: 0, message: "Не проверен" },
    eis: { name: "Официальная ЕИС RSS", ok: false, count: 0, message: "Не проверен" },
    tendik: { name: "Тендик API", ok: false, count: 0, total: 0, message: PropertiesService.getScriptProperties().getProperty("TENDIK_API_KEY") ? "Не проверен" : "Не подключён: нужен TENDIK_API_KEY" },
    matTender: { name: "МАТ-ТЕНДЕР", ok: false, available: true, mode: "manual", count: null, url: MAT_TENDER_URL_, message: "Дополнительная ручная сверка. Публичная документация API для внешнего импорта не найдена." }
  };
  var errors = [];

  // Fetch GenTender and the direct official EIS RSS URL together. UrlFetchApp.fetchAll
  // runs requests concurrently; each request has a 10-second ceiling instead of
  // UrlFetchApp's 360-second default. This prevents a slow source from freezing search.
  var genUrl = tenderBuildGenTenderUrl_(normalizedFilters);
  var tendikUrl = tenderBuildTendikUrl_(normalizedFilters);
  var eisParams = [
    "searchString=" + encodeURIComponent(query),
    "morphology=on",
    "sortDirection=false"
  ];
  // EIS RSS links use law flags (for example fz44=on). Do not send the
  // extended-search table pagination parameter recordsPerPage to the RSS endpoint.
  if (normalizedFilters.fz === "44") eisParams.push("fz44=on");
  else if (normalizedFilters.fz === "223") eisParams.push("fz223=on");
  else if (normalizedFilters.fz === "615") eisParams.push("fz615=on");
  else if (normalizedFilters.fz === "all") { eisParams.push("fz44=on"); eisParams.push("fz223=on"); eisParams.push("fz615=on"); }
  var eisPages = Number(PropertiesService.getScriptProperties().getProperty("EIS_RSS_PAGES") || 1);
  eisPages = Math.max(1, Math.min(5, Math.floor(eisPages || 3)));
  var eisUrls = [];
  for (var ep=1; ep<=eisPages; ep++) eisUrls.push(EIS_RSS_BASE_ + "?" + eisParams.concat(["pageNumber="+ep]).join("&"));
  var eisUrl = eisUrls[0];
  var batch = [];
  var batchKeys = [];
  if (genUrl) {
    batch.push({
      url: genUrl,
      method: "get",
      headers: { Accept: "application/json", "User-Agent": "STROY-PODRYAD/1.0" },
      muteHttpExceptions: true,
      followRedirects: true,
      timeoutSeconds: TENDER_HTTP_TIMEOUT_SECONDS_
    });
    batchKeys.push("gentender");
  } else {
    sources.gentender.message = "Для выбранного 615-ПП GenTender не заявляет отдельный фильтр; используем ЕИС.";
  }
  // ЕИС запускается отдельной группой ниже: её нестабильный RSS не должен
  // срывать обработку быстрых API GenTender и Тендика.
  if (tendikUrl) {
    batch.push({ url: tendikUrl, method: "get", headers: { Accept: "application/json", Authorization: "Bearer " + String(PropertiesService.getScriptProperties().getProperty("TENDIK_API_KEY") || "").trim(), "User-Agent": "STROY-PODRYAD/1.0" }, muteHttpExceptions: true, followRedirects: true, timeoutSeconds: TENDER_HTTP_TIMEOUT_SECONDS_ });
    batchKeys.push("tendik");
  } else {
    sources.tendik.message = "Не подключён: добавь TENDIK_API_KEY в Script Properties";
  }

  var batchStartedAt = Date.now();
  var batchResponses = null;
  var batchError = "";
  try {
    batchResponses = UrlFetchApp.fetchAll(batch);
  } catch (parallelError) {
    batchError = parallelError && parallelError.message ? parallelError.message : String(parallelError);
  }

  if (batchResponses) {
    for (var bi = 0; bi < batchResponses.length; bi++) {
      var sourceKey = batchKeys[bi];
      var response = batchResponses[bi];
      try {
        if (sourceKey === "gentender") {
          var genPayload = tenderParseJsonResponse_(response);
          var genRows = tenderExtractGenTenderRows_(genPayload);
          genRows = genRows.filter(function(item) { return tenderMatchesFilters_(item, normalizedFilters); });
          genRows.forEach(function(item) { results.push(item); });
          sources.gentender.ok = true;
          sources.gentender.count = genRows.length;
          sources.gentender.message = "Публичный REST API, без ключа";
        } else if (sourceKey === "tendik") {
          var tdPayload = tenderParseTendikResponse_(response);
          var tdRows = tdPayload.tenders.filter(function(item) { return tenderMatchesFilters_(item, normalizedFilters); });
          tdRows.forEach(function(item) { results.push(item); });
          sources.tendik.ok = true;
          sources.tendik.count = tdRows.length;
          sources.tendik.total = tdPayload.total;
          sources.tendik.message = "Тендик API; получено " + tdRows.length + " из " + tdPayload.total;
        } else if (sourceKey === "eis") {
          var eisPayload = tenderParseEisRssResponse_(response, eisUrl);
          var eisRows = eisPayload.tenders.filter(function(item) { return tenderMatchesFilters_(item, normalizedFilters); });
          eisRows.forEach(function(item) { results.push(item); });
          sources.eis.ok = true;
          sources.eis.count = Number(sources.eis.count || 0) + eisRows.length;
          sources.eis.pagesLoaded = Number(sources.eis.pagesLoaded || 0) + 1;
          sources.eis.message = "Официальная RSS-лента ЕИС; страниц получено: " + sources.eis.pagesLoaded;
          sources.eis.url = eisPayload.url;
        }
      } catch (sourceError) {
        var sourceMessage = sourceError && sourceError.message ? sourceError.message : String(sourceError);
        sources[sourceKey].message = sourceMessage;
        sources[sourceKey].httpError = sourceMessage;
      }
    }
    // REST and MCP are two public interfaces of GenTender. If REST is rejected,
    // try the documented MCP search tool before marking the provider unavailable.
    if (genUrl && !sources.gentender.ok) {
      try {
        var mcpStarted = Date.now();
        var mcpRows = genTenderMcpSearch_(normalizedFilters).filter(function(item) {
          return tenderMatchesFilters_(item, normalizedFilters);
        });
        mcpRows.forEach(function(item) { results.push(item); });
        sources.gentender.ok = true;
        sources.gentender.count = mcpRows.length;
        sources.gentender.mode = "MCP fallback";
        sources.gentender.message = "REST недоступен; результат получен через MCP. " + (sources.gentender.httpError || "");
        sources.gentender.elapsedMs = Date.now() - mcpStarted;
      } catch (mcpError) {
        sources.gentender.message = (sources.gentender.httpError ? "REST: " + sources.gentender.httpError + "; " : "") + "MCP: " + (mcpError.message || String(mcpError));
        errors.push("GenTender: " + sources.gentender.message);
      }
    } else if (!sources.gentender.ok && sources.gentender.message !== "Не проверен") {
      errors.push("GenTender: " + sources.gentender.message);
    }
    if (!sources.eis.ok && sources.eis.message !== "Не проверен") errors.push("ЕИС: " + sources.eis.message);
    if (!sources.tendik.ok && sources.tendik.message !== "Не проверен") errors.push("Тендик: " + sources.tendik.message);
  } else {
    // The GenTender/Tendik group can fail independently of EIS. Retry each configured API
    // source separately so one provider cannot discard the other provider result.
    if (genUrl) {
      try {
        var retryPayload = tenderFetchJson_(genUrl);
        var retryRows = tenderExtractGenTenderRows_(retryPayload).filter(function(item) {
          return tenderMatchesFilters_(item, normalizedFilters);
        });
        retryRows.forEach(function(item) { results.push(item); });
        sources.gentender.ok = true;
        sources.gentender.count = retryRows.length;
        sources.gentender.message = "Получено отдельным повторным запросом после сбоя общей группы";
      } catch (retryError) {
        var retryMessage = retryError && retryError.message ? retryError.message : String(retryError);
        try {
          var retryMcpRows = genTenderMcpSearch_(normalizedFilters).filter(function(item) {
            return tenderMatchesFilters_(item, normalizedFilters);
          });
          retryMcpRows.forEach(function(item) { results.push(item); });
          sources.gentender.ok = true;
          sources.gentender.count = retryMcpRows.length;
          sources.gentender.mode = "MCP fallback";
          sources.gentender.message = "REST повторно не ответил (" + retryMessage + "); результат получен через MCP.";
        } catch (retryMcpError) {
          sources.gentender.message = "Параллельный запрос: " + batchError + "; REST повтор: " + retryMessage + "; MCP: " + (retryMcpError.message || String(retryMcpError));
          errors.push("GenTender: " + sources.gentender.message);
        }
      }
    }
    // Ошибка общей группы GenTender/Тендик не определяет состояние ЕИС.
    // ЕИС проверяется независимым запросом ниже.
    if (tendikUrl) {
      try {
        var tendikRetryResponse = UrlFetchApp.fetch(tendikUrl, {
          method: "get",
          headers: { Accept: "application/json", Authorization: "Bearer " + String(PropertiesService.getScriptProperties().getProperty("TENDIK_API_KEY") || "").trim(), "User-Agent": "STROY-PODRYAD/1.0" },
          muteHttpExceptions: true, followRedirects: true, timeoutSeconds: TENDER_HTTP_TIMEOUT_SECONDS_
        });
        var tendikRetry = tenderParseTendikResponse_(tendikRetryResponse);
        var tendikRetryRows = tendikRetry.tenders.filter(function(item) { return tenderMatchesFilters_(item, normalizedFilters); });
        tendikRetryRows.forEach(function(item) { results.push(item); });
        sources.tendik.ok = true;
        sources.tendik.count = tendikRetryRows.length;
        sources.tendik.total = tendikRetry.total;
        sources.tendik.message = "Получено отдельным повторным запросом; " + tendikRetryRows.length + " из " + tendikRetry.total;
      } catch (tendikRetryError) {
        sources.tendik.message = "Параллельный запрос: " + batchError + "; повтор: " + (tendikRetryError.message || String(tendikRetryError));
        errors.push("Тендик: " + sources.tendik.message);
      }
    }
  }

  // ЕИС RSS проверяется отдельно от GenTender/Тендика. Таймаут ЕИС теперь
  // отражается только на ЕИС и не может оставить Тендик в состоянии "Не проверен".
  var eisBatchResponses = null;
  var eisBatchError = "";
  try {
    var eisRequests = eisUrls.map(function(eisPageUrl) {
      return {
        url: eisPageUrl,
        method: "get",
        headers: { Accept: "application/rss+xml, application/xml, text/xml, */*", "User-Agent": "Mozilla/5.0 STROY-PODRYAD" },
        muteHttpExceptions: true,
        followRedirects: true,
        timeoutSeconds: 6
      };
    });
    eisBatchResponses = UrlFetchApp.fetchAll(eisRequests);
  } catch (eisParallelError) {
    eisBatchError = eisParallelError && eisParallelError.message ? eisParallelError.message : String(eisParallelError);
  }
  if (eisBatchResponses) {
    for (var ei = 0; ei < eisBatchResponses.length; ei++) {
      try {
        var eisPayload = tenderParseEisRssResponse_(eisBatchResponses[ei], eisUrls[ei]);
        var eisRows = eisPayload.tenders.filter(function(item) { return tenderMatchesFilters_(item, normalizedFilters); });
        eisRows.forEach(function(item) { results.push(item); });
        sources.eis.ok = true;
        sources.eis.count = Number(sources.eis.count || 0) + eisRows.length;
        sources.eis.pagesLoaded = Number(sources.eis.pagesLoaded || 0) + 1;
        sources.eis.message = "Официальная RSS-лента ЕИС; страниц получено: " + sources.eis.pagesLoaded;
        sources.eis.url = eisPayload.url;
      } catch (eisSourceError) {
        var eisSourceMessage = eisSourceError && eisSourceError.message ? eisSourceError.message : String(eisSourceError);
        sources.eis.message = eisSourceMessage;
        sources.eis.httpError = eisSourceMessage;
      }
    }
  } else {
    sources.eis.message = "ЕИС RSS не ответила на отдельный запрос: " + (eisBatchError || "таймаут");
  }

  // If the direct RSS URL is rejected quickly (e.g. EIS requires generated feed params),
  // discover the official RSS URL. Discovery and second feed request are also bounded.
  var eisMessageForFallback = String(sources.eis.message || "");
  var shouldDiscoverEisRss = /HTTP 404|HTTP 400|не RSS\/XML/i.test(eisMessageForFallback);
  if (!sources.eis.ok && eisBatchResponses && shouldDiscoverEisRss) {
    try {
      var eisFallback = tenderFetchEisRssFallback_(query, normalizedFilters.fz);
      var fallbackRows = eisFallback.tenders.filter(function(item) { return tenderMatchesFilters_(item, normalizedFilters); });
      fallbackRows.forEach(function(item) { results.push(item); });
      sources.eis.ok = true;
      sources.eis.count = fallbackRows.length;
      sources.eis.message = "Официальная RSS-лента ЕИС (ссылка получена со страницы поиска)";
      sources.eis.url = eisFallback.url;
      errors = errors.filter(function(message) { return message.indexOf("ЕИС:") !== 0; });
    } catch (fallbackError) {
      sources.eis.message = (sources.eis.message || "RSS недоступна") + "; резервный запрос: " + (fallbackError.message || String(fallbackError));
      errors = errors.filter(function(message) { return message.indexOf("ЕИС:") !== 0; });
      errors.push("ЕИС: " + sources.eis.message);
    }
  }

  if (!sources.tendik.ok && sources.tendik.message === "Не проверен") {
    sources.tendik.message = "Запрос к Тендику не был обработан. Проверь развертывание серверного кода и наличие TENDIK_API_KEY в свойствах этого GAS-проекта.";
    errors.push("Тендик: " + sources.tendik.message);
  }
  if (!sources.eis.ok && errors.indexOf("ЕИС: " + sources.eis.message) === -1) {
    errors.push("ЕИС: " + sources.eis.message);
  }

  var sourceFetchElapsedMs = Date.now() - batchStartedAt;

  // Merge duplicates by procurement number, preserving all origins.
  var merged = {};
  var order = [];
  results.forEach(function(item) {
    var key = item.regNumber ? "N:" + item.regNumber : "T:" + String(item.title || "").toLowerCase() + "|" + String(item.customer || "").toLowerCase() + "|" + String(item.amount || "");
    if (!merged[key]) { merged[key] = item; order.push(key); }
    else merged[key] = tenderMergeSources_(merged[key], item);
  });
  var tenders = order.map(function(key) { return tenderApplyEvaluation_(merged[key]); });
  // Cache merged records so detail fallback retains all source attributions.
  tenders.forEach(function(item) {
    var detailCache = { success: true, tender: item };
    try {
      if (item.regNumber) cache.put("SP_TENDER_ITEM_V2_" + crmAdminHash_(item.regNumber), JSON.stringify(detailCache), 21600);
      if (item.tendikSource && item.tendikId) cache.put("SP_TENDER_ITEM_V2_TD_" + crmAdminHash_(item.tendikSource + ":" + item.tendikId), JSON.stringify(detailCache), 21600);
    } catch (cacheError) {}
  });
  tenders.forEach(function(item) {
    if (!item.link && item.regNumber) item.link = tenderMakeEisLink_(item.regNumber);
  });
  tenders.sort(function(a,b) {
    var scoreDiff = Number(b.score || 0) - Number(a.score || 0);
    if (scoreDiff) return scoreDiff;
    var da = tenderDateText_(a.deadline), db = tenderDateText_(b.deadline);
    if (da && db && da !== db) return da.localeCompare(db);
    return (tenderMoneyNumber_(b.amount) || 0) - (tenderMoneyNumber_(a.amount) || 0);
  });
  if (tenders.length > 200) tenders = tenders.slice(0, 200);

  var successfulAutomatedSources = (sources.gentender.ok ? 1 : 0) + (sources.eis.ok ? 1 : 0) + (sources.tendik.ok ? 1 : 0);
  var result = {
    success: successfulAutomatedSources > 0,
    tenders: tenders,
    count: tenders.length,
    sources: sources,
    warnings: errors,
    fromDate: normalizedFilters.periodDays ? (function(){ var d=new Date(); d.setDate(d.getDate()-normalizedFilters.periodDays); return Utilities.formatDate(d, MOSCOW_TZ, "dd.MM.yyyy"); })() : "—",
    toDate: Utilities.formatDate(new Date(), MOSCOW_TZ, "dd.MM.yyyy"),
    requestCount: (sources.gentender.ok ? 1 : 0) + (sources.eis.ok ? 1 : 0) + (sources.tendik.ok ? 1 : 0),
    elapsedMs: Date.now() - searchStartedAt,
    sourceFetchElapsedMs: sourceFetchElapsedMs,
    cached: false,
    message: successfulAutomatedSources ? "Поиск завершён." : "Не удалось получить данные из автоматических источников. Подробности указаны по каждому источнику.",
    diagnostic: errors.join("\n")
  };
  var serialized = JSON.stringify(result);
  if (serialized.length < 90000) { try { cache.put(cacheKey, serialized, 300); } catch (e) {} }
  return result;
}

/**
 * Расширенный поиск несколькими тематическими запросами. Использует тот же
 * проверенный поиск и те же источники; результаты объединяются по номеру закупки.
 * Ограничение запросов защищает квоты UrlFetch и длительность выполнения GAS.
 */
function searchTenders_(filters) {
  filters = filters || {};
  if (filters.expandSearch !== true) return searchTendersSingle_(filters);
  var baseQuery = String(filters.query || "").trim();
  if (!baseQuery) throw new Error("Введи тему строительных работ для расширенного поиска.");
  // FAST expanded search: GenTender/EIS use the main phrase; Tendik receives q_any
  // with the construction-related alternatives in one request to preserve API quota.
  var terms = [
    baseQuery,
    "строительство зданий и сооружений",
    "капитальный ремонт зданий и многоквартирных домов",
    "реконструкция объектов капитального строительства",
    "строительно-монтажные и общестроительные работы",
    "монолитные железобетонные работы",
    "кладка кирпича и стеновых блоков",
    "инженерные сети электроснабжение водоснабжение отопление",
    "ремонт кровли фасадов отделка благоустройство"
  ];
  var seen = {};
  terms = terms.filter(function(term) {
    var key = String(term || "").toLowerCase().replace(/\s+/g, " ").trim();
    if (!key || seen[key]) return false;
    seen[key] = true;
    return true;
  }).slice(0, 9);
  var combined = Object.assign({}, filters, {
    query: baseQuery,
    expandedTerms: terms,
    expandSearch: false,
  });
  var result = searchTendersSingle_(combined);
  result.expandedSearch = true;
  result.searchTerms = terms;
  result.message = result.success
    ? "Расширенный поиск завершён: GenTender и ЕИС проверили основной запрос, Тендик — основной и дополнительные строительные направления."
    : result.message;
  return result;
}

function tenderFetchTendikDetails_(source, procedureId, fallback) {
  var key = String(PropertiesService.getScriptProperties().getProperty("TENDIK_API_KEY") || "").trim();
  if (!key) throw new Error("Тендик API не подключён: отсутствует TENDIK_API_KEY.");
  source = tenderSafeText_(source, 80);
  procedureId = tenderSafeText_(procedureId, 120);
  if (!source || !procedureId) throw new Error("Не переданы источник и ID закупки Тендика.");
  var url = "https://tendik.ru/api/v1/tendery/" + encodeURIComponent(source) + "/" + encodeURIComponent(procedureId);
  var response = UrlFetchApp.fetch(url, {
    method: "get",
    headers: { Accept: "application/json", Authorization: "Bearer " + key, "User-Agent": "STROY-PODRYAD/1.0" },
    muteHttpExceptions: true,
    followRedirects: true,
    timeoutSeconds: TENDER_HTTP_TIMEOUT_SECONDS_
  });
  var status = response.getResponseCode();
  var body = response.getContentText("UTF-8") || "";
  if (status < 200 || status >= 300) throw new Error("Тендик: HTTP " + status + (body ? "; " + tenderResponseExcerpt_(body) : ""));
  var payload;
  try { payload = JSON.parse(body); } catch (e) { throw new Error("Тендик вернул некорректную карточку: " + tenderResponseExcerpt_(body)); }
  if (!payload || (typeof payload !== "object" && !Array.isArray(payload))) throw new Error("Тендик вернул пустую карточку.");
  if (payload.error) throw new Error("Тендик: " + tenderSafeText_(payload.error.message || payload.error, 400));

  var row = payload.tender || payload.item || payload.data || payload;
  if (row && row.tender) row = row.tender;
  if (Array.isArray(row)) row = row[0] || {};
  var normalized = tenderNormalizeTendik_(row);
  if (!normalized && fallback) {
    normalized = {};
    Object.keys(fallback).forEach(function(k) { normalized[k] = fallback[k]; });
  }
  if (!normalized) throw new Error("В карточке Тендика не найдено название закупки.");
  if (fallback) normalized = tenderMergeSources_(normalized, fallback);
  if (!normalized.link && normalized.regNumber) normalized.link = tenderMakeEisLink_(normalized.regNumber);

  var detailsRow = row.details || row.card || row;
  var rawDocuments = detailsRow.documents || detailsRow.docs || payload.documents || [];
  var documents = Array.isArray(rawDocuments) ? rawDocuments.map(function(doc) {
    doc = doc || {};
    var rawFiles = doc.files || doc.attachments || [];
    return {
      name: tenderSafeText_(doc.name || doc.title || doc.file_name || "Документ", 500),
      date: tenderSafeText_(doc.date || doc.published || "", 40),
      revision: tenderSafeText_(doc.revision || doc.version || "", 80),
      files: Array.isArray(rawFiles) ? rawFiles.map(function(file) {
        file = file || {};
        return { name: tenderSafeText_(file.name || file.title || file.file_name || "Открыть файл", 500), url: tenderSafeText_(file.url || file.link || file.href || "", 1500) };
      }).filter(function(file) { return /^https:\/\//i.test(file.url); }) : []
    };
  }) : [];

  normalized.details = {
    detailSource: "Тендик API",
    detailsNote: "Подробная карточка получена через Тендик. Проверь условия и документы по первоисточнику перед принятием решения.",
    description: tenderSafeText_(detailsRow.description || detailsRow.object || detailsRow.object_name || detailsRow.purchaseObjectInfo || detailsRow.name || "", 6000),
    customer: tenderSafeText_(detailsRow.customer || detailsRow.customer_name || normalized.customer || "", 500),
    customerInn: tenderSafeText_(detailsRow.customer_inn || detailsRow.inn || detailsRow.inn_customer || "", 20),
    customerAddress: tenderSafeText_(detailsRow.customer_address || detailsRow.address || "", 500),
    amount: tenderMoneyNumber_(detailsRow.nmck != null ? detailsRow.nmck : (detailsRow.amount != null ? detailsRow.amount : normalized.amount)),
    deadline: tenderDateText_(detailsRow.offer_deadline || detailsRow.deadline || detailsRow.deadline_date || normalized.deadline),
    startDate: tenderDateText_(detailsRow.start_date || detailsRow.application_start || ""),
    procedure: tenderSafeText_(detailsRow.deal || detailsRow.procedure || detailsRow.type || normalized.procedure || "", 200),
    platform: tenderSafeText_(detailsRow.etp_name || detailsRow.etp || detailsRow.platform || normalized.platform || "", 200),
    platformUrl: tenderSafeText_(detailsRow.etp_url || detailsRow.platform_url || "", 1500),
    okpd: tenderSafeText_(detailsRow.okpd2 || detailsRow.okpd || normalized.okpd || "", 100),
    eisStatus: tenderSafeText_(detailsRow.status || detailsRow.status_name || normalized.eisStatus || "", 200),
    requirements: tenderSafeText_(detailsRow.requirements || detailsRow.participant_requirements || "", 3000),
    restrictions: tenderSafeText_(detailsRow.restrictions || detailsRow.prohibitions || "", 3000),
    advantages: tenderSafeText_(detailsRow.advantages || detailsRow.preferences || "", 1500),
    place: tenderSafeText_(detailsRow.place || detailsRow.delivery_place || detailsRow.execution_place || "", 1000),
    securityApplication: tenderMoneyNumber_(detailsRow.security_application || detailsRow.application_security),
    securityContract: tenderMoneyNumber_(detailsRow.security_contract || detailsRow.contract_security),
    securityGuarantee: tenderMoneyNumber_(detailsRow.security_guarantee || detailsRow.guarantee_security),
    documents: documents,
    documentsUrl: tenderSafeText_(detailsRow.documents_url || detailsRow.docs_url || "", 1500),
    eisCardUrl: normalized.link && /zakupki\.gov\.ru/i.test(normalized.link) ? normalized.link : ""
  };
  return normalized;
}

function tenderParseEisPublicPage_(html) {
  var source = String(html || "");
  var clean = source.replace(/<script[\s\S]*?<\/script>/gi, " ").replace(/<style[\s\S]*?<\/style>/gi, " ");
  var pairs = {};
  var rowRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi, rowMatch;
  while ((rowMatch = rowRe.exec(clean)) !== null) {
    var cells = [], cellRe = /<(?:th|td)\b[^>]*>([\s\S]*?)<\/(?:th|td)>/gi, cellMatch;
    while ((cellMatch = cellRe.exec(rowMatch[1])) !== null) cells.push(tenderPlainText_(cellMatch[1]));
    if (cells.length >= 2 && cells[0] && cells[1]) pairs[cells[0].replace(/[:：]$/, "").toLowerCase()] = cells[1];
  }
  var dtRe = /<dt\b[^>]*>([\s\S]*?)<\/dt>\s*<dd\b[^>]*>([\s\S]*?)<\/dd>/gi, dtMatch;
  while ((dtMatch = dtRe.exec(clean)) !== null) pairs[tenderPlainText_(dtMatch[1]).replace(/[:：]$/, "").toLowerCase()] = tenderPlainText_(dtMatch[2]);
  var text = tenderPlainText_(clean.replace(/<\/(?:tr|p|div|li|h[1-6]|dt|dd)>/gi, " | "));
  function pick(keys, regex) {
    for (var i=0;i<keys.length;i++) if (pairs[keys[i]]) return tenderSafeText_(pairs[keys[i]], 1000);
    if (regex) { var m=text.match(regex); if(m&&m[1]) return tenderSafeText_(m[1],1000); }
    return "";
  }
  var customer = pick(["заказчик","наименование заказчика","организация заказчика"], /(?:Наименование заказчика|Заказчик)\s*[:：]?\s*([^|]{3,300})/i);
  var inn = pick(["инн заказчика","инн"], /ИНН(?: заказчика)?\s*[:№]?\s*(\d{10}(?:\d{2})?)/i);
  var amountText = pick(["начальная (максимальная) цена контракта","начальная цена контракта","начальная (максимальная) цена","нмцк"], /(?:Начальная\s*\(максимальная\)\s*цена[^|]{0,40}|НМЦК)\s*[:：]?\s*([\d\s\u00a0,.]+\s*(?:руб\.?|₽)?)/i);
  var deadline = pick(["дата и время окончания срока подачи заявок","дата окончания срока подачи заявок","окончание подачи заявок"], /(?:окончания срока подачи заявок|окончание подачи заявок)\s*[:：]?\s*(\d{2}\.\d{2}\.\d{4}(?:\s+\d{2}:\d{2})?)/i);
  var procedure = pick(["способ определения поставщика (подрядчика, исполнителя)","способ определения поставщика","способ закупки"], /Способ определения поставщика[^|]*?[:：]?\s*([^|]{3,200})/i);
  var okpd = pick(["окпд2","код окпд2"], /ОКПД2?\s*[:№]?\s*([\d.]{5,20})/i);
  var status = pick(["статус закупки","статус"], /Статус закупки\s*[:：]?\s*([^|]{3,120})/i);
  var region = pick(["место поставки товара, выполнения работы или оказания услуги","место поставки","место выполнения работ"], /(?:Место поставки|Место выполнения работ)\s*[:：]?\s*([^|]{3,300})/i);
  var description = pick(["объект закупки","наименование объекта закупки"], /Объект закупки\s*[:：]?\s*([^|]{3,1200})/i);
  var docsUrl = "";
  var docMatch = clean.match(/href\s*=\s*["']([^"']*\/epz\/order\/notice\/[^"']*\/view\/documents\.html\?[^"']*regNumber=[^"']+)["']/i);
  if (docMatch) { docsUrl = docMatch[1].replace(/&amp;/gi,"&"); if(docsUrl.charAt(0)==="/")docsUrl="https://zakupki.gov.ru"+docsUrl; }
  return {customer:customer,customerInn:inn.replace(/\D/g,""),amount:tenderMoneyNumber_(amountText),deadline:tenderDateText_(deadline),procedure:procedure,okpd:okpd,eisStatus:status,region:region,description:description,documentsUrl:docsUrl,textLength:text.length};
}

function tenderFetchEisPublicDetails_(regNumber) {
  var base = "https://zakupki.gov.ru/epz/order/notice/view/common-info.html?regNumber=" + encodeURIComponent(regNumber);
  var print = "https://zakupki.gov.ru/epz/order/notice/printForm/view.html?regNumber=" + encodeURIComponent(regNumber);
  var requests = [base, print].map(function(url){ return {url:url,method:"get",headers:{Accept:"text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8","User-Agent":"Mozilla/5.0 (compatible; STROY-PODRYAD/2.0)"},muteHttpExceptions:true,followRedirects:true,timeoutSeconds:8}; });
  var responses = UrlFetchApp.fetchAll(requests);
  var html = "";
  responses.forEach(function(response){ if(response.getResponseCode()>=200 && response.getResponseCode()<300){ var body=response.getContentText("UTF-8"); if(body.length>html.length)html=body; } });
  if(!html || /captcha|доступ ограничен|cloudflare/i.test(tenderPlainText_(html).substring(0,1500))) throw new Error("Публичная карточка ЕИС временно недоступна для автоматического чтения.");
  var parsed=tenderParseEisPublicPage_(html);
  if(!parsed.customer && parsed.amount==null && !parsed.deadline && !parsed.procedure && !parsed.description) throw new Error("ЕИС открыла страницу, но не удалось распознать структурированные поля карточки.");
  var detailsUrl=base;
  return {id:regNumber,regNumber:regNumber,title:parsed.description||("Закупка "+regNumber),customer:parsed.customer,customerInn:parsed.customerInn,amount:parsed.amount,deadline:parsed.deadline,procedure:parsed.procedure,okpd:parsed.okpd,eisStatus:parsed.eisStatus,region:parsed.region,link:detailsUrl,sources:["ЕИС"],details:{detailSource:"Публичная карточка ЕИС (HTML)",detailsNote:"Поля прочитаны с публичной карточки ЕИС. ЕИС может менять разметку или ограничивать автоматические запросы; проверь сведения на официальной странице.",description:parsed.description,customer:parsed.customer,customerInn:parsed.customerInn,amount:parsed.amount,deadline:parsed.deadline,procedure:parsed.procedure,okpd:parsed.okpd,status:parsed.eisStatus,documentsUrl:parsed.documentsUrl,eisCardUrl:detailsUrl}};
}

function getTenderDetails_(regNumber, tendikSource, tendikId) {
  regNumber = String(regNumber || "").trim();
  tendikSource = tenderSafeText_(tendikSource || "", 80);
  tendikId = tenderSafeText_(tendikId || "", 120);
  var validRegNumber = /^[A-Za-zА-Яа-я0-9._/-]{5,100}$/.test(regNumber);
  if (!validRegNumber && !(tendikSource && tendikId)) throw new Error("У закупки нет корректного номера ЕИС или ID Тендика.");
  var cache = CacheService.getScriptCache();
  var detailIdentity = validRegNumber ? regNumber : ("TENDIK:" + tendikSource + ":" + tendikId);
  var cacheKey = "SP_TENDER_DETAIL_V2_" + crmAdminHash_(detailIdentity);
  var cached = cache.get(cacheKey);
  if (cached) { try { var cachedTender = JSON.parse(cached); if (cachedTender.score == null || !cachedTender.recommendation) tenderApplyEvaluation_(cachedTender); return { success: true, tender: cachedTender, cached: true }; } catch(e) { cache.remove(cacheKey); } }
  var itemCached = validRegNumber
    ? cache.get("SP_TENDER_ITEM_V2_" + crmAdminHash_(regNumber))
    : cache.get("SP_TENDER_ITEM_V2_TD_" + crmAdminHash_(tendikSource + ":" + tendikId));
  var fallback = null;
  if (itemCached) { try { var parsed = JSON.parse(itemCached); fallback = parsed.tender || parsed; } catch(e) {} }
  var providerError = "";
  if (tendikSource && tendikId) {
    try {
      var tendikDetail = tenderFetchTendikDetails_(tendikSource, tendikId, fallback);
      tenderApplyEvaluation_(tendikDetail);
      try { cache.put(cacheKey, JSON.stringify(tendikDetail), 3600); } catch (e) {}
      return { success: true, tender: tendikDetail, cached: false, source: "Тендик API" };
    } catch (tendikError) {
      providerError = "Тендик: " + (tendikError.message || String(tendikError));
    }
  }
  var eisPublic = null;
  if (validRegNumber) try {
    eisPublic = tenderFetchEisPublicDetails_(regNumber);
    if (fallback) { eisPublic = tenderMergeSources_(eisPublic, fallback); if(fallback.title)eisPublic.title=fallback.title; }
  } catch (eisError) { providerError = [providerError, "Публичная карточка ЕИС: " + (eisError.message || String(eisError))].filter(Boolean).join("; "); }
  try {
    if (!validRegNumber) throw new Error("Для карточки без номера ЕИС доступен только источник Тендик.");
    var detail = genTenderMcpDetails_(regNumber);
    if (fallback) detail = tenderMergeSources_(detail, fallback);
    if (eisPublic) detail = tenderMergeSources_(detail, eisPublic);
    if (!detail.link) detail.link = tenderMakeEisLink_(regNumber);
    tenderApplyEvaluation_(detail);
    try { cache.put(cacheKey, JSON.stringify(detail), 3600); } catch(e) {}
    return { success: true, tender: detail, cached: false, source: eisPublic ? "GenTender MCP + публичная карточка ЕИС" : "GenTender MCP" };
  } catch (error) {
    if (eisPublic) {
      tenderApplyEvaluation_(eisPublic);
      eisPublic.details.detailsNote += " Дополнительные агрегированные данные не получены: " + (error.message || String(error));
      try { cache.put(cacheKey, JSON.stringify(eisPublic), 3600); } catch(e) {}
      return {success:true,tender:eisPublic,cached:false,source:"Публичная карточка ЕИС (HTML)",warning:providerError};
    }
    if (fallback) {
      fallback.details = fallback.details || {};
      fallback.details.detailsNote = "Детальная карточка временно недоступна. Показываем данные поиска и ссылку на первоисточник.";
      fallback.details.customer = fallback.details.customer || fallback.customer || "";
      fallback.details.region = fallback.details.region || fallback.region || "";
      fallback.details.amount = fallback.details.amount != null ? fallback.details.amount : fallback.amount;
      fallback.details.deadline = fallback.details.deadline || fallback.deadline || "";
      fallback.details.procedure = fallback.details.procedure || fallback.procedure || "";
      fallback.details.okpd = fallback.details.okpd || fallback.okpd || "";
      fallback.details.eisStatus = fallback.details.eisStatus || fallback.eisStatus || "";
      return { success: true, tender: fallback, cached: true, warning: [providerError, error.message || String(error)].filter(Boolean).join("; ") };
    }
    throw new Error("Не удалось загрузить подробности. Открой первоисточник ЕИС. " + [providerError, error.message || String(error)].filter(Boolean).join("; "));
  }
}

function getTenders_() {
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureTendersSheet_(ss);
    var last = sheet.getLastRow();
    var tenders = [];
    if (last >= 2) {
      var indexes = tenderHeaderIndexes_(sheet);
      var data = sheet.getRange(2, 1, last - 1, sheet.getLastColumn()).getValues();
      function value(row, header) { return indexes[header] == null ? "" : row[indexes[header]]; }
      tenders = data.map(function(row) {
        var deadlineValue = value(row, "Дедлайн");
        var publishedValue = value(row, "Дата публикации");
        var item = {
          id: String(value(row, "ID") || ""),
          name: String(value(row, "Название") || ""),
          object: String(value(row, "Объект") || ""),
          status: String(value(row, "Статус") || "Новый"),
          deadline: deadlineValue instanceof Date ? Utilities.formatDate(deadlineValue, MOSCOW_TZ, "dd.MM.yyyy") : String(deadlineValue || ""),
          amount: String(value(row, "Сумма") || ""),
          comment: String(value(row, "Комментарий") || ""),
          regNumber: String(value(row, "РегНомер") || ""),
          fz: String(value(row, "ФЗ") || ""),
          customer: String(value(row, "Заказчик") || ""),
          link: String(value(row, "Ссылка") || ""),
          publishedAt: publishedValue instanceof Date ? Utilities.formatDate(publishedValue, MOSCOW_TZ, "dd.MM.yyyy") : String(publishedValue || ""),
          region: String(value(row, "Регион") || value(row, "Объект") || ""),
          okpd: String(value(row, "ОКПД2") || ""),
          procedure: String(value(row, "Способ закупки") || ""),
          platform: String(value(row, "Площадка") || ""),
          eisStatus: String(value(row, "Статус ЕИС") || ""),
          sources: String(value(row, "Источники") || ""),
          genTenderLink: String(value(row, "Ссылка GenTender") || ""),
          eisLink: String(value(row, "Ссылка ЕИС") || ""),
          score: value(row, "Оценка") === "" ? null : Number(value(row, "Оценка")),
          recommendation: String(value(row, "Рекомендация") || ""),
          recommendationReasons: String(value(row, "Причины оценки") || "").split("; ").filter(Boolean),
          riskFlags: String(value(row, "Флаги риска") || "").split("; ").filter(Boolean),
        };
        if (item.score == null || !item.recommendation) tenderApplyEvaluation_(item);
        return item;
      });
    }
    return { success: true, tenders: tenders };
  } catch (e) {
    return { success: false, message: e.message || String(e), tenders: [] };
  }
}
function saveTender_(data) {
  data = data || {};
  var name = String(data.name || data.title || "").trim().substring(0, 1000);
  if (!name) throw new Error("Укажи название тендера.");
  if (data.score == null || !data.recommendation) tenderApplyEvaluation_(data);

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureTendersSheet_(ss);
    var indexes = tenderHeaderIndexes_(sheet);
    var regNumber = String(data.regNumber || "").trim();

    if (sheet.getLastRow() >= 2) {
      var existingValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues();
      function existingValue(row, header) { return indexes[header] == null ? "" : String(row[indexes[header]] || "").trim(); }
      var customerKey = String(data.customer || "").trim().toLowerCase();
      var titleKey = name.toLowerCase().replace(/\s+/g, " ");
      for (var i = 0; i < existingValues.length; i++) {
        var existingNumber = existingValue(existingValues[i], "РегНомер");
        var existingTitle = existingValue(existingValues[i], "Название").toLowerCase().replace(/\s+/g, " ");
        var existingCustomer = existingValue(existingValues[i], "Заказчик").toLowerCase();
        var sameNumber = regNumber && existingNumber === regNumber;
        var sameManualCard = !regNumber && !existingNumber && titleKey && existingTitle === titleKey && customerKey && existingCustomer === customerKey;
        if (sameNumber || sameManualCard) {
          var existingId = existingValue(existingValues[i], "ID");
          return { success: true, duplicate: true, id: existingId, message: "Эта закупка уже есть в разделе «Мои тендеры»." };
        }
      }
    }

    var status = String(data.status || "Новый").trim();
    if (TENDER_STATUSES_.indexOf(status) === -1) throw new Error("Недопустимый статус тендера.");

    var id = "TND-" + Utilities.getUuid().substring(0, 8).toUpperCase();
    var deadline = String(data.deadline || "").trim();
    var deadlineValue = /^\d{4}-\d{2}-\d{2}$/.test(deadline) ? new Date(deadline + "T00:00:00") : deadline;
    var row = Array(sheet.getLastColumn()).fill("");
    function put(header, value) { if (indexes[header] != null) row[indexes[header]] = value == null ? "" : value; }

    var region = String(data.region || data.object || "").trim();
    put("ID", id);
    put("Название", name);
    put("Объект", region);
    put("Статус", status);
    put("Дедлайн", deadlineValue);
    put("Сумма", data.amount == null ? "" : String(data.amount));
    put("Комментарий", String(data.comment || "").substring(0, 4000));
    put("РегНомер", regNumber);
    put("ФЗ", String(data.fz || ""));
    put("Заказчик", String(data.customer || "").substring(0, 500));
    put("Ссылка", String(data.link || "").substring(0, 1000));
    put("Дата публикации", String(data.publishedAt || ""));
    put("Регион", region);
    put("ОКПД2", String(data.okpd || ""));
    put("Способ закупки", String(data.procedure || ""));
    put("Площадка", String(data.platform || ""));
    put("Статус ЕИС", String(data.eisStatus || ""));
    put("Источники", Array.isArray(data.sources) ? data.sources.join(", ") : String(data.sources || ""));
    put("Ссылка GenTender", String(data.genTenderLink || ""));
    put("Ссылка ЕИС", String(data.eisLink || ""));
    put("Дата обновления", new Date());
    put("Оценка", data.score == null ? "" : Number(data.score));
    put("Рекомендация", String(data.recommendation || ""));
    put("Причины оценки", Array.isArray(data.recommendationReasons) ? data.recommendationReasons.join("; ") : String(data.recommendationReasons || ""));
    put("Флаги риска", Array.isArray(data.riskFlags) ? data.riskFlags.join("; ") : String(data.riskFlags || ""));

    sheet.appendRow(row);
    return { success: true, id: id, message: "Тендер добавлен." };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}


function updateTenderStatus_(tenderId, newStatus) {
  tenderId = String(tenderId || "").trim();
  newStatus = String(newStatus || "").trim();
  if (!tenderId) throw new Error("Не указан ID тендера.");
  if (TENDER_STATUSES_.indexOf(newStatus) === -1) throw new Error("Недопустимый статус тендера.");

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var sheet = ensureTendersSheet_(ss);
    var indexes = tenderHeaderIndexes_(sheet);
    var idColumn = indexes["ID"];
    var statusColumn = indexes["Статус"];
    var last = sheet.getLastRow();
    if (last < 2) throw new Error("Тендер не найден.");
    var ids = sheet.getRange(2, idColumn + 1, last - 1, 1).getDisplayValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || "").trim() === tenderId) {
        sheet.getRange(i + 2, statusColumn + 1).setValue(newStatus);
        return { success: true, id: tenderId, status: newStatus };
      }
    }
    throw new Error("Тендер не найден.");
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}/************************************************************
 * Пакет: сводка + документы + тендеры + экспорт
 * Добавить в crmAdminCall:
 *   getObjectSummary: getObjectSummary_,
 *   getObjectHistory: getObjectHistory_,
 *   exportTimesheet: exportTimesheet_
 ************************************************************/

/**
 * Сводка по объекту: сотрудники и фактические часы.
 */
function getObjectSummary_(objectName) {
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);

    var empSheet = ensureEmployeesSheet_(ss);
    var empLast = empSheet.getLastRow();
    var employees = [];
    if (empLast >= 2) {
      employees = empSheet.getRange(2, 1, empLast - 1, 12).getValues().filter(function(r) {
        return String(r[5] || "").trim() === String(objectName || "").trim() && String(r[6] || "") === "Работает";
      });
    }

    var tsSheet = ensureTimesheetSheet_(ss);
    var tsLast = tsSheet.getLastRow();
    var today = Utilities.formatDate(new Date(), "Europe/Moscow", "dd.MM.yyyy");
    var hoursToday = 0;
    var markedToday = 0;
    if (tsLast >= 2) {
      var marks = tsSheet.getRange(2, 1, tsLast - 1, 6).getValues();
      marks.forEach(function(r) {
        var d = r[0] instanceof Date ? Utilities.formatDate(r[0], "Europe/Moscow", "dd.MM.yyyy") : String(r[0] || "");
        if (d === today && String(r[3] || "").trim() === String(objectName).trim()) {
          var m = String(r[4] || "").match(/(\d+(?:[.,]\d+)?)/);
          markedToday++;
          if (m) hoursToday += Number(String(m[1]).replace(",", "."));
        }
      });
    }

    return {
      success: true,
      object: objectName,
      employees: employees.length,
      hoursToday: hoursToday,
      markedToday: markedToday
    };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/**
 * История объекта: последние отметки и документы.
 */
function getObjectHistory_(objectName) {
  try {
    var spreadsheetId = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
    if (!spreadsheetId) throw new Error("Не указан ID рабочей таблицы.");
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var events = [];

    var tsSheet = ensureTimesheetSheet_(ss);
    var tsLast = tsSheet.getLastRow();
    if (tsLast >= 2) {
      var marks = tsSheet.getRange(2, 1, tsLast - 1, 6).getValues();
      marks.forEach(function(r) {
        if (String(r[3] || "").trim() === String(objectName).trim()) {
          var d = r[0] instanceof Date ? Utilities.formatDate(r[0], "Europe/Moscow", "dd.MM.yyyy") : String(r[0]);
          events.push({ date: d, type: "Табель", text: (r[2] || "") + " · " + (r[4] || "") });
        }
      });
    }

    var docSheet = ensureDocsSheet_(ss);
    var docLast = docSheet.getLastRow();
    if (docLast >= 2) {
      var docs = docSheet.getRange(2, 1, docLast - 1, 5).getValues();
      docs.forEach(function(r) {
        if (String(r[1] || "").trim() === String(objectName).trim()) {
          var d = r[4] instanceof Date ? Utilities.formatDate(r[4], "Europe/Moscow", "dd.MM.yyyy") : "";
          events.push({ date: d, type: "Документ", text: r[2] || "" });
        }
      });
    }

    events.sort(function(a, b) { return String(b.date).localeCompare(String(a.date)); });
    return { success: true, events: events.slice(0, 30) };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/**
 * Экспорт табеля за период (возвращает CSV-текст).
 */
function exportTimesheet_(period, allowedObjects) {
  var res = getHoursSummary_(period || "month", allowedObjects);
  if (!res || !res.success) return res;
  function csvCell(value) {
    var text = String(value == null ? "" : value);
    if (/^[=+\-@\t\r]/.test(text)) text = "'" + text;
    return '"' + text.replace(/"/g, '""') + '"';
  }
  var lines = [["ID сотрудника","Сотрудник","Объект","Часы","Рабочих дней"].map(csvCell).join(";")];
  (res.rows || []).forEach(function(r) {
    // Excel (Russian locale) can auto-convert decimal hours like 17,5 into a date.
    // Emit a numeric formula for the hours column so Excel evaluates it as a number.
    var hours = Number(r.hours || 0);
    var hoursCell = isFinite(hours) ? "=" + String(hours).replace(".", ",") : "=0";
    lines.push([r.employeeId, r.name, r.object, hoursCell, r.days].map(csvCell).join(";"));
  });
  return { success: true, csv: lines.join("\r\n"), filename: "tabel_" + (period || "month") + ".csv", count:(res.rows||[]).length };
}




/************************************************************
 * STROY PODRYAD — STAGES 3–6: OPERATIONS / PTO / FINANCE / AI
 * Additive module. Existing candidate, mobile, calendar, MAX and
 * tender contracts are preserved. Run setupOperationsModules_ once.
 ************************************************************/
var SP_OPS_SCHEMAS_ = {
  tasks: { name: "Календарь задач", prefix: "TASK", headers: ["ID","Объект","Раздел","Этаж","Оси","Вид работ","Описание","Объём","Ед.","План начало","План окончание","Факт начало","Факт окончание","Статус","Приоритет","Ответственный","Комментарий","Создано","Обновлено","Автор","Период дня","Время с","Время до","Сотрудники","Назначения JSON","Порядок"] },
  taskMoves: { name: "История перемещений по задачам", prefix: "MOVE", headers: ["ID","Дата","Объект","ID сотрудника","ФИО","Старая задача","Новая задача","Роль","Автор","Создано"] },
  journal: { name: "Журнал работ", prefix: "WORK", headers: ["ID","Дата","Объект","Раздел","Этаж","Оси","Вид работ","Описание","Объём","Ед.","Погода","Температура","Прораб","Фото/ссылки","Примечание","Создано","Условия выполнения","Метод выполнения","Материалы/изделия","Испытания/контроль","Уполномоченный представитель","Должность представителя","Дата окончания работ"] },
  pto: { name: "Реестр ПТО", prefix: "PTO", headers: ["ID","Объект","Тип документа","Номер","Название","Дата","Статус","Ссылка","Раздел/работа","Примечание","Создано","Обновлено","Ответственный","Проверил","Дата проверки","Подраздел/оси","Дата подписания","Подписанты","Формат файла","Вид подписи"] },
  generalJournal: { name: "ОЖР — титульные сведения", prefix: "GJ", headers: ["ID","Объект","Номер журнала","Наименование объекта","Адрес объекта","Застройщик","Технический заказчик","Лицо, осуществляющее строительство","Генподрядчик","Проектировщик","Строительный контроль","Госстройнадзор","Разрешение на строительство","Дата начала работ","Дата окончания работ","Ответственный за ведение","Примечание","Создано","Обновлено"] },
  journalStaff: { name: "ОЖР — раздел 1", prefix: "GJS", headers: ["ID","Объект","Должность","ФИО","Организация","Дата начала работ","Дата окончания работ","Основание полномочий","Отметка о подписи","Примечание","Создано","Обновлено"] },
  journalSpecial: { name: "ОЖР — раздел 2", prefix: "GJ2", headers: ["ID","Объект","Наименование специального журнала","Номер","Дата выдачи","Организация","Ответственный представитель","Дата передачи","Кому передан","Отметка о получении","Примечание","Создано","Обновлено"] },
  journalControl: { name: "ОЖР — раздел 4", prefix: "GJ4", headers: ["ID","Объект","Дата","Организация строительного контроля","Представитель","Вид контроля","Место / оси / этаж","Результат / замечания","Срок устранения","Дата устранения","Ответственный","Ссылка на акт","Создано","Обновлено","Должность представителя","Подпись / отметка","Устранение подтвердил"] },
  journalState: { name: "ОЖР — раздел 6", prefix: "GJ6", headers: ["ID","Объект","Дата","Орган государственного надзора","ФИО инспектора","Мероприятие / проверка","Предписание / результат","Срок устранения","Дата устранения","Ссылка на акт / предписание","Примечание","Создано","Обновлено"] },
  aosr: { name: "Акты освидетельствования", prefix: "AOSR", headers: ["ID","Объект","Тип акта","Номер акта","Дата акта","Место работ","Работы, предъявленные к освидетельствованию","Проектная документация","Материалы и изделия","Документы соответствия","Дата начала работ","Дата окончания работ","Нормативные требования и проектные решения","Разрешение на последующие работы","Дополнительный пункт 1","Дополнительный пункт 2","Дополнительный пункт 3","Подписанты JSON","Ссылки на приложения","Статус","Ответственный","Примечание","Создано","Обновлено"] },
  geodesy: { name: "Геодезическая разбивочная основа и оси", prefix: "GEO", headers: ["ID","Объект","Тип документа","Номер","Дата","Участок / место","Наименование пункта / оси","Исходный пункт / ось","Система координат","Система высот","X","Y","Z / отметка","Проектная документация","Метод / прибор","Точность / контроль","Закрепление / описание","Представитель подрядчика","Представитель заказчика","Представитель проектировщика","Ссылка на схему / файл","Статус","Ответственный","Примечание","Создано","Обновлено"] },
  ptoAudit: { name: "История изменений ПТО", prefix: "PTOLOG", headers: ["ID","Объект","Тип записи","ID записи","Версия","Действие","Изменил","Дата изменения","Снимок JSON"] },
  contractors: { name: "Подрядчики и поставщики", prefix: "CTR", headers: ["ID","Тип","Наименование","ИНН","Контакт","Телефон","Email","Специализация","Регион","Статус","Рейтинг","Комментарий","Создано","Обновлено"] },
  materials: { name: "Материалы", prefix: "MAT", headers: ["ID","Наименование","Категория","Ед.","Мин. остаток","Активен","Создано","Обновлено"] },
  movements: { name: "Движение материалов", prefix: "MOV", headers: ["ID","Дата","Тип","Материал ID","Материал","Объект","Количество","Цена за ед.","Сумма","Поставщик ID","Документ","Комментарий","Автор","Создано","Объект-получатель"] },
  requests: { name: "Заявки на закупку", prefix: "REQ", headers: ["ID","Дата","Объект","Материал","Количество","Ед.","Нужно к","Статус","Ответственный","Комментарий","Создано","Обновлено"] },
  equipment: { name: "Оборудование и техника", prefix: "EQP", headers: ["ID","Наименование","Категория","Инв. номер","Объект","Статус","Ответственный","Стоимость","Комментарий","Создано","Обновлено"] },
  finance: { name: "Финансовые операции", prefix: "FIN", headers: ["ID","Дата","Тип","Категория","Объект","Контрагент","Сумма","Описание","Статус","Источник","Связанный ID","Автор","Создано"] },
  budgets: { name: "Бюджеты объектов", prefix: "BUD", headers: ["ID","Объект","Категория","План","Период","Комментарий","Обновлено"] },
  payrates: { name: "Ставки персонала", prefix: "RATE", headers: ["ID","ID сотрудника","ФИО","Объект","Тип ставки","Ставка","Действует с","Комментарий","Обновлено","Режим ставки","НДФЛ режим","Доп. тариф ОПС, %","НДФЛ база до CRM","База взносов до CRM","Год базы","Норма часов в месяц","Руководитель организации"] },
  payroll: { name: "Начисления зарплаты", prefix: "PAY", headers: ["ID","Период","ID сотрудника","ФИО","Объект","Часы","Дни","Тип ставки","Ставка","Начислено","Премия","Удержания","К выплате","Статус","ID финансовой операции","Комментарий","Создано","Обновлено","Режим ставки","НДФЛ режим","НДФЛ","НДФЛ база","На руки до авансов","Страховые взносы","База страховых взносов","Взносы на травматизм","Доп. тариф ОПС","Авансы","Переплата по авансам","Остаток к выплате","Полная стоимость","Учет налогов работодателя","Тариф травматизм, %","Доп. тариф ОПС, %","Резерв прочих затрат","Режим страховых взносов","Налоговый год","Нагрузка работодателя, %","НДФЛ удержан с авансов","НДФЛ остаток к удержанию","Руководитель организации"] },
  payrollAdvances: { name: "Авансы зарплаты", prefix: "ADV", headers: ["ID","Дата","Период","ID сотрудника","ФИО","Объект","Сумма","Статус","ID финансовой операции","Комментарий","Автор","Создано","НДФЛ удержан","ID финансовой операции НДФЛ"] },
  calculations: { name: "Расчёты ПТО", prefix: "CALC", headers: ["ID","Дата","Объект","Раздел расчёта","Наименование","Объём без запаса","Запас, %","Объём к заказу","Ед.","Формула","Данные JSON","Статус","Автор","Создано","Обновлено"] }
};
var SP_OPS_STATUSES_ = ["Новая","В работе","На проверке","Готово","Приостановлена","Отменена"];
var SP_PTO_STATUSES_ = ["Черновик","На проверке","Подписан","Отклонён","Архив"];
var SP_FIN_STATUSES_ = ["План","К оплате","Оплачено","Отменено"];

function spOpsText_(value, max) {
  var s = String(value == null ? "" : value).trim();
  return s.substring(0, max || 1000);
}
function spOpsNumber_(value, label, min, max, allowBlank) {
  if ((value === "" || value == null) && allowBlank) return "";
  var n = Number(String(value).replace(/\s/g, "").replace(",", "."));
  if (!isFinite(n) || n < (min == null ? 0 : min) || (max != null && n > max)) throw new Error("Проверь поле «" + label + "».");
  return n;
}
function spOpsIsoDate_(value, label, allowBlank) {
  var s = spOpsText_(value, 20);
  if (!s && allowBlank) return "";
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error("Поле «" + label + "»: укажи дату в формате ГГГГ-ММ-ДД.");
  var d = new Date(s + "T00:00:00Z");
  if (isNaN(d.getTime()) || Utilities.formatDate(d, "UTC", "yyyy-MM-dd") !== s) throw new Error("В поле «" + label + "» указана несуществующая дата.");
  return s;
}
function spOpsToday_() { return Utilities.formatDate(new Date(), MOSCOW_TZ, "yyyy-MM-dd"); }
function spOpsNormalizeObjectKey_(value) {
  var text = String(value == null ? "" : value);
  try { if (text.normalize) text = text.normalize("NFKC"); } catch (e) {}
  return text
    .replace(/\u00a0/g, " ")
    .replace(/[ёЁ]/g, function(ch) { return ch === "Ё" ? "Е" : "е"; })
    .toLowerCase()
    .replace(/^[\s]*(?:ж\s*к|жилой\s+комплекс|объект)[\s.:№-]*/i, "")
    .replace(/[«»„“”\"'`]/g, "")
    .replace(/[^a-zа-я0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function spOpsValidateObject_(value, allowBlank) {
  var name = spOpsText_(value, 250);
  if (!name && allowBlank) return "";
  if (!name) throw new Error("Укажи строительный объект.");

  var ss = spOpsSpreadsheet_();
  var sheet = ss.getSheetByName("Объекты");
  if (!sheet) throw new Error("Лист «Объекты» не найден. Сначала настрой справочник объектов.");
  var last = sheet.getLastRow();
  if (last < 2) throw new Error("В справочнике «Объекты» нет объектов.");

  var rows = sheet.getRange(2, 1, last - 1, 1).getDisplayValues()
    .map(function(r) { return String(r[0] || "").trim(); })
    .filter(Boolean);
  var key = spOpsNormalizeObjectKey_(name);
  var found = rows.find(function(item) {
    return spOpsNormalizeObjectKey_(item) === key;
  });

  // Допускаем уточнения вроде «Светский лес, Сочи» в справочнике,
  // но только когда совпадение по началу названия единственное.
  if (!found && key) {
    var related = rows.filter(function(item) {
      var rowKey = spOpsNormalizeObjectKey_(item);
      return rowKey.indexOf(key + " ") === 0 || key.indexOf(rowKey + " ") === 0;
    });
    if (related.length === 1) found = related[0];
  }

  if (!found) {
    throw new Error("Объект «" + name + "» не найден в справочнике «Объекты». Выбери объект из списка или проверь его название в справочнике.");
  }
  return found;
}
function spOpsSpreadsheet_() {
  var id = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROPERTY);
  if (!id) throw new Error("Не указан ID рабочей таблицы в свойствах скрипта.");
  return SpreadsheetApp.openById(id);
}
function spOpsEnsureSheet_(ss, key) {
  var schema = SP_OPS_SCHEMAS_[key];
  if (!schema) throw new Error("Неизвестный модуль данных: " + key);
  var sheet = ss.getSheetByName(schema.name);
  // Preserve existing production-task data while making the sheet easier to find.
  if (!sheet && key === "tasks") {
    sheet = ss.getSheetByName("Производственные задачи");
    if (sheet) sheet.setName(schema.name);
  }
  if (!sheet) sheet = ss.insertSheet(schema.name);
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getLastRow() > 0 ? sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(v){ return String(v || "").trim(); }) : [];
  if (!headers.length || headers.every(function(v){return !v;})) {
    sheet.getRange(1, 1, 1, schema.headers.length).setValues([schema.headers]);
    sheet.setFrozenRows(1);
    return sheet;
  }
  // Non-destructive schema migration: add only missing columns at the right edge.
  var missing = schema.headers.filter(function(h){ return headers.indexOf(h) === -1; });
  if (missing.length) sheet.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]);
  if (sheet.getFrozenRows() < 1) sheet.setFrozenRows(1);
  return sheet;
}
function spOpsEnsureAllSheets_() {
  var ss = spOpsSpreadsheet_();
  var report = [];
  Object.keys(SP_OPS_SCHEMAS_).forEach(function(key){
    var sh = spOpsEnsureSheet_(ss, key);
    report.push({key:key, sheet:sh.getName(), columns:sh.getLastColumn(), rows:Math.max(0, sh.getLastRow()-1)});
  });
  return {success:true, message:"Структура операционных модулей проверена. Существующие листы и данные сохранены.", sheets:report};
}
function setupOperationsModules_() {
  return spOpsEnsureAllSheets_();
}
function spOpsHeaderMap_(sheet) {
  var n = Math.max(sheet.getLastColumn(), 1);
  var h = sheet.getRange(1,1,1,n).getDisplayValues()[0];
  var map = {};
  h.forEach(function(v,i){ var key=String(v||"").trim(); if(key) map[key]=i; });
  return map;
}
function spOpsRead_(key) {
  var ss = spOpsSpreadsheet_();
  var sheet = spOpsEnsureSheet_(ss,key);
  var map = spOpsHeaderMap_(sheet);
  var last = sheet.getLastRow();
  if (last < 2) return {sheet:sheet,map:map,items:[]};
  var values = sheet.getRange(2,1,last-1,sheet.getLastColumn()).getDisplayValues();
  var items = values.map(function(row){
    var item = {};
    Object.keys(map).forEach(function(header){ item[header] = row[map[header]] || ""; });
    return item;
  }).filter(function(item){ return !!item.ID; });
  return {sheet:sheet,map:map,items:items};
}
function spOpsPut_(key, payload, required, maxLengths) {
  payload = payload || {};
  required = required || [];
  var clean = {};
  Object.keys(payload).forEach(function(k){
    var value = payload[k];
    clean[k] = typeof value === "string" ? spOpsText_(value, (maxLengths && maxLengths[k]) || 2000) : value;
  });
  required.forEach(function(k){ if (!spOpsText_(clean[k], 2000)) throw new Error("Заполни обязательное поле: " + k + "."); });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = spOpsSpreadsheet_();
    var schema = SP_OPS_SCHEMAS_[key];
    var sheet = spOpsEnsureSheet_(ss,key);
    var map = spOpsHeaderMap_(sheet);
    var id = spOpsText_(clean.id,100) || (schema.prefix + "-" + Utilities.getUuid().substring(0,8).toUpperCase());
    var rowIndex = -1;
    if (clean.id && sheet.getLastRow() >= 2 && map.ID != null) {
      var ids = sheet.getRange(2,map.ID+1,sheet.getLastRow()-1,1).getDisplayValues();
      for(var i=0;i<ids.length;i++){ if(String(ids[i][0]||"").trim()===id){ rowIndex=i+2; break; } }
    }
    var row = rowIndex > 0 ? sheet.getRange(rowIndex,1,1,sheet.getLastColumn()).getValues()[0] : Array(sheet.getLastColumn()).fill("");
    if (map.ID != null) row[map.ID] = id;
    Object.keys(clean).forEach(function(k){
      if (k === "id" || map[k] == null) return;
      row[map[k]] = clean[k] == null ? "" : clean[k];
    });
    if (map["Создано"] != null && !row[map["Создано"]]) row[map["Создано"]] = new Date();
    if (map["Обновлено"] != null) row[map["Обновлено"]] = new Date();
    if (rowIndex > 0) sheet.getRange(rowIndex,1,1,row.length).setValues([row]);
    else sheet.appendRow(row);
    spInvalidateOperationsCache_(key);
    return {success:true,id:id,updated:rowIndex>0,message:rowIndex>0?"Запись обновлена.":"Запись создана."};
  } finally { if(lock.hasLock()) lock.releaseLock(); }
}
function spOpsList_(key, objectName, limit) {
  var cacheKey="sp:ops-list:v1:"+String(key||"");
  var cached=spCacheGetJson_(cacheKey);
  var data=Array.isArray(cached)?cached:spOpsRead_(key).items;
  if(!Array.isArray(cached)) spCachePutJson_(cacheKey,data,25);
  var obj = spOpsText_(objectName,300);
  if (obj) data = data.filter(function(r){ return String(r["Объект"]||"").trim()===obj; });
  data.sort(function(a,b){ return String(b["Дата"]||b["План начало"]||b["Обновлено"]||b["Создано"]||"").localeCompare(String(a["Дата"]||a["План начало"]||a["Обновлено"]||a["Создано"]||"")); });
  return data.slice(0, Math.max(1,Math.min(Number(limit)||250,1000)));
}
function spOpsFindObjectById_(key, id) {
  var rows = spOpsRead_(key).items;
  var found = rows.find(function(r){ return String(r.ID)===String(id||""); });
  if (!found) throw new Error("Запись не найдена.");
  return String(found["Объект"]||"").trim();
}

// PTO CALCULATOR — persistent object-linked quantity calculations.
function spOpsGetPtoCalculations_(objectName) {
  try {
    var object = spOpsValidateObject_(objectName, false);
    var items = spOpsList_("calculations", object, 1000);
    return { success: true, items: items, count: items.length, object: object };
  } catch (e) {
    return { success: false, message: e.message || String(e), items: [] };
  }
}
function spOpsSavePtoCalculation_(data) {
  data = data || {};
  var object = spOpsValidateObject_(data.object, false);
  var category = spOpsText_(data.category, 100);
  var title = spOpsText_(data.title, 180);
  var unit = spOpsText_(data.unit, 30);
  var quantity = spOpsNumber_(data.quantity, "Объём без запаса", 0, 100000000000, false);
  var reserve = spOpsNumber_(data.reservePercent, "Запас, %", 0, 100, true);
  if (reserve === "") reserve = 0;
  var finalQuantity = spOpsNumber_(data.finalQuantity, "Объём к заказу", 0, 100000000000, false);
  var formula = spOpsText_(data.formula, 1000);
  var detailsJson = String(data.detailsJson || "[]");
  if (detailsJson.length > 45000) throw new Error("Слишком много строк в одном расчёте. Раздели расчёт на несколько частей.");
  try { JSON.parse(detailsJson); } catch (e) { throw new Error("Не удалось прочитать состав расчёта."); }
  if (!category || !title || !unit) throw new Error("Не заполнены категория, наименование или единица измерения.");
  var row = {
    id: data.id || "",
    "Дата": spOpsToday_(),
    "Объект": object,
    "Раздел расчёта": category,
    "Наименование": title,
    "Объём без запаса": quantity,
    "Запас, %": reserve,
    "Объём к заказу": finalQuantity,
    "Ед.": unit,
    "Формула": formula,
    "Данные JSON": detailsJson,
    "Статус": "Расчёт сохранён",
    "Автор": spOpsText_(data.author, 150)
  };
  var result = spOpsPut_("calculations", row, ["Объект", "Раздел расчёта", "Наименование", "Ед."] , {"Данные JSON": 45000, "Формула": 1000});
  result.message = "Расчёт сохранён в ведомости объекта.";
  return result;
}

// STAGE 3 — PRODUCTION TASKS AND DAILY WORK REPORTS
function spOpsGetProductionTasks_(objectName) {
  try { var items=spOpsList_("tasks",objectName,500); return {success:true,items:items,count:items.length}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsTaskParseMembers_(value) {
  var source = value;
  if (typeof source === "string") {
    try { source = JSON.parse(source || "[]"); } catch (e) { source = []; }
  }
  if (!Array.isArray(source)) return [];
  return source.map(function(member) {
    member = member || {};
    return {
      employeeId: String(member.employeeId || member.id || "").trim(),
      name: spOpsText_(member.name || member.fullName || "", 200),
      role: spOpsText_(member.role || "", 80)
    };
  }).filter(function(member) { return member.employeeId || member.name; });
}
function spOpsTaskPartLabel_(part) {
  var map = {
    all_day: "",
    first_half: "первая половина дня",
    second_half: "вторая половина дня",
    custom: ""
  };
  return map[String(part || "all_day")] == null ? "" : map[String(part || "all_day")];
}
function spOpsTaskTimeValid_(value) {
  return !value || /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(String(value));
}
function spOpsGetTaskEmployeeDirectory_() {
  var result = getEmployees_();
  if (!result || !result.success || !Array.isArray(result.employees)) throw new Error((result && result.message) || "Не удалось загрузить сотрудников.");
  return result.employees.filter(function(employee) {
    return String(employee.status || "Работает") === "Работает" && String(employee.employeeId || "").trim();
  });
}
function spOpsNormalizeTaskMembers_(members, objectName) {
  members = spOpsTaskParseMembers_(members);
  if (members.length > 10) throw new Error("На одну задачу можно назначить не более 10 человек.");
  if (!members.length) return [];
  var employees = spOpsGetTaskEmployeeDirectory_();
  var seen = {};
  return members.map(function(member) {
    var id = String(member.employeeId || "").trim();
    if (!id) throw new Error("Для каждого назначенного сотрудника нужен ID из справочника.");
    if (seen[id]) throw new Error("Один сотрудник не может быть добавлен в задачу дважды.");
    seen[id] = true;
    var employee = employees.find(function(item) { return String(item.employeeId || "").trim() === id; });
    if (!employee) throw new Error("Сотрудник не найден или уже не работает: " + (member.name || id));
    return { employeeId: id, name: String(employee.name || member.name || "").trim(), role: spOpsText_(member.role, 80) };
  });
}

function spOpsTaskTimeWindow_(task) {
  var part = String(task["Период дня"] || task.partOfDay || "all_day");
  if (part === "first_half") return { start:"08:00", end:"13:00", label:"первая половина дня" };
  if (part === "second_half") return { start:"14:00", end:"19:00", label:"вторая половина дня" };
  if (part === "custom") return { start:String(task["Время с"] || task.startTime || "00:00"), end:String(task["Время до"] || task.endTime || "23:59"), label:"указанное время" };
  return { start:"00:00", end:"23:59", label:"весь день" };
}
function spOpsTaskDatesOverlap_(a, b) {
  var aStart=String(a["План начало"]||a.plannedStart||"").slice(0,10),aEnd=String(a["План окончание"]||a.plannedEnd||aStart).slice(0,10);
  var bStart=String(b["План начало"]||b.plannedStart||"").slice(0,10),bEnd=String(b["План окончание"]||b.plannedEnd||bStart).slice(0,10);
  return !!aStart&&!!bStart&&aStart<=bEnd&&bStart<=aEnd;
}
function spOpsTaskEmployeeConflict_(employeeId, candidateTask, excludeIds) {
  excludeIds=excludeIds||[];
  var windowA=spOpsTaskTimeWindow_(candidateTask),rows=spOpsRead_("tasks").items;
  for(var i=0;i<rows.length;i++) {
    var task=rows[i],id=String(task.ID||"");
    if(excludeIds.indexOf(id)!==-1||["Отменена","Отменено"].indexOf(String(task["Статус"]||""))!==-1) continue;
    if(!spOpsTaskDatesOverlap_(candidateTask,task)) continue;
    var assigned=spOpsTaskParseMembers_(task["Назначения JSON"]||"[]").some(function(m){return String(m.employeeId||"")===String(employeeId||"");});
    if(!assigned) continue;
    var windowB=spOpsTaskTimeWindow_(task);
    if(windowA.start<windowB.end&&windowB.start<windowA.end) return task;
  }
  return null;
}
function spOpsAssertTaskMembersNoOverlap_(members, candidateTask, excludeIds) {
  (members||[]).forEach(function(member){
    var conflict=spOpsTaskEmployeeConflict_(member.employeeId,candidateTask,excludeIds);
    if(conflict) {
      var range=String(conflict["План начало"]||"");
      var name=String(member.name||member.employeeId||"Сотрудник");
      throw new Error(name+" уже назначен на задачу «"+String(conflict["Описание"]||"Без названия")+"» ("+range+", "+spOpsTaskTimeWindow_(conflict).label+"). Измени время или убери сотрудника из другой задачи.");
    }
  });
}

function spOpsSaveProductionTask_(data) {
  data=data||{};
  var status=spOpsText_(data.status,50)||"Новая";
  if (["Новая","В работе","На проверке","Готово","Приостановлена","Отменена"].indexOf(status)===-1) throw new Error("Недопустимый статус задачи.");
  var priority=spOpsText_(data.priority,30)||"Обычный";
  if (["Низкий","Обычный","Высокий","Критичный"].indexOf(priority)===-1) throw new Error("Недопустимый приоритет.");

  var objectName = spOpsValidateObject_(data.object,false);
  var existing = null;
  if (data.id) existing = spOpsRead_("tasks").items.find(function(item) { return String(item.ID || "") === String(data.id); }) || null;
  var hasMembers = Object.prototype.hasOwnProperty.call(data, "members") || Object.prototype.hasOwnProperty.call(data, "assignments");
  var members = hasMembers
    ? spOpsNormalizeTaskMembers_(data.members != null ? data.members : data.assignments, objectName)
    : spOpsTaskParseMembers_(existing && existing["Назначения JSON"] || "[]");

  var partOfDay = spOpsText_(data.partOfDay || (existing && existing["Период дня"]) || "all_day",30) || "all_day";
  if (["all_day","first_half","second_half","custom"].indexOf(partOfDay) === -1) throw new Error("Выбери корректную часть дня.");
  var startTime = spOpsText_(data.startTime != null ? data.startTime : (existing && existing["Время с"]),5);
  var endTime = spOpsText_(data.endTime != null ? data.endTime : (existing && existing["Время до"]),5);
  if (!spOpsTaskTimeValid_(startTime) || !spOpsTaskTimeValid_(endTime)) throw new Error("Время укажи в формате ЧЧ:ММ.");
  if (partOfDay === "custom" && (!startTime || !endTime || endTime <= startTime)) throw new Error("Для произвольного времени укажи начало и окончание, окончание должно быть позже.");

  var plannedStart = spOpsIsoDate_(data.plannedStart || (existing && existing["План начало"]) || spOpsToday_(),"Дата задачи",false);
  var plannedEnd = spOpsIsoDate_(data.plannedEnd || plannedStart,"Дата окончания",false);
  if (plannedEnd < plannedStart) throw new Error("Дата окончания не может быть раньше даты задачи.");
  var orderValue;
  if (data.order != null && isFinite(Number(data.order)) && Number(data.order) >= 1) {
    orderValue = Math.floor(Number(data.order));
  } else if (existing && Number(existing["Порядок"]) >= 1) {
    orderValue = Math.floor(Number(existing["Порядок"]));
  } else {
    var sameDayTasks = spOpsRead_("tasks").items;
    var maxOrder = 0;
    sameDayTasks.forEach(function(task) {
      var start = String(task["План начало"] || "").slice(0,10);
      var end = String(task["План окончание"] || start).slice(0,10);
      if (start && start <= plannedStart && end >= plannedStart) {
        maxOrder = Math.max(maxOrder, Number(task["Порядок"] || 0));
      }
    });
    orderValue = maxOrder + 1;
  }

  var candidateForConflict={"План начало":plannedStart,"План окончание":plannedEnd,"Период дня":partOfDay,"Время с":startTime,"Время до":endTime,"Описание":spOpsText_(data.description,1500)};
  spOpsAssertTaskMembersNoOverlap_(members,candidateForConflict,data.id?[String(data.id)]:[]);

  var row={
    id:data.id||"", "Объект":objectName, "Раздел":spOpsText_(data.section,150), "Этаж":spOpsText_(data.floor,80),
    "Оси":spOpsText_(data.axes,100), "Вид работ":spOpsText_(data.workType,150)||"Общестроительные работы", "Описание":spOpsText_(data.description,1500),
    "Объём":spOpsNumber_(data.quantity,"Объём",0,100000000,true), "Ед.":spOpsText_(data.unit,40),
    "План начало":plannedStart, "План окончание":plannedEnd,
    "Факт начало":spOpsIsoDate_(data.actualStart != null ? data.actualStart : (existing && existing["Факт начало"]),"Факт начало",true),
    "Факт окончание":spOpsIsoDate_(data.actualEnd != null ? data.actualEnd : (existing && existing["Факт окончание"]),"Факт окончание",true),
    "Статус":status, "Приоритет":priority, "Ответственный":spOpsText_(data.assignee,150),
    "Комментарий":spOpsText_(data.comment != null ? data.comment : (existing && existing["Комментарий"]),2000),
    "Автор":spOpsText_(data.author != null ? data.author : (existing && existing["Автор"]),150),
    "Период дня":partOfDay, "Время с":startTime, "Время до":endTime,
    "Сотрудники":members.map(function(m){return m.name + (m.role ? " (" + m.role + ")" : "");}).join("; "),
    "Назначения JSON":JSON.stringify(members), "Порядок":orderValue
  };
  var res=spOpsPut_("tasks",row,["Объект","Описание"],{"Назначения JSON":20000,"Комментарий":2000,"Описание":1500,"Сотрудники":2500});
  // Read-after-write verification: do not report success until the row is visible in the target sheet.
  var persisted=spOpsRead_("tasks").items.find(function(item){return String(item.ID||"")===String(res.id);});
  if(!persisted) throw new Error("Запись не появилась в листе «Производственные задачи». Проверь ID таблицы и права доступа скрипта.");
  var persistedMembers=spOpsTaskParseMembers_(persisted["Назначения JSON"]||"[]");
  if(persistedMembers.length!==members.length) throw new Error("Задача записана, но состав сотрудников не прошёл проверку чтения. Повтори сохранение и проверь структуру листа.");
  res.taskId=res.id;
  res.sheet="Производственные задачи";
  res.rowVerified=true;
  res.memberCount=persistedMembers.length;
  res.message="Задача и состав сотрудников записаны и проверены в листе «Производственные задачи».";
  return res;
}
function spOpsDeleteProductionTask_(taskId, context) {
  taskId=spOpsText_(taskId,100);
  if(!taskId) throw new Error("Не указан ID задачи.");
  var lock=LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet=spOpsEnsureSheet_(spOpsSpreadsheet_(),"tasks");
    var data=spOpsRead_("tasks");
    var task=data.items.find(function(r){return String(r.ID||"")===taskId;});
    if(!task) throw new Error("Задача уже удалена или не найдена.");
    if(context) crmAdminAssertObjectAccess_(context,String(task["Объект"]||""));
    var rowIndex=data.items.findIndex(function(r){return String(r.ID||"")===taskId;})+2;
    if(rowIndex<2) throw new Error("Не удалось определить строку задачи.");
    sheet.deleteRow(rowIndex);
    spInvalidateOperationsCache_("tasks");
    var verify=spOpsRead_("tasks").items.some(function(r){return String(r.ID||"")===taskId;});
    if(verify) throw new Error("Удаление не подтверждено чтением таблицы. Обнови календарь и повтори при необходимости.");
    return {success:true,taskId:taskId,message:"Задача удалена из календаря и листа «Производственные задачи»."};
  } finally { lock.releaseLock(); }
}
function spOpsUpdateProductionTaskStatus_(taskId,newStatus) {
  taskId=spOpsText_(taskId,100); newStatus=spOpsText_(newStatus,50);
  if(SP_OPS_STATUSES_.indexOf(newStatus)===-1) throw new Error("Недопустимый статус задачи.");
  var data=spOpsRead_("tasks"); var found=data.items.find(function(r){return r.ID===taskId;});
  if(!found) throw new Error("Задача не найдена.");
  var payload={id:taskId,object:found["Объект"],section:found["Раздел"],floor:found["Этаж"],axes:found["Оси"],workType:found["Вид работ"],description:found["Описание"],quantity:found["Объём"],unit:found["Ед."],plannedStart:found["План начало"],plannedEnd:found["План окончание"],actualStart:found["Факт начало"],actualEnd:found["Факт окончание"],status:newStatus,priority:found["Приоритет"],assignee:found["Ответственный"],comment:found["Комментарий"],author:found["Автор"],partOfDay:found["Период дня"]||"all_day",startTime:found["Время с"],endTime:found["Время до"],members:spOpsTaskParseMembers_(found["Назначения JSON"]),order:found["Порядок"]};
  if(newStatus==="В работе"&&!payload.actualStart) payload.actualStart=spOpsToday_();
  if(newStatus==="Готово"&&!payload.actualEnd) payload.actualEnd=spOpsToday_();
  return spOpsSaveProductionTask_(payload);
}
function spOpsGetTaskCalendarData_(context) {
  var taskRows=spOpsList_("tasks","",1000);
  var isWorker=context&&context.role==="worker",workerName=String(context&&context.name||"").trim().toLowerCase();
  var items=taskRows.map(function(t){
    var members=spOpsTaskParseMembers_(t["Назначения JSON"]||"[]");
    if(!members.length && String(t["Ответственный"]||"").trim()) members=[{employeeId:"",name:String(t["Ответственный"]).trim(),role:""}];
    var assigned=!isWorker;
    if(isWorker) assigned=members.some(function(m){return String(m.name||"").trim().toLowerCase()===workerName;});
    return Object.assign({},t,{object:String(t["Объект"]||""),members:members,canUpdate:assigned});
  });
  var objects=getObjects_()||[];
  var employees=[];
  var mayViewEmployees=context&&(context.role==="admin"||context.legacyAdmin||(context.permissions&&context.permissions.employees_view===true));
  if(mayViewEmployees){
    try {
      employees=spOpsGetTaskEmployeeDirectory_().filter(function(e){return crmAdminHasObjectAccess_(context,e.object);}).map(function(e){
        return {employeeId:String(e.employeeId||""),name:String(e.name||""),object:String(e.object||""),specialty:String(e.specialty||"")};
      });
    } catch(e) { employees=[]; }
  }
  if(context&&!crmAdminHasGlobalObjectAccess_(context)) {
    objects=objects.filter(function(name){return crmAdminHasObjectAccess_(context,name);});
    items=items.filter(function(task){return crmAdminHasObjectAccess_(context,task["Объект"]);});
  }
  var maxConfig;
  try { maxConfig=spOpsGetMaxGroups_(); }
  catch(maxConfigError) {
    Logger.log("MAX settings unavailable: "+(maxConfigError.message||maxConfigError));
    maxConfig={groups:[{id:"__SECRET__",name:"Основная группа (MAX_CHAT_ID из GitHub Secrets)",chatId:"",isDefault:true,isSecretDefault:true}],defaultGroupId:"__SECRET__",settingsUrl:""};
  }
  var maySendMax=!!(context&&(context.role==="admin"||context.legacyAdmin||(context.permissions&&context.permissions.production_edit===true)));
  return {success:true,items:items,objects:objects,employees:employees,employeeAccess:!!mayViewEmployees,canSendMax:maySendMax,maxGroups:maySendMax?maxConfig.groups:[],maxDefaultGroupId:maySendMax?maxConfig.defaultGroupId:"",maxSettingsUrl:maySendMax?(maxConfig.settingsUrl||""):"",generatedAt:new Date().toISOString()};
}

function spOpsWriteTaskMembersUnlocked_(taskId, members) {
  var ss=spOpsSpreadsheet_();
  var sheet=spOpsEnsureSheet_(ss,"tasks");
  var map=spOpsHeaderMap_(sheet);
  if(map.ID==null||map["Назначения JSON"]==null) throw new Error("В таблице задач отсутствуют колонки для состава сотрудников.");
  var last=sheet.getLastRow();
  if(last<2) throw new Error("Задача не найдена.");
  var ids=sheet.getRange(2,map.ID+1,last-1,1).getDisplayValues();
  var rowIndex=-1;
  for(var i=0;i<ids.length;i++){if(String(ids[i][0]||"").trim()===String(taskId||"")){rowIndex=i+2;break;}}
  if(rowIndex<0) throw new Error("Задача не найдена: "+taskId);
  var display=members.map(function(m){return m.name+(m.role?" ("+m.role+")":"");}).join("; ");
  var serialized = JSON.stringify(members);
  sheet.getRange(rowIndex,map["Назначения JSON"]+1).setValue(serialized);
  if(map["Сотрудники"]!=null) sheet.getRange(rowIndex,map["Сотрудники"]+1).setValue(display);
  if(map["Обновлено"]!=null) sheet.getRange(rowIndex,map["Обновлено"]+1).setValue(new Date());
  var persisted = sheet.getRange(rowIndex,map["Назначения JSON"]+1).getDisplayValues()[0][0];
  var persistedMembers = spOpsTaskParseMembers_(persisted || "[]");
  if (persistedMembers.length !== members.length || persistedMembers.some(function(member,index) {
    return String(member.employeeId || "") !== String(members[index].employeeId || "");
  })) throw new Error("Не удалось подтвердить запись состава сотрудников в таблицу задач.");
  spInvalidateOperationsCache_("tasks");
}
function spOpsEnsureMaxSheet_(name, headers) {
  var ss=spOpsSpreadsheet_();
  var sheet=ss.getSheetByName(name);
  if(!sheet) sheet=ss.insertSheet(name);
  var lastCol=Math.max(sheet.getLastColumn(),1);
  var current=sheet.getLastRow()>0?sheet.getRange(1,1,1,lastCol).getDisplayValues()[0].map(function(v){return String(v||"").trim();}):[];
  if(!current.length||current.every(function(v){return !v;})) {
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
  } else {
    var missing=headers.filter(function(h){return current.indexOf(h)===-1;});
    if(missing.length) sheet.getRange(1,lastCol+1,1,missing.length).setValues([missing]);
  }
  if(sheet.getFrozenRows()<1) sheet.setFrozenRows(1);
  return sheet;
}
function spOpsGetMaxGroups_() {
  var headers=["Название группы","Chat ID","Активна","По умолчанию"];
  var sheet=spOpsEnsureMaxSheet_("MAX_Настройки",headers);
  var lastRow=sheet.getLastRow(),lastCol=sheet.getLastColumn();
  var values=lastRow>=2?sheet.getRange(2,1,lastRow-1,lastCol).getDisplayValues():[];
  var headerRow=sheet.getRange(1,1,1,lastCol).getDisplayValues()[0];
  var map={};headerRow.forEach(function(h,i){map[String(h||"").trim()]=i;});
  function cell(row,key){return map[key]==null?"":String(row[map[key]]||"").trim();}
  function isOn(value, defaultValue){
    if(!value) return !!defaultValue;
    return ["да","true","1","yes","активна","вкл","on"].indexOf(value.toLowerCase())!==-1;
  }
  var configured=[],seen={},defaultId="__SECRET__";
  values.forEach(function(row){
    var name=cell(row,"Название группы"),chatId=cell(row,"Chat ID");
    if(!name&&!chatId) return;
    if(!name||!chatId) { Logger.log("Пропущена строка MAX_Настройки без названия группы или Chat ID."); return; }
    if(!isOn(cell(row,"Активна"),true)) return;
    if(seen[chatId]) { Logger.log("Повтор Chat ID в MAX_Настройки: "+chatId); return; }
    seen[chatId]=true;
    var isDefault=isOn(cell(row,"По умолчанию"),false);
    configured.push({id:chatId,name:name,chatId:chatId,isDefault:isDefault,isSecretDefault:false});
    if(isDefault&&defaultId==="__SECRET__") defaultId=chatId;
  });
  var groups=[{id:"__SECRET__",name:"Основная группа (MAX_CHAT_ID из GitHub Secrets)",chatId:"",isDefault:defaultId==="__SECRET__",isSecretDefault:true}].concat(configured);
  return {groups:groups,defaultGroupId:defaultId,settingsUrl:sheet.getParent().getUrl()+"#gid="+sheet.getSheetId()};
}
function spOpsResolveMaxGroup_(requestedId) {
  var config=spOpsGetMaxGroups_();
  var wanted=String(requestedId||config.defaultGroupId||"__SECRET__").trim();
  var group=config.groups.find(function(item){return String(item.id)===wanted;});
  if(!group) throw new Error("Группа MAX не найдена или отключена. Проверь лист «MAX_Настройки».");
  return group;
}
function spOpsEnsureMaxLogSheet_() {
  return spOpsEnsureMaxSheet_("MAX_Журнал",["Время","Тип","Источник","Дата плана","Группа","Chat ID","Объект","SHA-256","Статус","Ответ GitHub","Сообщение"]);
}
function spOpsAppendMaxLog_(entry) {
  try {
    var sheet=spOpsEnsureMaxLogSheet_();
    sheet.appendRow([
      new Date(),String(entry.type||""),String(entry.source||""),String(entry.date||""),
      String(entry.groupName||""),String(entry.chatId||""),String(entry.object||""),
      String(entry.hash||""),String(entry.status||""),String(entry.response||"").slice(0,1500),
      String(entry.message||"").slice(0,3500)
    ]);
  } catch(e) { Logger.log("MAX log write failed: "+(e.message||e)); }
}
function spOpsMaxMessageHash_(message) {
  var bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(message||""),Utilities.Charset.UTF_8);
  return bytes.map(function(b){return ((b+256)%256).toString(16).padStart(2,"0");}).join("");
}
function spOpsGetLatestMaxPlanLog_(dateIso, groupId, objectName) {
  try {
    var sheet=spOpsEnsureMaxLogSheet_(),last=sheet.getLastRow();
    if(last<2) return null;
    var headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0],map={};
    headers.forEach(function(h,i){map[String(h||"").trim()]=i;});
    var values=sheet.getRange(2,1,last-1,sheet.getLastColumn()).getDisplayValues();
    for(var i=values.length-1;i>=0;i--){
      var row=values[i];
      if(String(row[map["Тип"]]||"")==="daily_plan"&&String(row[map["Дата плана"]]||"")===String(dateIso)&&String(row[map["Chat ID"]]||"__SECRET__")==String(groupId||"__SECRET__")&&String(row[map["Объект"]]||"")===String(objectName||"")){
        return {hash:String(row[map["SHA-256"]]||""),status:String(row[map["Статус"]]||""),source:String(row[map["Источник"]]||"")};
      }
    }
  } catch(e) { Logger.log("MAX plan history read failed: "+(e.message||e)); }
  return null;
}
function spOpsSendMaxText_(dateIso, objectName, message, sourceLabel, requestedGroupId, eventType) {
  var properties=PropertiesService.getScriptProperties();
  var token=properties.getProperty("GITHUB_ACTIONS_TOKEN");
  var messageText=String(message||"").trim();
  var group=null,hash=spOpsMaxMessageHash_(messageText),type=String(eventType||"daily_plan");
  try { group=spOpsResolveMaxGroup_(requestedGroupId); }
  catch(groupError) { return {sent:false,message:groupError.message||String(groupError)}; }
  if(!messageText) return {sent:false,message:"Пустое сообщение не отправлено."};
  if(messageText.length>3500) return {sent:false,message:"Текст превышает лимит поля GitHub Actions (3500 символов). Скопируй план и отправь его вручную."};
  if(!token) {
    spOpsAppendMaxLog_({type:type,source:sourceLabel,date:dateIso,groupName:group.name,chatId:group.chatId,object:objectName,hash:hash,status:"Ошибка",response:"",message:"Не задан GITHUB_ACTIONS_TOKEN"});
    return {sent:false,message:"Не задан GITHUB_ACTIONS_TOKEN. Изменение сохранено, но MAX не получил сообщение."};
  }
  var dateParts=String(dateIso||spOpsToday_()).split("-");
  var titleDate=[String(dateParts[2]||"").padStart(2,"0"),String(dateParts[1]||"").padStart(2,"0"),String(dateParts[0]||"")].join(".");
  var inputs={event_type:type,full_name:"План работ",phone:"-",specialty:objectName||"Все объекты",meeting:titleDate,source:sourceLabel||"CRM · Календарь задач",comment:messageText,reason:(type==="daily_plan"||type==="task_move")?String(group.chatId||""):"",site_name:objectName||"Все объекты"};
  var payload={ref:"main",inputs:inputs};
  var url="https://api.github.com/repos/Alqoire/candidate-booking/actions/workflows/notify-max.yml/dispatches";
  try {
    var response=UrlFetchApp.fetch(url,{method:"post",contentType:"application/json",headers:{Authorization:"Bearer "+token,Accept:"application/vnd.github+json","X-GitHub-Api-Version":"2022-11-28"},payload:JSON.stringify(payload),muteHttpExceptions:true});
    var status=response.getResponseCode(),body=response.getContentText();
    if(status!==204) {
      spOpsAppendMaxLog_({type:type,source:sourceLabel,date:dateIso,groupName:group.name,chatId:group.chatId,object:objectName,hash:hash,status:"Ошибка GitHub",response:body,message:messageText});
      return {sent:false,message:"GitHub вернул HTTP "+status+": "+body};
    }
    spOpsAppendMaxLog_({type:type,source:sourceLabel,date:dateIso,groupName:group.name,chatId:group.chatId,object:objectName,hash:hash,status:"Передано в GitHub Actions",response:"HTTP 204",message:messageText});
    return {sent:true,message:"Запрос передан в GitHub Actions для группы «"+group.name+"». Доставка в MAX отдельно не подтверждена."};
  } catch(e) {
    spOpsAppendMaxLog_({type:type,source:sourceLabel,date:dateIso,groupName:group.name,chatId:group.chatId,object:objectName,hash:hash,status:"Ошибка отправки",response:e.message||String(e),message:messageText});
    return {sent:false,message:e.message||String(e)};
  }
}
function spOpsBuildTaskPlanText_(dateIso, items) {
  var p=String(dateIso||"").split("-"),titleDate=[String(p[2]||"").padStart(2,"0"),String(p[1]||"").padStart(2,"0"),String(p[0]||"")].join(".");
  var blocks=["План на "+titleDate];
  (items||[]).forEach(function(task,index){
    var description=String(task["Описание"]||"Задача").trim().replace(/[\s:;]+$/g,"");
    var lowerDescription=description.toLowerCase();
    var meta=[];
    function addMeta(label,value){
      value=String(value||"").trim();
      if(!value||lowerDescription.indexOf(value.toLowerCase())!==-1) return;
      meta.push(label+": "+value);
    }
    addMeta("объект",task["Объект"]||task.object);
    addMeta("секция",task["Раздел"]);
    addMeta("этаж",task["Этаж"]);
    addMeta("оси",task["Оси"]);
    var lines=[(index+1)+". "+description+(meta.length?" ("+meta.join("; ")+")":"")+":"];
    var members=spOpsTaskParseMembers_(task["Назначения JSON"]||task.members||"[]");
    if(!members.length&&String(task["Ответственный"]||"").trim()) members=[{name:String(task["Ответственный"]).trim(),role:""}];
    members.forEach(function(member){
      var name=String(member.name||"").trim();
      if(name) lines.push(name+(member.role?" ("+String(member.role).trim()+")":""));
    });
    blocks.push(lines.join("\n"));
  });
  return blocks.join("\n\n");
}
function getTaskPlanSendState_(dateIso, objectName, groupId, context) {
  dateIso=String(dateIso||spOpsToday_()).trim();
  if(!/^\d{4}-\d{2}-\d{2}$/.test(dateIso)) throw new Error("Выбери корректную дату плана.");
  objectName=String(objectName||"").trim();
  var config=spOpsGetTaskCalendarData_(context||{}),items=(config.items||[]).filter(function(t){
    if(["Отменена","Отменено"].indexOf(String(t["Статус"]||""))!==-1) return false;
    var start=String(t["План начало"]||"").slice(0,10),end=String(t["План окончание"]||t["План начало"]||"").slice(0,10);
    return !!start&&start<=dateIso&&(!end||end>=dateIso)&&(!objectName||String(t["Объект"]||"")===objectName);
  });
  items.sort(function(a,b){return Number(a["Порядок"]||9999)-Number(b["Порядок"]||9999)||String(a["План начало"]||"").localeCompare(String(b["План начало"]||""))||String(a["Создано"]||"").localeCompare(String(b["Создано"]||""));});
  if(!items.length) return {success:true,state:"empty",buttonLabel:"Отправить в MAX",message:"На выбранную дату нет задач."};
  var group=spOpsResolveMaxGroup_(groupId),planText=spOpsBuildTaskPlanText_(dateIso,items),hash=spOpsMaxMessageHash_(planText),logObject=objectName||"Все объекты";
  var previous=spOpsGetLatestMaxPlanLog_(dateIso,group.id,logObject);
  var wasSent=!!(previous&&previous.status==="Передано в GitHub Actions");
  var changed=wasSent&&previous.hash!==hash;
  return {
    success:true,state:changed?"updated":(wasSent?"same":"first"),changed:changed,alreadySent:wasSent,
    buttonLabel:changed?"Отправить обновлённую расстановку":(wasSent?"Отправить повторно":"Отправить в MAX"),
    message:changed?"После последней отправки состав плана изменился. Новое сообщение уйдёт только после ручного подтверждения.":(wasSent?"Этот вариант плана уже передавался в выбранную группу.":"Этот план ещё не отправлялся в выбранную группу."),
    count:items.length,groupName:group.name,planText:planText,hash:hash
  };
}
function sendDailyPlanToMax_(dateIso, objectName, groupId, expectedHash, context) {
  dateIso=String(dateIso||spOpsToday_()).trim();
  if(!/^\d{4}-\d{2}-\d{2}$/.test(dateIso)) throw new Error("Выбери корректную дату плана.");
  objectName=String(objectName||"").trim();
  var data=spOpsGetTaskCalendarData_(context||{});
  var items=(data.items||[]).filter(function(t){
    if(["Отменена","Отменено"].indexOf(String(t["Статус"]||""))!==-1) return false;
    var start=String(t["План начало"]||"").slice(0,10),end=String(t["План окончание"]||t["План начало"]||"").slice(0,10);
    var inRange=start&&start<=dateIso&&(!end||end>=dateIso);
    return inRange&&(!objectName||String(t["Объект"]||"")===objectName);
  });
  items.sort(function(a,b){
    var ao=Number(a["Порядок"]||9999),bo=Number(b["Порядок"]||9999);
    return ao-bo||String(a["План начало"]||"").localeCompare(String(b["План начало"]||""))||String(a["Создано"]||"").localeCompare(String(b["Создано"]||""));
  });
  if(!items.length) return {success:false,sent:false,message:"На выбранную дату нет задач для отправки в MAX."};
  var planText=spOpsBuildTaskPlanText_(dateIso,items),actualHash=spOpsMaxMessageHash_(planText);
  if(expectedHash&&String(expectedHash)!==actualHash) {
    return {success:false,sent:false,stalePreview:true,planText:planText,message:"План изменился после предпросмотра. Проверь обновлённый текст и подтверди отправку ещё раз."};
  }
  var dispatch=spOpsSendMaxText_(dateIso,objectName||"Все объекты",planText,"CRM · Календарь задач",groupId,"daily_plan");
  return {success:true,sent:!!dispatch.sent,message:dispatch.message,planText:planText,count:items.length,groupId:groupId||""};
}
function spOpsTomorrowDate_() {
  var p=spOpsToday_().split("-").map(Number);
  var d=new Date(Date.UTC(p[0],p[1]-1,p[2]+1));
  return d.getUTCFullYear()+"-"+String(d.getUTCMonth()+1).padStart(2,"0")+"-"+String(d.getUTCDate()).padStart(2,"0");
}
function sendTomorrowTaskPlanToMax_() {
  var autoLock=LockService.getScriptLock();
  if(!autoLock.tryLock(30000)) {
    Logger.log("Automatic MAX plan skipped: another plan dispatch is running.");
    return {success:false,sent:false,message:"Параллельная отправка уже выполняется."};
  }
  try {
  var dateIso=spOpsTomorrowDate_(),config=spOpsGetMaxGroups_(),groupId=config.defaultGroupId||"__SECRET__";
  var data=spOpsGetTaskCalendarData_({role:"admin",legacyAdmin:true});
  var items=(data.items||[]).filter(function(t){
    if(["Отменена","Отменено"].indexOf(String(t["Статус"]||""))!==-1) return false;
    var start=String(t["План начало"]||"").slice(0,10),end=String(t["План окончание"]||t["План начало"]||"").slice(0,10);
    return !!start&&start<=dateIso&&(!end||end>=dateIso);
  });
  items.sort(function(a,b){return Number(a["Порядок"]||9999)-Number(b["Порядок"]||9999)||String(a["План начало"]||"").localeCompare(String(b["План начало"]||""))||String(a["Создано"]||"").localeCompare(String(b["Создано"]||""));});
  if(!items.length) {
    spOpsAppendMaxLog_({type:"daily_plan",source:"CRM · Автоматический план 23:00",date:dateIso,groupName:"",chatId:"",object:"Все объекты",hash:"",status:"Пропущено: нет задач",response:"",message:"На завтра нет активных задач. Сообщение не отправлялось."});
    return {success:true,sent:false,message:"На завтра нет задач — пустое сообщение не отправлено.",date:dateIso};
  }
  var group=spOpsResolveMaxGroup_(groupId),previous=spOpsGetLatestMaxPlanLog_(dateIso,group.id,"Все объекты");
  if(previous&&previous.status==="Передано в GitHub Actions") {
    return {success:true,sent:false,skipped:true,message:"План на завтра уже передавался в MAX. Автоматически повторно не отправляем; изменения можно отправить вручную из календаря задач.",date:dateIso};
  }
  var planText=spOpsBuildTaskPlanText_(dateIso,items);
  var result=spOpsSendMaxText_(dateIso,"Все объекты",planText,"CRM · Автоматический план 23:00",group.id,"daily_plan");
  return {success:!!result.sent,sent:!!result.sent,message:result.message,date:dateIso,count:items.length};
  } finally {
    if(autoLock.hasLock()) autoLock.releaseLock();
  }
}
function setupTaskPlanAutomation_() {
  if(!PropertiesService.getScriptProperties().getProperty("GITHUB_ACTIONS_TOKEN")) {
    throw new Error("Не задан GITHUB_ACTIONS_TOKEN в настройках скрипта. Сначала добавь токен GitHub Actions в Script Properties.");
  }
  var settings=spOpsEnsureMaxSheet_("MAX_Настройки",["Название группы","Chat ID","Активна","По умолчанию"]);
  spOpsEnsureMaxLogSheet_();
  var handler="sendTomorrowTaskPlanToMax_";
  ScriptApp.getProjectTriggers().forEach(function(trigger){
    if(trigger.getHandlerFunction()===handler) ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger(handler).timeBased().everyDays(1).atHour(23).nearMinute(0).inTimezone(MOSCOW_TZ).create();
  return {success:true,message:"Автоматическая отправка включена: ежедневно около 23:00 по Москве. Пустой план не отправляется; повторная автоматическая отправка за ту же дату блокируется.",settingsUrl:spOpsSpreadsheet_().getUrl()+"#gid="+settings.getSheetId(),settingsSheet:"MAX_Настройки",logSheet:"MAX_Журнал"};
}

function moveTaskEmployee_(data, context) {
  data=data||{};
  var fromTaskId=spOpsText_(data.fromTaskId,100),toTaskId=spOpsText_(data.toTaskId,100),employeeId=spOpsText_(data.employeeId,100),dateIso=spOpsIsoDate_(data.date,"Дата перемещения",false);
  if(!fromTaskId||!employeeId) throw new Error("Не выбраны задача и сотрудник.");
  if(toTaskId&&toTaskId===fromTaskId) throw new Error("Выбери другую задачу.");
  var fromTask=null,toTask=null,member=null,fromObject="",toObject="",employeeName="";
  var lock=LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var tasks=spOpsRead_("tasks").items;
    fromTask=tasks.find(function(t){return String(t.ID||"")===fromTaskId;})||null;
    toTask=toTaskId?tasks.find(function(t){return String(t.ID||"")===toTaskId;})||null:null;
    if(!fromTask) throw new Error("Исходная задача не найдена.");
    if(toTaskId&&!toTask) throw new Error("Задача назначения не найдена.");
    function includesDate(task){var s=String(task["План начало"]||"").slice(0,10),e=String(task["План окончание"]||s).slice(0,10);return !!s&&s<=dateIso&&e>=dateIso;}
    function isSingleDay(task){var s=String(task["План начало"]||"").slice(0,10),e=String(task["План окончание"]||s).slice(0,10);return s===dateIso&&e===dateIso;}
    if(!includesDate(fromTask)) throw new Error("Исходная задача не относится к выбранной дате.");
    if(!isSingleDay(fromTask)) throw new Error("Это задача на несколько дней. Для переноса только на одну дату создай отдельную задачу на этот день — текущая расстановка не будет изменена.");
    if(toTask&&!includesDate(toTask)) throw new Error("Новая задача не относится к выбранной дате.");
    if(toTask&&!isSingleDay(toTask)) throw new Error("Новая задача рассчитана на несколько дней. Создай отдельную задачу на выбранную дату.");
    fromObject=String(fromTask["Объект"]||"");
    toObject=toTask?String(toTask["Объект"]||""):fromObject;
    if(context){crmAdminAssertObjectAccess_(context,fromObject);if(toTask)crmAdminAssertObjectAccess_(context,toObject);}
    var originalFromMembers=spOpsTaskParseMembers_(fromTask["Назначения JSON"]||"[]");
    member=originalFromMembers.find(function(m){return String(m.employeeId||"")===employeeId;})||null;
    if(!member) throw new Error("Сотрудник больше не назначен на исходную задачу.");
    employeeName=member.name;
    var fromMembers=originalFromMembers.filter(function(m){return String(m.employeeId||"")!==employeeId;});
    var originalToMembers=null,toMembers=null;
    if(toTask){
      originalToMembers=spOpsTaskParseMembers_(toTask["Назначения JSON"]||"[]");
      if(originalToMembers.some(function(m){return String(m.employeeId||"")===employeeId;})) throw new Error("Этот сотрудник уже назначен на выбранную задачу.");
      if(originalToMembers.length>=10) throw new Error("В одной задаче может быть не более 10 сотрудников.");
      spOpsAssertTaskMembersNoOverlap_([{employeeId:employeeId,name:employeeName}],toTask,[fromTaskId,toTaskId]);
      toMembers=originalToMembers.concat([{employeeId:employeeId,name:employeeName,role:spOpsText_(data.role != null ? data.role : member.role,80)}]);
    }
    // Remove from the source first; restore it if the destination write fails.
    spOpsWriteTaskMembersUnlocked_(fromTaskId,fromMembers);
    if(toTask){
      try { spOpsWriteTaskMembersUnlocked_(toTaskId,toMembers); }
      catch(writeError) {
        try { spOpsWriteTaskMembersUnlocked_(fromTaskId,originalFromMembers); }
        catch(rollbackError) { Logger.log("Task move rollback failed: "+(rollbackError.message||rollbackError)); }
        throw writeError;
      }
    }
  } finally { if(lock.hasLock()) lock.releaseLock(); }

  try {
    spOpsPut_("taskMoves",{"Дата":dateIso,"Объект":fromObject,"ID сотрудника":employeeId,"ФИО":employeeName,"Старая задача":String(fromTask["Описание"]||""),"Новая задача":toTask?String(toTask["Описание"]||""):"Без задачи","Роль":spOpsText_(data.role != null ? data.role : member.role,80),"Автор":spOpsText_(data.actor,150)||"CRM"},["Дата","ID сотрудника","ФИО"]);
  } catch(logError) { Logger.log("Task move history warning: "+(logError.message||logError)); }

  var dateParts=dateIso.split("-"),dateLabel=[String(dateParts[2]||"").padStart(2,"0"),String(dateParts[1]||"").padStart(2,"0"),String(dateParts[0]||"")].join(".");
  var message="Изменение расстановки на "+dateLabel+"\n"+employeeName+": «"+String(fromTask["Описание"]||"Задача")+"» → «"+(toTask?String(toTask["Описание"]||"Задача"):"снят с задачи")+"».";
  var notice=spOpsSendMaxText_(dateIso,toObject||fromObject,message,"CRM · Перемещение сотрудника",null,"task_move");
  return {success:true,employeeName:employeeName,maxSent:!!notice.sent,maxMessage:notice.message,message:"Сотрудник перемещён.",fromTaskId:fromTaskId,toTaskId:toTaskId};
}

function spOpsGetWorkJournal_(objectName) {
  try { var items=spOpsList_("journal",objectName,500); return {success:true,items:items,count:items.length}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSaveWorkJournal_(data) {
  data=data||{};
  var row={id:data.id||"", "Дата":spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false), "Объект":spOpsValidateObject_(data.object,false), "Раздел":spOpsText_(data.section,150),
    "Этаж":spOpsText_(data.floor,80), "Оси":spOpsText_(data.axes,100), "Вид работ":spOpsText_(data.workType,150), "Описание":spOpsText_(data.description,2500),
    "Объём":spOpsNumber_(data.quantity,"Объём",0,100000000,true), "Ед.":spOpsText_(data.unit,40), "Погода":spOpsText_(data.weather,150),
    "Температура":spOpsText_(data.temperature,30), "Прораб":spOpsText_(data.foreman,150), "Фото/ссылки":spOpsText_(data.links,1500), "Примечание":spOpsText_(data.note,2000),
    "Условия выполнения":spOpsText_(data.conditions,1500), "Метод выполнения":spOpsText_(data.method,1500), "Материалы/изделия":spOpsText_(data.materials,2000),
    "Испытания/контроль":spOpsText_(data.tests,1500), "Уполномоченный представитель":spOpsText_(data.authorizedRep,150), "Должность представителя":spOpsText_(data.authorizedRole,150),
    "Дата окончания работ":spOpsIsoDate_(data.workEndDate,"Дата окончания работ",true)};
  var res=spOpsPut_("journal",row,["Объект","Описание"]); res.entryId=res.id;
  spOpsPtoAudit_(row["Объект"],"ОЖР Раздел 3 / запись работ",res.id,res.updated?"Корректировка":"Создание",row,data.author);
  return res;
}

// PTO — GENERAL JOURNAL (Order of Minstroy of Russia 02.12.2022 No. 1026/pr).
// Section 3 is the daily work log (the legacy journal sheet); Section 5 is generated
// from signed executive-document register records. No electronic signature is forged.
function spOpsPtoAudit_(objectName, entityType, entityId, action, snapshot, author) {
  try {
    var existing = spOpsRead_("ptoAudit").items.filter(function(r){return r["Тип записи"]===entityType && r["ID записи"]===entityId;});
    var version = existing.length + 1;
    var json = JSON.stringify(snapshot || {});
    if (json.length > 42000) json = json.substring(0,42000);
    spOpsPut_("ptoAudit", {"Объект":objectName,"Тип записи":entityType,"ID записи":entityId,"Версия":version,"Действие":action,"Изменил":spOpsText_(author,150)||"Пользователь CRM","Дата изменения":new Date(),"Снимок JSON":json}, ["Объект","Тип записи","ID записи"] , {"Снимок JSON":42000});
  } catch(e) { Logger.log("PTO audit warning: " + (e.message||e)); }
}
function spOpsGetGeneralJournal_(objectName) {
  try {
    var object = spOpsValidateObject_(objectName, false);
    var all = spOpsRead_("generalJournal").items;
    var meta = all.find(function(r){return String(r["Объект"]||"").toLowerCase()===object.toLowerCase();}) || null;
    var docs = spOpsList_("pto", object, 1000);
    return {success:true,object:object,meta:meta,section1:spOpsList_("journalStaff",object,1000),section2:spOpsList_("journalSpecial",object,1000),section3:spOpsList_("journal",object,1000),section4:spOpsList_("journalControl",object,1000),section5:docs.filter(function(r){return String(r["Статус"]||"") === "Подписан";}),section6:spOpsList_("journalState",object,1000),acts:spOpsList_("aosr",object,1000)};
  } catch(e) { return {success:false,message:e.message||String(e)}; }
}
function spOpsSaveGeneralJournal_(data) {
  data=data||{};
  var object=spOpsValidateObject_(data.object,false);
  var existing=spOpsRead_("generalJournal").items.find(function(r){return String(r["Объект"]||"").toLowerCase()===object.toLowerCase();});
  var row={id:existing?existing.ID:(data.id||""),"Объект":object,"Номер журнала":spOpsText_(data.number,100),"Наименование объекта":spOpsText_(data.projectName,500)||object,
    "Адрес объекта":spOpsText_(data.address,500),"Застройщик":spOpsText_(data.developer,500),"Технический заказчик":spOpsText_(data.technicalCustomer,500),
    "Лицо, осуществляющее строительство":spOpsText_(data.builder,500),"Генподрядчик":spOpsText_(data.generalContractor,500),"Проектировщик":spOpsText_(data.designer,500),
    "Строительный контроль":spOpsText_(data.constructionControl,500),"Госстройнадзор":spOpsText_(data.stateSupervision,500),"Разрешение на строительство":spOpsText_(data.permit,200),
    "Дата начала работ":spOpsIsoDate_(data.startDate,"Дата начала работ",true),"Дата окончания работ":spOpsIsoDate_(data.endDate,"Дата окончания работ",true),
    "Ответственный за ведение":spOpsText_(data.journalManager,200),"Примечание":spOpsText_(data.note,2000)};
  var result=spOpsPut_("generalJournal",row,["Объект","Наименование объекта"]);
  spOpsPtoAudit_(object,"Общий журнал / титульные сведения",result.id,existing?"Обновление":"Создание",row,data.author);
  return result;
}
function spOpsSaveJournalStaff_(data) {
  data=data||{}; var object=spOpsValidateObject_(data.object,false);
  var row={id:data.id||"","Объект":object,"Должность":spOpsText_(data.position,200),"ФИО":spOpsText_(data.fullName,200),"Организация":spOpsText_(data.organization,500),
    "Дата начала работ":spOpsIsoDate_(data.startDate,"Дата начала работ",false),"Дата окончания работ":spOpsIsoDate_(data.endDate,"Дата окончания работ",true),"Основание полномочий":spOpsText_(data.authority,500),"Отметка о подписи":spOpsText_(data.signatureNote,300),"Примечание":spOpsText_(data.note,1500)};
  var r=spOpsPut_("journalStaff",row,["Объект","Должность","ФИО","Организация"]); spOpsPtoAudit_(object,"ОЖР Раздел 1",r.id,r.updated?"Обновление":"Создание",row,data.author); return r;
}
function spOpsSaveJournalSpecial_(data) {
  data=data||{}; var object=spOpsValidateObject_(data.object,false);
  var row={id:data.id||"","Объект":object,"Наименование специального журнала":spOpsText_(data.name,300),"Номер":spOpsText_(data.number,100),"Дата выдачи":spOpsIsoDate_(data.issueDate,"Дата выдачи",true),
    "Организация":spOpsText_(data.organization,500),"Ответственный представитель":spOpsText_(data.representative,200),"Дата передачи":spOpsIsoDate_(data.transferDate,"Дата передачи",true),"Кому передан":spOpsText_(data.transferredTo,300),"Отметка о получении":spOpsText_(data.receivedNote,300),"Примечание":spOpsText_(data.note,1500)};
  var r=spOpsPut_("journalSpecial",row,["Объект","Наименование специального журнала"]); spOpsPtoAudit_(object,"ОЖР Раздел 2",r.id,r.updated?"Обновление":"Создание",row,data.author); return r;
}
function spOpsSaveJournalControl_(data) {
  data=data||{}; var object=spOpsValidateObject_(data.object,false);
  var row={id:data.id||"","Объект":object,"Дата":spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false),"Организация строительного контроля":spOpsText_(data.organization,500),"Представитель":spOpsText_(data.representative,200),
    "Вид контроля":spOpsText_(data.controlType,200),"Место / оси / этаж":spOpsText_(data.location,500),"Результат / замечания":spOpsText_(data.result,3000),"Срок устранения":spOpsIsoDate_(data.dueDate,"Срок устранения",true),"Дата устранения":spOpsIsoDate_(data.fixedDate,"Дата устранения",true),"Ответственный":spOpsText_(data.assignee,200),"Ссылка на акт":spOpsText_(data.link,1200),"Должность представителя":spOpsText_(data.representativeRole,200),"Подпись / отметка":spOpsText_(data.signatureNote,300),"Устранение подтвердил":spOpsText_(data.fixedBy,250)};
  var r=spOpsPut_("journalControl",row,["Объект","Вид контроля","Место / оси / этаж","Результат / замечания"]); spOpsPtoAudit_(object,"ОЖР Раздел 4",r.id,r.updated?"Обновление":"Создание",row,data.author); return r;
}
function spOpsSaveJournalState_(data) {
  data=data||{}; var object=spOpsValidateObject_(data.object,false);
  var row={id:data.id||"","Объект":object,"Дата":spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false),"Орган государственного надзора":spOpsText_(data.authority,500),"ФИО инспектора":spOpsText_(data.inspector,200),
    "Мероприятие / проверка":spOpsText_(data.event,1000),"Предписание / результат":spOpsText_(data.result,3000),"Срок устранения":spOpsIsoDate_(data.dueDate,"Срок устранения",true),"Дата устранения":spOpsIsoDate_(data.fixedDate,"Дата устранения",true),"Ссылка на акт / предписание":spOpsText_(data.link,1200),"Примечание":spOpsText_(data.note,1500)};
  var r=spOpsPut_("journalState",row,["Объект","Орган государственного надзора","Мероприятие / проверка"]); spOpsPtoAudit_(object,"ОЖР Раздел 6 / запись по документу надзора",r.id,r.updated?"Обновление":"Создание",row,data.author); return r;
}

function spOpsGetGeodesy_(objectName) {
  try { var object=spOpsValidateObject_(objectName,false); var items=spOpsList_("geodesy",object,1000); return {success:true,object:object,items:items,count:items.length}; }
  catch(e) { return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSaveGeodesy_(data) {
  data=data||{};
  var object=spOpsValidateObject_(data.object,false);
  var type=spOpsText_(data.docType,40);
  var types={geo_base:"Акт передачи / закрепления геодезической разбивочной основы (приложение 1)",axis_layout:"Акт разбивки осей объекта капитального строительства (приложение 2)"};
  if(!types[type]) throw new Error("Выбери тип геодезического документа.");
  var number=spOpsText_(data.number,100);
  if(!number) throw new Error("Укажи номер документа.");
  var date=spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false);
  var row={id:data.id||"","Объект":object,"Тип документа":type,"Номер":number,"Дата":date,"Участок / место":spOpsText_(data.location,500),
    "Наименование пункта / оси":spOpsText_(data.pointName,500),"Исходный пункт / ось":spOpsText_(data.sourcePoint,500),"Система координат":spOpsText_(data.coordinateSystem,300),"Система высот":spOpsText_(data.heightSystem,300),
    "X":spOpsText_(data.x,80),"Y":spOpsText_(data.y,80),"Z / отметка":spOpsText_(data.z,80),"Проектная документация":spOpsText_(data.projectDocs,1500),"Метод / прибор":spOpsText_(data.method,500),
    "Точность / контроль":spOpsText_(data.accuracy,500),"Закрепление / описание":spOpsText_(data.fixation,1500),"Представитель подрядчика":spOpsText_(data.builderRep,250),"Представитель заказчика":spOpsText_(data.customerRep,250),
    "Представитель проектировщика":spOpsText_(data.designerRep,250),"Ссылка на схему / файл":spOpsText_(data.link,1500),"Статус":spOpsText_(data.status,50)||"Черновик","Ответственный":spOpsText_(data.assignee,150),"Примечание":spOpsText_(data.note,1500)};
  if(!row["Участок / место"]||!row["Наименование пункта / оси"]||!row["Система координат"]||!row["Система высот"]||!row["Проектная документация"]||!row["Метод / прибор"]||!row["Закрепление / описание"]) throw new Error("Заполни место, пункт/ось, системы координат и высот, проектную документацию, метод/прибор и описание закрепления.");
  if(type==="geo_base" && (!row["X"]||!row["Y"]||!row["Z / отметка"])) throw new Error("Для геодезической разбивочной основы укажи координаты X, Y и Z / высотную отметку.");
  if(type==="axis_layout" && (!row["Исходный пункт / ось"]||!row["X"]||!row["Y"])) throw new Error("Для акта разбивки осей укажи исходный пункт/ось и координаты закрепляемой оси X и Y.");
  if(["Черновик","На проверке","Подписан","Отклонён","Архив"].indexOf(row["Статус"])<0) throw new Error("Недопустимый статус геодезического документа.");
  if(row["Статус"]==="Подписан"&&!row["Ссылка на схему / файл"]) throw new Error("Для статуса «Подписан» укажи ссылку на подписанный документ или файл.");
  var saved=spOpsPut_("geodesy",row,["Объект","Тип документа","Номер"]);
  spOpsPut_("pto",{id:"PTO-GEO-"+saved.id,"Объект":object,"Тип документа":types[type],"Номер":number,"Название":types[type]+" №"+number,"Дата":date,"Статус":row["Статус"],"Ссылка":row["Ссылка на схему / файл"],"Раздел/работа":row["Наименование пункта / оси"],"Ответственный":row["Ответственный"],"Подраздел/оси":row["Участок / место"],"Примечание":row["Примечание"]},["Объект","Тип документа","Название"]);
  spOpsPtoAudit_(object,types[type],saved.id,saved.updated?"Корректировка":"Создание",row,data.author);
  saved.message=saved.updated?"Геодезический документ обновлён и синхронизирован с реестром ПТО.":"Геодезический документ создан и добавлен в реестр ПТО.";
  return saved;
}

function spOpsGetAosr_(objectName) {
  try { var object=spOpsValidateObject_(objectName,false); return {success:true,items:spOpsList_("aosr",object,1000),object:object}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSaveAosr_(data) {
  data=data||{};
  var object=spOpsValidateObject_(data.object,false);
  var actType=spOpsText_(data.actType,40)||"aosr_hidden";
  var actTypes={aosr_hidden:"Акт освидетельствования скрытых работ (приложение 3)",aosr_structure:"Акт освидетельствования ответственных конструкций (приложение 4)",aosr_network:"Акт освидетельствования участков сетей инженерно-технического обеспечения (приложение 5)"};
  if(!actTypes[actType]) throw new Error("Неизвестный тип акта.");
  var number=spOpsText_(data.number,100), actDate=spOpsIsoDate_(data.date||spOpsToday_(),"Дата акта",false);
  if(!number) throw new Error("Укажи номер акта.");
  var duplicate=spOpsRead_("aosr").items.find(function(r){return r.ID!==String(data.id||"")&&r["Объект"]===object&&String(r["Тип акта"]||"aosr_hidden")===actType&&String(r["Номер акта"]||"").toLowerCase()===number.toLowerCase();});
  if(duplicate) throw new Error("Акт этого типа с таким номером уже зарегистрирован: "+duplicate.ID);
  var start=spOpsIsoDate_(data.startDate,"Дата начала работ",false), end=spOpsIsoDate_(data.endDate,"Дата окончания работ",false);
  if(end<start) throw new Error("Дата окончания работ не может быть раньше даты начала.");
  var signers=Array.isArray(data.signatories)?data.signatories.slice(0,6):[];
  while(signers.length<6) signers.push({});
  signers=signers.map(function(x){x=x||{};return {role:spOpsText_(x.role,300),organization:spOpsText_(x.organization,500),fullName:spOpsText_(x.fullName,200),authority:spOpsText_(x.authority,500)};});
  if(!signers[0].fullName||!signers[1].fullName||!signers[2].fullName) throw new Error("Заполни ФИО первых трёх представителей: застройщика/заказчика, подрядчика и строительного контроля подрядчика.");
  var status=spOpsText_(data.status,50)||"Черновик";
  if(["Черновик","На проверке","Подписан","Отклонён","Архив"].indexOf(status)<0) throw new Error("Недопустимый статус АОСР.");
  var attachmentLinks=spOpsText_(data.attachments,3000);
  if(status==="Подписан"&&!attachmentLinks) throw new Error("Для статуса «Подписан» укажи ссылку на подписанный скан или электронный документ.");
  var row={id:data.id||"","Объект":object,"Тип акта":actType,"Номер акта":number,"Дата акта":actDate,"Место работ":spOpsText_(data.location,500),
    "Работы, предъявленные к освидетельствованию":spOpsText_(data.works,3000),"Проектная документация":spOpsText_(data.projectDocs,3000),"Материалы и изделия":spOpsText_(data.materials,3000),
    "Документы соответствия":spOpsText_(data.complianceDocs,3000),"Дата начала работ":start,"Дата окончания работ":end,"Нормативные требования и проектные решения":spOpsText_(data.requirements,3000),
    "Разрешение на последующие работы":spOpsText_(data.nextWorks,2000),"Дополнительный пункт 1":spOpsText_(data.extra1,3000),"Дополнительный пункт 2":spOpsText_(data.extra2,3000),"Дополнительный пункт 3":spOpsText_(data.extra3,3000),"Подписанты JSON":JSON.stringify(signers),"Ссылки на приложения":attachmentLinks,"Статус":status,
    "Ответственный":spOpsText_(data.assignee,200),"Примечание":spOpsText_(data.note,2000)};
  var requiredFields=["Место работ","Работы, предъявленные к освидетельствованию","Проектная документация","Материалы и изделия","Документы соответствия","Нормативные требования и проектные решения"];
  if(actType==="aosr_hidden") requiredFields.push("Разрешение на последующие работы");
  if(actType==="aosr_structure" && !row["Дополнительный пункт 1"]) throw new Error("Для акта ответственных конструкций заполни пункт 3: скрытые работы, влияющие на безопасность конструкций, с датами и номерами актов.");
  if(actType==="aosr_network") {
    if(!row["Дополнительный пункт 1"]) throw new Error("Для акта участков сетей укажи технические условия подключения: номер, дату, организацию и срок действия.");
    if(!row["Дополнительный пункт 2"]) throw new Error("Для акта участков сетей укажи скрытые работы, влияющие на безопасность сетей, с датами и номерами АОСР.");
    if(!row["Дополнительный пункт 3"]) throw new Error("Для акта участков сетей укажи необходимые испытания и опробования.");
  }
  requiredFields.forEach(function(k){if(!row[k])throw new Error("Заполни поле акта: «"+k+"». ");});
  var saved=spOpsPut_("aosr",row,["Объект","Номер акта","Работы, предъявленные к освидетельствованию"],{"Подписанты JSON":12000});
  var registerId="PTO-"+saved.id;
  spOpsPut_("pto",{id:registerId,"Объект":object,"Тип документа":actTypes[actType],"Номер":number,"Название":actTypes[actType]+" №"+number,"Дата":actDate,"Статус":status,"Ссылка":attachmentLinks,"Раздел/работа":row["Работы, предъявленные к освидетельствованию"],"Примечание":row["Примечание"],"Ответственный":row["Ответственный"],"Подраздел/оси":row["Место работ"],"Дата подписания":status==="Подписан"?actDate:"","Подписанты":signers.filter(function(x){return x.fullName;}).map(function(x){return [x.role,x.fullName,x.organization,x.authority].filter(Boolean).join(" — ");}).join("; "),"Формат файла":"PDF / скан (по ссылке)","Вид подписи":"Не подтверждён системой; проверь исходный файл"},["Объект","Тип документа","Название"],{"Раздел/работа":300,"Подписанты":3000});
  spOpsPtoAudit_(object,actTypes[actType],saved.id,saved.updated?"Обновление":"Создание",row,data.author);
  saved.message=saved.updated?"Акт обновлён и реестр ПТО синхронизирован.":"Акт создан и добавлен в реестр ПТО.";
  return saved;
}

// STAGE 3 — PTO DOCUMENT REGISTER (not a substitute for legally signed executive documents)
function spOpsGetPtoDocs_(objectName) {
  try { var items=spOpsList_("pto",objectName,500); return {success:true,items:items,count:items.length}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSavePtoDoc_(data) {
  data=data||{};
  var status=spOpsText_(data.status,50)||"Черновик";
  if(SP_PTO_STATUSES_.indexOf(status)===-1) throw new Error("Недопустимый статус документа ПТО.");
  var docObject=spOpsValidateObject_(data.object,false), docType=spOpsText_(data.docType,100), docNumber=spOpsText_(data.number,100);
  if (docNumber) {
    var duplicate=spOpsRead_("pto").items.find(function(r) {
      return r.ID!==String(data.id||"") && String(r["Объект"]||"")===docObject && String(r["Тип документа"]||"")===docType && String(r["Номер"]||"").trim().toLowerCase()===docNumber.toLowerCase();
    });
    if (duplicate) throw new Error("Документ с таким номером уже зарегистрирован для этого объекта: "+duplicate.ID);
  }
  var docName=spOpsText_(data.name,500);
  if (!docType || !docName) throw new Error("Укажи тип и название документа.");
  var date=spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false);
  var checkedAt=spOpsIsoDate_(data.checkedAt,"Дата проверки",true);
  var signedDate=spOpsIsoDate_(data.signedDate,"Дата подписания",true);
  var link=spOpsText_(data.link,1500), signatories=spOpsText_(data.signatories,1500);
  var fileFormat=spOpsText_(data.fileFormat,40)||"Не указан";
  var signatureType=spOpsText_(data.signatureType,80)||"Не указано";
  var formats=["XML","DOCX","ODT","PDF","IFC","LandXML","XLSX","ZIP","Другое","Не указан"];
  var signatureTypes=["УКЭП","УНЭП / Госуслуги","Бумажная подпись (скан)","Бумажный оригинал","Не подписан","Не указано"];
  if(formats.indexOf(fileFormat)<0) throw new Error("Недопустимый формат файла.");
  if(signatureTypes.indexOf(signatureType)<0) throw new Error("Недопустимый вид подписи.");
  if (status === "Подписан") {
    if (!link) throw new Error("Для статуса «Подписан» добавь ссылку на подписанный файл.");
    if (!signedDate) throw new Error("Для подписанного документа укажи дату подписания.");
    if (!signatories) throw new Error("Для подписанного документа укажи ФИО и должности подписантов.");
    if (signatureType==="Не подписан" || signatureType==="Не указано") throw new Error("Укажи фактический вид подписи. Система не создаёт и не проверяет электронную подпись.");
  }
  var row={id:data.id||"", "Объект":docObject, "Тип документа":docType, "Номер":docNumber,
    "Название":docName, "Дата":date, "Статус":status,
    "Ссылка":link, "Раздел/работа":spOpsText_(data.workRef,300), "Примечание":spOpsText_(data.note,2000),
    "Ответственный":spOpsText_(data.assignee,150), "Проверил":spOpsText_(data.checkedBy,150), "Дата проверки":checkedAt, "Подраздел/оси":spOpsText_(data.axes,200),
    "Дата подписания":signedDate,"Подписанты":signatories,"Формат файла":fileFormat,"Вид подписи":signatureType};
  var res=spOpsPut_("pto",row,["Объект","Тип документа","Название"],{"Подписанты":1500});
  spOpsPtoAudit_(docObject,"Реестр ПТО",res.id,res.updated?"Обновление":"Создание",row,data.author);
  res.docId=res.id; return res;
}

// STAGE 5 — CONTRACTORS / SUPPLIERS
function spOpsGetContractors_() {
  try { var items=spOpsList_("contractors","",500); return {success:true,items:items,count:items.length}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSaveContractor_(data) {
  data=data||{};
  var type=spOpsText_(data.type,50)||"Подрядчик";
  if(["Подрядчик","Поставщик","Субподрядчик","Аренда техники","Другое"].indexOf(type)===-1) throw new Error("Недопустимый тип контрагента.");
  var status=spOpsText_(data.status,50)||"Проверяется";
  if(["Проверяется","Активен","Приостановлен","Чёрный список","Архив"].indexOf(status)===-1) throw new Error("Недопустимый статус контрагента.");
  var inn=spOpsText_(data.inn,12);
  if(inn && !/^\d{10}(\d{2})?$/.test(inn)) throw new Error("ИНН должен содержать 10 или 12 цифр.");
  var cleanName=spOpsText_(data.name,300), cleanRegion=spOpsText_(data.region,150);
  var duplicate=spOpsRead_("contractors").items.find(function(r) {
    if (r.ID===String(data.id||"")) return false;
    if (inn) return String(r["ИНН"]||"").trim()===inn;
    return !String(r["ИНН"]||"").trim() && String(r["Наименование"]||"").trim().toLowerCase()===cleanName.toLowerCase() && String(r["Регион"]||"").trim().toLowerCase()===cleanRegion.toLowerCase();
  });
  if(duplicate) throw new Error("Похожий контрагент уже есть в базе: "+duplicate.ID);
  var rating=spOpsNumber_(data.rating,"Рейтинг",0,5,true);
  var row={id:data.id||"", "Тип":type,"Наименование":cleanName,"ИНН":inn,"Контакт":spOpsText_(data.contact,150),"Телефон":spOpsText_(data.phone,50),"Email":spOpsText_(data.email,150),"Специализация":spOpsText_(data.specialty,500),"Регион":cleanRegion,"Статус":status,"Рейтинг":rating,"Комментарий":spOpsText_(data.note,2000)};
  var res=spOpsPut_("contractors",row,["Наименование"]); res.contractorId=res.id; return res;
}

// STAGE 5 — MATERIAL CATALOG / STOCK MOVEMENTS / PURCHASE REQUESTS
function spOpsGetMaterials_() {
  try {
    var rows=spOpsRead_("materials").items;
    var movements=spOpsRead_("movements").items;
    var stockByMaterial={};
    function addStock(materialId,location,delta){
      if(!materialId)return;
      var loc=String(location||"Без склада").trim()||"Без склада";
      if(!stockByMaterial[materialId])stockByMaterial[materialId]={};
      stockByMaterial[materialId][loc]=(stockByMaterial[materialId][loc]||0)+delta;
    }
    movements.forEach(function(m){
      var id=m["Материал ID"], qty=Number(m["Количество"]||0), type=m["Тип"], from=m["Объект"]||"Без склада", to=m["Объект-получатель"]||"";
      if(type==="Приход")addStock(id,from,qty);
      else if(type==="Расход"||type==="Списание")addStock(id,from,-qty);
      else if(type==="Перемещение"){addStock(id,from,-qty);addStock(id,to,qty);}
    });
    var items=rows.map(function(r){
      var locMap=stockByMaterial[r.ID]||{};
      var locations=Object.keys(locMap).map(function(name){return {object:name,quantity:locMap[name]};});
      var total=locations.reduce(function(sum,item){return sum+Number(item.quantity||0);},0);
      var min=Number(r["Мин. остаток"]||0);
      return {id:r.ID,name:r["Наименование"],category:r["Категория"],unit:r["Ед."],minStock:min,active:r["Активен"]!=="Нет",stock:total,locations:locations,low:total<min};
    });
    return {success:true,items:items,count:items.length};
  } catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSaveMaterial_(data) {
  data=data||{};
  var cleanName=spOpsText_(data.name,300), cleanUnit=spOpsText_(data.unit,40);
  var duplicate=spOpsRead_("materials").items.find(function(r) {
    return r.ID!==String(data.id||"") && String(r["Наименование"]||"").trim().toLowerCase()===cleanName.toLowerCase() && String(r["Ед."]||"").trim().toLowerCase()===cleanUnit.toLowerCase();
  });
  if(duplicate) throw new Error("Материал с таким названием и единицей уже существует: "+duplicate.ID);
  var row={id:data.id||"", "Наименование":cleanName,"Категория":spOpsText_(data.category,120),"Ед.":cleanUnit,"Мин. остаток":spOpsNumber_(data.minStock,"Минимальный остаток",0,100000000,true),"Активен":data.active===false?"Нет":"Да"};
  var res=spOpsPut_("materials",row,["Наименование","Ед."]); res.materialId=res.id; return res;
}
function spOpsGetMaterialMovements_(objectName) {
  try { var items=spOpsList_("movements",objectName,500); return {success:true,items:items,count:items.length}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSaveMaterialMovement_(data) {
  data=data||{};
  var type=spOpsText_(data.type,30);
  if(["Приход","Расход","Списание","Перемещение"].indexOf(type)===-1) throw new Error("Выбери тип движения: приход, расход, списание или перемещение.");
  var materialId=spOpsText_(data.materialId,100);
  var mat=spOpsRead_("materials").items.find(function(r){return r.ID===materialId;});
  if(!mat) throw new Error("Материал не найден. Сначала добавь его в справочник.");
  var location=spOpsValidateObject_(data.object,false), destination=spOpsValidateObject_(data.destinationObject,type==="Перемещение"?false:true);
  if(!location)throw new Error("Укажи склад или объект, откуда выполняется движение.");
  if(type==="Перемещение"&&(!destination||destination===location))throw new Error("Для перемещения укажи другой объект-получатель.");
  var qty=spOpsNumber_(data.quantity,"Количество",0.000001,100000000,false);
  var movements=spOpsRead_("movements").items;
  var stock=0;
  movements.forEach(function(m){
    if(m["Материал ID"]!==materialId)return;
    var from=String(m["Объект"]||"Без склада"), to=String(m["Объект-получатель"]||""), q=Number(m["Количество"]||0);
    if(from===location){if(m["Тип"]==="Приход")stock+=q;else if(m["Тип"]==="Расход"||m["Тип"]==="Списание"||m["Тип"]==="Перемещение")stock-=q;}
    if(m["Тип"]==="Перемещение"&&to===location)stock+=q;
  });
  if(type!=="Приход"&&qty>stock) throw new Error("Недостаточный остаток на «"+location+"»: доступно "+stock+" "+mat["Ед."]+". Движение не сохранено.");
  var price=spOpsNumber_(data.price,"Цена за единицу",0,1000000000,true);
  var row={id:"", "Дата":spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false),"Тип":type,"Материал ID":materialId,"Материал":mat["Наименование"],"Объект":location,"Количество":qty,"Цена за ед.":price,"Сумма":price===""?"":qty*price,"Поставщик ID":spOpsText_(data.supplierId,100),"Документ":spOpsText_(data.document,200),"Комментарий":spOpsText_(data.note,1500),"Автор":spOpsText_(data.author,150),"Объект-получатель":destination};
  var res=spOpsPut_("movements",row,["Объект","Материал","Количество"]); res.movementId=res.id; return res;
}
function spOpsGetPurchaseRequests_(objectName) {
  try { var items=spOpsList_("requests",objectName,500); return {success:true,items:items,count:items.length}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSavePurchaseRequest_(data) {
  data=data||{};
  var status=spOpsText_(data.status,50)||"Новая";
  if(["Новая","Согласование","Заказана","Получена","Отклонена"].indexOf(status)===-1) throw new Error("Недопустимый статус заявки.");
  var row={id:data.id||"", "Дата":spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false),"Объект":spOpsValidateObject_(data.object,false),"Материал":spOpsText_(data.material,300),"Количество":spOpsNumber_(data.quantity,"Количество",0.000001,100000000,false),"Ед.":spOpsText_(data.unit,40),"Нужно к":spOpsIsoDate_(data.neededBy,"Нужно к",true),"Статус":status,"Ответственный":spOpsText_(data.assignee,150),"Комментарий":spOpsText_(data.note,1500)};
  var res=spOpsPut_("requests",row,["Объект","Материал","Количество"]); res.requestId=res.id; return res;
}
function spOpsUpdatePurchaseRequestStatus_(id,status) {
  var r=spOpsRead_("requests").items.find(function(x){return x.ID===String(id||"");});
  if(!r) throw new Error("Заявка на закупку не найдена.");
  return spOpsSavePurchaseRequest_({id:id,date:r["Дата"],object:r["Объект"],material:r["Материал"],quantity:r["Количество"],unit:r["Ед."],neededBy:r["Нужно к"],status:status,assignee:r["Ответственный"],note:r["Комментарий"]});
}
function spOpsGetEquipment_(objectName) {
  try { var items=spOpsList_("equipment",objectName,500); return {success:true,items:items,count:items.length}; }
  catch(e){ return {success:false,message:e.message||String(e),items:[]}; }
}
function spOpsSaveEquipment_(data) {
  data=data||{};
  var status=spOpsText_(data.status,50)||"На объекте";
  if(["На объекте","На складе","В ремонте","Списано","Аренда"].indexOf(status)===-1) throw new Error("Недопустимый статус техники.");
  var inventoryNo=spOpsText_(data.inventoryNo,100);
  if(inventoryNo){var duplicate=spOpsRead_("equipment").items.find(function(r){return r.ID!==String(data.id||"")&&String(r["Инв. номер"]||"").trim().toLowerCase()===inventoryNo.toLowerCase();});if(duplicate)throw new Error("Оборудование с таким инвентарным номером уже зарегистрировано: "+duplicate.ID);}
  var row={id:data.id||"", "Наименование":spOpsText_(data.name,300),"Категория":spOpsText_(data.category,120),"Инв. номер":inventoryNo,"Объект":spOpsValidateObject_(data.object,true),"Статус":status,"Ответственный":spOpsText_(data.assignee,150),"Стоимость":spOpsNumber_(data.cost,"Стоимость",0,10000000000,true),"Комментарий":spOpsText_(data.note,1500)};
  var res=spOpsPut_("equipment",row,["Наименование"]); res.equipmentId=res.id; return res;
}

// STAGE 5 — FINANCE: CASH MOVEMENTS AND PROJECT BUDGETS
function spOpsGetFinanceDashboard_(period, allowedObjects) {
  try {
    period=spOpsText_(period,20)||"month";
    var allowedKeys = Array.isArray(allowedObjects) ? allowedObjects.map(function(v){return String(v||"").trim().toLowerCase();}) : null;
    if (allowedKeys && allowedKeys.indexOf("*") !== -1) allowedKeys = null;
    function allowed(row){ return !allowedKeys || allowedKeys.indexOf(String(row["Объект"]||"").trim().toLowerCase()) !== -1; }
    var today=spOpsToday_(); var start=today.substring(0,7)+"-01";
    if(period==="week"){ var w=new Date(); w.setDate(w.getDate()-6); start=Utilities.formatDate(w,MOSCOW_TZ,"yyyy-MM-dd"); }
    else if(period==="year") start=today.substring(0,4)+"-01-01";
    var rows=spOpsRead_("finance").items.filter(function(r){return String(r["Дата"]||"")>=start && r["Статус"]!=="Отменено" && allowed(r);});
    var paidRows=rows.filter(function(r){return r["Статус"]==="Оплачено";});
    var pendingRows=rows.filter(function(r){return r["Статус"]!=="Оплачено";});
    var income=0,expense=0,pendingIncome=0,pendingExpense=0,byObject={};
    paidRows.forEach(function(r){ var amount=Number(r["Сумма"]||0); var isIncome=r["Тип"]==="Доход"; if(isIncome) income+=amount; else expense+=amount; var o=r["Объект"]||"Без объекта"; if(!byObject[o])byObject[o]={object:o,income:0,expense:0}; byObject[o][isIncome?"income":"expense"]+=amount; });
    pendingRows.forEach(function(r){var amount=Number(r["Сумма"]||0);if(r["Тип"]==="Доход")pendingIncome+=amount;else pendingExpense+=amount;});
    var budgetRows=spOpsRead_("budgets").items.filter(allowed); var budgetTotal=0; var budgetPeriod=today.substring(0,7); budgetRows.forEach(function(b){var bp=String(b["Период"]||"");if(!bp||bp===budgetPeriod||(period==="year"&&bp.substring(0,4)===today.substring(0,4)))budgetTotal+=Number(b["План"]||0);});
    return {success:true,period:period,from:start,to:today,income:income,expense:expense,balance:income-expense,pendingIncome:pendingIncome,pendingExpense:pendingExpense,budget:budgetTotal,utilization:budgetTotal>0?expense/budgetTotal:0,byObject:Object.keys(byObject).map(function(k){return byObject[k];}).sort(function(a,b){return b.expense-a.expense;}),items:rows.slice(0,300)};
  } catch(e){return {success:false,message:e.message||String(e),items:[]};}
}
function spOpsSaveFinanceOperation_(data) {
  data=data||{};
  var type=spOpsText_(data.type,30);
  if(["Доход","Расход"].indexOf(type)===-1) throw new Error("Выбери тип операции: доход или расход.");
  var status=spOpsText_(data.status,50)||"Оплачено";
  if(SP_FIN_STATUSES_.indexOf(status)===-1) throw new Error("Недопустимый статус операции.");
  var row={id:data.id||"", "Дата":spOpsIsoDate_(data.date||spOpsToday_(),"Дата",false),"Тип":type,"Категория":spOpsText_(data.category,120),"Объект":spOpsValidateObject_(data.object,true),"Контрагент":spOpsText_(data.counterparty,250),"Сумма":spOpsNumber_(data.amount,"Сумма",0.01,100000000000,false),"Описание":spOpsText_(data.description,2000),"Статус":status,"Источник":spOpsText_(data.source,80)||"CRM","Связанный ID":spOpsText_(data.relatedId,100),"Автор":spOpsText_(data.author,150)};
  var res=spOpsPut_("finance",row,["Тип","Категория","Сумма"]); res.operationId=res.id; return res;
}
function spOpsGetBudgets_(objectName, allowedObjects) {
  try {
    var items=spOpsList_("budgets",objectName,500);
    if (Array.isArray(allowedObjects)) {
      var keys=allowedObjects.map(function(v){return String(v||"").trim().toLowerCase();});
      if (keys.indexOf("*")===-1) items=items.filter(function(r){return keys.indexOf(String(r["Объект"]||"").trim().toLowerCase())!==-1;});
    }
    return {success:true,items:items,count:items.length};
  }
  catch(e){return {success:false,message:e.message||String(e),items:[]};}
}
function spOpsSaveBudget_(data) {
  data=data||{};
  var object=spOpsValidateObject_(data.object,false);
  var category=spOpsText_(data.category,120);
  var period=spOpsText_(data.period,30)||Utilities.formatDate(new Date(),MOSCOW_TZ,"yyyy-MM");
  if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(period)) throw new Error("Период бюджета укажи в формате ГГГГ-ММ.");
  var existingId=String(data.id||"");
  if(!existingId){
    var existing=spOpsRead_("budgets").items.find(function(r){return String(r["Объект"]||"")===object&&String(r["Категория"]||"").trim().toLowerCase()===category.toLowerCase()&&String(r["Период"]||"")===period;});
    if(existing) existingId=existing.ID;
  }
  var row={id:existingId, "Объект":object,"Категория":category,"План":spOpsNumber_(data.planned,"Плановый бюджет",0,100000000000,false),"Период":period,"Комментарий":spOpsText_(data.note,1500)};
  var res=spOpsPut_("budgets",row,["Объект","Категория","План"]); res.budgetId=res.id; return res;
}

// STAGE 5 — PAYROLL: RF 2026 tax estimate, employer cost and advances.
// This is an operational estimate, not statutory payroll/tax reporting.
var SP_PAYROLL_SETTINGS_KEY_ = "SP_PAYROLL_TAX_SETTINGS_V3";
var SP_PAYROLL_DEFAULT_SETTINGS_ = {
  settingsYear: 2026,
  insuranceBase: 2979000,
  insuranceRate: 30,
  insuranceAboveRate: 15.1,
  mrot: 27093,
  insuranceScheme: "general", // general statutory tariff; special schemes are intentionally not enabled in this construction-company profile
  injuryRate: 0.2,             // minimum tariff; replace with the employer's SFR notice
  reserveRate: 0,
  includeEmployerCosts: true
};

function spPayrollGetSettings_() {
  var settings = Object.assign({}, SP_PAYROLL_DEFAULT_SETTINGS_);
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(SP_PAYROLL_SETTINGS_KEY_);
    if (raw) settings = Object.assign(settings, JSON.parse(raw));
    if (settings.insuranceScheme !== "general") settings.insuranceScheme = "general";
  } catch (e) {}
  return {success:true, settings:settings, ndflScale:[
    {from:0,to:2400000,rate:13},{from:2400000,to:5000000,rate:15},
    {from:5000000,to:20000000,rate:18},{from:20000000,to:50000000,rate:20},
    {from:50000000,to:null,rate:22}
  ]};
}
function spPayrollSaveSettings_(data) {
  data = data || {};
  var settings = {
    settingsYear: spOpsNumber_(data.settingsYear, "Год тарифов", 2026, 2035, false),
    insuranceBase: spOpsNumber_(data.insuranceBase, "Предельная база страховых взносов", 1, 1000000000, false),
    insuranceRate: spOpsNumber_(data.insuranceRate, "Тариф страховых взносов", 0, 100, false),
    insuranceAboveRate: spOpsNumber_(data.insuranceAboveRate, "Тариф сверх предельной базы", 0, 100, false),
    mrot: SP_PAYROLL_DEFAULT_SETTINGS_.mrot,
    insuranceScheme: spOpsText_(data.insuranceScheme, 40) || "general",
    injuryRate: spOpsNumber_(data.injuryRate, "Тариф травматизма", 0, 8.5, false),
    reserveRate: spOpsNumber_(data.reserveRate, "Резерв прочих затрат", 0, 100, false),
    includeEmployerCosts: data.includeEmployerCosts !== false
  };
  if (settings.insuranceScheme !== "general") throw new Error("Для текущего профиля доступен общий тариф. Льготный тариф можно включить только после отдельной проверки права на него.");
  if (settings.settingsYear !== 2026) throw new Error("В этой версии проверены налоговые параметры 2026 года. Для другого года нужен обновлённый нормативный профиль.");
  if (settings.insuranceScheme === "general" && (settings.insuranceRate !== 30 || settings.insuranceAboveRate !== 15.1)) {
    // Custom general rates are allowed for a formally confirmed special case, but are visible in settings.
  }
  PropertiesService.getScriptProperties().setProperty(SP_PAYROLL_SETTINGS_KEY_, JSON.stringify(settings));
  return {success:true, settings:settings, message:"Параметры зарплатных расчётов сохранены."};
}
function spPayrollMoney_(n) { return Math.round((Number(n) || 0) * 100) / 100; }
function spPayrollNdfLTotal_(annualBase, mode) {
  var income = Math.max(0, Number(annualBase) || 0);
  if (mode === "Нерезидент 30%") return Math.round(income * 0.30);
  var bands = [
    {limit:2400000, rate:0.13},
    {limit:5000000, rate:0.15},
    {limit:20000000, rate:0.18},
    {limit:50000000, rate:0.20},
    {limit:Infinity, rate:0.22}
  ];
  var tax = 0, lower = 0;
  bands.forEach(function(b) {
    if (income > lower) tax += (Math.min(income, b.limit) - lower) * b.rate;
    lower = b.limit;
  });
  return Math.round(tax);
}
function spPayrollNdfLCurrent_(previousBase, currentGross, mode) {
  return Math.max(0, spPayrollNdfLTotal_(Number(previousBase || 0) + Number(currentGross || 0), mode) - spPayrollNdfLTotal_(Number(previousBase || 0), mode));
}
function spPayrollGrossUpNet_(targetNet, previousBase, mode) {
  var target = Math.max(0, Number(targetNet) || 0);
  if (!target) return 0;
  var low = target, high = Math.max(target * 1.6 + 1000, target + 1000), i;
  function netAt(gross) { return gross - spPayrollNdfLCurrent_(previousBase, gross, mode); }
  for (i = 0; i < 20 && netAt(high) < target; i++) high *= 2;
  for (i = 0; i < 80; i++) {
    var mid = (low + high) / 2;
    if (netAt(mid) < target) low = mid; else high = mid;
  }
  var result = Math.ceil(high * 100) / 100;
  while (netAt(result) + 0.00001 < target) result = spPayrollMoney_(result + 0.01);
  return spPayrollMoney_(result);
}
function spPayrollGeneralInsurance_(previousBase, currentBase, settings) {
  var cap = Number(settings.insuranceBase || 2979000), rate = Number(settings.insuranceRate || 30), above = Number(settings.insuranceAboveRate || 15.1);
  var before = Math.max(0, Number(previousBase) || 0), amount = Math.max(0, Number(currentBase) || 0), after = before + amount;
  var within = Math.max(0, Math.min(after, cap) - Math.min(before, cap));
  var over = Math.max(0, after - Math.max(before, cap));
  return spPayrollMoney_(within * rate / 100 + over * above / 100);
}
function spPayrollInsurance_(monthlyGross, previousAnnualBase, settings) {
  return spPayrollGeneralInsurance_(previousAnnualBase, monthlyGross, settings);
}
function spPayrollPriorBases_(employeeId, period, payrate, payrollItems) {
  var year = String(period).substring(0,4), taxBase = 0, insuranceBase = 0;
  var carryYear = String(payrate && payrate["Год базы"] || "");
  if (carryYear === year) {
    taxBase += Number(payrate["НДФЛ база до CRM"] || 0);
    insuranceBase += Number(payrate["База взносов до CRM"] || 0);
  }
  (payrollItems || []).forEach(function(r) {
    if (String(r["ID сотрудника"] || "") !== String(employeeId) || String(r["Период"] || "").substring(0,4) !== year || String(r["Период"] || "") >= String(period)) return;
    if (String(r["Статус"] || "") === "Отменено") return;
    var gross = Number(r["НДФЛ база"] || 0);
    if (!gross) gross = Number(r["Начислено"] || 0) + Number(r["Премия"] || 0);
    taxBase += gross;
    var ins = Number(r["База страховых взносов"] || 0);
    insuranceBase += ins || gross;
  });
  return {ndfl:taxBase, insurance:insuranceBase};
}
function spPayrollAdvanceTotals_(period) {
  var totals = {};
  var rows = spOpsRead_("payrollAdvances").items;
  rows.forEach(function(r) {
    if (String(r["Период"] || "") !== String(period) || String(r["Статус"] || "Оплачено") !== "Оплачено") return;
    var key = String(r["ID сотрудника"] || "");
    if (!key) return;
    if (!totals[key]) totals[key] = {amount:0, ndfl:0};
    totals[key].amount += Number(r["Сумма"] || 0);
    totals[key].ndfl += Number(r["НДФЛ удержан"] || 0);
  });
  Object.keys(totals).forEach(function(k){
    totals[k].amount = spPayrollMoney_(totals[k].amount);
    totals[k].ndfl = spPayrollMoney_(totals[k].ndfl);
  });
  return totals;
}
function spPayrollBuildAmounts_(grossBase, bonus, deductions, advances, previous, payrate, settings) {
  var mode = String(payrate && payrate["НДФЛ режим"] || "Прогрессивная 13–22%");
  if (["Прогрессивная 13–22%","Нерезидент 30%"].indexOf(mode) === -1) mode = "Прогрессивная 13–22%";
  var gross = spPayrollMoney_(Number(grossBase || 0) + Number(bonus || 0));
  var ndfl = spPayrollNdfLCurrent_(previous.ndfl, gross, mode);
  var netBeforeAdvances = spPayrollMoney_(Math.max(0, gross - ndfl - Number(deductions || 0)));
  var advanceInfo = advances && typeof advances === "object" ? advances : {amount:Number(advances || 0),ndfl:0};
  var advance = spPayrollMoney_(Number(advanceInfo.amount || 0));
  var advanceNdfl = spPayrollMoney_(Number(advanceInfo.ndfl || 0));
  var ndflOverheld = spPayrollMoney_(Math.max(0, advanceNdfl - ndfl));
  var ndflRemaining = spPayrollMoney_(Math.max(0, ndfl - advanceNdfl));
  var overadvance = spPayrollMoney_(Math.max(0, advance - netBeforeAdvances));
  var payable = spPayrollMoney_(Math.max(0, netBeforeAdvances - advance));
  var isExecutive = !!(payrate && (payrate["Руководитель организации"] === "Да" || payrate.isExecutive === true));
  var insuranceBase = isExecutive ? Math.max(gross, Number(settings.mrot || SP_PAYROLL_DEFAULT_SETTINGS_.mrot || 27093)) : gross;
  var insurance = spPayrollInsurance_(insuranceBase, previous.insurance, settings);
  var injuryRate = Number(settings.injuryRate || 0);
  var additionalRate = Number(payrate && payrate["Доп. тариф ОПС, %"] || 0);
  var injury = spPayrollMoney_(gross * injuryRate / 100);
  var additional = spPayrollMoney_(gross * additionalRate / 100);
  var reserve = spPayrollMoney_(gross * Number(settings.reserveRate || 0) / 100);
  var include = settings.includeEmployerCosts !== false;
  var companyCost = spPayrollMoney_(gross + (include ? insurance + injury + additional + reserve : 0));
  var overheadPercent = netBeforeAdvances > 0 ? spPayrollMoney_((companyCost / netBeforeAdvances - 1) * 100) : 0;
  return {gross:gross,insuranceBase:spPayrollMoney_(insuranceBase),isExecutive:isExecutive,ndfl:ndfl,ndflAdvance:advanceNdfl,ndflRemaining:ndflRemaining,ndflOverheld:ndflOverheld,netBeforeAdvances:netBeforeAdvances,advances:advance,overadvance:overadvance,payable:payable,insurance:insurance,injury:injury,additional:additional,reserve:reserve,companyCost:companyCost,overheadPercent:overheadPercent,include:include,taxMode:mode,injuryRate:injuryRate,additionalRate:additionalRate};
}
function spPayrollFinanceUpsert_(source, relatedId, data) {
  var existing = spOpsRead_("finance").items.find(function(r){return String(r["Источник"] || "") === source && String(r["Связанный ID"] || "") === relatedId;});
  // Deterministic fallback ID prevents duplicate finance rows if two authorized users confirm the same payroll action concurrently.
  var stableId = "PFIN-" + (String(source || "") + "_" + String(relatedId || "")).replace(/[^A-Za-z0-9_-]/g,"_").substring(0,84);
  var payload = Object.assign({}, data, {source:source, relatedId:relatedId, id:existing ? existing.ID : stableId});
  return spOpsSaveFinanceOperation_(payload);
}
function spPayrollFinanceCancel_(source, relatedId, reason) {
  var existing = spOpsRead_("finance").items.find(function(r){return String(r["Источник"] || "") === source && String(r["Связанный ID"] || "") === relatedId;});
  if (!existing || String(existing["Статус"] || "") === "Отменено") return null;
  return spOpsSaveFinanceOperation_({
    id:existing.ID,
    type:existing["Тип"] || "Расход",
    category:existing["Категория"] || "НДФЛ",
    object:existing["Объект"] || "",
    counterparty:existing["Контрагент"] || "ФНС — НДФЛ",
    amount:Math.max(0.01,Number(existing["Сумма"] || 0.01)),
    date:spOpsToday_(),
    description:(existing["Описание"] || "") + " · " + (reason || "Обязательство скорректировано при сверке зарплаты"),
    status:"Отменено",
    author:existing["Автор"] || "Payroll",
    source:source,
    relatedId:relatedId
  });
}
function spPayrollGetPayrate_(employeeId, name, rates, period) {
  var candidates = (rates || []).filter(function(r) {
    var same = String(r["ID сотрудника"] || "") === String(employeeId) || (!r["ID сотрудника"] && String(r["ФИО"] || "").trim().toLowerCase() === String(name || "").trim().toLowerCase());
    return same && (!r["Действует с"] || String(r["Действует с"]) <= String(period) + "-31");
  }).sort(function(a,b){return String(b["Действует с"] || "").localeCompare(String(a["Действует с"] || ""));});
  return candidates[0] || null;
}
function spOpsGetPayRates_(){
  try {var items=spOpsList_("payrates","",1000);return {success:true,items:items,count:items.length};}
  catch(e){return {success:false,message:e.message||String(e),items:[]};}
}
function spOpsSavePayRate_(data){
  data=data||{};
  var type=spOpsText_(data.rateType,30)||"Часовая";
  if(["Часовая","Сменная","Оклад"].indexOf(type)===-1)throw new Error("Поддерживаются часовая, сменная ставка и месячный оклад.");
  var rateMode=spOpsText_(data.rateMode,30)||"До НДФЛ";
  if(["На руки","До НДФЛ"].indexOf(rateMode)===-1)throw new Error("Выбери, ставка указана на руки или до НДФЛ.");
  var taxMode=spOpsText_(data.taxMode,60)||"Прогрессивная 13–22%";
  if(["Прогрессивная 13–22%","Нерезидент 30%"].indexOf(taxMode)===-1)throw new Error("Недопустимый режим НДФЛ.");
  var employeeId=spOpsText_(data.employeeId,100), name=spOpsText_(data.name,200);
  var isExecutive = data.isExecutive === true;
  var rate=spOpsNumber_(data.rate,"Ставка",isExecutive?0:0.01,10000000,false);
  if(!employeeId&&!name)throw new Error("Укажи сотрудника или его ID.");
  var extra=spOpsNumber_(data.additionalRate,"Доп. тариф ОПС",0,9,true); if(extra==="")extra=0;
  if ([0,2,4,6,7,8,9].indexOf(Number(extra)) === -1) throw new Error("Дополнительный тариф ОПС должен соответствовать применимой ставке: 0, 2, 4, 6, 7, 8 или 9%. Проверь основание по СОУТ / ст. 428 НК РФ.");
  var taxCarry=spOpsNumber_(data.taxCarry,"НДФЛ база до CRM",0,1000000000,true); if(taxCarry==="")taxCarry=0;
  var insCarry=spOpsNumber_(data.insuranceCarry,"База взносов до CRM",0,1000000000,true); if(insCarry==="")insCarry=0;
  var carryYear=spOpsText_(data.carryYear,4)||"2026";
  if(!/^20\d{2}$/.test(carryYear))throw new Error("Год базы должен быть указан в формате ГГГГ.");
  var normHours=spOpsNumber_(data.normHours,"Норма часов в месяц",1,400,true); if(normHours==="") normHours=208;
  var effectiveFrom=spOpsIsoDate_(data.effectiveFrom||spOpsToday_(),"Действует с",false);
  // Keep rate history: update only the rate version with the same effective date.
  // A new effective date creates a new row so historical payrolls keep their original terms.
  var allRateRows=spOpsRead_("payrates").items;
  function sameEmployeeRate_(r){return employeeId?String(r["ID сотрудника"]||"")===employeeId:(!r["ID сотрудника"]&&String(r["ФИО"]||"").trim().toLowerCase()===name.toLowerCase());}
  var existing=allRateRows.find(function(r){return sameEmployeeRate_(r) && String(r["Действует с"]||"")===effectiveFrom;});
  // When a new rate version is added mid-year, carry-forward bases from the latest earlier version
  // unless the accountant explicitly supplied non-zero carry values in this form. This prevents
  // a pay-rate change from silently resetting the employee's accumulated annual tax/insurance base.
  if(existing){
    // Editing an existing effective-date version must not wipe its imported annual bases
    // just because the form was opened with default zero values.
    if(Number(taxCarry||0)===0)taxCarry=Number(existing["НДФЛ база до CRM"]||0);
    if(Number(insCarry||0)===0)insCarry=Number(existing["База взносов до CRM"]||0);
  } else {
    var priorCarry=allRateRows.filter(function(r){return sameEmployeeRate_(r) && String(r["Год базы"]||"")===carryYear && String(r["Действует с"]||"")<effectiveFrom;})
      .sort(function(a,b){return String(b["Действует с"]||"").localeCompare(String(a["Действует с"]||""));})[0];
    if(priorCarry){
      if(Number(taxCarry||0)===0)taxCarry=Number(priorCarry["НДФЛ база до CRM"]||0);
      if(Number(insCarry||0)===0)insCarry=Number(priorCarry["База взносов до CRM"]||0);
    }
  }
  var row={id:existing?existing.ID:"", "ID сотрудника":employeeId,"ФИО":name,"Объект":spOpsValidateObject_(data.object,true),"Тип ставки":type,"Ставка":rate,"Действует с":effectiveFrom,"Комментарий":spOpsText_(data.note,1000),"Режим ставки":rateMode,"НДФЛ режим":taxMode,"Доп. тариф ОПС, %":extra,"НДФЛ база до CRM":taxCarry,"База взносов до CRM":insCarry,"Год базы":carryYear,"Норма часов в месяц":normHours,"Руководитель организации":isExecutive?"Да":"Нет"};
  var res=spOpsPut_("payrates",row,["Тип ставки","Ставка"]);res.rateId=res.id;return res;
}
function spOpsGetPayroll_(period){
  try {
    var items=spOpsList_("payroll","",1000), p=spOpsText_(period,7);
    if(p) items=items.filter(function(r){return String(r["Период"])===p;});
    var advances = p ? spPayrollAdvanceTotals_(p) : {};
    items.forEach(function(r){
      var base = Number(r["На руки до авансов"] || 0);
      if (!base) base = Math.max(0, Number(r["Начислено"]||0) + Number(r["Премия"]||0) - Number(r["НДФЛ"]||0) - Number(r["Удержания"]||0));
      var advanceInfo = advances[String(r["ID сотрудника"]||"")] || {amount:0,ndfl:0};
      var paidAdv = Number(advanceInfo.amount || 0);
      var ndflAdvance = Number(advanceInfo.ndfl || 0);
      r["Авансы"] = paidAdv;
      r["НДФЛ удержан с авансов"] = ndflAdvance;
      r["НДФЛ остаток к удержанию"] = spPayrollMoney_(Math.max(0,Number(r["НДФЛ"]||0)-ndflAdvance));
      r["Переплата по НДФЛ"] = spPayrollMoney_(Math.max(0,ndflAdvance-Number(r["НДФЛ"]||0)));
      r["Переплата по авансам"] = spPayrollMoney_(Math.max(0,paidAdv-base));
      r["Остаток к выплате"] = spPayrollMoney_(Math.max(0,base-paidAdv));
      r["К выплате"] = r["Остаток к выплате"];
      if (r["Нагрузка работодателя, %"] === "" || r["Нагрузка работодателя, %"] == null) {
        var cost = Number(r["Полная стоимость"] || 0);
        r["Нагрузка работодателя, %"] = base > 0 && cost > 0 ? spPayrollMoney_((cost / base - 1) * 100) : 0;
      }
    });
    return {success:true,items:items,count:items.length,settings:spPayrollGetSettings_().settings};
  } catch(e){return {success:false,message:e.message||String(e),items:[]};}
}
function spOpsGeneratePayroll_(period, options){
  period=spOpsText_(period,7)||Utilities.formatDate(new Date(),MOSCOW_TZ,"yyyy-MM");
  if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(period))throw new Error("Период укажи в формате ГГГГ-ММ.");
  var settings=spPayrollGetSettings_().settings;
  if(options && typeof options === "object") {
    settings=spPayrollSaveSettings_(options).settings;
  }
  if(Number(period.substring(0,4))!==Number(settings.settingsYear)) throw new Error("Параметры страховой базы настроены на "+settings.settingsYear+" год. Для периода "+period+" сначала обнови налоговые параметры.");
  var monthStart=period+"-01";var monthEnd=new Date(Number(period.substring(0,4)),Number(period.substring(5,7)),0);var end=Utilities.formatDate(monthEnd,MOSCOW_TZ,"yyyy-MM-dd");
  var ss=spOpsSpreadsheet_(), ts=ensureTimesheetSheet_(ss), last=ts.getLastRow();
  // Read the timesheet only when it has rows. Executive minimum contributions may still require a payroll row without attendance.
  var rows=last>=2?ts.getRange(2,1,last-1,6).getDisplayValues():[], aggregates={};
  rows.forEach(function(r){
    var rawDate=r[0], date=rawDate;
    if(rawDate instanceof Date)date=Utilities.formatDate(rawDate,MOSCOW_TZ,"yyyy-MM-dd");
    else {var rawText=String(rawDate||"").trim(),ru=rawText.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);if(ru)date=ru[3]+"-"+ru[2]+"-"+ru[1];else{var d=new Date(rawText);if(!isNaN(d.getTime()))date=Utilities.formatDate(d,MOSCOW_TZ,"yyyy-MM-dd");}}
    if(String(date).substring(0,7)!==period)return;
    var employeeId=String(r[1]||"").trim(), name=String(r[2]||"").trim();if(!employeeId||!name)return;
    var status=String(r[4]||""),m=status.match(/(\d+(?:[.,]\d+)?)/),hours=m?Number(m[1].replace(",",".")):((status==="Был")?8:0);if(hours<=0)return;
    if(!aggregates[employeeId])aggregates[employeeId]={employeeId:employeeId,name:name,objects:{},hours:0,days:0};
    var objectName=String(r[3]||"").trim();if(objectName)aggregates[employeeId].objects[objectName]=true;
    aggregates[employeeId].hours+=hours;aggregates[employeeId].days+=1;
  });
  var rates=spOpsRead_("payrates").items;
  // The executive minimum insurance base can apply even when no timesheet hours were recorded.
  rates.forEach(function(candidate){
    var empId=String(candidate["ID сотрудника"]||"").trim();
    if(!empId) return;
    var currentRate=spPayrollGetPayrate_(empId,candidate["ФИО"],rates,period);
    if(!currentRate || currentRate["Руководитель организации"]!=="Да" || aggregates[empId]) return;
    var obj=String(currentRate["Объект"]||"").trim();
    var objectMap={}; if(obj)objectMap[obj]=true;
    aggregates[empId]={employeeId:empId,name:String(currentRate["ФИО"]||"Руководитель").trim(),objects:objectMap,hours:0,days:0};
  });
  var payrollData=spOpsRead_("payroll"), payroll=payrollData.items, advances=spPayrollAdvanceTotals_(period), created=0, updated=0, missing=[];
  // Keep employees with recorded advances in the payroll register even when no timesheet rows exist.
  // This prevents a cash advance from disappearing from reconciliation merely because attendance is empty.
  var advanceEmployeeIds=Object.keys(advances);
  if(advanceEmployeeIds.some(function(id){return !aggregates[id];})) {
    var employeeSheet=ensureEmployeesSheet_(ss), employeeLast=employeeSheet.getLastRow();
    var employeeRows=employeeLast>=2?employeeSheet.getRange(2,1,employeeLast-1,7).getDisplayValues():[];
    advanceEmployeeIds.forEach(function(id){
      if(aggregates[id]) return;
      var rate=spPayrollGetPayrate_(id,"",rates,period);
      var employee=employeeRows.find(function(r){return String(r[0]||"").trim()===String(id);});
      var name=String((rate&&rate["ФИО"])||(employee&&employee[2])||"").trim();
      var objectName=String((rate&&rate["Объект"])||(employee&&employee[5])||"").trim();
      aggregates[id]={employeeId:id,name:name||("Сотрудник "+id),objects:objectName?((function(){var o={};o[objectName]=true;return o;})()):{},hours:0,days:0};
    });
  }
  if(!Object.keys(aggregates).length) return {success:true,created:0,updated:0,missingRates:[],message:"За выбранный период нет отметок табеля, авансов и сотрудников с признаком руководителя организации."};
  Object.keys(aggregates).forEach(function(key){
    var a=aggregates[key], objectNames=Object.keys(a.objects);a.object=objectNames.length===1?objectNames[0]:(objectNames.length>1?"Несколько объектов":"Не указан");
    var rate=spPayrollGetPayrate_(key,a.name,rates,period);
    if(!rate){missing.push({employeeId:key,name:a.name,object:a.object});return;}
    var rateValue=Number(rate["Ставка"]||0), rateType=String(rate["Тип ставки"]||"Часовая");
    var normHours=Math.max(1,Number(rate["Норма часов в месяц"]||208));
    var rawAmount=rateType==="Сменная"?a.days*rateValue:(rateType==="Оклад"?rateValue*Math.min(1,a.hours/normHours):a.hours*rateValue);
    var existing=payroll.find(function(r){return String(r["Период"])===period&&String(r["ID сотрудника"])===key;});
    if(existing&&existing["Статус"]==="Оплачено")return;
    var prem=existing?Number(existing["Премия"]||0):0, deduct=existing?Number(existing["Удержания"]||0):0;
    var previous=spPayrollPriorBases_(key,period,rate,payroll);
    var rateMode=String(rate["Режим ставки"]||"До НДФЛ");
    var grossBase=rateMode==="На руки"?spPayrollGrossUpNet_(rawAmount,previous.ndfl,String(rate["НДФЛ режим"]||"Прогрессивная 13–22%")):rawAmount;
    var amounts=spPayrollBuildAmounts_(grossBase,prem,deduct,advances[key]||{amount:0,ndfl:0},previous,rate,settings);
    var stablePayrollId="PAY-"+period.replace("-","")+"-"+String(key).replace(/[^A-Za-z0-9_-]/g,"_").substring(0,48);
    var row={id:existing?existing.ID:stablePayrollId, "Период":period,"ID сотрудника":key,"ФИО":a.name,"Объект":a.object,"Часы":a.hours,"Дни":a.days,"Тип ставки":rateType,"Ставка":rateValue,"Начислено":spPayrollMoney_(grossBase),"Премия":spPayrollMoney_(prem),"Удержания":spPayrollMoney_(deduct),"К выплате":amounts.payable,"Статус":"Черновик","Комментарий":"Расчёт по табелю. НДФЛ и взносы — предварительная оценка; проверь режим сотрудника и тариф СФР.","Режим ставки":rateMode,"НДФЛ режим":amounts.taxMode,"НДФЛ":amounts.ndfl,"НДФЛ база":amounts.gross,"На руки до авансов":amounts.netBeforeAdvances,"Страховые взносы":amounts.insurance,"База страховых взносов":amounts.insuranceBase,"Взносы на травматизм":amounts.injury,"Доп. тариф ОПС":amounts.additional,"Авансы":amounts.advances,"Переплата по авансам":amounts.overadvance,"Остаток к выплате":amounts.payable,"Полная стоимость":amounts.companyCost,"Учет налогов работодателя":amounts.include?"Да":"Нет","Тариф травматизм, %":amounts.injuryRate,"Доп. тариф ОПС, %":amounts.additionalRate,"Резерв прочих затрат":amounts.reserve,"Режим страховых взносов":settings.insuranceScheme,"Налоговый год":settings.settingsYear,"Нагрузка работодателя, %":amounts.overheadPercent,"НДФЛ удержан с авансов":amounts.ndflAdvance,"НДФЛ остаток к удержанию":amounts.ndflRemaining,"Руководитель организации":amounts.isExecutive?"Да":"Нет"};
    var res=spOpsPut_("payroll",row,["Период","ID сотрудника","ФИО"]);if(res.updated)updated++;else created++;
  });
  var warning="Применён общий тариф 30% / 15,1%. Травматизм рассчитан по настройке "+settings.injuryRate+"%; сверь с уведомлением СФР. Для особых льготных режимов нужен отдельный подтверждённый профиль работодателя.";
  return {success:true,created:created,updated:updated,missingRates:missing,warning:warning,message:"Черновики начислений сформированы: добавлены НДФЛ, взносы работодателя, травматизм и авансы. Проверь ставки и налоговые статусы перед выплатой."};
}
function spOpsRecordPayrollAdvance_(data){
  data=data||{};
  var employeeId=spOpsText_(data.employeeId,100), period=spOpsText_(data.period,7);
  if(!employeeId)throw new Error("Выбери сотрудника для аванса.");
  if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(period))throw new Error("Период аванса укажи в формате ГГГГ-ММ.");
  var amount=spOpsNumber_(data.amount,"Сумма аванса на руки",0.01,100000000,false);
  var ndflWithheld=spOpsNumber_(data.ndflWithheld,"НДФЛ, удержанный при выдаче аванса",0,amount,true);
  if(ndflWithheld==="")ndflWithheld=0;
  var date=spOpsIsoDate_(data.date||spOpsToday_(),"Дата аванса",false);
  if(date.substring(0,7)!==period)throw new Error("Дата аванса должна относиться к выбранному расчётному месяцу.");
  // Use the canonical employee record: never trust the browser's editable name/object fields.
  var ss=spOpsSpreadsheet_();
  var employeeSheet=ensureEmployeesSheet_(ss), lastEmployeeRow=employeeSheet.getLastRow();
  if(lastEmployeeRow<2)throw new Error("В базе сотрудников нет записей.");
  var employeeRows=employeeSheet.getRange(2,1,lastEmployeeRow-1,7).getDisplayValues();
  var employee=employeeRows.find(function(r){return String(r[0]||"").trim()===employeeId;});
  if(!employee)throw new Error("Сотрудник с таким ID не найден. Обнови список сотрудников.");
  var name=String(employee[2]||"").trim(), object=spOpsValidateObject_(String(employee[5]||""),true);
  if(!name)throw new Error("В карточке сотрудника не заполнено ФИО.");
  var closedPayroll=spOpsRead_("payroll").items.find(function(r){return String(r["Период"]||"")===period&&String(r["ID сотрудника"]||"")===employeeId&&String(r["Статус"]||"")==="Оплачено";});
  if(closedPayroll) throw new Error("Начисление за этот период уже закрыто. Новый аванс нельзя добавить задним числом.");
  var advanceId=spOpsText_(data.id,100)||("ADV-"+Utilities.getUuid().substring(0,12).toUpperCase());
  var existing=spOpsRead_("payrollAdvances").items.find(function(r){return String(r.ID)===advanceId;});
  if(existing){
    if(Number(existing["Сумма"]||0)!==Number(amount)||Number(existing["НДФЛ удержан"]||0)!==Number(ndflWithheld)||String(existing["ID сотрудника"]||"")!==employeeId||String(existing["Период"]||"")!==period)throw new Error("Запрос аванса с таким ID уже существует с другими данными.");
    // Recover safely if a previous execution saved the advance row but stopped before writing Finance operations.
    date=spOpsIsoDate_(String(existing["Дата"]||date),"Дата аванса",false);
  }
  var author=spOpsText_(data.author,150)||(existing&&String(existing["Автор"]||""))||"CRM";
  var advanceRow={id:advanceId,"Дата":date,"Период":period,"ID сотрудника":employeeId,"ФИО":name,"Объект":object,"Сумма":amount,"Статус":"Оплачено","Комментарий":spOpsText_(data.note,1000)||(existing&&String(existing["Комментарий"]||"")),"Автор":author,"НДФЛ удержан":ndflWithheld};
  var saved=spOpsPut_("payrollAdvances",advanceRow,["Период","ID сотрудника","ФИО","Сумма"]);
  var finance=spPayrollFinanceUpsert_("PayrollAdvance","ADVANCE:"+advanceId,{type:"Расход",category:"Аванс",object:object,counterparty:name,amount:amount,date:date,description:"Аванс на руки за "+period+"; сотрудник "+employeeId,status:"Оплачено",author:author});
  var ndflFinance=null;
  if(Number(ndflWithheld)>0){
    ndflFinance=spPayrollFinanceUpsert_("PayrollAdvanceNDFL","ADVANCE_NDFL:"+advanceId,{type:"Расход",category:"НДФЛ",object:object,counterparty:"ФНС — НДФЛ",amount:ndflWithheld,date:date,description:"НДФЛ удержан при выдаче аванса за "+period+"; сотрудник "+employeeId,status:"К оплате",author:author});
  } else {
    spPayrollFinanceCancel_("PayrollAdvanceNDFL","ADVANCE_NDFL:"+advanceId,"НДФЛ по повторно проверенному авансу не удерживался");
  }
  advanceRow.id=advanceId;advanceRow["ID финансовой операции"]=finance.id;advanceRow["ID финансовой операции НДФЛ"]=ndflFinance?ndflFinance.id:"";
  spOpsPut_("payrollAdvances",advanceRow,["Период","ID сотрудника","ФИО","Сумма"]);
  return {success:true,id:advanceId,financeId:finance.id,ndflFinanceId:ndflFinance?ndflFinance.id:"",amount:amount,ndflWithheld:ndflWithheld,alreadyExists:!!existing,message:existing?"Существующий аванс сверён; финансовые операции восстановлены без повторного расхода.":"Аванс и фактически удержанный при выплате НДФЛ зарегистрированы отдельно."};
}
function spOpsUpdatePayrollAdjustments_(payrollId,bonus,deductions,comment){
  payrollId=spOpsText_(payrollId,100);
  var payrollData=spOpsRead_("payroll"), item=payrollData.items.find(function(r){return r.ID===payrollId;});
  if(!item)throw new Error("Начисление не найдено.");
  if(item["Статус"]==="Оплачено")throw new Error("Закрытое начисление нельзя менять.");
  var b=spOpsNumber_(bonus,"Премия",0,100000000,true),d=spOpsNumber_(deductions,"Удержания",0,100000000,true);b=b===""?0:b;d=d===""?0:d;
  var gross=Number(item["Начислено"]||0), totalGross=gross+b;
  if(d>totalGross)throw new Error("Удержания не могут превышать начисление и премию.");
  var settings=spPayrollGetSettings_().settings, rates=spOpsRead_("payrates").items;
  var rate=spPayrollGetPayrate_(item["ID сотрудника"],item["ФИО"],rates,item["Период"])||{"НДФЛ режим":item["НДФЛ режим"],"Доп. тариф ОПС, %":item["Доп. тариф ОПС, %"],"Руководитель организации":item["Руководитель организации"]};
  var previous=spPayrollPriorBases_(item["ID сотрудника"],item["Период"],rate,payrollData.items);
  var advances=spPayrollAdvanceTotals_(item["Период"])[String(item["ID сотрудника"]||"")]||{amount:0,ndfl:0};
  var amounts=spPayrollBuildAmounts_(gross,b,d,advances,previous,rate,settings);
  var row={id:payrollId,"Период":item["Период"],"ID сотрудника":item["ID сотрудника"],"ФИО":item["ФИО"],"Объект":item["Объект"],"Часы":item["Часы"],"Дни":item["Дни"],"Тип ставки":item["Тип ставки"],"Ставка":item["Ставка"],"Начислено":gross,"Премия":b,"Удержания":d,"К выплате":amounts.payable,"Статус":"Черновик","ID финансовой операции":"","Комментарий":spOpsText_(comment,1000)||item["Комментарий"],"Режим ставки":item["Режим ставки"]||"До НДФЛ","НДФЛ режим":amounts.taxMode,"НДФЛ":amounts.ndfl,"НДФЛ база":amounts.gross,"На руки до авансов":amounts.netBeforeAdvances,"Страховые взносы":amounts.insurance,"База страховых взносов":amounts.insuranceBase,"Взносы на травматизм":amounts.injury,"Доп. тариф ОПС":amounts.additional,"Авансы":amounts.advances,"Переплата по авансам":amounts.overadvance,"Остаток к выплате":amounts.payable,"Полная стоимость":amounts.companyCost,"Учет налогов работодателя":amounts.include?"Да":"Нет","Тариф травматизм, %":amounts.injuryRate,"Доп. тариф ОПС, %":amounts.additionalRate,"Резерв прочих затрат":amounts.reserve,"Режим страховых взносов":settings.insuranceScheme,"Налоговый год":settings.settingsYear,"Нагрузка работодателя, %":amounts.overheadPercent,"НДФЛ удержан с авансов":amounts.ndflAdvance,"НДФЛ остаток к удержанию":amounts.ndflRemaining,"Руководитель организации":amounts.isExecutive?"Да":"Нет"};
  return spOpsPut_("payroll",row,["Период","ID сотрудника","ФИО"]);
}
function spOpsMarkPayrollPaid_(payrollId){
  payrollId=spOpsText_(payrollId,100);
  var item=spOpsRead_("payroll").items.find(function(r){return r.ID===payrollId;});
  if(!item)throw new Error("Начисление не найдено.");
  if(item["Статус"]==="Оплачено")return {success:true,alreadyPaid:true,message:"Расчёт с сотрудником уже закрыт."};
  var advanceInfo=spPayrollAdvanceTotals_(item["Период"])[String(item["ID сотрудника"]||"")]||{amount:0,ndfl:0};
  var advances=Number(advanceInfo.amount||0), ndflAdvance=Number(advanceInfo.ndfl||0);
  var gross=Number(item["Начислено"]||0)+Number(item["Премия"]||0);
  var ndfl=Number(item["НДФЛ"]||0), ndflRemaining=spPayrollMoney_(Math.max(0,ndfl-ndflAdvance)), ndflOver=spPayrollMoney_(Math.max(0,ndflAdvance-ndfl)), deductions=Number(item["Удержания"]||0);
  if(ndflOver>0)throw new Error("НДФЛ, удержанный с авансов, превышает налог за месяц на "+spOpsMoney_(ndflOver)+" ₽. Нужна сверка бухгалтера перед закрытием.");
  var netBefore=Number(item["На руки до авансов"]||0);
  if(!netBefore && !item["НДФЛ"]) netBefore=Math.max(0,Number(item["К выплате"]||0)+Number(item["Удержания"]||0));
  if(!netBefore) netBefore=Math.max(0,gross-ndfl-deductions);
  var over=spPayrollMoney_(Math.max(0,advances-netBefore));
  if(over>0)throw new Error("Авансы превышают сумму к выдаче на "+spOpsMoney_(over)+". Проверь авансы и начисление; закрыть расчёт нельзя.");
  var payable=spPayrollMoney_(Math.max(0,netBefore-advances));
  var object=(item["Объект"]==="Несколько объектов"||item["Объект"]==="Не указан")?"":item["Объект"];
  var netFinance=null;
  if(payable>0) netFinance=spPayrollFinanceUpsert_("PayrollNet","PAYROLL_NET:"+payrollId,{type:"Расход",category:"Зарплата",object:object,counterparty:item["ФИО"],amount:payable,date:spOpsToday_(),description:"Окончательная выплата зарплаты за "+item["Период"]+"; начисление "+payrollId,status:"Оплачено",author:"Payroll"});
  // Withheld NDFL is a liability, not an extra cost over gross salary. Reuse a stable key and retire the earlier preview key to avoid duplicate tax entries.
  if(ndflRemaining>0){
    spPayrollFinanceUpsert_("PayrollTax","PAYROLL_NDFL:"+payrollId,{type:"Расход",category:"НДФЛ",object:object,counterparty:"ФНС — НДФЛ",amount:ndflRemaining,date:spOpsToday_(),description:"Остаток НДФЛ к перечислению после учёта удержаний с авансов за "+item["Период"]+"; начисление "+payrollId,status:"К оплате",author:"Payroll"});
  } else {
    spPayrollFinanceCancel_("PayrollTax","PAYROLL_NDFL:"+payrollId,"НДФЛ полностью учтён в удержаниях с авансов");
  }
  spPayrollFinanceCancel_("PayrollTax","PAYROLL_NDFL_FINAL:"+payrollId,"Перенесено на единый ID налогового обязательства PAYROLL_NDFL");
  var insurance=Number(item["Страховые взносы"]||0), injury=Number(item["Взносы на травматизм"]||0), extra=Number(item["Доп. тариф ОПС"]||0);
  if(insurance>0)spPayrollFinanceUpsert_("PayrollTax","PAYROLL_INSURANCE:"+payrollId,{type:"Расход",category:"Страховые взносы",object:object,counterparty:"ФНС — страховые взносы",amount:insurance,date:spOpsToday_(),description:"Страховые взносы работодателя за "+item["Период"]+"; начисление "+payrollId,status:"К оплате",author:"Payroll"});
  if(injury>0)spPayrollFinanceUpsert_("PayrollTax","PAYROLL_INJURY:"+payrollId,{type:"Расход",category:"Взносы на травматизм",object:object,counterparty:"СФР — травматизм",amount:injury,date:spOpsToday_(),description:"Взносы на травматизм за "+item["Период"]+"; тариф "+item["Тариф травматизм, %"]+"%; начисление "+payrollId,status:"К оплате",author:"Payroll"});
  if(extra>0)spPayrollFinanceUpsert_("PayrollTax","PAYROLL_OPS_EXTRA:"+payrollId,{type:"Расход",category:"Дополнительный тариф ОПС",object:object,counterparty:"ФНС — дополнительный тариф ОПС",amount:extra,date:spOpsToday_(),description:"Дополнительный тариф ОПС по СОУТ за "+item["Период"]+"; начисление "+payrollId,status:"К оплате",author:"Payroll"});
  var row={id:payrollId,"Период":item["Период"],"ID сотрудника":item["ID сотрудника"],"ФИО":item["ФИО"],"Объект":item["Объект"],"Часы":item["Часы"],"Дни":item["Дни"],"Тип ставки":item["Тип ставки"],"Ставка":item["Ставка"],"Начислено":item["Начислено"],"Премия":item["Премия"],"Удержания":item["Удержания"],"К выплате":payable,"Статус":"Оплачено","ID финансовой операции":netFinance?netFinance.id:(item["ID финансовой операции"]||""),"Комментарий":item["Комментарий"],"НДФЛ":ndfl,"Авансы":advances,"На руки до авансов":netBefore,"Остаток к выплате":payable,"Переплата по авансам":0,"НДФЛ удержан с авансов":ndflAdvance,"НДФЛ остаток к удержанию":ndflRemaining};
  var saved=spOpsPut_("payroll",row,["Период","ID сотрудника","ФИО"]);
  return {success:true,id:payrollId,financeId:netFinance?netFinance.id:"",message:payable>0?"Окончательная выплата сотруднику отмечена. Остаток НДФЛ и страховые обязательства добавлены в финансы со статусом «К оплате». НДФЛ, удержанный с авансов, учтён отдельно.":"Расчёт закрыт авансами. Остаток НДФЛ и страховые обязательства добавлены в финансы со статусом «К оплате». НДФЛ, удержанный с авансов, учтён отдельно."};
}

// STAGE 6 — RULE-BASED OPERATIONAL INTELLIGENCE (no third-party AI calls / no secrets)
function spOpsGetOperationalOverview_(allowedObjects) {
  try {
    var allowedKeys = Array.isArray(allowedObjects) ? allowedObjects.map(function(value){return String(value||"").trim().toLowerCase();}) : null;
    if (allowedKeys && allowedKeys.indexOf("*") !== -1) allowedKeys = null;
    function scoped(items) { return !allowedKeys ? items : (items||[]).filter(function(item){return allowedKeys.indexOf(String(item["Объект"]||"").trim().toLowerCase())!==-1;}); }
    var tasks=scoped(spOpsRead_("tasks").items);
    var journal=scoped(spOpsRead_("journal").items);
    var requests=scoped(spOpsRead_("requests").items);
    var finance=scoped(spOpsRead_("finance").items);
    var activeTasks=tasks.filter(function(t){return ["Готово","Отменена"].indexOf(t["Статус"])===-1;});
    var overdue=activeTasks.filter(function(t){return t["План окончание"] && t["План окончание"]<spOpsToday_();});
    return {success:true,objects:[],tasksTotal:tasks.length,tasksActive:activeTasks.length,tasksOverdue:overdue.length,journalEntries:journal.length,openPurchaseRequests:requests.filter(function(r){return ["Получена","Отклонена"].indexOf(r["Статус"])===-1;}).length,financeOperations:finance.length};
  } catch(e){return {success:false,message:e.message||String(e)};}
}
function spOpsGetAiBriefing_(allowedObjects) {
  try {
    var today=spOpsToday_();
    var allowedKeys = Array.isArray(allowedObjects) ? allowedObjects.map(function(value){return String(value||"").trim().toLowerCase();}) : null;
    if (allowedKeys && allowedKeys.indexOf("*") !== -1) allowedKeys = null;
    function scoped(items) { return !allowedKeys ? items : (items||[]).filter(function(item){return allowedKeys.indexOf(String(item["Объект"]||"").trim().toLowerCase())!==-1;}); }
    var tasks=scoped(spOpsRead_("tasks").items);
    var materials=spOpsGetMaterials_().items||[];
    if (allowedKeys) materials = materials.map(function(m){var loc=(m.locations||[]).filter(function(x){return allowedKeys.indexOf(String(x.object||"").trim().toLowerCase())!==-1;});var stock=loc.reduce(function(sum,x){return sum+Number(x.quantity||0);},0);return Object.assign({},m,{locations:loc,stock:stock,low:stock<Number(m.minStock||0)});}).filter(function(m){return m.locations.length>0;});
    var budgets=scoped(spOpsRead_("budgets").items);
    var finance=scoped(spOpsRead_("finance").items).filter(function(r){return r["Статус"]!=="Отменено";});
    var insights=[];
    tasks.forEach(function(t){
      if(t["План окончание"] && t["План окончание"]<today && ["Готово","Отменена"].indexOf(t["Статус"])===-1) insights.push({level:"danger",type:"Просрочка",object:t["Объект"],title:t["Описание"],detail:"Плановый срок завершения: "+t["План окончание"],action:"Проверь ответственного и обнови план."});
      else if(t["План окончание"] && t["План окончание"]<=Utilities.formatDate(new Date(Date.now()+3*86400000),MOSCOW_TZ,"yyyy-MM-dd") && ["Готово","Отменена"].indexOf(t["Статус"])===-1) insights.push({level:"warning",type:"Скоро срок",object:t["Объект"],title:t["Описание"],detail:"Срок: "+t["План окончание"],action:"Проверь готовность работ."});
    });
    materials.filter(function(m){return m.low;}).forEach(function(m){insights.push({level:"warning",type:"Низкий остаток",object:"Склад",title:m.name,detail:"Остаток: "+m.stock+" "+m.unit+"; минимум: "+m.minStock,action:"Создай заявку на закупку."});});
    var spendByObjectCategoryPeriod={}; finance.forEach(function(r){if(r["Тип"]!=="Расход"||r["Статус"]!=="Оплачено")return;var month=String(r["Дата"]||"").substring(0,7);var key=String(r["Объект"]||"Без объекта")+"|"+String(r["Категория"]||"")+"|"+month;spendByObjectCategoryPeriod[key]=(spendByObjectCategoryPeriod[key]||0)+Number(r["Сумма"]||0);});
    budgets.forEach(function(b){var o=b["Объект"];var category=b["Категория"];var budgetPeriod=String(b["Период"]||"");var spend=0;if(budgetPeriod){spend=spendByObjectCategoryPeriod[String(o)+"|"+String(category)+"|"+budgetPeriod]||0;}else{Object.keys(spendByObjectCategoryPeriod).forEach(function(key){if(key.indexOf(String(o)+"|"+String(category)+"|")===0)spend+=spendByObjectCategoryPeriod[key];});}var plan=Number(b["План"]||0);if(plan>0&&spend>plan)insights.push({level:"danger",type:"Превышение бюджета",object:o,title:category,detail:"Оплаченные расходы "+spend.toLocaleString("ru-RU")+" ₽ при плане "+plan.toLocaleString("ru-RU")+" ₽ за период "+(budgetPeriod||"всё время"),action:"Проверь операции и обнови прогноз."});});
    var result={success:true,generatedAt:Utilities.formatDate(new Date(),MOSCOW_TZ,"dd.MM.yyyy HH:mm"),engine:"Внутренние правила STROY PODRYAD — без отправки данных сторонним AI-сервисам",insights:insights.slice(0,100),summary:{overdue:insights.filter(function(i){return i.type==="Просрочка";}).length,soon:insights.filter(function(i){return i.type==="Скоро срок";}).length,lowStock:insights.filter(function(i){return i.type==="Низкий остаток";}).length,budgetRisk:insights.filter(function(i){return i.type==="Превышение бюджета";}).length}};
    return result;
  } catch(e){return {success:false,message:e.message||String(e),insights:[]};}
}


/** Visible manual setup entrypoint for the Apps Script editor. Safe to run once; can be rerun. */
function setupOperationsModules() {
  return setupOperationsModules_();
}
