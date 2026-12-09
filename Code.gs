/************************************************************
 * MISTY WOOD — БОТ РАСХОДОВ
 * Версия: 2.1 TEST
 *
 * Листы: Параметры, Статьи, Расходы
 * Маршруты: строка 7 и ниже
 * Точка | Тип оплаты | CHAT_ID | THREAD_ID
 *
 * Все маршруты пока тестовые.
 ************************************************************/


/**
 * 1. ЧТЕНИЕ НАСТРОЕК
 */
function getConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Параметры");

  if (!sheet) {
    throw new Error("Не найден лист «Параметры»");
  }

  const lastRow = Math.max(sheet.getLastRow(), 17);
  const data = sheet.getRange(1, 1, lastRow, 4).getValues();
  const cfg = { routes: [] };

  // Строки 1–6: общие параметры
  for (let i = 0; i < Math.min(6, data.length); i++) {
    const key = String(data[i][0] || "").trim();
    const val = String(data[i][1] || "").trim();

    if (key && key !== "Точка") {
      cfg[key] = val;
    }
  }

  // Строки 7 и ниже: маршрутизация
  for (let i = 6; i < data.length; i++) {
    const location = String(data[i][0] || "").trim();
    const paymentType = String(data[i][1] || "").trim();
    const chatId = String(data[i][2] || "").trim();
    const threadId = String(data[i][3] || "").trim();

    if (location && location !== "Точка" && paymentType && chatId) {
      cfg.routes.push({
        location: location,
        paymentType: paymentType,
        chatId: chatId,
        threadId: threadId
      });
    }
  }

  return cfg;
}


/**
 * 2. СЛУЖЕБНЫЕ ФУНКЦИИ
 */
function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}


function isUserAllowed(userId, cfg) {
  if (!cfg.ALLOWED_USERS) return true;

  const allowed = cfg.ALLOWED_USERS
    .split(",")
    .map(x => x.trim())
    .filter(Boolean);

  return allowed.includes(String(userId || "").trim());
}


function escapeHtml(value) {
  return String(value == null ? "" : value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}


function findRoute(cfg, location, paymentType) {
  return cfg.routes.find(r =>
    r.location.toLowerCase() === String(location).trim().toLowerCase() &&
    r.paymentType.toLowerCase() === String(paymentType).trim().toLowerCase()
  );
}


function addThread(payload, route) {
  if (route.threadId) {
    const threadId = Number(route.threadId);

    if (!Number.isFinite(threadId)) {
      throw new Error("Некорректный THREAD_ID: " + route.threadId);
    }

    payload.message_thread_id = threadId;
  }

  return payload;
}


function telegramRequest(token, method, payload) {
  const response = UrlFetchApp.fetch(
    "https://api.telegram.org/bot" + token + "/" + method,
    {
      method: "post",
      payload: payload,
      muteHttpExceptions: true
    }
  );

  const responseText = response.getContentText();
  let result;

  try {
    result = JSON.parse(responseText);
  } catch (e) {
    throw new Error("Telegram вернул некорректный ответ: " + responseText);
  }

  if (!result.ok) {
    throw new Error(
      "Telegram API: " + (result.description || responseText)
    );
  }

  return result;
}


function sendTelegramMessage(token, route, text) {
  const payload = addThread({
    chat_id: String(route.chatId),
    text: text,
    parse_mode: "HTML",
    disable_web_page_preview: true
  }, route);

  return telegramRequest(token, "sendMessage", payload);
}


/**
 * 3. GET — ЗАГРУЗКА СПРАВОЧНИКОВ MINI APP
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = getConfig();

    const userId =
      e && e.parameter && e.parameter.userId
        ? String(e.parameter.userId).trim()
        : "";

    if (!isUserAllowed(userId, cfg)) {
      return jsonResponse({
        status: "forbidden",
        userId: userId
      });
    }

    const locations = [...new Set(cfg.routes.map(r => r.location))];

    const paymentTypes = cfg.PAYMENT_TYPES
      ? cfg.PAYMENT_TYPES.split(",").map(x => x.trim()).filter(Boolean)
      : ["Нал", "Безнал"];

    const catSheet = ss.getSheetByName("Статьи");

    if (!catSheet) {
      throw new Error("Не найден лист «Статьи»");
    }

    const lastRow = catSheet.getLastRow();
    const categories = lastRow >= 2
      ? catSheet.getRange(2, 1, lastRow - 1, 1)
          .getValues()
          .map(r => String(r[0] || "").trim())
          .filter(Boolean)
      : [];

    return jsonResponse({
      status: "ok",
      locations: locations,
      paymentTypes: paymentTypes,
      categories: categories
    });

  } catch (err) {
    Logger.log("Ошибка doGet: " + err.toString());

    return jsonResponse({
      status: "error",
      message: err.toString()
    });
  }
}


/**
 * 4. ПРОВЕРКА ОБЯЗАТЕЛЬНЫХ ДАННЫХ
 */
function validateExpense(data) {
  if (!data) throw new Error("Не получены данные расхода");
  if (!data.date) throw new Error("Не указана дата расхода");
  if (!data.location) throw new Error("Не указана точка");
  if (!data.paymentType) throw new Error("Не указан тип оплаты");
  if (!data.category) throw new Error("Не указана статья расхода");

  const amount = Number(data.amount);

  if (!Number.isFinite(amount) || amount <= 0) {
    throw new Error("Некорректная сумма расхода");
  }

  if (!data.userId) {
    throw new Error("Не определён пользователь Telegram");
  }

  return amount;
}


/**
 * 5. СОХРАНЕНИЕ ФАЙЛА НА GOOGLE ДИСК
 */
function saveExpenseFile(data, cfg) {
  if (!data.file || !data.file.base64) {
    return {
      blob: null,
      url: "Нет документа",
      ext: ""
    };
  }

  const folderValue = cfg.DRIVE_FOLDER_ID || "";
  const folderMatch = folderValue.match(/[-\w]{25,}/);
  const folderId = folderMatch ? folderMatch[0] : folderValue;

  if (!folderId) {
    throw new Error("Не указан DRIVE_FOLDER_ID");
  }

  const fileName = String(data.file.name || "document.jpg");
  const ext = (fileName.split(".").pop() || "jpg")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");

  const allowedExtensions = [
    "jpg", "jpeg", "png", "webp",
    "pdf", "doc", "docx", "xls", "xlsx"
  ];

  if (!allowedExtensions.includes(ext)) {
    throw new Error("Недопустимый формат файла: " + ext);
  }

  const bytes = Utilities.base64Decode(data.file.base64);

  if (!bytes.length) {
    throw new Error("Прикреплён пустой файл");
  }

  if (bytes.length > 15 * 1024 * 1024) {
    throw new Error("Файл превышает лимит 15 МБ");
  }

  const safePart = value =>
    String(value || "")
      .replace(/[\\/:*?"<>|]/g, "_")
      .substring(0, 60);

  const cleanName = [
    safePart(data.date),
    safePart(data.location),
    safePart(data.paymentType),
    safePart(data.category),
    String(data.amount) + "р"
  ].join("_") + "." + ext;

  const blob = Utilities.newBlob(
    bytes,
    data.file.type || "application/octet-stream",
    cleanName
  );

  const folder = DriveApp.getFolderById(folderId);
  const driveFile = folder.createFile(blob);

  return {
    blob: blob,
    url: driveFile.getUrl(),
    ext: ext
  };
}


/**
 * 6. ФОРМИРОВАНИЕ СООБЩЕНИЯ
 */
function buildExpenseMessage(data, expId, fileUrl) {
  let docLine;

  if (fileUrl && fileUrl !== "Нет документа") {
    docLine =
      '📎 <b>Документ:</b> ' +
      '<a href="' + escapeHtml(fileUrl) + '">Открыть на Диске</a>\n';
  } else {
    docLine = "📎 <b>Документ:</b> не приложен\n";
  }

  return (
    "💸 <b>НОВЫЙ РАСХОД (" + escapeHtml(expId) + ")</b>\n\n" +
    "📅 <b>Дата расхода:</b> " + escapeHtml(data.date) + "\n" +
    "📍 <b>Точка:</b> " + escapeHtml(data.location) + "\n" +
    "💳 <b>Оплата:</b> " + escapeHtml(data.paymentType) + "\n" +
    "📂 <b>Статья:</b> " + escapeHtml(data.category) + "\n" +
    "💰 <b>Сумма:</b> <b>" + escapeHtml(data.amount) + " ₽</b>\n" +
    "📝 <b>Комментарий:</b> " + escapeHtml(data.comment || "—") + "\n" +
    docLine +
    "👤 <b>Внес:</b> " + escapeHtml(data.userName || "Неизвестно")
  );
}


/**
 * 7. ОТПРАВКА РАСХОДА В TELEGRAM
 */
function sendExpenseToTelegram(token, route, reportText, fileInfo) {
  if (!fileInfo.blob) {
    return sendTelegramMessage(token, route, reportText);
  }

  const isImage = ["jpg", "jpeg", "png", "webp"].includes(fileInfo.ext);
  const method = isImage ? "sendPhoto" : "sendDocument";
  const fieldName = isImage ? "photo" : "document";

  const payload = addThread({
    chat_id: String(route.chatId),
    [fieldName]: fileInfo.blob,
    caption: reportText,
    parse_mode: "HTML"
  }, route);

  try {
    return telegramRequest(token, method, payload);

  } catch (fileError) {
    Logger.log("Не удалось прикрепить файл: " + fileError.toString());

    const fallbackText =
      reportText +
      "\n\n⚠️ <i>Файл сохранён на Google Диск, но не прикрепился к сообщению.</i>";

    return sendTelegramMessage(token, route, fallbackText);
  }
}


/**
 * 8. ЗАЩИТА ОТ ПОВТОРНОЙ ЗАПИСИ
 */
function getRequestPropertyKey(requestId) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(requestId),
    Utilities.Charset.UTF_8
  );

  return "MW_EXP_" +
    Utilities.base64EncodeWebSafe(digest).replace(/=/g, "");
}


/**
 * 9. POST — СОХРАНЕНИЕ РАСХОДА
 */
function doPost(e) {
  let expId = "";
  let lock = null;

  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("Пустой POST-запрос");
    }

    const data = JSON.parse(e.postData.contents);
    const cfg = getConfig();
    const token = cfg.BOT_TOKEN;

    if (!token) throw new Error("Не указан BOT_TOKEN");

    if (!isUserAllowed(data.userId, cfg)) {
      return jsonResponse({ status: "forbidden" });
    }

    const amount = validateExpense(data);
    const route = findRoute(cfg, data.location, data.paymentType);

    if (!route) {
      throw new Error(
        "Не найден маршрут: " + data.location + " + " + data.paymentType
      );
    }

    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    const requestId = String(data.requestId || "").trim();

    if (!requestId) {
      throw new Error("Не передан requestId. Обновите Mini App.");
    }

    const properties = PropertiesService.getScriptProperties();
    const propertyKey = getRequestPropertyKey(requestId);
    const existing = properties.getProperty(propertyKey);

    if (existing) {
      const saved = JSON.parse(existing);

      return jsonResponse({
        status: "duplicate",
        id: saved.id
      });
    }

    const fileInfo = saveExpenseFile(data, cfg);

    expId = "EXP-" + Utilities.getUuid().substring(0, 8).toUpperCase();

    const createdAt = Utilities.formatDate(
      new Date(),
      "Europe/Moscow",
      "dd.MM.yyyy HH:mm:ss"
    );

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Расходы");

    if (!sheet) {
      throw new Error("Не найден лист «Расходы»");
    }

    // Сохраняем прежнюю структуру из 10 колонок
    sheet.appendRow([
      expId,
      createdAt,
      data.date,
      data.location,
      data.paymentType,
      data.category,
      amount,
      data.comment || "—",
      fileInfo.url,
      data.userName || "Неизвестно"
    ]);

    SpreadsheetApp.flush();

    // Запоминаем requestId после записи строки
    properties.setProperty(
      propertyKey,
      JSON.stringify({
        id: expId,
        createdAt: createdAt
      })
    );

    const reportText = buildExpenseMessage(data, expId, fileInfo.url);

    try {
      sendExpenseToTelegram(token, route, reportText, fileInfo);

    } catch (tgError) {
      Logger.log(
        "Расход записан, ошибка Telegram: " + tgError.toString()
      );

      return jsonResponse({
        status: "partial",
        id: expId,
        message:
          "Расход записан в таблицу, но не отправлен в Telegram: " +
          tgError.toString()
      });
    }

    return jsonResponse({
      status: "success",
      id: expId
    });

  } catch (err) {
    Logger.log("Ошибка doPost: " + err.toString());

    return jsonResponse({
      status: "error",
      id: expId,
      message: err.toString()
    });

  } finally {
    if (lock && lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


/**
 * 10. АВТОРИЗАЦИЯ СЕРВИСОВ
 * Запустить вручную один раз из редактора.
 */
function authorizePermissions() {
  const cfg = getConfig();

  DriveApp.getRootFolder().getName();
  SpreadsheetApp.getActiveSpreadsheet().getName();

  Logger.log(
    "Авторизация подтверждена. Маршрутов: " + cfg.routes.length
  );
}
