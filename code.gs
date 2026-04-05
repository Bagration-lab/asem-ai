// ============================================================
//  КУРОРТ SARYAGASH — Google Apps Script Backend
//  Автор: Senior Full-Stack Dev
//  Описание: API для управления номерами и бронированием
// ============================================================

// --- НАСТРОЙКИ (заполнить после создания таблицы и папки) ---
const SPREADSHEET_ID  = '1LlEFlYOurZgHLOaeYAtipT91c9WPVzkt0d7vGzAmkJw'; // ID Google Таблицы
const DRIVE_FOLDER_ID = '1AjQaBhiXYb09Y5AnaXvsjlmpUaNkAEf3';           // ID папки на Google Drive
const ADMIN_PIN       = '1234';                                          // PIN-код

// --- Названия листов ---
const SHEET_ROOMS    = 'Rooms';
const SHEET_BOOKINGS = 'Bookings';

// ============================================================
//  ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
// ============================================================

/**
 * Формирует ответ с CORS-заголовками (разрешаем запросы с любого домена).
 */
function buildResponse(data) {
  const output = ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
  return output;
}

/**
 * Получает лист по названию из таблицы.
 */
function getSheet(name) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return ss.getSheetByName(name);
}

/**
 * Генерирует уникальный ID (timestamp + random).
 */
function generateId() {
  return Date.now().toString(36) + Math.random().toString(36).substr(2, 5);
}

/**
 * Преобразует строку таблицы в объект.
 * ВАЖНО: Google Sheets возвращает даты как Date-объекты, не строки.
 * Конвертируем через Utilities.formatDate → YYYY-MM-DD.
 */
function rowToObject(headers, row) {
  const tz  = Session.getScriptTimeZone();
  const obj = {};
  headers.forEach((h, i) => {
    let val = row[i] !== undefined ? row[i] : '';
    // Если значение является объектом Date — приводим к строке YYYY-MM-DD
    if (val instanceof Date) {
      val = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
    }
    obj[h] = val;
  });
  return obj;
}

/**
 * Возвращает все строки листа как массив объектов.
 */
function getAllRows(sheetName) {
  const sheet = getSheet(sheetName);
  const data  = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1)
    .filter(row => row[0] !== '')                  // пропускаем пустые строки
    .map(row  => rowToObject(headers, row));
}

/**
 * Проверяет, пересекаются ли два периода дат.
 * (checkIn < existingOut) && (checkOut > existingIn)
 */
function datesOverlap(checkIn, checkOut, existIn, existOut) {
  const ci = new Date(checkIn);
  const co = new Date(checkOut);
  const ei = new Date(existIn);
  const eo = new Date(existOut);
  return ci < eo && co > ei;
}

/**
 * Возвращает строку даты YYYY-MM-DD для переданной даты.
 */
function toDateStr(d) {
  const date = new Date(d);
  return date.toISOString().split('T')[0];
}

// ============================================================
//  ТОЧКА ВХОДА — GET-ЗАПРОСЫ
// ============================================================
function doGet(e) {
  try {
    const action = e.parameter.action || '';
    let result;

    switch (action) {
      case 'getRooms':
        result = getRooms(e.parameter);
        break;
      case 'getBookings':
        result = getBookings(e.parameter);
        break;
      case 'getDashboard':
        result = getDashboardStats();
        break;
      case 'checkPin':
        result = checkPin(e.parameter.pin);
        break;
      default:
        result = { success: false, error: 'Неизвестный action: ' + action };
    }

    return buildResponse(result);
  } catch (err) {
    return buildResponse({ success: false, error: err.message });
  }
}

// ============================================================
//  ТОЧКА ВХОДА — POST-ЗАПРОСЫ
// ============================================================
function doPost(e) {
  try {
    const body   = JSON.parse(e.postData.contents);
    const action = body.action || '';
    let result;

    switch (action) {
      case 'addRoom':
        result = addRoom(body.data);
        break;
      case 'updateRoom':
        result = updateRoom(body.data);
        break;
      case 'deleteRoom':
        result = deleteRoom(body.id);
        break;
      case 'uploadPhoto':
        result = uploadPhoto(body.base64, body.fileName, body.mimeType);
        break;
      case 'addBooking':
        result = addBooking(body.data);
        break;
      case 'updateBookingStatus':
        result = updateBookingStatus(body.id, body.status);
        break;
      default:
        result = { success: false, error: 'Неизвестный action: ' + action };
    }

    return buildResponse(result);
  } catch (err) {
    return buildResponse({ success: false, error: err.message });
  }
}

// ============================================================
//  ФУНКЦИИ НОМЕРОВ (Rooms)
// ============================================================

/**
 * Возвращает список всех номеров.
 * Если переданы checkIn и checkOut — помечает занятые номера (isAvailable: false).
 */
function getRooms(params) {
  const rooms    = getAllRows(SHEET_ROOMS);
  const bookings = getAllRows(SHEET_BOOKINGS);

  const checkIn  = params.checkIn  || null;
  const checkOut = params.checkOut || null;

  // Активные статусы броней (номер считается занятым)
  const activeStatuses = ['ожидает_предоплаты', 'бронь_предоплата', 'заселен'];

  const result = rooms.map(room => {
    let isAvailable = true;

    if (checkIn && checkOut) {
      // Проверяем пересечение броней для этого номера
      const conflicts = bookings.filter(b =>
        b['ID номера'] === room['ID'] &&
        activeStatuses.includes(b['Статус']) &&
        datesOverlap(checkIn, checkOut, b['Дата заезда'], b['Дата выезда'])
      );
      isAvailable = conflicts.length === 0;
    }

    return { ...room, isAvailable };
  });

  return { success: true, data: result };
}

/**
 * Добавляет новый номер в таблицу.
 */
function addRoom(data) {
  const sheet = getSheet(SHEET_ROOMS);
  const id    = generateId();

  sheet.appendRow([
    id,
    data['Номер']      || '',
    data['Описание']   || '',
    data['Удобства']   || '',
    data['Кол-во комнат'] || 1,
    data['Фото']       || '',    // URL через запятую
    data['Цена']       || 0
  ]);

  return { success: true, id };
}

/**
 * Обновляет данные номера по ID.
 */
function updateRoom(data) {
  const sheet   = getSheet(SHEET_ROOMS);
  const values  = sheet.getDataRange().getValues();
  const headers = values[0];
  const idCol   = headers.indexOf('ID');

  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === data['ID']) {
      const row = i + 1; // 1-indexed
      sheet.getRange(row, headers.indexOf('Номер')         + 1).setValue(data['Номер']          || '');
      sheet.getRange(row, headers.indexOf('Описание')      + 1).setValue(data['Описание']       || '');
      sheet.getRange(row, headers.indexOf('Удобства')      + 1).setValue(data['Удобства']       || '');
      sheet.getRange(row, headers.indexOf('Кол-во комнат') + 1).setValue(data['Кол-во комнат']  || 1);
      sheet.getRange(row, headers.indexOf('Фото')          + 1).setValue(data['Фото']           || '');
      sheet.getRange(row, headers.indexOf('Цена')          + 1).setValue(data['Цена']           || 0);
      return { success: true };
    }
  }
  return { success: false, error: 'Номер не найден' };
}

/**
 * Удаляет номер по ID (помечает ID как удалённый путём очистки строки).
 */
function deleteRoom(id) {
  const sheet   = getSheet(SHEET_ROOMS);
  const values  = sheet.getDataRange().getValues();
  const headers = values[0];
  const idCol   = headers.indexOf('ID');

  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === id) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Номер не найден' };
}

// ============================================================
//  ФУНКЦИИ ФОТО (Google Drive)
// ============================================================

/**
 * Загружает фото (base64) на Google Drive и возвращает публичный URL.
 */
function uploadPhoto(base64, fileName, mimeType) {
  try {
    // Убираем prefixes типа "data:image/jpeg;base64,"
    const cleanBase64 = base64.replace(/^data:[^;]+;base64,/, '');
    const blob        = Utilities.newBlob(
      Utilities.base64Decode(cleanBase64),
      mimeType || 'image/jpeg',
      fileName || ('photo_' + generateId() + '.jpg')
    );

    const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
    const file   = folder.createFile(blob);

    // Открываем файл для всех (чтобы отображался на сайте)
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // Формируем прямую ссылку для <img src="...">
    const fileId  = file.getId();
    const viewUrl = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w800';

    return { success: true, url: viewUrl, fileId };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ============================================================
//  ФУНКЦИИ БРОНЕЙ (Bookings)
// ============================================================

/**
 * Возвращает список броней. Опционально фильтрует по статусу.
 */
function getBookings(params) {
  let bookings = getAllRows(SHEET_BOOKINGS);

  if (params && params.status) {
    const statuses = params.status.split(',');
    bookings = bookings.filter(b => statuses.includes(b['Статус']));
  }
  return { success: true, data: bookings };
}

/**
 * Добавляет новую бронь со статусом 'ожидает_предоплаты'.
 * Защита от дублей: проверяем тот же номер + тот же телефон + пересекающиеся даты.
 */
function addBooking(data) {
  const sheet    = getSheet(SHEET_BOOKINGS);
  const existing = getAllRows(SHEET_BOOKINGS);

  const activeStatuses = ['ожидает_предоплаты', 'бронь_предоплата', 'заселен'];

  // Ищем дубликат: тот же номер + тот же телефон + даты пересекаются
  const isDuplicate = existing.some(b =>
    b['ID номера']   === data['ID номера'] &&
    b['Телефон']     === data['Телефон'] &&
    activeStatuses.includes(b['Статус']) &&
    datesOverlap(
      data['Дата заезда'], data['Дата выезда'],
      b['Дата заезда'],    b['Дата выезда']
    )
  );

  if (isDuplicate) {
    return { success: false, duplicate: true, error: 'Бронь уже существует' };
  }

  const id = generateId();
  sheet.appendRow([
    id,
    data['ID номера']   || '',
    data['Имя клиента'] || '',
    '',                           // Телефон пишем отдельно ниже — сначала формат!
    data['Дата заезда'] || '',
    data['Дата выезда'] || '',
    'ожидает_предоплаты'
  ]);

  // Сначала ставим формат "Текст", ПОТОМ записываем номер
  // (если записать сначала — Sheets воспримет +7... как формулу → #ERROR)
  const lastRow  = sheet.getLastRow();
  const hdrRow   = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const phoneCol = hdrRow.indexOf('Телефон') + 1; // 1-indexed
  if (phoneCol > 0) {
    const phoneCell = sheet.getRange(lastRow, phoneCol);
    phoneCell.setNumberFormat('@STRING');           // 1. Сначала — текстовый формат
    phoneCell.setValue(data['Телефон'] || '');     // 2. Потом — значение
  }

  return { success: true, id };
}

/**
 * Меняет статус брони по ID.
 * Допустимые статусы: ожидает_предоплаты, бронь_предоплата, заселен, выехал
 */
function updateBookingStatus(id, status) {
  const allowedStatuses = ['ожидает_предоплаты', 'бронь_предоплата', 'заселен', 'выехал'];
  if (!allowedStatuses.includes(status)) {
    return { success: false, error: 'Недопустимый статус: ' + status };
  }

  const sheet   = getSheet(SHEET_BOOKINGS);
  const values  = sheet.getDataRange().getValues();
  const headers = values[0];
  const idCol   = headers.indexOf('ID брони');
  const stCol   = headers.indexOf('Статус');

  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === id) {
      sheet.getRange(i + 1, stCol + 1).setValue(status);
      return { success: true };
    }
  }
  return { success: false, error: 'Бронь не найдена' };
}

// ============================================================
//  ДАШБОРД — СТАТИСТИКА НА СЕГОДНЯ
// ============================================================

/**
 * Возвращает агрегированную статистику для панели администратора.
 */
function getDashboardStats() {
  const today    = toDateStr(new Date());
  const tomorrow = toDateStr(new Date(Date.now() + 86400000));

  const rooms    = getAllRows(SHEET_ROOMS);
  const bookings = getAllRows(SHEET_BOOKINGS);

  const totalRooms = rooms.length;

  // Номера, занятые сегодня (статус: заселен)
  const occupiedIds = bookings
    .filter(b => b['Статус'] === 'заселен')
    .map(b => b['ID номера']);

  // Номера в ожидании заезда (предоплата внесена)
  const bookedIds = bookings
    .filter(b => b['Статус'] === 'бронь_предоплата')
    .map(b => b['ID номера']);

  // Свободные: не заселён и не в ожидании
  const busyIds = [...new Set([...occupiedIds, ...bookedIds])];
  const freeRooms = totalRooms - busyIds.length;

  // Выезжают сегодня или завтра
  const checkingOut = bookings.filter(b =>
    b['Статус'] === 'заселен' &&
    (toDateStr(b['Дата выезда']) === today || toDateStr(b['Дата выезда']) === tomorrow)
  ).length;

  return {
    success: true,
    data: {
      totalRooms,
      freeRooms:    Math.max(freeRooms, 0),
      bookedRooms:  bookedIds.length,
      occupiedRooms: occupiedIds.length,
      checkingOut
    }
  };
}

// ============================================================
//  АВТОРИЗАЦИЯ
// ============================================================

/**
 * Проверяет PIN-код администратора.
 */
function checkPin(pin) {
  return { success: pin === ADMIN_PIN };
}
