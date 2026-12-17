// ============================================================
//  Проверка контактов директоров по ИИН — параллельная версия
//
//  Что ускорено по сравнению со старой версией:
//    1) Запросы идут пачками через UrlFetchApp.fetchAll — до PARALLEL штук
//       одновременно (по умолчанию 6), пачки стартуют не чаще 1 раза в INTERVAL_MS.
//    2) Лист читается одним getValues/getDisplayValues, а не по ячейке на строку.
//    3) Ошибка одного ИИН не тормозит остальные: он уходит в отложенную очередь
//       со своей лесенкой пауз, а остальные продолжают идти.
//    4) Адаптивный параллелизм: при ошибках/429 число потоков уменьшается вдвое,
//       после 10 чистых пачек подряд — растёт на 1 до PARALLEL.
//    5) Пункт меню «Тест скорости API» — замеряет 1/3/6/10 потоков на реальных
//       непроверенных строках (результаты записываются, деньги не пропадают).
//
//  СЕКРЕТЫ И НАСТРОЙКИ — Script Properties
//  (Редактор Apps Script → Project Settings (шестерёнка) → Script Properties):
//    DB_API_URL     — адрес вашей базы, напр. https://cf.com/      (обязательно)
//    DB_API_TOKEN   — токен вашей базы                              (обязательно)
//    PARALLEL       — макс. число одновременных запросов, по умолч. 6   (необязательно)
//    INTERVAL_MS    — мин. пауза между стартами пачек, мс, по умолч. 1000 (необязательно)
//  В коде секретов нет — файл можно спокойно хранить в git.
// ============================================================
const PROP_DB_URL    = 'DB_API_URL';
const PROP_DB_TOKEN  = 'DB_API_TOKEN';
const PROP_PARALLEL  = 'PARALLEL';
const PROP_INTERVAL  = 'INTERVAL_MS';

const DEFAULT_PARALLEL    = 6;
const DEFAULT_INTERVAL_MS = 1000;
const MAX_PARALLEL_HARD   = 20;     // защита от опечатки в PARALLEL

// Структура листа work (проверяем только директора):
//   A — БИН (пустая ячейка = конец данных)
//   C — ФИО директора
//   D — ИИН директора
//   E — контакт из базы (сюда пишет скрипт)
const WORK_SHEET   = 'work';
const BIN_COL      = 1;   // A
const DIR_NAME_COL = 3;   // C
const IIN_COL      = 4;   // D
const PHONE_COL    = 5;   // E
const START_ROW    = 2;   // строка 1 — шапка

// Лесенка пауз при ошибке на один ИИН (мс): 5с, 10с, 20с, 60с, затем 4×60с.
const RETRY_DELAYS = [5000, 10000, 20000, 60000, 60000, 60000, 60000, 60000];

// --- Автопродолжение: обход лимита ~6 минут на один запуск ---
const MAX_RUNTIME_MS      = 5 * 60 * 1000;
const RESUME_AFTER_SEC    = 60;
const RESUME_FUNC         = 'proveritIIN';
const PROP_LOWER_BOUND    = 'LOWER_BOUND';
const PROP_STOP_AFTER_ROW = 'STOP_AFTER_ROW';

const CONTROL_SHEET = 'control';
const B2_MAXLEN = 5000;

// Тест скорости: какие уровни параллельности пробуем и сколько пачек на уровень.
const BENCH_LEVELS = [1, 3, 6, 10];
const BENCH_BATCHES_PER_LEVEL = 3;

// ============================================================
//  Конфиг
// ============================================================
function getConfig() {
  const p = PropertiesService.getScriptProperties();
  const url = p.getProperty(PROP_DB_URL);
  const token = p.getProperty(PROP_DB_TOKEN);
  if (!url)   throw new Error('Адрес базы не найден. Добавь DB_API_URL в Script Properties.');
  if (!token) throw new Error('Токен базы не найден. Добавь DB_API_TOKEN в Script Properties.');
  return {
    url: url,
    token: token,
    parallel: clampInt(p.getProperty(PROP_PARALLEL), DEFAULT_PARALLEL, 1, MAX_PARALLEL_HARD),
    interval: clampInt(p.getProperty(PROP_INTERVAL), DEFAULT_INTERVAL_MS, 0, 60000)
  };
}

function clampInt(raw, def, min, max) {
  const n = parseInt(raw, 10);
  if (isNaN(n)) return def;
  return Math.max(min, Math.min(max, n));
}

// ============================================================
//  Меню
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Проверка ИИН')
    .addItem('Проверить ИИН', 'proveritIIN')
    .addItem('Тест скорости API', 'testSkorostiApi')
    .addSeparator()
    .addItem('Закрыть вкладку', 'zakrytVkladku')
    .addItem('Остановить код', 'ostanovitCode')
    .addToUi();
}

// ============================================================
//  Лист control
// ============================================================
function getControlSheet(ss) {
  let cs = ss.getSheetByName(CONTROL_SHEET);
  if (!cs) {
    cs = ss.insertSheet(CONTROL_SHEET);
    cs.getRange('A1').setValue('Статус');
    cs.getRange('B1').setValue('Последний ответ сервера');
    cs.getRange('A1:B1').setFontWeight('bold');
  }
  return cs;
}

function setStatus(cs, statusText) {
  if (cs) cs.getRange('A2').setValue(statusText);
}

function setLastResponse(cs, text) {
  if (!cs) return;
  // B2 заполняем только если в C2 стоит 1.
  if (String(cs.getRange('C2').getValue()).trim() !== '1') return;
  let t = (text == null) ? '' : String(text);
  if (isListResponse(t)) { cs.getRange('B2').setValue('OK'); return; }
  if (t.length > B2_MAXLEN) t = t.substring(0, B2_MAXLEN) + '…[обрезано]';
  cs.getRange('B2').setValue(t);
}

function isListResponse(text) {
  return text != null && String(text).trim().startsWith('{"List');
}

function containsNotEnough(text) {
  return text != null && String(text).indexOf('There is not enough') !== -1;
}

// alert из триггера бросает исключение — поэтому через try.
function safeAlert(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* запуск из триггера — UI нет */ }
}

// ============================================================
//  Точка входа
// ============================================================
function proveritIIN(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(WORK_SHEET);
  if (!sheet) { safeAlert('Лист "' + WORK_SHEET + '" не найден.'); return; }

  const cs = getControlSheet(ss);
  const props = PropertiesService.getScriptProperties();
  const lastRow = sheet.getLastRow();
  const isTrigger = !!(e && e.triggerUid);
  let lowerBound;

  if (isTrigger) {
    deleteResumeTriggers();
    const saved = props.getProperty(PROP_LOWER_BOUND);
    lowerBound = saved ? parseInt(saved, 10) : START_ROW;
    setStatus(cs, 'Автопродолжение: возобновление работы…');
  } else {
    const ui = SpreadsheetApp.getUi();
    const choice = ui.alert(
      'Начать проверку',
      'С начала таблицы — нажмите «Да».\nС конкретной строки — нажмите «Нет».',
      ui.ButtonSet.YES_NO_CANCEL
    );
    if (choice === ui.Button.CANCEL || choice === ui.Button.CLOSE) return;

    if (choice === ui.Button.YES) {
      lowerBound = START_ROW;
    } else {
      const resp = ui.prompt('Начать со строки №',
        'Введите номер строки (>= ' + START_ROW + '):', ui.ButtonSet.OK_CANCEL);
      if (resp.getSelectedButton() !== ui.Button.OK) return;
      const raw = String(resp.getResponseText()).trim();
      const n = parseInt(raw, 10);
      if (!/^\d+$/.test(raw) || isNaN(n) || n < START_ROW) {
        ui.alert('Некорректный номер строки: "' + raw + '". Запуск отменён.');
        return;
      }
      if (n > lastRow) {
        ui.alert('Строка ' + n + ' за пределами данных (последняя: ' + lastRow + '). Запуск отменён.');
        return;
      }
      lowerBound = n;
    }

    props.setProperty(PROP_LOWER_BOUND, String(lowerBound));
    props.deleteProperty(PROP_STOP_AFTER_ROW);
    deleteResumeTriggers();
    setStatus(cs, 'Запуск (с ' + (lowerBound === START_ROW ? 'начала' : 'строки ' + lowerBound) + ')…');
  }

  runPass(ss, sheet, cs, lowerBound, props);
}

// ============================================================
//  Чтение листа одним запросом → очередь ИИН на проверку
// ============================================================
function readQueue(sheet, lowerBound) {
  const lastRow = sheet.getLastRow();
  const from = Math.max(START_ROW, lowerBound || START_ROW);
  if (from > lastRow) return { queue: [], endRow: from - 1, hasData: false };

  const n = lastRow - from + 1;
  const range = sheet.getRange(from, 1, n, PHONE_COL);
  const values = range.getValues();
  const display = range.getDisplayValues();

  const queue = [];
  let endRow = lastRow;
  for (let i = 0; i < n; i++) {
    const row = from + i;
    const bin = values[i][BIN_COL - 1];
    if (bin === '' || bin === null) { endRow = row - 1; break; }

    const phone = values[i][PHONE_COL - 1];
    if (phone !== '' && phone !== null) continue;   // уже проверен

    const iin = normalizeIin(values[i][IIN_COL - 1], display[i][IIN_COL - 1]);
    if (iin) queue.push({ row: row, iin: iin, attempt: 0, notBefore: 0 });
  }
  return { queue: queue, endRow: endRow, hasData: endRow >= from };
}

// ИИН может начинаться с 0 (родившиеся в 2000-х). Если ячейка числовая,
// ведущий ноль теряется — восстанавливаем до 12 знаков.
function normalizeIin(raw, shown) {
  let s = String(shown == null ? '' : shown).replace(/\s/g, '');
  if (!/^\d{12}$/.test(s) && typeof raw === 'number' && isFinite(raw)) {
    s = String(Math.round(raw));
    if (/^\d{11}$/.test(s)) s = '0' + s;
  }
  return /^\d{12}$/.test(s) ? s : null;
}

// ============================================================
//  Сеть: пачка параллельных запросов
// ============================================================
function buildRequest(iin, cfg) {
  return {
    url: cfg.url,
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ token: cfg.token, request: iin, limit: 100, lang: 'ru' }),
    muteHttpExceptions: true
  };
}

// Возвращает массив {code, text, retryable, ms} в том же порядке, что и iins.
function fetchBatch(iins, cfg) {
  const reqs = iins.map(function (iin) { return buildRequest(iin, cfg); });
  const t0 = Date.now();
  try {
    const resps = UrlFetchApp.fetchAll(reqs);
    const ms = Date.now() - t0;
    return resps.map(function (r) {
      const code = r.getResponseCode();
      return { code: code, text: r.getContentText(), retryable: (code < 200 || code >= 300), ms: ms };
    });
  } catch (err) {
    // fetchAll падает целиком при сетевой ошибке любого из запросов —
    // все ИИН пачки уйдут на повтор по своей лесенке.
    const ms = Date.now() - t0;
    return iins.map(function () {
      return { code: 0, text: 'Ошибка запроса: ' + err.message, retryable: true, ms: ms };
    });
  }
}

// Разбор успешного (2xx) ответа → что записать в E.
// Возвращает строку телефонов, '—' (нормальный ответ без телефонов) или null (нестандартный ответ).
function resultToCell(res) {
  let phones = '';
  try {
    const json = JSON.parse(res.text);
    const raw = extractPhones(json);
    const split = [];
    raw.forEach(function (p) { String(p).split(',').forEach(function (part) { split.push(part); }); });
    const clean = split.map(cleanPhone).filter(function (p) { return p !== ''; });
    phones = clean.filter(function (v, i, a) { return a.indexOf(v) === i; }).join('; ');
  } catch (e) {
    phones = '';
  }
  if (phones) return phones;
  if (isListResponse(res.text)) return '—';
  return null;  // ответ нестандартный — оставляем пусто, ИИН запросится при следующем проходе
}

function extractPhones(obj, results) {
  results = results || [];
  if (Array.isArray(obj)) {
    for (let i = 0; i < obj.length; i++) extractPhones(obj[i], results);
  } else if (obj !== null && typeof obj === 'object') {
    for (const key in obj) {
      if (!obj.hasOwnProperty(key)) continue;
      const value = obj[key];
      if (key.toLowerCase().indexOf('phone') !== -1) {
        if (value !== null && typeof value !== 'object') {
          if (value !== '' && value !== 0) results.push(value);
        } else {
          extractPhones(value, results);
        }
      } else {
        extractPhones(value, results);
      }
    }
  }
  return results;
}

function cleanPhone(phone) {
  return String(phone).replace(/[+\-()\s,]/g, '');
}

// ============================================================
//  Основной проход
// ============================================================
function runPass(ss, sheet, cs, lowerBound, props) {
  const startTime = Date.now();
  const cfg = getConfig();

  const q = readQueue(sheet, lowerBound);
  if (!q.hasData) {
    finish(props);
    setStatus(cs, 'Готово: нет данных (БИН) начиная со строки ' + lowerBound + '.');
    safeAlert('Нет данных (БИН) начиная со строки ' + lowerBound + '. Проверять нечего.');
    return;
  }

  let pending = q.queue;
  const total = pending.length;
  let parallel = cfg.parallel;
  let cleanStreak = 0;
  let lastBatchAt = 0;
  const stat = { found: 0, empty: 0, nonstd: 0, skipped: 0 };

  const saveBound = function () {
    const next = pending.length ? pending[0].row : q.endRow + 1;   // pending отсортирован по строке
    props.setProperty(PROP_LOWER_BOUND, String(next));
  };
  const pauseAndResume = function (msg) {
    saveBound();
    createResumeTrigger();
    setStatus(cs, msg);
  };

  while (pending.length) {
    // --- Сигналы на сворачивание ---
    if (props.getProperty(PROP_STOP_AFTER_ROW) === 'true') {
      props.deleteProperty(PROP_STOP_AFTER_ROW);
      pauseAndResume('Пачка завершена. Автопродолжение через ' + RESUME_AFTER_SEC + 'с — вкладку можно закрыть.');
      return;
    }
    const elapsed = Date.now() - startTime;
    if (elapsed > MAX_RUNTIME_MS) {
      pauseAndResume('Пауза (лимит времени). Автопродолжение через ' + RESUME_AFTER_SEC + 'с. ' + progressText(stat, total, pending.length));
      try { ss.toast('Пауза на ' + RESUME_AFTER_SEC + ' сек, продолжу автоматически.', 'Проверка ИИН', 10); } catch (e) {}
      return;
    }

    // --- Выбираем готовые к отправке ИИН (у которых истекла пауза после ошибки) ---
    const now = Date.now();
    const ready = [];
    for (let i = 0; i < pending.length && ready.length < parallel; i++) {
      if (pending[i].notBefore <= now) ready.push(pending[i]);
    }
    if (!ready.length) {
      // Все оставшиеся ждут повтора — спим до ближайшего, но не дольше остатка времени.
      const nearest = Math.min.apply(null, pending.map(function (x) { return x.notBefore; }));
      const wait = Math.min(nearest - now, MAX_RUNTIME_MS - elapsed, 30000);
      setStatus(cs, 'Ожидание повтора после ошибок сервера (' + Math.ceil(wait / 1000) + 'с)… ' + progressText(stat, total, pending.length));
      Utilities.sleep(Math.max(wait, 200));
      continue;
    }

    // --- Ограничение частоты: пачки не чаще 1 раза в INTERVAL_MS ---
    const since = Date.now() - lastBatchAt;
    if (since < cfg.interval) Utilities.sleep(cfg.interval - since);
    lastBatchAt = Date.now();

    const results = fetchBatch(ready.map(function (x) { return x.iin; }), cfg);

    // --- Разбор ответов ---
    const doneRows = {};
    let batchErrors = 0;
    let stopRes = null, stopItem = null;
    let reportText = null;

    for (let k = 0; k < ready.length; k++) {
      const item = ready[k];
      const res = results[k];

      if (containsNotEnough(res.text)) {
        if (!stopRes) { stopRes = res; stopItem = item; }
        continue;
      }
      if (reportText === null && !isListResponse(res.text)) reportText = res.text;

      if (res.retryable) {
        batchErrors++;
        if (item.attempt < RETRY_DELAYS.length) {
          item.notBefore = Date.now() + RETRY_DELAYS[item.attempt];
          item.attempt++;
        } else {
          doneRows[item.row] = true;   // сдаёмся, E оставляем пустым
          stat.skipped++;
        }
        continue;
      }

      const cell = resultToCell(res);
      if (cell === null) {
        stat.nonstd++;
      } else {
        sheet.getRange(item.row, PHONE_COL).setValue(cell);
        if (cell === '—') stat.empty++; else stat.found++;
      }
      doneRows[item.row] = true;
    }

    setLastResponse(cs, reportText !== null ? reportText : results[results.length - 1].text);
    pending = pending.filter(function (x) { return !doneRows[x.row]; });

    // --- Закончились средства: успешное из этой пачки уже записано, останавливаемся ---
    if (stopRes) {
      deleteResumeTriggers();
      finish(props);
      SpreadsheetApp.flush();
      setStatus(cs, 'Остановлено: недостаточно средств/лимита на балансе (строка ' + stopItem.row + ').');
      setLastResponse(cs, stopRes.text);
      const fio = String(sheet.getRange(stopItem.row, DIR_NAME_COL).getValue()).trim();
      safeAlert('Скрипт остановлен: недостаточно средств/лимита на балансе.\n' +
        'Строка: ' + stopItem.row + (fio ? ', директор: ' + fio : '') + ', ИИН: ' + stopItem.iin + '.\n' +
        'Ответ сервера: ' + stopRes.text);
      return;
    }

    // --- Адаптивный параллелизм ---
    if (batchErrors > 0) {
      parallel = Math.max(1, Math.floor(parallel / 2));
      cleanStreak = 0;
    } else if (++cleanStreak >= 10 && parallel < cfg.parallel) {
      parallel++;
      cleanStreak = 0;
    }

    saveBound();
    setStatus(cs, 'Строки до ' + ready[ready.length - 1].row + ', потоков: ' + parallel +
      (batchErrors ? ' (ошибок в пачке: ' + batchErrors + ')' : '') + '. ' + progressText(stat, total, pending.length));
  }

  deleteResumeTriggers();
  finish(props);
  const msg = 'Готово. ' + progressText(stat, total, 0);
  setStatus(cs, msg);
  safeAlert(msg);
}

function progressText(stat, total, left) {
  return 'Найдено: ' + stat.found + ', без телефона: ' + stat.empty +
    ', нестанд. ответ: ' + stat.nonstd + ', пропущено после ошибок: ' + stat.skipped +
    ', осталось: ' + left + ' из ' + total + '.';
}

function finish(props) {
  props.deleteProperty(PROP_LOWER_BOUND);
  props.deleteProperty(PROP_STOP_AFTER_ROW);
}

// ============================================================
//  Тест скорости API
//  Берёт реальные непроверенные строки, гоняет их пачками по 1/3/6/10
//  потоков без паузы между пачками и пишет отчёт в control!D1.
//  Найденные контакты записываются в E — запросы не пропадают зря.
// ============================================================
function testSkorostiApi() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(WORK_SHEET);
  const ui = SpreadsheetApp.getUi();
  if (!sheet) { ui.alert('Лист "' + WORK_SHEET + '" не найден.'); return; }
  const cs = getControlSheet(ss);
  const cfg = getConfig();

  const perLevel = BENCH_LEVELS.map(function (l) { return l * BENCH_BATCHES_PER_LEVEL; });
  const need = perLevel.reduce(function (a, b) { return a + b; }, 0);
  const ok = ui.alert('Тест скорости API',
    'Будет отправлено до ' + need + ' платных запросов по непроверенным строкам ' +
    '(уровни потоков: ' + BENCH_LEVELS.join(', ') + '). Результаты запишутся в колонку E. Продолжить?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  let pending = readQueue(sheet, START_ROW).queue;
  const report = [['Потоков', 'Запросов', 'Ср. время пачки, мс', 'Запросов/сек', 'Ошибок', 'Коды ошибок']];

  for (let li = 0; li < BENCH_LEVELS.length && pending.length; li++) {
    const level = BENCH_LEVELS[li];
    setStatus(cs, 'Тест скорости: ' + level + ' потоков…');
    let sent = 0, errors = 0, totalMs = 0, batches = 0;
    const codes = {};

    for (let b = 0; b < BENCH_BATCHES_PER_LEVEL && pending.length; b++) {
      const batch = pending.slice(0, level);
      const t0 = Date.now();
      const results = fetchBatch(batch.map(function (x) { return x.iin; }), cfg);
      totalMs += Date.now() - t0;
      batches++;
      sent += batch.length;

      for (let k = 0; k < batch.length; k++) {
        const res = results[k];
        if (containsNotEnough(res.text)) {
          report.push([level, sent, '', '', '', 'СТОП: недостаточно средств']);
          writeBenchReport(cs, report);
          setStatus(cs, 'Тест остановлен: недостаточно средств/лимита.');
          ui.alert('Тест остановлен: недостаточно средств/лимита на балансе.');
          return;
        }
        if (res.retryable) {
          errors++;
          codes[res.code] = (codes[res.code] || 0) + 1;
          continue;   // строка останется пустой и проверится обычным проходом
        }
        const cell = resultToCell(res);
        if (cell !== null) sheet.getRange(batch[k].row, PHONE_COL).setValue(cell);
      }
      // и успешные, и ошибочные убираем из теста, чтобы следующая пачка шла по новым ИИН
      pending = pending.slice(batch.length);
    }

    const avg = batches ? Math.round(totalMs / batches) : 0;
    const rps = totalMs ? Math.round(sent / (totalMs / 1000) * 10) / 10 : 0;
    report.push([level, sent, avg, rps, errors,
      Object.keys(codes).map(function (c) { return (c === '0' ? 'сеть' : 'HTTP ' + c) + '×' + codes[c]; }).join(', ')]);
    writeBenchReport(cs, report);
    Utilities.sleep(2000);   // небольшая пауза между уровнями, чтобы не смешивать эффекты
  }

  setStatus(cs, 'Тест скорости завершён — отчёт в control!D1.');
  ui.alert('Тест завершён. Отчёт на листе control, начиная с D1.\n\n' +
    'Выбирайте максимальное число потоков, при котором ошибок нет и «Запросов/сек» ещё растёт, ' +
    'и пропишите его в Script Properties → PARALLEL.');
}

function writeBenchReport(cs, report) {
  cs.getRange(1, 4, 1 + BENCH_LEVELS.length + 1, 6).clearContent();
  cs.getRange(1, 4, report.length, 6).setValues(report);
  cs.getRange(1, 4, 1, 6).setFontWeight('bold');
}

// ============================================================
//  Управление: свернуть / остановить / триггеры
// ============================================================
function zakrytVkladku() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cs = getControlSheet(ss);
  const props = PropertiesService.getScriptProperties();

  const hasBound = props.getProperty(PROP_LOWER_BOUND) !== null;
  const hasTrigger = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === RESUME_FUNC;
  });
  if (!hasBound && !hasTrigger) {
    SpreadsheetApp.getUi().alert('Скрипт сейчас не запущен. Флаг не требуется.');
    return;
  }

  props.setProperty(PROP_STOP_AFTER_ROW, 'true');
  setStatus(cs, 'Запрошено сворачивание — скрипт свернётся после текущей пачки (несколько секунд).');
  SpreadsheetApp.getUi().alert(
    'Флаг поставлен. Скрипт доделает текущую пачку запросов, поставит триггер автопродолжения ' +
    'через ' + RESUME_AFTER_SEC + ' сек и завершится. После этого можно закрыть вкладку — ' +
    'процесс продолжится сам.\n\n' +
    'Если активного прохода сейчас нет (идёт пауза между перезапусками), флаг подхватит следующий заход.'
  );
}

function ostanovitCode() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cs = getControlSheet(ss);
  deleteResumeTriggers();
  finish(PropertiesService.getScriptProperties());
  setStatus(cs, 'Остановлено пользователем. Триггеры удалены.');
  SpreadsheetApp.getUi().alert('Автопродолжение остановлено. Триггеры удалены.');
}

function createResumeTrigger() {
  ScriptApp.newTrigger(RESUME_FUNC).timeBased().after(RESUME_AFTER_SEC * 1000).create();
}

function deleteResumeTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === RESUME_FUNC) ScriptApp.deleteTrigger(t);
  });
}
