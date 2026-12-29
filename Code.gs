/**
 * СКЛАД — WMS для Google Sheets
 * Web App: HTML-интерфейс + синхронизация входных данных без изменения формул.
 */

const SCRIPT_PROPS = PropertiesService.getScriptProperties();
const SPREADSHEET_ID = String(SCRIPT_PROPS.getProperty('SPREADSHEET_ID') || '').trim();
const API_TOKEN = String(SCRIPT_PROPS.getProperty('API_TOKEN') || '').trim();
const TZ = Session.getScriptTimeZone() || 'Europe/Moscow';

const SH = {
  REQ: 'Запросы',
  SHIPMENT_PLAN: 'План отгрузки',
  PICKING: 'Отбор',
  RECEIPT_PLAN: 'План приёмки',
  PLACEMENT: 'Размещение',
  STATE: '_WMS_STATE',
  DATA: '_DATA',
  MOVE: 'Перемещение',
  STOCK: 'Остатки',
  REF: 'Справочник',
  ARCHIVE: 'СКЛАД (архив)',
  TEAM: 'В команду',
  ASSETS: '_ASSETS',
  JOURNAL: 'Журнал операций'
};

const TEAM_HEADERS = ['Дата', '#ID', 'Описание закупки', 'Кол-во', 'Команда', 'Инициатор', 'Комментарий'];
const ASSET_HEADERS = ['Дата', 'Пользователь', '#ID', 'PLM ID', 'Наименование', 'Описание', 'Кол-во', 'Источник', 'Команда', 'Адрес', 'Комментарий'];
const JOURNAL_HEADERS = ['Дата/время', 'Пользователь', 'ID синхронизации', 'Тип операции', 'Лист/строка', 'До (JSON)', 'После (JSON)', 'Статус', 'Комментарий'];

const SNAPSHOT_CACHE_KEY = 'SKLAD_WMS_SNAPSHOT_V1';
const SNAPSHOT_CACHE_TTL = 45;
const BOM_CACHE_KEY = 'SKLAD_WMS_BOM_V1';
const BOM_CACHE_TTL = 21600;
const BOM_DIRTY_PROP = 'BOM_CACHE_DIRTY';
let __ssCache = null;
let __sheetCache = {};

function ss_() {
  if (!__ssCache) __ssCache = SpreadsheetApp.openById(SPREADSHEET_ID);
  return __ssCache;
}

function sheet_(name) {
  if (!__sheetCache[name]) {
    __sheetCache[name] = ss_().getSheetByName(name);
  }
  return __sheetCache[name];
}

function readSheetValues_(sh, maxCols) {
  if (!sh) return [];
  const values = sh.getDataRange().getValues();
  if (!values) return [];
  const rows = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (maxCols && row.length > maxCols) row.length = maxCols;
    let hasValue = false;
    for (let j = 0; j < row.length; j++) {
      if (!isBlank_(row[j])) { hasValue = true; break; }
    }
    if (hasValue || i === 0) rows.push(row);
  }
  return rows;
}

function norm_(v) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toLowerCase().replace(/ё/g, 'е');
}

function str_(v) {
  if (v == null) return '';
  if (v instanceof Date) return toDateStr_(v);
  if (typeof v === 'number') {
    if (isFinite(v) && Math.floor(v) === v) return String(v);
    return String(v);
  }
  return String(v).trim();
}

function num_(v) {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  const s = String(v).replace(/\s+/g, '').replace(',', '.').trim();
  if (s === '') return 0;
  const n = Number(s);
  return isFinite(n) ? n : 0;
}

function isBlank_(v) {
  return v == null || String(v).trim() === '';
}

function toDateStr_(v) {
  if (v == null || v === '') return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  if (typeof v === 'number' && v > 20000 && v < 90000) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return d.getUTCFullYear() + '-' + pad2_(d.getUTCMonth() + 1) + '-' + pad2_(d.getUTCDate());
  }
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  return s;
}

function toDateTimeStr_(v) {
  if (v == null || v === '') return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  return String(v);
}

function pad2_(n) {
  return n < 10 ? '0' + n : String(n);
}

function dateStrToDate_(v) {
  if (v == null || v === '') return '';
  if (v instanceof Date) return v;
  if (typeof v === 'number') {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  }
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v).trim());
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return v;
}

function todayStr_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function nowIso_() {
  return new Date().toISOString();
}

function findCol_(headers, names) {
  for (let i = 0; i < names.length; i++) {
    const target = norm_(names[i]);
    const idx = headers.indexOf(target);
    if (idx !== -1) return idx;
  }
  return -1;
}

function getCell_(rowVals, idx) {
  return idx >= 0 && idx < rowVals.length ? rowVals[idx] : '';
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  } else if (headers && headers.length && sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getRealLastRow_(sh, maxCol) {
  if (!sh) return 0;
  const last = sh.getLastRow();
  if (last < 1) return 0;
  const cols = Math.max(1, maxCol || sh.getLastColumn());
  const vals = sh.getRange(1, 1, last, cols).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    for (let j = 0; j < vals[i].length; j++) {
      if (!isBlank_(vals[i][j])) return i + 1;
    }
  }
  return 0;
}

function readWmsState_() {
  const sh = sheet_(SH.STATE);
  if (!sh) return {version: 1, updatedAt: '', tempAddresses: [], crossdockMigrated: false};
  const head = sh.getRange(1, 1, 1, 5).getValues()[0] || [];
  const result = {
    version: num_(head[1]) || 1,
    updatedAt: head[2] ? toDateTimeStr_(head[2]) : '',
    tempAddresses: [],
    crossdockMigrated: false
  };
  const metaTempRaw = head.length > 3 ? String(head[3] || '') : '';
  const metaFlagRaw = head.length > 4 ? String(head[4] || '') : '';
  if (metaTempRaw) {
    try {
      const parsedTemps = JSON.parse(metaTempRaw);
      if (Array.isArray(parsedTemps)) result.tempAddresses = parsedTemps;
    } catch (e) {}
  }
  result.crossdockMigrated = metaFlagRaw === '1' || metaFlagRaw === 'true';
  return result;
}

function readWmsVersion_() {
  return readWmsState_().version;
}

/* ============================ КОМПАКТНЫЙ СЛОЙ _DATA ============================ */

function chunkString_(s, size) {
  size = size || 45000;
  const out = [];
  for (let i = 0; i < s.length; i += size) out.push(s.slice(i, i + size));
  return out;
}

function snapshotCore_(state) {
  const core = Object.assign({}, state);
  delete core.bom;
  delete core.stock;
  delete core.journal;
  core.bomLazy = true;
  return core;
}

function readCachedBom_() {
  try {
    const cache = CacheService.getScriptCache();
    const metaRaw = cache.get(BOM_CACHE_KEY);
    if (!metaRaw) return null;
    const meta = JSON.parse(metaRaw);
    if (!meta || !meta.count) return null;
    const parts = [];
    for (let i = 0; i < meta.count; i++) {
      const part = cache.get(BOM_CACHE_KEY + '_' + i);
      if (part == null) return null;
      parts.push(part);
    }
    const parsed = JSON.parse(parts.join(''));
    return Array.isArray(parsed) ? parsed : null;
  } catch (e) {
    return null;
  }
}

function clearCachedBom_() {
  try {
    const cache = CacheService.getScriptCache();
    const metaRaw = cache.get(BOM_CACHE_KEY);
    if (metaRaw) {
      try {
        const meta = JSON.parse(metaRaw);
        if (meta && meta.count) {
          for (let i = 0; i < meta.count; i++) cache.remove(BOM_CACHE_KEY + '_' + i);
        }
      } catch (e) {}
    }
    cache.remove(BOM_CACHE_KEY);
  } catch (e) {}
}

function writeCachedBom_(bom) {
  try {
    const cache = CacheService.getScriptCache();
    const json = JSON.stringify(Array.isArray(bom) ? bom : []);
    const size = 40000;
    const count = Math.ceil(json.length / size);
    if (count > 100) return false;
    clearCachedBom_();
    cache.put(BOM_CACHE_KEY, JSON.stringify({count: count}), BOM_CACHE_TTL);
    for (let i = 0; i < count; i++) {
      cache.put(BOM_CACHE_KEY + '_' + i, json.slice(i * size, (i + 1) * size), BOM_CACHE_TTL);
    }
    return true;
  } catch (e) {
    clearCachedBom_();
    return false;
  }
}

function loadBomFromDataSheet_(ss) {
  try {
    const book = ss || ss_();
    const sh = book.getSheetByName(SH.DATA);
    if (!sh) return null;
    const head = sh.getRange(1, 1, 1, 5).getValues()[0] || [];
    const marker = String(head[0] || '');
    if (marker !== 'SKLAD_DATA_V1' && marker !== 'SKLAD_DATA_STALE') return null;
    const bomCount = num_(head[4]) || 0;
    if (bomCount <= 0) return null;
    const last = sh.getLastRow();
    if (last < 3) return null;
    const rows = Math.min(last - 2, bomCount);
    if (rows <= 0) return null;
    const colB = sh.getRange(3, 2, rows, 1).getValues();
    let json = '';
    for (let i = 0; i < colB.length; i++) {
      if (!isBlank_(colB[i][0])) json += String(colB[i][0]);
    }
    if (!json) return null;
    const parsed = JSON.parse(json);
    return Array.isArray(parsed) ? parsed : null;
  } catch (e) {
    return null;
  }
}

function saveBomToDataSheet_(bom) {
  try {
    const ss = ss_();
    let sh = ss.getSheetByName(SH.DATA);
    if (!sh) {
      sh = ss.insertSheet(SH.DATA);
      sh.hideSheet();
      __sheetCache[SH.DATA] = sh;
    }
    const head = sh.getRange(1, 1, 1, 5).getValues()[0] || [];
    const markerRaw = String(head[0] || '');
    const headValid = markerRaw === 'SKLAD_DATA_V1' || markerRaw === 'SKLAD_DATA_STALE';
    const marker = headValid ? markerRaw : 'SKLAD_DATA_V1';
    const version = headValid ? (num_(head[1]) || 1) : 1;
    const coreCount = headValid ? (num_(head[3]) || 0) : 0;
    const bomChunks = chunkString_(JSON.stringify(Array.isArray(bom) ? bom : []), 45000);
    const oldLast = sh.getLastRow();
    if (oldLast >= 3) sh.getRange(3, 2, oldLast - 2, 1).clearContent();
    sh.getRange(1, 1, 1, 5).setValues([[
      marker,
      version,
      nowIso_(),
      coreCount,
      bomChunks.length
    ]]);
    if (bomChunks.length) sh.getRange(3, 2, bomChunks.length, 1).setValues(bomChunks.map(function(c) { return [c]; }));
    return true;
  } catch (e) {
    return false;
  }
}

function saveDataSnapshot_(fullState, options) {
  options = options || {};
  try {
    const ss = ss_();
    const core = snapshotCore_(fullState);
    const coreChunks = chunkString_(JSON.stringify(core), 45000);
    let sh = ss.getSheetByName(SH.DATA);
    if (!sh) {
      sh = ss.insertSheet(SH.DATA);
      sh.hideSheet();
      __sheetCache[SH.DATA] = sh;
    }
    const head = sh.getRange(1, 1, 1, 5).getValues()[0] || [];
    const markerRaw = String(head[0] || '');
    const headValid = markerRaw === 'SKLAD_DATA_V1' || markerRaw === 'SKLAD_DATA_STALE';
    const existingVersion = headValid ? (num_(head[1]) || 1) : 1;
    const existingBomCount = headValid ? (num_(head[4]) || 0) : 0;
    const writeBom = !!options.writeBom || (existingBomCount === 0 && Array.isArray(fullState.bom) && fullState.bom.length > 0);
    const bomChunks = writeBom ? chunkString_(JSON.stringify(fullState.bom || []), 45000) : null;
    const bomCount = writeBom ? bomChunks.length : existingBomCount;
    const oldLast = Math.max(sh.getLastRow(), 2);
    if (oldLast >= 3) {
      if (writeBom) {
        const oldCols = Math.max(sh.getLastColumn(), 2);
        sh.getRange(3, 1, oldLast - 2, oldCols).clearContent();
      } else {
        sh.getRange(3, 1, oldLast - 2, 1).clearContent();
      }
    }
    sh.getRange(1, 1, 1, 5).setValues([[
      'SKLAD_DATA_V1',
      fullState.version || existingVersion || 1,
      nowIso_(),
      coreChunks.length,
      bomCount
    ]]);
    if (coreChunks.length) sh.getRange(3, 1, coreChunks.length, 1).setValues(coreChunks.map(function(c) { return [c]; }));
    if (writeBom && bomChunks && bomChunks.length) sh.getRange(3, 2, bomChunks.length, 1).setValues(bomChunks.map(function(c) { return [c]; }));
    return true;
  } catch (e) {
    return false;
  }
}

function loadDataSnapshot_(includeBom) {
  try {
    const sh = sheet_(SH.DATA);
    if (!sh) return null;
    const head = sh.getRange(1, 1, 1, 5).getValues()[0] || [];
    if (String(head[0] || '') !== 'SKLAD_DATA_V1') return null;
    const last = sh.getLastRow();
    if (last < 3) return null;
    const n = last - 2;
    const coreCount = isBlank_(head[3]) ? (last - 2) : num_(head[3]);
    if (coreCount <= 0) return null;
    const colA = sh.getRange(3, 1, Math.min(n, coreCount), 1).getValues();
    let json = '';
    for (let i = 0; i < colA.length; i++) {
      if (!isBlank_(colA[i][0])) json += String(colA[i][0]);
    }
    if (!json) return null;
    const core = JSON.parse(json);
    core.bomLazy = true;
    if (includeBom) {
      const bom = loadBomFromDataSheet_(ss_());
      if (Array.isArray(bom)) core.bom = bom;
      if (!Array.isArray(core.bom)) core.bom = [];
    }
    return core;
  } catch (e) {
    return null;
  }
}

function buildAndSaveSnapshot_() {
  const tables = readAllTables_({includeStock: false, includeBom: false});
  const wms = readWmsState_();
  const full = buildClientState_(tables, wms);
  persistState_(full, {writeBom: false});
  return full;
}

function invalidateDataSnapshot_() {
  try {
    const sh = sheet_(SH.DATA);
    if (sh) sh.getRange(1, 1).setValue('SKLAD_DATA_STALE');
    clearCachedState_();
  } catch (e) {}
}

function getCurrentCoreSnapshot_() {
  let snap = loadDataSnapshot_(false);
  const currentVersion = readWmsVersion_();
  if (!snap || Number(snap.version) !== Number(currentVersion)) {
    snap = buildAndSaveSnapshot_();
  }
  return snapshotCore_(snap);
}

function writeWmsHeaderFast_(version, tempAddresses, crossdockMigrated) {
  const ss = ss_();
  let sh = sheet_(SH.STATE);
  if (!sh) {
    sh = ss.insertSheet(SH.STATE);
    sh.hideSheet();
    __sheetCache[SH.STATE] = sh;
  }
  sh.getRange(1, 1, 1, 5).setValues([[
    'WMS_STATE_V1',
    version,
    nowIso_(),
    JSON.stringify(tempAddresses || []),
    crossdockMigrated ? '1' : '0'
  ]]);
}

function getActiveUserInfo_() {
  let email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').trim(); } catch (e) { email = ''; }
  if (!email) return {email: '', name: '', display: 'Пользователь'};
  const cache = CacheService.getScriptCache();
  const key = 'SKLAD_USER_' + email.replace(/[^a-zA-Z0-9]/g, '_');
  try {
    const cached = cache.get(key);
    if (cached) {
      const parsed = JSON.parse(cached);
      if (parsed && parsed.display) return parsed;
    }
  } catch (e) {}
  let name = '';
  try {
    const token = ScriptApp.getOAuthToken();
    if (token) {
      const resp = UrlFetchApp.fetch('https://www.googleapis.com/oauth2/v2/userinfo', {
        headers: {Authorization: 'Bearer ' + token},
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() === 200) {
        const data = JSON.parse(resp.getContentText());
        if (data && data.email && norm_(data.email) === norm_(email) && data.name) name = String(data.name);
      }
    }
  } catch (e) {}
  if (!name) name = email.split('@')[0];
  const info = {email: email, name: name, display: name || email};
  try { cache.put(key, JSON.stringify(info), 21600); } catch (e) {}
  return info;
}

/* ============================ TELEGRAM ============================ */

function tgGetToken_() {
  try {
    return String(PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN') || '').trim();
  } catch (e) {
    return '';
  }
}

function tgEscape_(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function tgResolveChatId_(userId) {
  const raw = String(userId || '').trim();
  if (!raw) return '';
  return /^-?\d+$/.test(raw) ? raw : '';
}

function tgChatIdsForInitiator_(initiator, tables) {
  const k = norm_(initiator);
  if (!k) return [];
  const map = (tables && tables.initiatorTelegram) || {};
  const raw = map[k];
  if (!raw) return [];
  const list = Array.isArray(raw) ? raw : [raw];
  const out = [];
  list.forEach(function(v) {
    const id = tgResolveChatId_(v);
    if (id && out.indexOf(id) === -1) out.push(id);
  });
  return out;
}

function tgSendMessageResult_(chatId, text) {
  const token = tgGetToken_();
  if (!token || !chatId) return {ok: false, messageId: '', error: 'нет токена или chat_id'};
  try {
    const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post',
      payload: {
        chat_id: String(chatId),
        text: text,
        parse_mode: 'HTML',
        disable_web_page_preview: true
      },
      muteHttpExceptions: true
    });
    const raw = res.getContentText();
    if (res.getResponseCode() !== 200) {
      Logger.log('Telegram sendMessage chat_id=' + String(chatId) + ' ' + res.getResponseCode() + ': ' + raw);
      return {ok: false, messageId: '', error: raw};
    }
    let messageId = '';
    try {
      const data = JSON.parse(raw || '{}');
      if (data && data.result && data.result.message_id) messageId = String(data.result.message_id);
    } catch (e) {}
    return {ok: true, messageId: messageId, error: ''};
  } catch (e) {
    Logger.log('Telegram sendMessage error: ' + e);
    return {ok: false, messageId: '', error: String(e)};
  }
}

function tgSendMessage_(chatId, text) {
  return tgSendMessageResult_(chatId, text).ok;
}

function tgNotifyInitiator_(initiator, text, tables) {
  const name = String(initiator || '').trim();
  if (!name) return false;
  const ids = tgChatIdsForInitiator_(name, tables);
  if (!ids.length) {
    Logger.log('Telegram: не найден chat_id для инициатора «' + name + '»');
    return false;
  }
  let sent = false;
  ids.forEach(function(id) {
    if (tgSendMessage_(id, text)) sent = true;
    else Logger.log('Telegram: ошибка отправки инициатору «' + name + '» chat_id=' + id);
  });
  return sent;
}

function notifyTeamRow_(ss, row, suppliedVals) {
  const book = ss || ss_();
  const sh = book.getSheetByName(SH.TEAM);
  if (!sh || row < 2) return false;
  const vals = suppliedVals || sh.getRange(row, 1, 1, 7).getValues()[0];
  const id = str_(vals[1]);
  const desc = str_(vals[2]);
  const qty = num_(vals[3]);
  const team = str_(vals[4]);
  const initiator = str_(vals[5]);
  const comment = str_(vals[6]);
  if (!initiator || (!id && !desc)) return false;
  const hash = [id, desc, initiator].join('|');
  const markerKey = 'TEAM_TG_SENT_' + row;
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(markerKey) === hash) return false;
  const lines = [
    '🚚 <b>Заявка передана в команду</b>',
    id ? 'Заказ: <b>#' + tgEscape_(id) + '</b>' : '',
    desc ? 'Описание: ' + tgEscape_(desc) : '',
    qty ? 'Количество: <b>' + tgEscape_(qty) + ' шт.</b>' : '',
    team ? 'Команда: ' + tgEscape_(team) : '',
    comment ? 'Комментарий: ' + tgEscape_(comment) : ''
  ].filter(Boolean).join('\n');
  const sent = tgNotifyInitiator_(initiator, lines, {initiatorTelegram: tgGetInitiatorMapCached_(book)});
  if (sent) props.setProperty(markerKey, hash);
  return sent;
}

function notifyTeamFromJournal_(ss, journalRows) {
  (journalRows || []).forEach(function(jr) {
    if (!Array.isArray(jr) || jr[3] !== 'receipt_crossdock') return;
    const m = /!(\d+)$/.exec(String(jr[4] || ''));
    if (m) notifyTeamRow_(ss, Number(m[1]));
  });
}

function tgGetInitiatorMapCached_(ss) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'REF_INITIATOR_TELEGRAM_MAP';
  try {
    const cached = cache.get(cacheKey);
    if (cached) {
      const parsed = JSON.parse(cached);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (e) {}
  const map = {};
  try {
    const sh = (ss || ss_()).getSheetByName(SH.REF);
    const last = sh ? sh.getLastRow() : 0;
    if (last >= 2) {
      const vals = sh.getRange(2, 4, last - 1, 2).getValues();
      vals.forEach(function(r) {
        const init = str_(r[0]);
        const tg = str_(r[1]);
        if (!init || !tg || !/^-?\d+$/.test(tg)) return;
        const k = norm_(init);
        if (!map[k]) map[k] = [];
        if (map[k].indexOf(tg) === -1) map[k].push(tg);
      });
    }
  } catch (e) {
    Logger.log('tg initiator map read error: ' + e);
  }
  try { cache.put(cacheKey, JSON.stringify(map), 300); } catch (e) {}
  return map;
}

function clearTelegramInitiatorCache() {
  try { CacheService.getScriptCache().remove('REF_INITIATOR_TELEGRAM_MAP'); } catch (e) {}
}

function tgLoadReadyRequestsMap_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('REQ_TG_READY_MAP');
    if (raw === null) return null;
    const obj = JSON.parse(raw || '{}');
    return (obj && typeof obj === 'object') ? obj : {};
  } catch (e) {
    return null;
  }
}

function tgSaveReadyRequestsMap_(map) {
  try {
    PropertiesService.getScriptProperties().setProperty('REQ_TG_READY_MAP', JSON.stringify(map || {}));
  } catch (e) {}
}

/** Запомнить текущие строки «Запросы» со статусом «Готово» без отправки сообщений. */
function initTelegramRequestStatuses() {
  const sh = ss_().getSheetByName(SH.REQ);
  if (!sh || sh.getLastRow() < 2) {
    tgSaveReadyRequestsMap_({});
    Logger.log('Карта готовых заявок инициализирована: 0');
    return;
  }
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues();
  const map = {};
  for (let i = 0; i < vals.length; i++) {
    const statusNorm = norm_(String(vals[i][9] || '').trim());
    if (statusNorm.indexOf('готово') !== -1) map[String(i + 2)] = '1';
  }
  tgSaveReadyRequestsMap_(map);
  Logger.log('Карта готовых заявок инициализирована: ' + Object.keys(map).length);
}

/**
 * Проверяет «Запросы!J» и отправляет уведомления только по строкам,
 * у которых статус сменился на «Готово» с момента прошлой проверки.
 */
function checkRequestStatusNotifications(ssArg) {
  const ss = ssArg || ss_();
  const sh = ss.getSheetByName(SH.REQ);
  if (!sh || sh.getLastRow() < 2) return;
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues();
  const oldMap = tgLoadReadyRequestsMap_();
  const newMap = {};
  const jobs = [];
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const row = i + 2;
    const statusNorm = norm_(String(r[9] || '').trim());
    if (statusNorm.indexOf('готово') === -1) continue;
    newMap[String(row)] = '1';
    if (oldMap === null) continue;
    if (oldMap[String(row)]) continue;
    const initiator = String(r[8] || '').trim();
    if (!initiator) continue;
    jobs.push({row: row, vals: r, initiator: initiator});
  }
  const oldJson = oldMap === null ? '' : JSON.stringify(oldMap);
  const newJson = JSON.stringify(newMap);
  if (oldMap === null || oldJson !== newJson) tgSaveReadyRequestsMap_(newMap);
  if (oldMap === null || !jobs.length) return;
  const tables = {initiatorTelegram: tgGetInitiatorMapCached_(ss)};
  jobs.forEach(function(job) {
    const rowVals = job.vals;
    const id = String(rowVals[0] || '').trim();
    const assembly = String(rowVals[2] || '').trim();
    const single = String(rowVals[3] || '').trim();
    const qty = num_(rowVals[4]);
    const team = String(rowVals[7] || '').trim();
    const lines = [
      '✅ <b>Заявка готова</b>',
      id ? 'Заказ: <b>#' + tgEscape_(id) + '</b>' : '',
      assembly ? 'Узел: ' + tgEscape_(assembly) : (single ? 'Позиция: ' + tgEscape_(single) : ''),
      qty ? 'Количество: <b>' + tgEscape_(qty) + ' шт.</b>' : '',
      team ? 'Команда: ' + tgEscape_(team) : ''
    ].filter(Boolean).join('\n');
    try {
      tgNotifyInitiator_(job.initiator, lines, tables);
    } catch (err) {
      Logger.log('Telegram request notify error: ' + err);
    }
  });
}

function getFastSnapshot_(force) {
  if (!force) {
    const cached = readCachedState_();
    if (cached && Array.isArray(cached.requests)) return {state: cached, cached: true};
    const snap = loadDataSnapshot_(false);
    if (snap) {
      const currentVersion = readWmsVersion_();
      if (!currentVersion || Number(snap.version) === Number(currentVersion)) {
        writeCachedState_(snap);
        return {state: snap, cached: true};
      }
    }
  }
  const fresh = snapshotCore_(buildAndSaveSnapshot_());
  writeCachedState_(fresh);
  return {state: fresh, cached: false};
}

function getBomSnapshot_() {
  return getBomCached_(ss_(), false);
}

/* ============================ ЧТЕНИЕ ЛИСТОВ ============================ */

function readRequestsSheet_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    id: findCol_(h, ['#id', 'id']),
    date: findCol_(h, ['дата']),
    assembly: findCol_(h, ['комплектация по узлу']),
    single: findCol_(h, ['штучный заказ']),
    qty: findCol_(h, ['кол-во', 'количество']),
    revision: findCol_(h, ['ревизия']),
    availability: findCol_(h, ['в наличии']),
    team: findCol_(h, ['команда']),
    initiator: findCol_(h, ['инициатор']),
    status: findCol_(h, ['статус'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const id = str_(getCell_(r, c.id));
    const assembly = str_(getCell_(r, c.assembly));
    const single = str_(getCell_(r, c.single));
    if (!id && !assembly && !single) continue;
    out.push({
      row: i + 1,
      id: id,
      date: toDateStr_(getCell_(r, c.date)),
      assembly: assembly,
      singleItem: single,
      qty: num_(getCell_(r, c.qty)),
      revision: str_(getCell_(r, c.revision)),
      availability: str_(getCell_(r, c.availability)),
      team: str_(getCell_(r, c.team)),
      initiator: str_(getCell_(r, c.initiator)),
      status: str_(getCell_(r, c.status))
    });
  }
  return out;
}

function readPicking_(ss) {
  const sh = ss.getSheetByName(SH.PICKING);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    id: findCol_(h, ['#id', 'id']),
    date: findCol_(h, ['дата']),
    node: findCol_(h, ['комплектация по узлу']),
    part: findCol_(h, ['штучный заказ']),
    req: findCol_(h, ['требуется']),
    fact: findCol_(h, ['факт']),
    picked: findCol_(h, ['адрес изъятия']),
    revision: findCol_(h, ['ревизия']),
    plmId: findCol_(h, ['plm id', 'plm_id']),
    team: findCol_(h, ['команда']),
    initiator: findCol_(h, ['инициатор'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const id = str_(getCell_(r, c.id));
    const node = str_(getCell_(r, c.node));
    const part = str_(getCell_(r, c.part));
    if (!id && !node && !part) continue;
    out.push({
      row: i + 1,
      id: id,
      date: toDateStr_(getCell_(r, c.date)),
      node: node,
      part: part,
      req: num_(getCell_(r, c.req)),
      fact: num_(getCell_(r, c.fact)),
      picked: str_(getCell_(r, c.picked)),
      revision: str_(getCell_(r, c.revision)),
      plmId: str_(getCell_(r, c.plmId)),
      team: str_(getCell_(r, c.team)),
      initiator: str_(getCell_(r, c.initiator))
    });
  }
  return out;
}

function readPlacements_(ss) {
  const sh = ss.getSheetByName(SH.PLACEMENT);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    id: findCol_(h, ['#id', 'id']),
    date: findCol_(h, ['дата']),
    purchaseDesc: findCol_(h, ['описание закупки']),
    plmId: findCol_(h, ['plm id', 'plm_id']),
    name: findCol_(h, ['наименование']),
    required: findCol_(h, ['требуется']),
    fact: findCol_(h, ['факт']),
    address: findCol_(h, ['адрес размещения']),
    revision: findCol_(h, ['ревизия'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const obj = {
      row: i + 1,
      id: str_(getCell_(r, c.id)),
      date: toDateStr_(getCell_(r, c.date)),
      purchaseDesc: str_(getCell_(r, c.purchaseDesc)),
      plmId: str_(getCell_(r, c.plmId)),
      name: str_(getCell_(r, c.name)),
      required: num_(getCell_(r, c.required)),
      fact: num_(getCell_(r, c.fact)),
      address: str_(getCell_(r, c.address)),
      revision: str_(getCell_(r, c.revision))
    };
    if (!obj.id && !obj.purchaseDesc && !obj.plmId && !obj.name && !obj.required && !obj.fact && !obj.address) continue;
    out.push(obj);
  }
  return out;
}

function readReceipts_(ss) {
  const sh = ss.getSheetByName(SH.RECEIPT_PLAN);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    receiptId: findCol_(h, ['#id', 'id']),
    description: findCol_(h, ['описание']),
    qty: findCol_(h, ['количество, шт.', 'количество']),
    planDate: findCol_(h, ['дата поставки плановая']),
    factDate: findCol_(h, ['дата поставки факт o', 'дата поставки факт о', 'дата поставки факт']),
    status: findCol_(h, ['статус']),
    supplier: findCol_(h, ['поставщик']),
    team: findCol_(h, ['команда']),
    initiator: findCol_(h, ['инициатор'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const id = str_(getCell_(r, c.receiptId));
    const desc = str_(getCell_(r, c.description));
    if (!id && !desc) continue;
    out.push({
      row: i + 1,
      receiptId: id,
      description: desc,
      qty: num_(getCell_(r, c.qty)),
      planDate: toDateStr_(getCell_(r, c.planDate)),
      factDate: toDateStr_(getCell_(r, c.factDate)),
      status: str_(getCell_(r, c.status)),
      supplier: str_(getCell_(r, c.supplier)),
      team: str_(getCell_(r, c.team)),
      initiator: str_(getCell_(r, c.initiator))
    });
  }
  return out;
}

function readMoves_(ss) {
  const sh = ss.getSheetByName(SH.MOVE);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    from: findCol_(h, ['откуда']),
    code: findCol_(h, ['код материала']),
    name: findCol_(h, ['наименование']),
    qty: findCol_(h, ['количество']),
    to: findCol_(h, ['куда']),
    revision: findCol_(h, ['ревизия'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const obj = {
      row: i + 1,
      from: str_(getCell_(r, c.from)),
      code: str_(getCell_(r, c.code)),
      name: str_(getCell_(r, c.name)),
      qty: num_(getCell_(r, c.qty)),
      to: str_(getCell_(r, c.to)),
      revision: str_(getCell_(r, c.revision))
    };
    if (!obj.from && !obj.code && !obj.name && !obj.qty && !obj.to) continue;
    out.push(obj);
  }
  return out;
}

function readStock_(ss) {
  const sh = ss.getSheetByName(SH.STOCK);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    address: findCol_(h, ['адрес']),
    code: findCol_(h, ['код материала']),
    name: findCol_(h, ['наименование']),
    revision: findCol_(h, ['ревизия']),
    initial: findCol_(h, ['нач. остаток (склад)', 'нач. остаток (склад)']),
    income: findCol_(h, ['приход (размещение)']),
    expense: findCol_(h, ['расход (отбор)']),
    actual: findCol_(h, ['актуальный остаток']),
    status: findCol_(h, ['статус наличия'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const address = str_(getCell_(r, c.address));
    if (!address) continue;
    const status = str_(getCell_(r, c.status));
    const actual = num_(getCell_(r, c.actual));
    out.push({
      row: i + 1,
      address: address,
      code: str_(getCell_(r, c.code)),
      name: str_(getCell_(r, c.name)),
      revision: str_(getCell_(r, c.revision)),
      initial: num_(getCell_(r, c.initial)),
      income: num_(getCell_(r, c.income)),
      expense: num_(getCell_(r, c.expense)),
      actual: actual,
      statusRaw: status,
      hasQty: !/есть на складе/i.test(status)
    });
  }
  return out;
}

function readArchive_(ss) {
  const sh = ss.getSheetByName(SH.ARCHIVE);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const address = str_(r[0]);
    const code = str_(r[2]);
    const name = str_(r[4]);
    if (!address && !code && !name) continue;
    const qtyRaw = r[1];
    out.push({
      row: i + 1,
      address: address,
      qty: isBlank_(qtyRaw) ? null : num_(qtyRaw),
      code: code,
      revision: str_(r[3]),
      name: name
    });
  }
  return out;
}

function readRefData_(ss) {
  const sh = ss.getSheetByName(SH.REF);
  if (!sh) return {refAddresses: [], refTeams: [], refInitiators: [], initiatorTelegram: {}};
  const last = sh.getLastRow();
  if (last < 2) return {refAddresses: [], refTeams: [], refInitiators: [], initiatorTelegram: {}};
  const cgVals = sh.getRange(2, 3, last - 1, 5).getValues();
  const refAddresses = [];
  const seenAddr = {};
  const refTeams = [];
  const refInitiators = [];
  const seenTeam = {}, seenInit = {};
  const initiatorTelegram = {};
  for (let i = 0; i < cgVals.length; i++) {
    const r = cgVals[i];
    const team = str_(r[0]);
    const init = str_(r[1]);
    const tg = str_(r[2]);
    const address = str_(r[4]);
    if (address && !seenAddr[norm_(address)]) {
      seenAddr[norm_(address)] = true;
      refAddresses.push(address);
    }
    if (team && !seenTeam[norm_(team)]) {
      seenTeam[norm_(team)] = true;
      refTeams.push(team);
    }
    if (init && !seenInit[norm_(init)]) {
      seenInit[norm_(init)] = true;
      refInitiators.push(init);
    }
    if (init && tg && /^-?\d+$/.test(tg)) {
      const k = norm_(init);
      if (!initiatorTelegram[k]) initiatorTelegram[k] = [];
      if (initiatorTelegram[k].indexOf(tg) === -1) initiatorTelegram[k].push(tg);
    }
  }
  return {
    refAddresses: refAddresses,
    refTeams: refTeams,
    refInitiators: refInitiators,
    initiatorTelegram: initiatorTelegram
  };
}

function readBomFromRef_(ss) {
  const sh = (ss || ss_()).getSheetByName(SH.REF);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vaVals = sh.getRange(2, 22, last - 1, 6).getValues();
  const bom = [];
  for (let i = 0; i < vaVals.length; i++) {
    const r = vaVals[i];
    const id = str_(r[1]);
    if (!id) continue;
    bom.push({
      level: str_(r[0]),
      id: id,
      name: str_(r[2]),
      revision: str_(r[3]),
      qty: str_(r[4]),
      type: str_(r[5])
    });
  }
  return bom;
}

function getBomCached_(ss, force) {
  const book = ss || ss_();
  let mustRefresh = !!force;
  if (!mustRefresh) {
    try {
      if (PropertiesService.getScriptProperties().getProperty(BOM_DIRTY_PROP) === '1') mustRefresh = true;
    } catch (e) {}
  }
  if (!mustRefresh) {
    const cached = readCachedBom_();
    if (cached) return cached;
    const fromData = loadBomFromDataSheet_(book);
    if (fromData) {
      writeCachedBom_(fromData);
      return fromData;
    }
  }
  const bom = readBomFromRef_(book);
  writeCachedBom_(bom);
  saveBomToDataSheet_(bom);
  try { PropertiesService.getScriptProperties().deleteProperty(BOM_DIRTY_PROP); } catch (e) {}
  return bom;
}

/** Принудительно перечитать Справочник!V:AA и обновить кэш BOM. */
function rebuildBomCache() {
  const bom = getBomCached_(ss_(), true);
  Logger.log('BOM cache rebuilt: ' + bom.length);
}

function readTeamSheet_(ss) {
  const sh = ss.getSheetByName(SH.TEAM);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    date: findCol_(h, ['дата']),
    id: findCol_(h, ['#id', 'id']),
    description: findCol_(h, ['описание закупки']),
    qty: findCol_(h, ['кол-во', 'количество']),
    team: findCol_(h, ['команда']),
    initiator: findCol_(h, ['инициатор']),
    comment: findCol_(h, ['комментарий'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const obj = {
      row: i + 1,
      date: toDateStr_(getCell_(r, c.date)),
      id: str_(getCell_(r, c.id)),
      description: str_(getCell_(r, c.description)),
      qty: num_(getCell_(r, c.qty)),
      team: str_(getCell_(r, c.team)),
      initiator: str_(getCell_(r, c.initiator)),
      comment: str_(getCell_(r, c.comment))
    };
    if (!obj.id && !obj.description && !obj.qty) continue;
    out.push(obj);
  }
  return out;
}

function ensureAssetsSheet_() {
  const ss = ss_();
  const existed = !!ss.getSheetByName(SH.ASSETS);
  const sh = ensureSheet_(ss, SH.ASSETS, ASSET_HEADERS);
  if (!existed) sh.hideSheet();
  return sh;
}

function readAssetsSheet_(ss) {
  const sh = ss.getSheetByName(SH.ASSETS);
  if (!sh) return [];
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return [];
  const h = vals[0].map(norm_);
  const c = {
    date: findCol_(h, ['дата']),
    user: findCol_(h, ['пользователь']),
    id: findCol_(h, ['#id', 'id']),
    plmId: findCol_(h, ['plm id', 'plm_id']),
    name: findCol_(h, ['наименование']),
    desc: findCol_(h, ['описание']),
    qty: findCol_(h, ['кол-во', 'количество']),
    source: findCol_(h, ['источник']),
    team: findCol_(h, ['команда']),
    address: findCol_(h, ['адрес']),
    comment: findCol_(h, ['комментарий'])
  };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const obj = {
      row: i + 1,
      date: toDateStr_(getCell_(r, c.date)),
      user: str_(getCell_(r, c.user)),
      id: str_(getCell_(r, c.id)),
      plmId: str_(getCell_(r, c.plmId)),
      name: str_(getCell_(r, c.name)),
      desc: str_(getCell_(r, c.desc)),
      qty: num_(getCell_(r, c.qty)),
      source: str_(getCell_(r, c.source)),
      team: str_(getCell_(r, c.team)),
      address: str_(getCell_(r, c.address)),
      comment: str_(getCell_(r, c.comment))
    };
    if (!obj.plmId && !obj.name && !obj.desc) continue;
    out.push(obj);
  }
  return out;
}

function readJournalRaw_(ss, maxRows) {
  const sh = sheet_(SH.JOURNAL);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < 1) return [];
  const headerVals = sh.getRange(1, 1, 1, 9).getValues()[0] || [];
  const h = headerVals.map(norm_);
  let c = {
    at: findCol_(h, ['дата/время', 'дата / время']),
    user: findCol_(h, ['пользователь']),
    batchId: findCol_(h, ['id синхронизации']),
    type: findCol_(h, ['тип операции']),
    target: findCol_(h, ['лист/строка', 'лист / строка']),
    before: findCol_(h, ['до (json)']),
    after: findCol_(h, ['после (json)']),
    status: findCol_(h, ['статус']),
    comment: findCol_(h, ['комментарий'])
  };
  // Если заголовок отсутствует или переименован — читаем по фиксированному порядку колонок
  let startRow = 1;
  const headerLooksValid = c.batchId >= 0 && c.type >= 0 && c.at >= 0;
  if (!headerLooksValid) {
    const firstIsHeader = h.indexOf('тип операции') !== -1 || h.indexOf('id синхронизации') !== -1 ||
      h.indexOf('пользователь') !== -1 || h.indexOf('дата/время') !== -1;
    startRow = firstIsHeader ? 2 : 1;
    c = {at: 0, user: 1, batchId: 2, type: 3, target: 4, before: 5, after: 6, status: 7, comment: 8};
  } else {
    startRow = 2;
  }
  let from = startRow;
  if (maxRows && lastRow - startRow + 1 > maxRows) from = lastRow - maxRows + 1;
  if (from > lastRow) return [];
  const vals = sh.getRange(from, 1, lastRow - from + 1, 9).getValues();
  const out = [];
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const batchId = str_(getCell_(r, c.batchId));
    const type = str_(getCell_(r, c.type));
    if (!batchId && !type) continue;
    out.push({
      row: from + i,
      at: toDateTimeStr_(getCell_(r, c.at)),
      user: str_(getCell_(r, c.user)),
      batchId: batchId,
      type: type,
      target: str_(getCell_(r, c.target)),
      beforeRaw: String(getCell_(r, c.before) == null ? '' : getCell_(r, c.before)),
      afterRaw: String(getCell_(r, c.after) == null ? '' : getCell_(r, c.after)),
      status: str_(getCell_(r, c.status)),
      comment: str_(getCell_(r, c.comment))
    });
  }
  return out;
}

function journalForClient_(rawEntries) {
  return rawEntries.map(function(e) {
    return {
      row: e.row,
      at: e.at,
      user: e.user,
      batchId: e.batchId,
      type: e.type,
      target: e.target,
      before: parseJsonSafe_(e.beforeRaw),
      after: parseJsonSafe_(e.afterRaw),
      status: e.status,
      comment: e.comment
    };
  });
}

function parseJsonSafe_(s) {
  if (!s) return null;
  try { return JSON.parse(s); } catch (e) { return s; }
}

function readAllTables_(options) {
  const opts = options || {};
  const ss = ss_();
  const ref = readRefData_(ss);
  return {
    requests: readRequestsSheet_(ss, SH.REQ),
    shipmentPlan: readRequestsSheet_(ss, SH.SHIPMENT_PLAN),
    picking: readPicking_(ss),
    placements: readPlacements_(ss),
    receipts: readReceipts_(ss),
    moves: readMoves_(ss),
    stock: opts.includeStock ? readStock_(ss) : [],
    archive: readArchive_(ss),
    bom: opts.includeBom ? getBomCached_(ss, false) : [],
    refAddresses: ref.refAddresses,
    refTeams: ref.refTeams || [],
    refInitiators: ref.refInitiators || [],
    initiatorTelegram: ref.initiatorTelegram || {},
    crossdock: readTeamSheet_(ss),
    assets: readAssetsSheet_(ss)
  };
}

function buildClientState_(tables, wms) {
  return {
    version: wms.version,
    updatedAt: wms.updatedAt,
    tempAddresses: wms.tempAddresses,
    crossdockMigrated: wms.crossdockMigrated,
    requests: tables.requests,
    shipmentPlan: tables.shipmentPlan,
    picking: tables.picking,
    placements: tables.placements,
    receipts: tables.receipts,
    moves: tables.moves,
    archive: tables.archive,
    bom: tables.bom,
    refAddresses: tables.refAddresses,
    teams: tables.refTeams || [],
    initiators: tables.refInitiators || [],
    crossdock: tables.crossdock,
    assets: tables.assets || [],
    generatedAt: nowIso_()
  };
}

/* ============================ BOM ============================ */

function resolveBomNodeIndex_(bom, rawNode) {
  const raw = String(rawNode || '').trim();
  if (!raw || !bom || !bom.length) return -1;
  const full = raw.toLowerCase();
  const stripped = raw.replace(/-[^-]*$/, '').trim().toLowerCase();
  let i;
  for (i = 0; i < bom.length; i++) {
    if (String(bom[i].id || '').trim().toLowerCase() === full) return i;
  }
  for (i = 0; i < bom.length; i++) {
    if (String(bom[i].id || '').trim().toLowerCase() === stripped) return i;
  }
  // «ID-наименование»: ID BOM-позиции является префиксом введённой строки
  for (i = 0; i < bom.length; i++) {
    const id = String(bom[i].id || '').trim().toLowerCase();
    if (id && full.indexOf(id) === 0 && (full.length === id.length || /[- ]/.test(full.charAt(id.length)))) return i;
  }
  return -1;
}

function expandBomServer_(bom, rawNode, qty) {
  const raw = String(rawNode || '').trim();
  if (!raw) return [];
  const factor = (qty === '' || qty == null || isNaN(Number(qty))) ? 1 : Number(qty);
  var startIdx = resolveBomNodeIndex_(bom, raw);
  if (startIdx === -1) return [];
  if (String(bom[startIdx].type || '').trim().toLowerCase() !== 'сборочная единица') return [];
  const rootLvl = num_(bom[startIdx].level);
  const ids = [];
  const qtys = [];
  for (let i = startIdx + 1; i < bom.length; i++) {
    const lvlRaw = String(bom[i].level == null ? '' : bom[i].level).trim();
    if (lvlRaw !== '' && num_(lvlRaw) <= rootLvl) break;
    const id = String(bom[i].id || '').trim();
    if (!id) continue;
    const type = String(bom[i].type || '').trim().toLowerCase();
    if (type !== 'сборочная единица' || id.toUpperCase().indexOf('SAREF') !== -1) {
      ids.push(id);
      qtys.push(bom[i].qty);
    }
  }
  const groups = {};
  const order = [];
  for (let i = 0; i < ids.length; i++) {
    const key = ids[i].toLowerCase();
    if (!groups[key]) {
      groups[key] = {part: ids[i], qty: 0, hasNum: false};
      order.push(key);
    }
    const qRaw = String(qtys[i] == null ? '' : qtys[i]).trim();
    if (qRaw !== '' && isFinite(Number(qRaw.replace(',', '.')))) {
      groups[key].qty += Number(qRaw.replace(',', '.')) * factor;
      groups[key].hasNum = true;
    }
  }
  order.sort();
  return order.map(function(k) {
    return {part: groups[k].part, qty: groups[k].hasNum ? groups[k].qty : ''};
  });
}

/* ============================ ЖУРНАЛ ============================ */

function ensureJournalSheet_(ss) {
  return ensureSheet_(ss, SH.JOURNAL, JOURNAL_HEADERS);
}

// Колонки PLM ID / Команда / Инициатор в «Отбор» (создаются при необходимости справа от G)
function ensurePickingExtraColumns_(sh) {
  const wanted = [['plmId', 'PLM ID'], ['team', 'Команда'], ['initiator', 'Инициатор']];
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0] || [];
  const out = {};
  wanted.forEach(function(w) {
    const idx = header.map(norm_).indexOf(norm_(w[1]));
    out[w[0]] = idx >= 0 ? idx + 1 : -1;
  });
  let col = Math.max(lastCol, 7);
  wanted.forEach(function(w) {
    if (out[w[0]] > 0) return;
    col++;
    sh.getRange(1, col).setValue(w[1]).setFontWeight('bold');
    out[w[0]] = col;
  });
  return out;
}

function ensureTeamSheet_(ss) {
  return ensureSheet_(ss, SH.TEAM, TEAM_HEADERS);
}

function journalEntry_(user, batchId, type, target, before, after, status, comment) {
  return [
    new Date(),
    user,
    batchId,
    type,
    target,
    before == null ? '' : (typeof before === 'string' ? before : JSON.stringify(before)),
    after == null ? '' : (typeof after === 'string' ? after : JSON.stringify(after)),
    status || 'applied',
    comment || ''
  ];
}

function journalDetailsFromOp_(op, before, after) {
  op = op || {};
  const type = String(op.type || '');
  const text = function(v) { return String(v == null ? '' : v).trim(); };
  const qtyText = function(v) {
    const n = num_(v);
    const s = Math.abs(n - Math.round(n)) < 1e-9
      ? String(Math.round(n))
      : String(Math.round(n * 1000) / 1000).replace('.', ',');
    return s + ' шт.';
  };
  const joinUnique = function(list) {
    const out = [];
    (list || []).forEach(function(x) {
      const s = text(x);
      if (s && out.indexOf(s) === -1) out.push(s);
    });
    return out.join(', ');
  };
  const nameOf = function(x) {
    return x ? text(x.name || x.plmId || x.code || x.purchaseDesc) : '';
  };

  let action = '', position = '', qty = '', address = '';

  if (type === 'picking_update') {
    action = 'Отбор';
    const part = text(op.part) || text(after && after.part) || text(before && before.part);
    position = part || ('строка ' + op.row);
    const delta = num_(after && after.fact) - num_(before && before.fact);
    qty = (delta > 0 ? '+' : '') + qtyText(delta);
    address = text(op.picked || (after && after.picked));
  } else if (type === 'picking_header_complete') {
    action = 'Отгрузка сборки';
    const part = text(op.part) || text(after && after.part) || text(before && before.part);
    position = part || ('строка ' + op.row);
    qty = qtyText(op.req);
    address = text((before && before.picked) || op.picked);
  } else if (type === 'picking_add_block') {
    const order = op.order || {};
    action = op.kind === 'assembly' ? 'Создание отбора (узел)' : 'Создание отбора';
    const item = text(order.node || order.part || order.singleItem);
    const orderId = text(order.id);
    position = item ? (item + (orderId ? ' · заказ #' + orderId : '')) : ('заказ #' + orderId);
    qty = qtyText(order.qty);
  } else if (type === 'picking_manual_add') {
    const lines = Array.isArray(op.lines) ? op.lines : [];
    action = 'Ручной отбор';
    position = joinUnique(lines.map(function(l) { return text(l.name || l.plmId); })) || ('строк: ' + lines.length);
    qty = qtyText(lines.reduce(function(s, l) {
      return s + num_(l.fact !== undefined ? l.fact : l.qty);
    }, 0));
    address = joinUnique(lines.map(function(l) { return l.address; }));
  } else if (type === 'placement_add') {
    const lines = Array.isArray(op.lines) ? op.lines : [];
    action = 'Размещение';
    position = joinUnique(lines.map(nameOf)) || ('строк: ' + lines.length);
    qty = qtyText(lines.reduce(function(s, l) { return s + num_(l.fact); }, 0));
    address = joinUnique(lines.map(function(l) { return l.address; }));
  } else if (type === 'placement_update') {
    const f = op.fields || {};
    const bf = (op.before && op.before.fields) || {};
    action = 'Изменение размещения';
    position = text(f.name || f.plmId || bf.name || bf.plmId) || ('строка ' + op.row);
    qty = qtyText(f.fact !== undefined ? f.fact : bf.fact);
    address = text(f.address !== undefined ? f.address : bf.address);
  } else if (type === 'receipt_crossdock' || type === 'receipt_crossdock_update') {
    action = type === 'receipt_crossdock_update' && after && after.deleted ? 'Удаление из команды' : 'Кросс-докинг';
    const desc = text(op.description) || text(after && after.description) || text(after && after.values && after.values[2]);
    position = desc || ('#' + text(op.receiptId || (after && after.id)));
    qty = qtyText(type === 'receipt_crossdock_update' && after && after.deleted ? (before && before.qty) : op.qty);
  } else if (type === 'move_add') {
    action = 'Перемещение';
    position = text(op.name || op.code);
    qty = qtyText(op.qty);
    address = text(op.from) + ' → ' + text(op.to);
  } else if (type === 'archive_rows_address') {
    const rows = Array.isArray(op.rows) ? op.rows : [];
    const names = Array.isArray(after && after.names) ? after.names : [];
    action = 'Перенос адреса в архиве';
    position = joinUnique(names) || (rows.length === 1 ? ('строка ' + rows[0]) : (rows.length + ' строк(и)'));
    address = text(op.from) + ' → ' + text(op.to);
  } else if (type === 'asset_anchor_add') {
    action = 'Основное средство';
    position = text(op.name || op.plmId || op.desc);
    qty = qtyText(op.qty);
    address = text(op.address);
  } else {
    action = type;
  }

  return {action: action, position: position, qty: qty, address: address};
}

function appendJournalRows_(ss, entriesRows) {
  if (!entriesRows.length) return;
  const sh = ensureJournalSheet_(ss);
  const start = Math.max(2, sh.getLastRow() + 1);
  sh.getRange(start, 1, entriesRows.length, JOURNAL_HEADERS.length).setValues(entriesRows);
}

function batchVersion_(batchId) {
  const m = /^v(\d+)-/.exec(String(batchId || ''));
  return m ? Number(m[1]) : 0;
}

function journalSinceVersion_(journal, baseVersion) {
  return journal.filter(function(j) {
    return batchVersion_(j.batchId) > Number(baseVersion || 0);
  });
}

/* ============================ ОПЕРАЦИИ: ВАЛИДАЦИЯ ============================ */

function processedForReceipt_(placements, crossdock, receiptId) {
  const id = String(receiptId || '').trim();
  if (!id) return 0;
  let sum = 0;
  for (let i = 0; i < placements.length; i++) {
    if (String(placements[i].id || '').trim() === id) sum += num_(placements[i].fact);
  }
  for (let i = 0; i < crossdock.length; i++) {
    if (String(crossdock[i].id || '').trim() === id) sum += num_(crossdock[i].qty);
  }
  return sum;
}

function buildAvail_ (stock) {
  const byAddr = new Map();
  (stock || []).forEach(function(s) {
    const a = norm_(s.address);
    if (!a) return;
    let entries = byAddr.get(a);
    if (!entries) { entries = []; byAddr.set(a, entries); }
    entries.push({
      code: norm_(s.code),
      name: norm_(s.name),
      actual: num_(s.actual),
      hasQty: s.hasQty !== false
    });
  });
  return {byAddr: byAddr};
}

function availForItem_(avail, address, code, name) {
  const a = norm_(address);
  const c = norm_(code);
  const n = norm_(name);
  const list = (avail && avail.byAddr && avail.byAddr.get(a)) || [];
  const entries = [];
  for (let i = 0; i < list.length; i++) {
    const e = list[i];
    if (c) {
      if (e.code === c || (e.name && e.name === c)) entries.push(e);
    } else if (n && e.name === n) {
      entries.push(e);
    }
  }
  if (!entries.length) return {unlimited: false, qty: 0, entries: []};
  let unlimited = false;
  let qty = 0;
  for (let i = 0; i < entries.length; i++) {
    if (!entries[i].hasQty) unlimited = true;
    else qty += Math.max(0, entries[i].actual);
  }
  return {unlimited: unlimited, qty: qty, entries: entries};
}

function consumeAvail_(avail, address, code, name, qty) {
  const found = availForItem_(avail, address, code, name);
  if (found.unlimited) return true;
  if (found.qty + 1e-9 < qty) return false;
  let left = qty;
  for (let i = 0; i < found.entries.length && left > 0; i++) {
    const e = found.entries[i];
    if (!e.hasQty) continue;
    const take = Math.min(Math.max(0, e.actual), left);
    e.actual -= take;
    left -= take;
  }
  return true;
}

function nextFreeRowFrom_(rows) {
  let max = 1;
  for (let i = 0; i < rows.length; i++) {
    if (Number(rows[i].row) > max) max = Number(rows[i].row);
  }
  return max + 1;
}

function validateOps_(tables, ops) {
  const errors = [];
  if (!Array.isArray(ops)) return ['ops не является массивом'];
  const sim = {
    picking: tables.picking.map(function(x) { return Object.assign({}, x); }),
    placements: tables.placements.map(function(x) { return Object.assign({}, x); }),
    receipts: tables.receipts.map(function(x) { return Object.assign({}, x); }),
    crossdock: tables.crossdock.map(function(x) { return Object.assign({}, x); }),
    moves: tables.moves.map(function(x) { return Object.assign({}, x); }),
    archive: tables.archive.map(function(x) { return Object.assign({}, x); }),
    avail: null
  };
  function simAvail() {
    if (!sim.avail) sim.avail = buildAvail_(tables.stock || []);
    return sim.avail;
  }

  for (let oi = 0; oi < ops.length; oi++) {
    const op = ops[oi] || {};
    const label = 'Операция ' + (oi + 1) + (op.type ? ' (' + op.type + ')' : '');
    try {
      if (op.type === 'placement_add') {
        const lines = Array.isArray(op.lines) ? op.lines : [];
        if (!lines.length) { errors.push(label + ': нет строк размещения'); continue; }
        const receiptId = String(op.receiptId || '').trim();
        let receipt = null;
        let processed = 0;
        if (receiptId) {
          receipt = sim.receipts.filter(function(r) { return String(r.receiptId).trim() === receiptId; })[0];
          if (!receipt) { errors.push(label + ': поступление #' + receiptId + ' не найдено'); continue; }
          processed = processedForReceipt_(sim.placements, sim.crossdock, receiptId);
        }
        let addSum = 0;
        const start = nextFreeRowFrom_(sim.placements);
        for (let li = 0; li < lines.length; li++) {
          const l = lines[li] || {};
          const required = num_(l.required);
          const fact = num_(l.fact);
          const addr = String(l.address || '').trim();
          const nm = String(l.name || '').trim();
          const plm = String(l.plmId || '').trim();
          if (!nm && !plm) { errors.push(label + ', строка ' + (li + 1) + ': нужен PLM ID или наименование'); }
          if (!addr) { errors.push(label + ', строка ' + (li + 1) + ': нужен адрес размещения'); }
          if (fact <= 0) { errors.push(label + ', строка ' + (li + 1) + ': факт должен быть больше 0'); }
          addSum += fact;
          sim.placements.push({
            row: start + li,
            id: receiptId || String(l.id || '').trim(),
            date: toDateStr_(l.date || todayStr_()),
            purchaseDesc: String(l.purchaseDesc || '').trim(),
            plmId: plm,
            name: nm,
            required: required,
            fact: fact,
            address: addr,
            revision: String(l.revision !== undefined ? l.revision : (op.revision || '')).trim()
          });
        }
        if (receipt && processed + addSum > num_(receipt.qty) + 1e-9) {
          errors.push(label + ': сумма факта (' + (processed + addSum) + ') превышает количество поступления (' + num_(receipt.qty) + ')');
        }
      } else if (op.type === 'placement_update') {
        const p = sim.placements.filter(function(x) { return Number(x.row) === Number(op.row); })[0];
        if (!p) { errors.push(label + ': строка ' + op.row + ' не найдена в «Размещение»'); continue; }
        const f = op.fields || {};
        if (f.plmId !== undefined) p.plmId = String(f.plmId || '').trim();
        if (f.name !== undefined) p.name = String(f.name || '').trim();
        if (f.required !== undefined) p.required = num_(f.required);
        if (f.fact !== undefined) p.fact = num_(f.fact);
        if (f.address !== undefined) p.address = String(f.address || '').trim();
        if (f.revision !== undefined) p.revision = String(f.revision || '').trim();
        if (!p.name && !p.plmId) errors.push(label + ': нужен PLM ID или наименование');
        if (!p.address) errors.push(label + ': нужен адрес размещения');
        if (num_(f.fact) < 0 || num_(f.required) < 0) errors.push(label + ': отрицательное количество');
      } else if (op.type === 'receipt_crossdock') {
        const receiptId = String(op.receiptId || '').trim();
        const r = sim.receipts.filter(function(x) { return String(x.receiptId).trim() === receiptId; })[0];
        if (!r) { errors.push(label + ': поступление #' + receiptId + ' не найдено'); continue; }
        const qty = num_(op.qty);
        if (qty <= 0) { errors.push(label + ': количество должно быть больше 0'); continue; }
        sim.crossdock.push({
          row: nextFreeRowFrom_(sim.crossdock),
          date: toDateStr_(op.date || todayStr_()),
          id: receiptId,
          description: r.description,
          qty: qty,
          team: r.team,
          initiator: r.initiator,
          comment: String(op.comment || '').trim()
        });
      } else if (op.type === 'receipt_crossdock_update') {
        const rowNo = Number(op.row);
        const idx = sim.crossdock.findIndex(function(x) { return Number(x.row) === rowNo; });
        if (idx === -1) { errors.push(label + ': строка «В команду» не найдена'); continue; }
        const c = sim.crossdock[idx];
        if (op.receiptId && str_(c.id) !== str_(op.receiptId)) {
          errors.push(label + ': строка «В команду» не соответствует поступлению');
          continue;
        }
        const qty = num_(op.qty);
        if (qty < 0) { errors.push(label + ': количество не может быть отрицательным'); continue; }
        if (qty === 0) {
          sim.crossdock.splice(idx, 1);
          for (let ci = 0; ci < sim.crossdock.length; ci++) {
            if (Number(sim.crossdock[ci].row) > rowNo) sim.crossdock[ci].row = Number(sim.crossdock[ci].row) - 1;
          }
        } else {
          c.qty = qty;
        }
      } else if (op.type === 'move_add') {
        const from = String(op.from || '').trim();
        const to = String(op.to || '').trim();
        const qty = num_(op.qty);
        const code = String(op.code || '').trim();
        const name = String(op.name || '').trim();
        if (!from || !to) { errors.push(label + ': нужны «Откуда» и «Куда»'); continue; }
        if (from === to) { errors.push(label + ': «Откуда» и «Куда» совпадают'); continue; }
        if (!code && !name) { errors.push(label + ': нужен код материала или наименование'); continue; }
        if (qty <= 0) { errors.push(label + ': количество должно быть больше 0'); continue; }
        if (!consumeAvail_(simAvail(), from, code, name, qty)) {
          const found = availForItem_(simAvail(), from, code, name);
          errors.push(label + ': на адресе ' + from + ' недостаточно остатка (доступно ' + found.qty + ')');
          continue;
        }
        sim.moves.push({row: nextFreeRowFrom_(sim.moves), from: from, code: code, name: name, qty: qty, to: to});
      } else if (op.type === 'picking_update' || op.type === 'picking_header_complete') {
        const p = sim.picking.filter(function(x) { return Number(x.row) === Number(op.row); })[0];
        if (!p) { errors.push(label + ': строка ' + op.row + ' не найдена в «Отбор»'); continue; }
        if (op.part && String(op.part).trim() !== '' && norm_(p.part) !== norm_(op.part)) {
          errors.push(label + ': строка ' + op.row + ' не соответствует позиции');
        }
        if (op.type === 'picking_header_complete') {
          p.fact = p.req;
        } else {
          const newFact = num_(op.fact);
          if (newFact < p.fact - 1e-9) { errors.push(label + ': факт не может уменьшаться'); continue; }
          if (newFact > p.req + 1e-9) { errors.push(label + ': факт (' + newFact + ') больше требуемого (' + p.req + ')'); continue; }
          p.fact = newFact;
          p.picked = String(op.picked || '').trim();
        }
      } else if (op.type === 'picking_add_block') {
        const order = op.order || {};
        const kind = op.kind === 'single' ? 'single' : 'assembly';
        const manual = !!op.manual;
        const id = String(order.id || '').trim() || (manual ? 'РУЧНОЙ' : '');
        if (!id) { errors.push(label + ': не указан #ID заказа'); continue; }
        if (!(num_(order.qty) > 0)) { errors.push(label + ': количество должно быть больше 0'); continue; }
        if (kind === 'assembly') {
          const node = String(order.node || '').trim();
          if (!node) { errors.push(label + ': не указан узел'); continue; }
          if (!manual) {
            const exists = sim.picking.some(function(x) {
              return str_(x.id) === id && norm_(x.node) === norm_(node);
            });
            if (exists) { errors.push(label + ': блок заказа #' + id + ' уже есть в «Отбор»'); continue; }
          }
          const items = expandBomServer_(tables.bom, node, num_(order.qty));
          if (!items.length) { errors.push(label + ': спецификация узла не найдена или пуста'); continue; }
          const start = nextFreeRowFrom_(sim.picking);
          sim.picking.push({row: start, id: id, date: toDateStr_(order.date || todayStr_()), node: node, part: '', req: num_(order.qty), fact: 0, picked: '', freeStock: 0, addrList: '', done: ''});
          for (let ii = 0; ii < items.length; ii++) {
            sim.picking.push({row: start + ii + 1, id: '', date: '', node: '', part: items[ii].part, req: num_(items[ii].qty), fact: 0, picked: '', freeStock: 0, addrList: '', done: ''});
          }
        } else {
          const part = String(order.part || order.singleItem || '').trim();
          if (!part) { errors.push(label + ': не указана штучная позиция'); continue; }
          if (!manual) {
            const exists = sim.picking.some(function(x) {
              return str_(x.id) === id && norm_(x.part) === norm_(part) && !str_(x.node);
            });
            if (exists) { errors.push(label + ': позиция заказа #' + id + ' уже есть в «Отбор»'); continue; }
          }
          const start = nextFreeRowFrom_(sim.picking);
          sim.picking.push({row: start, id: id, date: toDateStr_(order.date || todayStr_()), node: '', part: part, req: num_(order.qty), fact: 0, picked: '', freeStock: 0, addrList: '', done: ''});
        }
      } else if (op.type === 'picking_manual_add') {
        const lines = Array.isArray(op.lines) ? op.lines : [];
        if (!lines.length) { errors.push(label + ': нет строк отбора'); continue; }
        const startManual = nextFreeRowFrom_(sim.picking);
        for (let li = 0; li < lines.length; li++) {
          const l = lines[li] || {};
          const plm = String(l.plmId || '').trim();
          const nm = String(l.name || '').trim();
          const addr = String(l.address || '').trim();
          const qty = num_(l.fact !== undefined ? l.fact : l.qty);
          if (!plm && !nm) { errors.push(label + ', строка ' + (li + 1) + ': нужен PLM ID или наименование'); continue; }
          if (!addr) { errors.push(label + ', строка ' + (li + 1) + ': нужен адрес отбора'); continue; }
          if (qty <= 0) { errors.push(label + ', строка ' + (li + 1) + ': факт должен быть больше 0'); continue; }
          sim.picking.push({
            row: startManual + li, id: 'РУЧНОЙ', date: toDateStr_(l.date || op.date || todayStr_()),
            node: '', part: nm || plm, req: 0, fact: qty, picked: addr, freeStock: 0, addrList: '', done: '',
            revision: String(l.revision !== undefined ? l.revision : (op.revision || '')).trim(),
            plmId: plm, team: String(l.team || '').trim(), initiator: String(l.initiator || '').trim()
          });
        }
      } else if (op.type === 'archive_rows_address') {
        const rows = Array.isArray(op.rows) ? op.rows : [];
        if (!rows.length) { errors.push(label + ': не указаны строки архива'); continue; }
        for (let ri = 0; ri < rows.length; ri++) {
          const a = sim.archive.filter(function(x) { return Number(x.row) === Number(rows[ri]); })[0];
          if (!a) { errors.push(label + ': строка ' + rows[ri] + ' не найдена в архиве'); break; }
          if (norm_(a.address) !== norm_(op.from)) { errors.push(label + ': строка ' + rows[ri] + ' не относится к адресу ' + op.from); break; }
          a.address = String(op.to || '').trim();
        }
      } else if (op.type === 'asset_anchor_add') {
        const qty = num_(op.qty);
        if (!String(op.plmId || '').trim() && !String(op.name || '').trim() && !String(op.desc || '').trim()) {
          errors.push(label + ': нужен PLM ID, наименование или описание');
        }
        if (qty <= 0) errors.push(label + ': количество должно быть больше 0');
      } else {
        errors.push(label + ': неизвестный тип операции');
      }
    } catch (e) {
      errors.push(label + ': ' + (e && e.message ? e.message : e));
    }
  }
  return errors;
}

/* ============================ ОПЕРАЦИИ: ПРИМЕНЕНИЕ ============================ */

function applyOps_(ss, ops, tables, user, batchId, journalRowsOut) {
  const journalRows = [];
  let appliedCount = 0;
  const lastRows = {};
  function nextStart(key, sh, cols, count) {
    if (lastRows[key] == null) lastRows[key] = getRealLastRow_(sh, cols);
    const start = lastRows[key] + 1;
    lastRows[key] += count;
    return start;
  }
  function tableRow_(list, rowNo) {
    for (let i = 0; i < (list || []).length; i++) {
      if (Number(list[i].row) === Number(rowNo)) return list[i];
    }
    return null;
  }
  for (let oi = 0; oi < ops.length; oi++) {
    const op = ops[oi] || {};
    let before = {};
    let after = {};
    let target = '';
    let comment = op.comment || '';
    if (op.type === 'placement_add') {
      const sh = sheet_(SH.PLACEMENT);
      if (!sh) throw new Error('Лист «Размещение» не найден');
      const receiptId = String(op.receiptId || '').trim();
      const lines = Array.isArray(op.lines) ? op.lines : [];
      const start = nextStart('placement', sh, 9, lines.length);
      const rows = lines.map(function(l) {
        return [
          String(l.id || receiptId || '').trim(),
          dateStrToDate_(l.date || todayStr_()),
          String(l.purchaseDesc || '').trim(),
          String(l.plmId || '').trim(),
          String(l.name || '').trim(),
          num_(l.required),
          num_(l.fact),
          String(l.address || '').trim(),
          String(l.revision !== undefined ? l.revision : (op.revision || '')).trim()
        ];
      });
      sh.getRange(start, 1, rows.length, 9).setValues(rows);
      for (let ri = 0; ri < rows.length; ri++) {
        const rv = rows[ri];
        tables.placements.push({
          row: start + ri, id: str_(rv[0]), date: toDateStr_(rv[1]),
          purchaseDesc: str_(rv[2]), plmId: str_(rv[3]), name: str_(rv[4]),
          required: num_(rv[5]), fact: num_(rv[6]), address: str_(rv[7]), revision: str_(rv[8])
        });
      }
      target = 'Размещение!' + start + (rows.length > 1 ? '–' + (start + rows.length - 1) : '');
      after = {sheet: SH.PLACEMENT, startRow: start, count: rows.length};
      if (!comment) comment = 'Добавлено строк размещения: ' + rows.length + (receiptId ? ' (поступление #' + receiptId + ')' : ' (вручную)');
    } else if (op.type === 'placement_update') {
      const sh = sheet_(SH.PLACEMENT);
      if (!sh) throw new Error('Лист «Размещение» не найден');
      const f = op.fields || {};
      const bf = op.before || {};
      const rowNo = Number(op.row);
      let curRev = f.revision !== undefined ? String(f.revision || '').trim()
        : (bf.revision !== undefined ? String(bf.revision || '').trim() : '');
      if (f.revision === undefined && bf.revision === undefined) {
        try { curRev = String(sh.getRange(rowNo, 9).getValue() || '').trim(); } catch (eNote) { curRev = ''; }
      }
      const rowVals = [
        String(f.plmId !== undefined ? f.plmId : bf.plmId || '').trim(),
        String(f.name !== undefined ? f.name : bf.name || '').trim(),
        num_(f.required !== undefined ? f.required : bf.required),
        num_(f.fact !== undefined ? f.fact : bf.fact),
        String(f.address !== undefined ? f.address : bf.address || '').trim(),
        curRev
      ];
      sh.getRange(rowNo, 4, 1, 6).setValues([rowVals]);
      const plcRow = tableRow_(tables.placements, rowNo);
      if (plcRow) {
        plcRow.plmId = rowVals[0];
        plcRow.name = rowVals[1];
        plcRow.required = rowVals[2];
        plcRow.fact = rowVals[3];
        plcRow.address = rowVals[4];
        plcRow.revision = rowVals[5];
      }
      target = 'Размещение!' + op.row;
      before.sheet = SH.PLACEMENT;
      before.row = rowNo;
      before.fields = {
        plmId: String(bf.plmId || '').trim(),
        name: String(bf.name || '').trim(),
        required: num_(bf.required),
        fact: num_(bf.fact),
        address: String(bf.address || '').trim(),
        revision: String(bf.revision !== undefined ? bf.revision : curRev).trim()
      };
      after = {sheet: SH.PLACEMENT, row: rowNo, fields: {
        plmId: rowVals[0], name: rowVals[1], required: rowVals[2], fact: rowVals[3], address: rowVals[4], revision: rowVals[5]
      }};
      if (!comment) comment = 'Изменена строка размещения ' + op.row;
    } else if (op.type === 'receipt_crossdock') {
      const sh = ensureTeamSheet_(ss);
      const receiptId = String(op.receiptId || '').trim();
      const r = tables.receipts.filter(function(x) { return String(x.receiptId).trim() === receiptId; })[0];
      if (!r) throw new Error('Поступление #' + receiptId + ' не найдено');
      const start = nextStart('team', sh, 7, 1);
      const dateStr = toDateStr_(op.date || todayStr_());
      sh.getRange(start, 1, 1, 7).setValues([[
        dateStrToDate_(dateStr), r.receiptId, r.description, num_(op.qty), r.team, r.initiator, String(op.comment || '').trim()
      ]]);
      tables.crossdock.push({
        row: start, date: dateStr, id: r.receiptId, description: r.description,
        qty: num_(op.qty), team: r.team, initiator: r.initiator, comment: String(op.comment || '').trim()
      });
      target = 'В команду!' + start;
      after = {sheet: SH.TEAM, row: start, values: [dateStr, r.receiptId, r.description, num_(op.qty), r.team, r.initiator, String(op.comment || '').trim()]};
      if (!comment) comment = 'Кросс-докинг #' + r.receiptId + ': ' + num_(op.qty) + ' шт. → ' + r.team;
    } else if (op.type === 'receipt_crossdock_update') {
      const sh = ensureTeamSheet_(ss);
      const rowNo = Number(op.row);
      const idx = tables.crossdock.findIndex(function(x) { return Number(x.row) === rowNo; });
      if (idx === -1) throw new Error('Строка «В команду» ' + rowNo + ' не найдена');
      const teamRow = tables.crossdock[idx];
      if (op.receiptId && str_(teamRow.id) !== str_(op.receiptId)) {
        throw new Error('Строка «В команду» не соответствует поступлению');
      }
      const newQty = num_(op.qty);
      if (newQty < 0) throw new Error('Количество не может быть отрицательным');
      const oldQty = num_(teamRow.qty);
      const rowValues = [
        teamRow.date ? dateStrToDate_(teamRow.date) : '',
        str_(teamRow.id), str_(teamRow.description), oldQty,
        str_(teamRow.team), str_(teamRow.initiator), str_(teamRow.comment)
      ];
      target = 'В команду!' + rowNo;
      before = {sheet: SH.TEAM, row: rowNo, qty: oldQty, id: str_(teamRow.id), description: str_(teamRow.description), values: rowValues};
      if (newQty === 0) {
        sh.deleteRow(rowNo);
        tables.crossdock.splice(idx, 1);
        for (let ci = 0; ci < tables.crossdock.length; ci++) {
          if (Number(tables.crossdock[ci].row) > rowNo) tables.crossdock[ci].row = Number(tables.crossdock[ci].row) - 1;
        }
        if (lastRows.team != null && lastRows.team >= rowNo) lastRows.team = Math.max(1, lastRows.team - 1);
        after = {sheet: SH.TEAM, row: rowNo, qty: 0, deleted: true, id: str_(teamRow.id), description: str_(teamRow.description)};
        if (!comment) comment = 'Удалён кросс-докинг #' + teamRow.id + ' из «В команду»';
      } else {
        sh.getRange(rowNo, 4).setValue(newQty);
        teamRow.qty = newQty;
        after = {sheet: SH.TEAM, row: rowNo, qty: newQty, id: str_(teamRow.id), description: str_(teamRow.description), values: [teamRow.date, teamRow.id, teamRow.description, newQty, teamRow.team, teamRow.initiator, teamRow.comment]};
        if (!comment) comment = 'Изменено количество кросс-докинга #' + teamRow.id + ': ' + oldQty + ' → ' + newQty;
      }
    } else if (op.type === 'move_add') {
      const sh = sheet_(SH.MOVE);
      if (!sh) throw new Error('Лист «Перемещение» не найден');
      const start = nextStart('move', sh, 6, 1);
      const rev = String(op.revision !== undefined ? op.revision : '').trim();
      sh.getRange(start, 1, 1, 6).setValues([[
        String(op.from || '').trim(), String(op.code || '').trim(), String(op.name || '').trim(), num_(op.qty), String(op.to || '').trim(), rev
      ]]);
      tables.moves.push({
        row: start, from: String(op.from || '').trim(), code: String(op.code || '').trim(),
        name: String(op.name || '').trim(), qty: num_(op.qty), to: String(op.to || '').trim(), revision: rev
      });
      target = 'Перемещение!' + start;
      after = {sheet: SH.MOVE, row: start, values: [String(op.from || '').trim(), String(op.code || '').trim(), String(op.name || '').trim(), num_(op.qty), String(op.to || '').trim(), rev]};
      if (!comment) comment = 'Перемещение: ' + op.from + ' → ' + op.to + ', ' + num_(op.qty) + ' шт.';
    } else if (op.type === 'picking_update') {
      const sh = sheet_(SH.PICKING);
      if (!sh) throw new Error('Лист «Отбор» не найден');
      const rowNo = Number(op.row);
      const rowInfo = sh.getRange(rowNo, 3, 1, 2).getValues()[0];
      const rowNode = String(rowInfo[0] || '').trim();
      const rowPart = String(rowInfo[1] || '').trim();
      const partName = rowPart || rowNode || String(op.part || '').trim();
      const bf = op.before || {};
      const oldFact = num_(bf.fact);
      const oldPicked = String(bf.picked || '');
      sh.getRange(rowNo, 6, 1, 2).setValues([[num_(op.fact), String(op.picked || '').trim()]]);
      const pickRow = tableRow_(tables.picking, rowNo);
      if (pickRow) {
        pickRow.fact = num_(op.fact);
        pickRow.picked = String(op.picked || '').trim();
      }
      target = 'Отбор!' + rowNo;
      before.sheet = SH.PICKING;
      before.row = rowNo;
      before.fact = oldFact;
      before.picked = oldPicked;
      before.part = partName;
      after = {sheet: SH.PICKING, row: rowNo, fact: num_(op.fact), picked: String(op.picked || '').trim(), part: partName};
      if (!comment) comment = 'Отбор строки ' + rowNo + ': факт ' + oldFact + ' → ' + num_(op.fact) + (op.picked ? ', адрес: ' + op.picked : '');
    } else if (op.type === 'picking_header_complete') {
      const sh = sheet_(SH.PICKING);
      if (!sh) throw new Error('Лист «Отбор» не найден');
      const rowNo = Number(op.row);
      const rowInfo = sh.getRange(rowNo, 3, 1, 2).getValues()[0];
      const rowNode = String(rowInfo[0] || '').trim();
      const rowPart = String(rowInfo[1] || '').trim();
      const partName = rowPart || rowNode || String(op.part || '').trim();
      const bf = op.before || {};
      sh.getRange(rowNo, 6).setValue(num_(op.req));
      const pickHead = tableRow_(tables.picking, rowNo);
      if (pickHead) pickHead.fact = num_(op.req);
      target = 'Отбор!' + rowNo;
      before.sheet = SH.PICKING;
      before.row = rowNo;
      before.fact = num_(bf.fact);
      before.part = partName;
      after = {sheet: SH.PICKING, row: rowNo, fact: num_(op.req), picked: null, header: true, part: partName};
      if (!comment) comment = 'Сборка отгружена (шапка строки ' + rowNo + ')';
    } else if (op.type === 'picking_add_block') {
      const sh = sheet_(SH.PICKING);
      if (!sh) throw new Error('Лист «Отбор» не найден');
      const order = op.order || {};
      const kind = op.kind === 'single' ? 'single' : 'assembly';
      const id = String(order.id || '').trim() || (op.manual ? 'РУЧНОЙ' : '');
      const dateObj = dateStrToDate_(order.date || todayStr_());
      const rev = String(order.revision !== undefined ? order.revision : '').trim();
      const rows = [];
      if (kind === 'assembly') {
        const node = String(order.node || '').trim();
        const items = expandBomServer_(tables.bom, node, num_(order.qty));
        rows.push([id, dateObj, node, '', num_(order.qty), 0, '', rev]);
        for (let i = 0; i < items.length; i++) {
          rows.push(['', '', '', items[i].part, num_(items[i].qty), 0, '', '']);
        }
      } else {
        const part = String(order.part || order.singleItem || '').trim();
        rows.push([id, dateObj, '', part, num_(order.qty), 0, '', rev]);
      }
      const start = nextStart('picking', sh, 8, rows.length);
      sh.getRange(start, 1, rows.length, 8).setValues(rows);
      for (let ri = 0; ri < rows.length; ri++) {
        const rv = rows[ri];
        tables.picking.push({
          row: start + ri, id: str_(rv[0]), date: rv[1] ? toDateStr_(rv[1]) : '',
          node: str_(rv[2]), part: str_(rv[3]), req: num_(rv[4]), fact: num_(rv[5]),
          picked: str_(rv[6]), revision: str_(rv[7]), plmId: '', team: '', initiator: ''
        });
      }
      target = 'Отбор!' + start + '–' + (start + rows.length - 1);
      after = {sheet: SH.PICKING, startRow: start, count: rows.length, kind: kind, orderId: id};
      if (!comment) comment = 'Создан отбор по заказу #' + id + (kind === 'assembly' ? ' (узел ' + order.node + ')' : '') + ': ' + rows.length + ' строк(и)';
    } else if (op.type === 'picking_manual_add') {
      const sh = sheet_(SH.PICKING);
      if (!sh) throw new Error('Лист «Отбор» не найден');
      const lines = Array.isArray(op.lines) ? op.lines : [];
      const cols = ensurePickingExtraColumns_(sh);
      const start = nextStart('picking', sh, 8, lines.length);
      const maxCol = Math.max(8, cols.plmId, cols.team, cols.initiator);
      const rows = lines.map(function(l) {
        const row = new Array(maxCol).fill('');
        row[0] = 'РУЧНОЙ';
        row[1] = dateStrToDate_(l.date || op.date || todayStr_());
        row[3] = String(l.name || l.plmId || '').trim();
        row[5] = num_(l.fact !== undefined ? l.fact : l.qty);
        row[6] = String(l.address || '').trim();
        row[cols.plmId - 1] = String(l.plmId || '').trim();
        row[cols.team - 1] = String(l.team || '').trim();
        row[cols.initiator - 1] = String(l.initiator || '').trim();
        return row;
      });
      sh.getRange(start, 1, rows.length, maxCol).setValues(rows);
      for (let ri = 0; ri < rows.length; ri++) {
        const rv = rows[ri];
        tables.picking.push({
          row: start + ri, id: 'РУЧНОЙ', date: toDateStr_(rv[1]), node: '',
          part: str_(rv[3]), req: 0, fact: num_(rv[5]), picked: str_(rv[6]), revision: '',
          plmId: str_(rv[cols.plmId - 1]), team: str_(rv[cols.team - 1]), initiator: str_(rv[cols.initiator - 1])
        });
      }
      target = 'Отбор!' + start + '–' + (start + rows.length - 1);
      after = {sheet: SH.PICKING, startRow: start, count: rows.length, kind: 'manual', maxCol: maxCol};
      if (!comment) comment = 'Ручной отбор: ' + rows.length + ' строк(и)';
    } else if (op.type === 'archive_rows_address') {
      const sh = sheet_(SH.ARCHIVE);
      if (!sh) throw new Error('Лист «СКЛАД (архив)» не найден');
      const rows = Array.isArray(op.rows) ? op.rows : [];
      const rowNames = rows.map(function(r) {
        const rv = sh.getRange(Number(r), 1, 1, 5).getValues()[0];
        return String(rv[4] || rv[2] || '').trim();
      });
      const toVal = String(op.to || '').trim();
      const beforeRows = rows.map(function(r) { return {row: Number(r), value: String(op.from || '').trim()}; });
      const afterRows = rows.map(function(r) { return {row: Number(r), value: toVal}; });
      writeColumnValues_(sh, 1, afterRows);
      for (let ri = 0; ri < rows.length; ri++) {
        const archRow = tableRow_(tables.archive, rows[ri]);
        if (archRow) archRow.address = toVal;
      }
      target = 'СКЛАД (архив)!' + rows.join(',');
      before = {sheet: SH.ARCHIVE, rows: beforeRows};
      after = {sheet: SH.ARCHIVE, rows: afterRows, names: rowNames};
      if (!comment) comment = 'Перенесён адрес в архиве: ' + op.from + ' → ' + op.to;
    } else if (op.type === 'asset_anchor_add') {
      const sh = ensureAssetsSheet_();
      const start = nextStart('assets', sh, ASSET_HEADERS.length, 1);
      const vals = [
        new Date(),
        user,
        String(op.docId || '').trim(),
        String(op.plmId || '').trim(),
        String(op.name || '').trim(),
        String(op.desc || '').trim(),
        num_(op.qty),
        String(op.source || '').trim(),
        String(op.team || '').trim(),
        String(op.address || '').trim(),
        String(op.comment || '').trim()
      ];
      sh.getRange(start, 1, 1, ASSET_HEADERS.length).setValues([vals]);
      tables.assets.push({
        row: start, date: toDateStr_(vals[0]), user: user, id: String(op.docId || '').trim(),
        plmId: String(op.plmId || '').trim(), name: String(op.name || '').trim(),
        desc: String(op.desc || '').trim(), qty: num_(op.qty), source: String(op.source || '').trim(),
        team: String(op.team || '').trim(), address: String(op.address || '').trim(),
        comment: String(op.comment || '').trim()
      });
      target = '_ASSETS!' + start;
      after = {sheet: SH.ASSETS, row: start, values: vals.slice(1)};
      if (!comment) comment = 'Основное средство: ' + (op.name || op.plmId || op.desc || '') + ', ' + num_(op.qty) + ' шт.';
    } else {
      throw new Error('Неизвестный тип операции: ' + op.type);
    }
    after = Object.assign({}, after || {}, {
      details: journalDetailsFromOp_(op, before, after)
    });
    const journalRow = journalEntry_(user, batchId, op.type, target, before, after, 'applied', comment);
    journalRows.push(journalRow);
    if (journalRowsOut && journalRowsOut !== journalRows) journalRowsOut.push(journalRow);
    appliedCount++;
  }
  return {journalRows: journalRows, appliedCount: appliedCount};
}

/* Компенсация уже применённых операций пакета при ошибке до фиксации версии и журнала */
function reverseAppliedJournalRows_(ss, rows, user) {
  for (let i = rows.length - 1; i >= 0; i--) {
    const row = rows[i];
    if (!Array.isArray(row) || row.length < 7) continue;
    const entry = {
      type: String(row[3] || ''),
      target: String(row[4] || ''),
      beforeRaw: String(row[5] == null ? '' : row[5]),
      afterRaw: String(row[6] == null ? '' : row[6])
    };
    try {
      reverseJournalEntry_(ss, entry, user);
    } catch (e) {
      Logger.log('sync compensation error for ' + entry.type + ': ' + (e && e.message ? e.message : e));
    }
  }
  try { SpreadsheetApp.flush(); } catch (e) {}
}

/* ============================ АВТОПЕРЕНОС КРОСС-ДОКИНГА ============================ */

function migrateCrossdock_(ss, user, batchId) {
  const sh = sheet_(SH.PICKING);
  if (!sh) return {count: 0, journalRows: []};
  const vals = readSheetValues_(sh);
  if (vals.length < 2) return {count: 0, journalRows: []};
  const journalRows = [];
  const rowsToMove = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const idA = str_(r[0]);
    const partD = str_(r[3]);
    const reqE = num_(r[4]);
    const factF = num_(r[5]);
    if (!idA || !partD) continue;
    if (!isBlank_(r[2])) continue; // у кросс-докинга C пустой
    if (/^\d+([.,]0+)?$/.test(idA.trim())) continue;
    // Старый кросс-докинг: нечисловой #ID в A, заполнен D
    const moveQty = factF > 0 ? factF : reqE;
    if (moveQty <= 0) continue;
    rowsToMove.push({
      row: i + 1,
      values: [
        idA,
        toDateStr_(r[1]),
        str_(r[2]),
        partD,
        reqE,
        factF,
        str_(r[6])
      ],
      id: idA,
      date: toDateStr_(r[1]),
      desc: partD,
      qty: moveQty
    });
  }
  if (!rowsToMove.length) return {count: 0, journalRows: journalRows};
  const team = ensureTeamSheet_(ss);
  let teamStart = getRealLastRow_(team, 7) + 1;
  const teamRows = [];
  for (let i = 0; i < rowsToMove.length; i++) {
    const m = rowsToMove[i];
    let orderId = '';
    let desc = m.desc;
    const dm = /^#([^,\s]+)\s*,?\s*(.*)$/.exec(m.desc);
    if (dm) {
      orderId = dm[1];
      desc = dm[2];
    }
    let teamName = '';
    let initiator = '';
    const parts = m.id.split(',');
    if (parts.length > 1) {
      teamName = parts.shift().trim();
      initiator = parts.join(',').trim();
    } else {
      teamName = m.id.trim();
    }
    teamRows.push([
      dateStrToDate_(m.date),
      orderId,
      desc,
      m.qty,
      teamName,
      initiator,
      ''
    ]);
  }
  team.getRange(teamStart, 1, teamRows.length, 7).setValues(teamRows);
  // Очищаем строки кросс-докинга в «Отбор» (A:G), не удаляя строки
  clearConsecutiveRows_(sh, rowsToMove.map(function(m) { return m.row; }), 7);
  for (let i = 0; i < rowsToMove.length; i++) {
    const m = rowsToMove[i];
    const toRow = teamStart + i;
    const afterVals = teamRows[i].map(function(v) { return v instanceof Date ? toDateStr_(v) : v; });
    const target = 'Отбор!' + m.row + ' → В команду!' + toRow;
    const jr = journalEntry_(
      user, batchId, 'crossdock_migrate', target,
      {fromRow: m.row, values: m.values},
      {toRow: toRow, values: afterVals},
      'applied',
      'Автоперенос старого кросс-докинга: #' + (afterVals[1] || '—') + ' → ' + afterVals[4]
    );
    journalRows.push(jr);
  }
  return {count: rowsToMove.length, journalRows: journalRows};
}

/* ============================ СНИМОК СОСТОЯНИЯ ============================ */

function persistState_(state, options) {
  options = options || {};
  const sh = sheet_(SH.STATE);
  writeWmsHeaderFast_(state.version || 1, state.tempAddresses || [], !!state.crossdockMigrated);
  if (sh) {
    const oldLast = sh.getLastRow();
    if (oldLast >= 3) sh.getRange(3, 1, oldLast - 2, 1).clearContent();
  }
  saveDataSnapshot_(state, {writeBom: !!options.writeBom});
  clearCachedState_();
}


/* ============================ SYNC ============================ */

function opsNeedStock_(ops) {
  return (ops || []).some(function(op) { return op && op.type === 'move_add'; });
}

function opsNeedBom_(ops) {
  return (ops || []).some(function(op) {
    return op && op.type === 'picking_add_block' && op.kind !== 'single';
  });
}

function opsAffectRequestStatus_(ops, migrated) {
  if (migrated > 0) return true;
  return (ops || []).some(function(op) {
    return op && String(op.type || '').indexOf('picking_') === 0;
  });
}

function syncAction_(payload) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return {ok: false, error: 'Не удалось получить блокировку. Попробуйте ещё раз.'};
  let journalRows = [];
  let txSs = null;
  let txUser = 'Пользователь';
  try {
    payload = payload || {};
    const ss = ss_();
    txSs = ss;
    const wms = readWmsState_();
    const currentVersion = wms.version;
    const baseVersion = Number(payload.baseVersion || 0);
    if (baseVersion !== currentVersion) {
      const st = getCurrentCoreSnapshot_();
      const conflictJournal = journalSinceVersion_(journalForClient_(readJournalRaw_(ss)), baseVersion);
      return {
        ok: false,
        conflict: true,
        version: currentVersion,
        state: st,
        conflictingJournal: conflictJournal,
        error: 'Данные в таблице изменились другим пользователем. Выполните пересчёт.'
      };
    }
    let user = String(payload.user || '').trim().slice(0, 80);
    if (!user || user === 'Пользователь') { const u = getActiveUserInfo_(); user = (u && (u.display || u.email)) || 'Пользователь'; }
    txUser = user;
    const ops = Array.isArray(payload.ops) ? payload.ops : [];
    const tempAddresses = Array.isArray(payload.tempAddresses) ? payload.tempAddresses : (wms.tempAddresses || []);
    const crossdockMigrated = !!wms.crossdockMigrated;
    const needStock = opsNeedStock_(ops);
    const needBom = opsNeedBom_(ops);
    const tables = readAllTables_({includeStock: needStock, includeBom: needBom});
    const currentState = function() { return snapshotCore_(buildClientState_(tables, wms)); };
    // Валидация клиентских операций до записи
    const errors = validateOps_(tables, ops);
    if (errors.length) {
      return {ok: false, error: 'Проверка операций не пройдена', errors: errors, version: currentVersion, state: currentState()};
    }
    // Автоперенос старого кросс-докинга выполняется один раз
    const newVersion = currentVersion + 1;
    const batchId = 'v' + newVersion + '-sync-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.random().toString(36).slice(2, 7);
    let migrated = 0;
    if (!crossdockMigrated) {
      const mig = migrateCrossdock_(ss, user, batchId);
      migrated = mig.count;
      Array.prototype.push.apply(journalRows, mig.journalRows);
      if (migrated > 0) {
        tables.picking = readPicking_(ss);
        tables.crossdock = readTeamSheet_(ss);
      }
    }
    if (!ops.length && !migrated) {
      return {ok: true, state: currentState(), version: currentVersion, applied: 0, message: 'Нет изменений для синхронизации'};
    }
    const applied = applyOps_(ss, ops, tables, user, batchId, journalRows);
    appendJournalRows_(ss, journalRows);
    SpreadsheetApp.flush();
    const full = buildClientState_(tables, {
      version: newVersion,
      updatedAt: nowIso_(),
      tempAddresses: tempAddresses,
      crossdockMigrated: true
    });
    persistState_(full, {writeBom: false});
    try {
      notifyTeamFromJournal_(ss, applied.journalRows);
    } catch (e) {
      Logger.log('Telegram team notify error: ' + e);
    }
    try {
      if (opsAffectRequestStatus_(ops, migrated)) checkRequestStatusNotifications();
    } catch (e) {
      Logger.log('Telegram status check error: ' + e);
    }
    return {
      ok: true,
      state: snapshotCore_(full),
      version: newVersion,
      applied: applied.appliedCount,
      migrated: migrated,
      batchId: batchId,
      message: 'Синхронизировано операций: ' + applied.appliedCount + (migrated ? ', перенесено строк кросс-докинга: ' + migrated : '')
    };
  } catch (e) {
    if (txSs && journalRows.length) reverseAppliedJournalRows_(txSs, journalRows, txUser);
    return {ok: false, error: String(e && e.message ? e.message : e)};
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* ============================ ROLLBACK ============================ */

function clearRangeValues_(sh, row, col, numRows, numCols) {
  if (!sh || row < 1) return;
  sh.getRange(row, col, numRows, numCols).clearContent();
}

function writeColumnValues_(sh, col, rowsMap) {
  const list = rowsMap.slice().sort(function(a, b) { return a.row - b.row; });
  let i = 0;
  while (i < list.length) {
    const start = list[i].row;
    const vals = [[String(list[i].value || '')]];
    let j = i + 1;
    while (j < list.length && list[j].row === start + vals.length) {
      vals.push([String(list[j].value || '')]);
      j++;
    }
    sh.getRange(start, col, vals.length, 1).setValues(vals);
    i = j;
  }
}

function clearConsecutiveRows_(sh, rows, cols) {
  const sorted = rows.map(Number).filter(function(n) { return n > 0; }).sort(function(a, b) { return a - b; });
  let i = 0;
  while (i < sorted.length) {
    const start = sorted[i];
    let count = 1;
    while (i + count < sorted.length && sorted[i + count] === start + count) count++;
    sh.getRange(start, 1, count, cols).clearContent();
    i += count;
  }
}

function reverseJournalEntry_(ss, entry, curUser) {
  const after = parseJsonSafe_(entry.afterRaw) || {};
  const before = parseJsonSafe_(entry.beforeRaw) || {};
  const type = entry.type;
  const sh = function(name) {
    const s = ss.getSheetByName(name);
    if (!s) throw new Error('Лист «' + name + '» не найден');
    return s;
  };
  if (type === 'placement_add') {
    const sheetName = after.sheet || SH.PLACEMENT;
    const s = sh(sheetName);
    const start = Number(after.startRow || 0);
    const count = Number(after.count || 0);
    if (start && count) clearRangeValues_(s, start, 1, count, 9);
    return {summary: 'Очищены строки «Размещение» ' + start + (count > 1 ? '–' + (start + count - 1) : '')};
  }
  if (type === 'placement_update') {
    const s = sh(SH.PLACEMENT);
    const fields = before.fields || {};
    const updRow = Number(before.row || entry.row || 0);
    let rev = fields.revision;
    if (rev === undefined) {
      try { rev = s.getRange(updRow, 9).getValue(); } catch (e) { rev = ''; }
    }
    s.getRange(updRow, 4, 1, 6).setValues([[
      String(fields.plmId || '').trim(),
      String(fields.name || '').trim(),
      num_(fields.required),
      num_(fields.fact),
      String(fields.address || '').trim(),
      String(rev || '').trim()
    ]]);
    return {summary: 'Восстановлены значения строки «Размещение» ' + before.row};
  }
  if (type === 'receipt_crossdock') {
    const s = sh(SH.TEAM);
    const row = Number(after.row || 0);
    if (row) clearRangeValues_(s, row, 1, 1, 7);
    return {summary: 'Удалена строка «В команду» ' + row};
  }
  if (type === 'receipt_crossdock_update') {
    const s = sh(SH.TEAM);
    const row = Number(after.row || before.row || 0);
    if (row && after.deleted) {
      const vals = Array.isArray(before.values) ? before.values.slice() : [];
      if (vals.length) vals[0] = dateStrToDate_(vals[0]);
      s.insertRowBefore(row);
      if (vals.length) s.getRange(row, 1, 1, Math.min(7, vals.length)).setValues([vals.slice(0, 7)]);
      return {summary: 'Восстановлена строка «В команду» ' + row + ': #' + (before.id || '')};
    }
    if (row) s.getRange(row, 4).setValue(num_(before.qty));
    return {summary: 'Восстановлено количество «В команду» строка ' + row + ': ' + num_(before.qty)};
  }
  if (type === 'move_add') {
    const s = sh(SH.MOVE);
    const row = Number(after.row || 0);
    if (row) clearRangeValues_(s, row, 1, 1, 6);
    return {summary: 'Удалена строка «Перемещение» ' + row};
  }
  if (type === 'picking_update') {
    const s = sh(SH.PICKING);
    s.getRange(Number(before.row || 0), 6, 1, 2).setValues([[num_(before.fact), String(before.picked || '')]]);
    return {summary: 'Восстановлен отбор строки ' + before.row + ': факт ' + num_(before.fact)};
  }
  if (type === 'picking_header_complete') {
    const s = sh(SH.PICKING);
    s.getRange(Number(before.row || 0), 6).setValue(num_(before.fact));
    return {summary: 'Восстановлена шапка сборки: строка ' + before.row + ', факт ' + num_(before.fact)};
  }
  if (type === 'picking_add_block') {
    const s = sh(SH.PICKING);
    const start = Number(after.startRow || 0);
    const count = Number(after.count || 0);
    if (start && count) clearRangeValues_(s, start, 1, count, 8);
    return {summary: 'Очищены строки «Отбор» ' + start + (count > 1 ? '–' + (start + count - 1) : '')};
  }
  if (type === 'picking_manual_add') {
    const s = sh(SH.PICKING);
    const start = Number(after.startRow || 0);
    const count = Number(after.count || 0);
    const maxCol = Math.max(7, Number(after.maxCol || 0), s.getLastColumn());
    if (start && count) clearRangeValues_(s, start, 1, count, maxCol);
    return {summary: 'Очищены строки ручного отбора «Отбор» ' + start + (count > 1 ? '–' + (start + count - 1) : '')};
  }
  if (type === 'crossdock_migrate') {
    const pSheet = sh(SH.PICKING);
    const tSheet = ensureTeamSheet_(ss);
    const fromRow = Number(before.fromRow || 0);
    const toRow = Number(after.toRow || 0);
    if (fromRow && Array.isArray(before.values)) {
      const vals = before.values.slice(0, 7).map(function(v, idx) {
        return idx === 1 ? dateStrToDate_(v) : v;
      });
      pSheet.getRange(fromRow, 1, 1, 7).setValues([vals]);
    }
    if (toRow) clearRangeValues_(tSheet, toRow, 1, 1, 7);
    return {summary: 'Возвращена строка кросс-докинга в «Отбор» ' + fromRow + ', очищена «В команду» ' + toRow};
  }
  if (type === 'archive_rows_address') {
    const s = sh(SH.ARCHIVE);
    const rows = Array.isArray(before.rows) ? before.rows : [];
    writeColumnValues_(s, 1, rows.map(function(r) { return {row: Number(r.row), value: String(r.value || '').trim()}; }));
    return {summary: 'Восстановлены адреса в «СКЛАД (архив)»: ' + rows.length + ' строк(и)'};
  }
  if (type === 'asset_anchor_add') {
    const s = sh(SH.ASSETS);
    const row = Number(after.row || 0);
    if (row) clearRangeValues_(s, row, 1, 1, ASSET_HEADERS.length);
    return {summary: 'Удалена строка «Основные средства» ' + row};
  }
  throw new Error('Неизвестный тип операции для отката: ' + type);
}

function rollbackAction_(payload) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return {ok: false, error: 'Не удалось получить блокировку. Попробуйте ещё раз.'};
  try {
    payload = payload || {};
    const wms = readWmsState_();
    const currentVersion = wms.version;
    const baseVersion = Number(payload.baseVersion || 0);
    if (baseVersion && baseVersion !== currentVersion) {
      let st = null;
      try { st = loadDataSnapshot_(false); } catch (e) {}
      if (!st) st = getCurrentCoreSnapshot_();
      const conflictJournal = journalSinceVersion_(journalForClient_(readJournalRaw_(ss_())), baseVersion);
      return {ok: false, conflict: true, version: currentVersion, state: st, conflictingJournal: conflictJournal, error: 'Данные изменились. Выполните пересчёт.'};
    }
    let user = String(payload.user || '').trim().slice(0, 80);
    if (!user || user === 'Пользователь') { const u = getActiveUserInfo_(); user = (u && (u.display || u.email)) || 'Пользователь'; }
    const ss = ss_();
    const raw = readJournalRaw_(ss);
    const selectable = raw.filter(function(e) {
      return e.status === 'applied' && !/^rollback/i.test(e.type);
    });
    let targetIdx = -1;
    if (payload.row) {
      targetIdx = selectable.findIndex(function(e) { return Number(e.row) === Number(payload.row); });
    } else if (payload.batchId) {
      targetIdx = selectable.findIndex(function(e) { return e.batchId === payload.batchId; });
    }
    if (targetIdx === -1) return {ok: false, error: 'Операция для отката не найдена или уже откачена'};
    const toReverse = selectable.slice(targetIdx).slice().reverse();
    const newVersion = currentVersion + 1;
    const rollbackBatch = 'v' + newVersion + '-rollback-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.random().toString(36).slice(2, 7);
    const jSheet = ensureJournalSheet_(ss);
    const statusCol = 8;
    const report = [];
    const newJournalRows = [];
    const statusRows = [];
    for (let i = 0; i < toReverse.length; i++) {
      const entry = toReverse[i];
      const res = reverseJournalEntry_(ss, entry, user);
      report.push({row: entry.row, batchId: entry.batchId, type: entry.type, target: entry.target, summary: res.summary});
      statusRows.push({row: entry.row, value: 'rolled_back'});
      newJournalRows.push(journalEntry_(
        user, rollbackBatch, 'rollback:' + entry.type, entry.target,
        parseJsonSafe_(entry.afterRaw) || {},
        parseJsonSafe_(entry.beforeRaw) || {},
        'applied',
        'Откат операции из строки ' + entry.row + ': ' + res.summary
      ));
    }
    writeColumnValues_(jSheet, statusCol, statusRows);
    appendJournalRows_(ss, newJournalRows);
    // Быстрый путь: обновляем только заголовок _WMS_STATE и помечаем снимок устаревшим.
    // Тяжёлая пересборка _WMS_STATE/_DATA выполняется по кнопке «Обновить» или при следующем открытии.
    writeWmsHeaderFast_(newVersion, wms.tempAddresses || [], wms.crossdockMigrated || false);
    invalidateDataSnapshot_();
    return {
      ok: true,
      version: newVersion,
      report: report,
      batchId: rollbackBatch,
      message: 'Откатано операций: ' + report.length
    };
  } catch (e) {
    return {ok: false, error: String(e && e.message ? e.message : e)};
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function readCachedState_() {
  try {
    const cache = CacheService.getScriptCache();
    const metaRaw = cache.get(SNAPSHOT_CACHE_KEY);
    if (!metaRaw) return null;
    const meta = JSON.parse(metaRaw);
    if (!meta || !meta.count) return null;
    const parts = [];
    for (let i = 0; i < meta.count; i++) {
      const part = cache.get(SNAPSHOT_CACHE_KEY + '_' + i);
      if (part == null) return null;
      parts.push(part);
    }
    return JSON.parse(parts.join(''));
  } catch (e) {
    return null;
  }
}

function writeCachedState_(state) {
  try {
    const cache = CacheService.getScriptCache();
    const json = JSON.stringify(state);
    const size = 40000;
    const count = Math.ceil(json.length / size);
    const meta = {count: count, version: state.version || 1};
    cache.put(SNAPSHOT_CACHE_KEY, JSON.stringify(meta), SNAPSHOT_CACHE_TTL);
    for (let i = 0; i < count; i++) {
      cache.put(SNAPSHOT_CACHE_KEY + '_' + i, json.slice(i * size, (i + 1) * size), SNAPSHOT_CACHE_TTL);
    }
    return true;
  } catch (e) {
    clearCachedState_();
    return false;
  }
}

function clearCachedState_() {
  try {
    const cache = CacheService.getScriptCache();
    const metaRaw = cache.get(SNAPSHOT_CACHE_KEY);
    if (metaRaw) {
      const meta = JSON.parse(metaRaw);
      if (meta && meta.count) {
        for (let i = 0; i < meta.count; i++) cache.remove(SNAPSHOT_CACHE_KEY + '_' + i);
      }
    }
    cache.remove(SNAPSHOT_CACHE_KEY);
  } catch (e) {}
}

/* ============================ API ============================ */

function apiCall(token, action, payload) {
  if (String(token) !== API_TOKEN) return {ok: false, error: 'Неверный токен доступа'};
  return apiCallInternal(action, payload);
}

function apiCallInternal(action, payload) {
  try {
    payload = payload || {};
    if (action === 'ping') return {ok: true, version: readWmsVersion_(), time: nowIso_()};
    if (action === 'bootstrap' || action === 'refresh') {
      const force = action === 'refresh' || !!payload.force;
      const res = getFastSnapshot_(force);
      let userInfo = null;
      try { userInfo = getActiveUserInfo_(); } catch (e) { userInfo = null; }
      return {ok: true, state: res.state, cached: res.cached, bomLazy: true, user: userInfo};
    }
    if (action === 'bom') {
      return {ok: true, bom: getBomSnapshot_(), version: readWmsVersion_()};
    }
    if (action === 'journal') {
      const list = journalForClient_(readJournalRaw_(ss_(), 600));
      return {ok: true, journal: list, version: readWmsVersion_(), total: list.length};
    }
    if (action === 'sync') return syncAction_(payload);
    if (action === 'rollback') return rollbackAction_(payload);
    return {ok: false, error: 'Неизвестное действие: ' + action};
  } catch (e) {
    return {ok: false, error: String(e && e.message ? e.message : e)};
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    const res = apiCall(e.parameter.token, e.parameter.action, e.parameter.payload ? parseJsonSafe_(e.parameter.payload) : {});
    return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('СКЛАД')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const res = apiCall(body.token, body.action, body.payload || {});
    return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok: false, error: String(err && err.message ? err.message : err)})).setMimeType(ContentService.MimeType.JSON);
  }
}

/** Пересобрать компактный снимок _DATA из листов (запустить один раз после обновления) */
function rebuildSnapshot() {
  const full = buildAndSaveSnapshot_();
  writeCachedState_(snapshotCore_(full));
  Logger.log('snapshot rebuilt: version=' + full.version + ', requests=' + full.requests.length + ', picking=' + full.picking.length +
    ', receipts=' + full.receipts.length + ', bom=' + full.bom.length + ', archive=' + full.archive.length);
}

/** Автодата в «Запросы!B» при заполнении C или D */
function onRequestEdit(e) {
  try {
    if (!e || !e.range) return;
    const sh = e.range.getSheet();
    const sheetName = sh.getName();
    if (sheetName === SH.REF) {
      const fc = e.range.getColumn();
      const lc = e.range.getLastColumn();
      if (fc <= 27 && lc >= 22) {
        try { PropertiesService.getScriptProperties().setProperty(BOM_DIRTY_PROP, '1'); } catch (err) {}
        clearCachedBom_();
      }
      return;
    }
    if (sheetName !== SH.REQ && sheetName !== SH.PICKING && sheetName !== SH.TEAM) return;

    if (sheetName === SH.TEAM) {
      const firstRow = Math.max(2, e.range.getRow());
      const lastRow = Math.max(firstRow, e.range.getLastRow());
      for (let r = firstRow; r <= lastRow; r++) {
        const vals = sh.getRange(r, 1, 1, 7).getValues()[0];
        notifyTeamRow_(e.source || null, r, vals);
      }
      return;
    }

    if (sheetName === SH.PICKING) {
      const fc = e.range.getColumn();
      const lc = e.range.getLastColumn();
      const affectsStatus = (fc <= 1 && lc >= 1) || (fc <= 6 && lc >= 4);
      if (!affectsStatus) return;
    }

    if (sheetName === SH.REQ) {
      const firstRow = Math.max(2, e.range.getRow());
      const lastRow = Math.max(firstRow, e.range.getLastRow());
      const firstCol = e.range.getColumn();
      const lastCol = e.range.getLastColumn();

      // Автодата в «Запросы!B» при заполнении C или D
      if (lastCol >= 3 && firstCol <= 4) {
        for (let r = firstRow; r <= lastRow; r++) {
          const c = sh.getRange(r, 3).getValue();
          const d = sh.getRange(r, 4).getValue();
          if (isBlank_(c) && isBlank_(d)) continue;
          const b = sh.getRange(r, 2);
          if (!isBlank_(b.getValue())) continue;
          try { if (b.getFormula()) b.clearContent(); } catch (err) {}
          b.setNumberFormat('dd.MM.yyyy');
          b.setValue(new Date());
        }
      }
    }

    // Статус «Запросы!J» считается формулой, поэтому проверяем его
    // после изменений и в «Запросы», и в «Отбор».
    checkRequestStatusNotifications(e.source || undefined);
  } catch (err) {
    Logger.log('onRequestEdit error: ' + err);
  }
}

/** Запустить ОДИН РАЗ из редактора Apps Script для установки триггера */
function installRequestDateTrigger() {
  try {
    ScriptApp.getProjectTriggers().forEach(function(t) {
      const fn = t.getHandlerFunction();
      if (fn === 'onRequestEdit' || fn === 'flushTelegramQueue' || fn === 'pollTelegramUpdates') ScriptApp.deleteTrigger(t);
    });
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    clearTelegramInitiatorCache();
    initTelegramRequestStatuses();
    const tr = ScriptApp.newTrigger('onRequestEdit')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
    Logger.log('Триггер установлен: ' + tr.getUniqueId() + ', тип=' + tr.getEventType() + ', функция=' + tr.getHandlerFunction());
  } catch (err) {
    Logger.log('installRequestDateTrigger error: ' + err);
    throw err;
  }
}
