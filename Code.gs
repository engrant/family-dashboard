// ==================== CONFIGURATION ====================
const CONFIG = {
  // 'primary' uses your own default Google Calendar.
  // For Alyssa's shared calendar, paste her Google Calendar ID.
  GRANT_CALENDAR_ID: 'primary',
  ALYSSA_CALENDAR_ID: 'PASTE_ALYSSAS_CALENDAR_ID_HERE',

  // Change this to a long random URL-safe string inside Google Apps Script ONLY.
  // Do NOT commit your real token to a public GitHub repo.
  API_TOKEN: 'CHANGE_ME_TO_A_LONG_RANDOM_STRING',

  // Optional: add your kids' first names here inside Apps Script ONLY
  // (e.g. ['daughter', 'emma']) so calendar events mentioning them in
  // the title or description are automatically tagged as kids' events.
  DAUGHTER_KEYWORDS: ['daughter'],
  SON_KEYWORDS: ['son'],

  // Calendar sync window
  DAYS_BACK: 15,
  DAYS_AHEAD: 65,

  // Skip events marked "Private"
  EXCLUDE_PRIVATE: true
};

const SHEET_SCHEMA = {
  Chores:       ['id', 'title', 'assignee', 'done', 'stars', 'metaJson', 'updatedAt'],
  Packing:      ['id', 'listName', 'item', 'packed', 'metaJson', 'updatedAt'],
  PackingLists: ['id', 'name', 'linkType', 'metaJson', 'updatedAt'],
  Groceries:    ['id', 'category', 'item', 'checked', 'updatedAt'],
  Meals:        ['day', 'meal', 'notes', 'updatedAt'],
  Notes:        ['id', 'title', 'body', 'color', 'pinned', 'itemsJson', 'updatedAt'],
  EventMeta:    ['eventKey', 'driver', 'kidTag', 'notes', 'updatedAt']
};

// ==================== ONE-TIME SETUP ====================
function setupSheets() {
  Object.entries(SHEET_SCHEMA).forEach(([name, headers]) => {
    ensureTab_(name, headers);
  });

  const mealsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Meals');
  if (mealsSheet && mealsSheet.getLastRow() === 1) {
    const days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
    const now = new Date().toISOString();
    mealsSheet.getRange(2, 1, days.length, 4).setValues(days.map(d => [d, '', '', now]));
  }
}

// ==================== API ENDPOINTS ====================
function doGet(e) {
  if (!isAuthorized_(e)) return jsonResponse_({ error: 'Unauthorized' });

  const eventMetaRows = readTab_('EventMeta');
  const eventMetaMap = {};
  eventMetaRows.forEach(row => {
    if (row.eventKey) eventMetaMap[String(row.eventKey)] = row;
  });

  const events = getMergedEvents_().map(ev => {
    const key = ev.id + '|' + ev.start;
    const saved = eventMetaMap[key];
    const detectedKid = detectKidTag_(ev);
    return {
      ...ev,
      eventKey: key,
      driver: saved && saved.driver ? String(saved.driver) : '',
      kidTag: (saved && saved.kidTag) ? String(saved.kidTag) : detectedKid,
      driverNotes: saved && saved.notes ? String(saved.notes) : ''
    };
  });

  const payload = {
    updatedAt: new Date().toISOString(),
    events: events,
    chores: readTab_('Chores').map(c => ({
      ...c,
      meta: safeParseJson_(c.metaJson, {})
    })),
    packing: readTab_('Packing').map(p => ({
      ...p,
      meta: safeParseJson_(p.metaJson, {})
    })),
    packingLists: readTab_('PackingLists').map(l => ({
      ...l,
      meta: safeParseJson_(l.metaJson, {})
    })),
    groceries: readTab_('Groceries'),
    meals: readTab_('Meals'),
    notes: readTab_('Notes').map(n => ({
      ...n,
      items: safeParseJson_(n.itemsJson, [])
    }))
  };
  return jsonResponse_(payload);
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse_({ error: 'Invalid JSON body' });
  }

  if (body.token !== CONFIG.API_TOKEN) {
    return jsonResponse_({ error: 'Unauthorized' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const now = new Date().toISOString();
    switch (body.action) {
      case 'toggleChore': {
        ensureTab_('Chores', SHEET_SCHEMA.Chores);
        const updates = { done: Boolean(body.done), updatedAt: now };
        if (body.meta !== undefined) updates.metaJson = JSON.stringify(body.meta || {});
        if (body.assignee !== undefined) updates.assignee = body.assignee || 'Family';
        updateRowById_('Chores', body.id, updates);
        break;
      }
      case 'resetChores':
        ensureTab_('Chores', SHEET_SCHEMA.Chores);
        resetColumn_('Chores', 'done', false);
        break;
      case 'addChore':
        ensureTab_('Chores', SHEET_SCHEMA.Chores);
        appendRow_('Chores', {
          id: body.id || Utilities.getUuid(),
          title: body.title,
          assignee: body.assignee || 'Family',
          done: false,
          stars: Number(body.stars || 1),
          metaJson: JSON.stringify(body.meta || {}),
          updatedAt: now
        });
        break;
      case 'saveChore':
        upsertChore_(body.chore || body, now);
        break;
      case 'togglePacking':
        ensureTab_('Packing', SHEET_SCHEMA.Packing);
        updateRowById_('Packing', body.id, { packed: Boolean(body.packed), updatedAt: now });
        break;
      case 'addPacking':
        ensureTab_('Packing', SHEET_SCHEMA.Packing);
        appendRow_('Packing', {
          id: body.id || Utilities.getUuid(),
          listName: body.listName || 'General',
          item: body.item,
          packed: false,
          metaJson: JSON.stringify(body.meta || {}),
          updatedAt: now
        });
        break;
      case 'savePackingItem':
        upsertPackingItem_(body.itemObj || body, now);
        break;
      case 'savePackingList':
        upsertPackingList_(body.list || body, now);
        break;
      case 'resetPackingList':
        resetPackingByListName_(body.listName, now);
        break;
      case 'deletePackingList':
        deletePackingListAndItems_(body.id, body.listName);
        break;
      case 'toggleGrocery':
        updateRowById_('Groceries', body.id, { checked: Boolean(body.checked), updatedAt: now });
        break;
      case 'addGrocery':
        appendRow_('Groceries', {
          id: body.id || Utilities.getUuid(),
          category: body.category || 'Other',
          item: body.item,
          checked: false,
          updatedAt: now
        });
        break;
      case 'deleteRow':
        deleteRowById_(body.tab, body.id);
        break;
      case 'saveMeal':
        updateRowByKey_('Meals', 'day', body.day, {
          meal: body.meal || '',
          notes: body.notes || '',
          updatedAt: now
        });
        break;
      case 'saveNote':
        upsertNote_(body.note, now);
        break;
      case 'saveEventMeta':
        upsertEventMeta_(body, now);
        break;
      default:
        return jsonResponse_({ error: 'Unknown action: ' + body.action });
    }
    return jsonResponse_({ ok: true, updatedAt: now });
  } finally {
    lock.releaseLock();
  }
}

// ==================== CALENDAR MERGING ====================
function getMergedEvents_() {
  const start = new Date();
  start.setDate(start.getDate() - CONFIG.DAYS_BACK);
  start.setHours(0, 0, 0, 0);

  const end = new Date();
  end.setDate(end.getDate() + CONFIG.DAYS_AHEAD);
  end.setHours(23, 59, 59, 999);

  const sources = [
    { id: (CONFIG.GRANT_CALENDAR_ID || '').trim(), profile: 'Grant' },
    { id: (CONFIG.ALYSSA_CALENDAR_ID || '').trim(), profile: 'Alyssa' }
  ];

  const merged = new Map();

  sources.forEach(src => {
    if (!src.id || src.id.includes('PASTE_')) return;
    const cal = src.id === 'primary'
      ? CalendarApp.getDefaultCalendar()
      : CalendarApp.getCalendarById(src.id);
    if (!cal) return;

    cal.getEvents(start, end).forEach(ev => {
      if (CONFIG.EXCLUDE_PRIVATE && ev.getVisibility() === CalendarApp.Visibility.PRIVATE) return;

      const key = ev.getId() + '|' + ev.getStartTime().toISOString();
      if (merged.has(key)) {
        merged.get(key).profile = 'Family';
      } else {
        merged.set(key, {
          id: ev.getId(),
          title: ev.getTitle(),
          start: ev.getStartTime().toISOString(),
          end: ev.getEndTime().toISOString(),
          allDay: ev.isAllDayEvent(),
          location: ev.getLocation() || '',
          description: ev.getDescription() || '',
          profile: src.profile
        });
      }
    });
  });

  return Array.from(merged.values()).sort((a, b) => a.start.localeCompare(b.start));
}

function matchesAnyKeyword_(text, keywords) {
  if (!text || !Array.isArray(keywords)) return false;
  const hay = String(text).toLowerCase();
  return keywords.some(kw => {
    const clean = String(kw || '').trim().toLowerCase();
    return clean && hay.indexOf(clean) !== -1;
  });
}

function detectKidTag_(ev) {
  const text = (ev.title || '') + ' ' + (ev.description || '');
  const hasDaughter = matchesAnyKeyword_(text, CONFIG.DAUGHTER_KEYWORDS);
  const hasSon = matchesAnyKeyword_(text, CONFIG.SON_KEYWORDS);
  if (hasDaughter && hasSon) return 'Both';
  if (hasDaughter) return 'Daughter';
  if (hasSon) return 'Son';
  return '';
}

// ==================== SHEET HELPERS ====================
function ensureTab_(tabName, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    return sheet;
  }
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const existing = sheet.getRange(1, 1, 1, lastCol).getValues()[0].filter(Boolean);
  headers.forEach(h => {
    if (existing.indexOf(h) === -1) {
      sheet.getRange(1, existing.length + 1).setValue(h);
      existing.push(h);
    }
  });
  return sheet;
}

function readTab_(tabName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => (obj[h] = row[i]));
    return obj;
  });
}

function appendRow_(tabName, obj) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.appendRow(headers.map(h => (obj[h] !== undefined ? obj[h] : '')));
}

function updateRowById_(tabName, id, updates) {
  return updateRowByKey_(tabName, 'id', id, updates);
}

function updateRowByKey_(tabName, keyCol, keyVal, updates) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  if (!sheet || sheet.getLastRow() < 2) return false;
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const keyIdx = headers.indexOf(keyCol);
  if (keyIdx === -1) return false;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][keyIdx]) === String(keyVal)) {
      Object.entries(updates).forEach(([col, val]) => {
        const cIdx = headers.indexOf(col);
        if (cIdx !== -1) sheet.getRange(r + 1, cIdx + 1).setValue(val);
      });
      return true;
    }
  }
  return false;
}

function deleteRowById_(tabName, id) {
  const allowedTabs = ['Chores', 'Packing', 'PackingLists', 'Groceries', 'Notes'];
  if (!allowedTabs.includes(tabName)) return;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  if (!sheet || sheet.getLastRow() < 2) return;
  const data = sheet.getDataRange().getValues();
  const idIdx = data[0].indexOf('id');
  if (idIdx === -1) return;
  for (let r = data.length - 1; r >= 1; r--) {
    if (String(data[r][idIdx]) === String(id)) {
      sheet.deleteRow(r + 1);
      return;
    }
  }
}

function resetColumn_(tabName, colName, value) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const cIdx = headers.indexOf(colName);
  if (cIdx === -1) return;
  sheet.getRange(2, cIdx + 1, lastRow - 1, 1).setValue(value);
}

function upsertChore_(chore, now) {
  ensureTab_('Chores', SHEET_SCHEMA.Chores);
  const updates = {
    title: chore.title || '',
    assignee: chore.assignee || 'Family',
    done: Boolean(chore.done),
    stars: Number(chore.stars || 1),
    metaJson: JSON.stringify(chore.meta || {}),
    updatedAt: now
  };
  if (!chore.id || !updateRowById_('Chores', chore.id, updates)) {
    appendRow_('Chores', { id: chore.id || Utilities.getUuid(), ...updates });
  }
}

function upsertPackingItem_(itemObj, now) {
  ensureTab_('Packing', SHEET_SCHEMA.Packing);
  const updates = {
    listName: itemObj.listName || 'General',
    item: itemObj.item || '',
    packed: Boolean(itemObj.packed),
    metaJson: JSON.stringify(itemObj.meta || {}),
    updatedAt: now
  };
  if (!itemObj.id || !updateRowById_('Packing', itemObj.id, updates)) {
    appendRow_('Packing', { id: itemObj.id || Utilities.getUuid(), ...updates });
  }
}

function upsertPackingList_(list, now) {
  ensureTab_('PackingLists', SHEET_SCHEMA.PackingLists);
  const updates = {
    name: list.name || 'General',
    linkType: list.linkType === 'event' ? 'event' : 'trip',
    metaJson: JSON.stringify(list.meta || {}),
    updatedAt: now
  };
  if (list.previousName && list.previousName !== updates.name) {
    renamePackingListItems_(list.previousName, updates.name, now);
  }
  if (!list.id || !updateRowById_('PackingLists', list.id, updates)) {
    appendRow_('PackingLists', { id: list.id || Utilities.getUuid(), ...updates });
  }
}

function renamePackingListItems_(oldName, newName, now) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Packing');
  if (!sheet || sheet.getLastRow() < 2) return;
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const nameIdx = headers.indexOf('listName');
  const updIdx = headers.indexOf('updatedAt');
  if (nameIdx === -1) return;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][nameIdx]) === String(oldName)) {
      sheet.getRange(r + 1, nameIdx + 1).setValue(newName);
      if (updIdx !== -1) sheet.getRange(r + 1, updIdx + 1).setValue(now);
    }
  }
}

function resetPackingByListName_(listName, now) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Packing');
  if (!sheet || sheet.getLastRow() < 2) return;
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const nameIdx = headers.indexOf('listName');
  const packedIdx = headers.indexOf('packed');
  const updIdx = headers.indexOf('updatedAt');
  if (nameIdx === -1 || packedIdx === -1) return;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][nameIdx]) === String(listName)) {
      sheet.getRange(r + 1, packedIdx + 1).setValue(false);
      if (updIdx !== -1) sheet.getRange(r + 1, updIdx + 1).setValue(now);
    }
  }
}

function deletePackingListAndItems_(id, listName) {
  if (id) deleteRowById_('PackingLists', id);
  if (!listName) return;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Packing');
  if (!sheet || sheet.getLastRow() < 2) return;
  const data = sheet.getDataRange().getValues();
  const nameIdx = data[0].indexOf('listName');
  if (nameIdx === -1) return;
  for (let r = data.length - 1; r >= 1; r--) {
    if (String(data[r][nameIdx]) === String(listName)) {
      sheet.deleteRow(r + 1);
    }
  }
}

function upsertNote_(note, now) {
  ensureTab_('Notes', SHEET_SCHEMA.Notes);
  const updates = {
    title: note.title || '',
    body: note.body || '',
    color: note.color || 'yellow',
    pinned: Boolean(note.pinned),
    itemsJson: JSON.stringify(note.items || []),
    updatedAt: now
  };
  if (!updateRowById_('Notes', note.id, updates)) {
    appendRow_('Notes', { id: note.id || Utilities.getUuid(), ...updates });
  }
}

function upsertEventMeta_(body, now) {
  const sheet = ensureTab_('EventMeta', SHEET_SCHEMA.EventMeta);
  const eventKey = String(body.eventKey || '').trim();
  if (!eventKey) return;
  const driver = String(body.driver || '').trim();
  const kidTag = String(body.kidTag || '').trim();
  const notes = String(body.notes || '').trim();

  if (!driver && !kidTag && !notes) {
    if (sheet.getLastRow() >= 2) {
      const data = sheet.getDataRange().getValues();
      const kIdx = data[0].indexOf('eventKey');
      for (let r = data.length - 1; r >= 1; r--) {
        if (String(data[r][kIdx]) === eventKey) {
          sheet.deleteRow(r + 1);
          return;
        }
      }
    }
    return;
  }

  const updates = { driver: driver, kidTag: kidTag, notes: notes, updatedAt: now };
  if (!updateRowByKey_('EventMeta', 'eventKey', eventKey, updates)) {
    appendRow_('EventMeta', { eventKey: eventKey, ...updates });
  }
}

function isAuthorized_(e) {
  return e && e.parameter && e.parameter.token === CONFIG.API_TOKEN;
}

function safeParseJson_(str, fallback) {
  try { return str ? JSON.parse(str) : fallback; } catch (e) { return fallback; }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
