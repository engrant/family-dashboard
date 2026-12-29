// ==================== CONFIGURATION ====================
const CONFIG = {
  // 'primary' uses your own default Google Calendar.
  // For Alyssa's shared calendar, paste her Google Calendar ID.
  GRANT_CALENDAR_ID: 'primary',
  ALYSSA_CALENDAR_ID: 'PASTE_ALYSSAS_CALENDAR_ID_HERE',

  // Change this to a long random URL-safe string inside Google Apps Script ONLY.
  // Do NOT commit your real token to a public GitHub repo.
  API_TOKEN: 'CHANGE_ME_TO_A_LONG_RANDOM_STRING',

  // Calendar sync window
  DAYS_BACK: 1,
  DAYS_AHEAD: 35,

  // Skip events marked "Private"
  EXCLUDE_PRIVATE: true
};

// ==================== ONE-TIME SETUP ====================
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schema = {
    Chores:    ['id', 'title', 'assignee', 'done', 'stars', 'updatedAt'],
    Packing:   ['id', 'listName', 'item', 'packed', 'updatedAt'],
    Groceries: ['id', 'category', 'item', 'checked', 'updatedAt'],
    Meals:     ['day', 'meal', 'notes', 'updatedAt'],
    Notes:     ['id', 'title', 'body', 'color', 'pinned', 'itemsJson', 'updatedAt']
  };

  Object.entries(schema).forEach(([name, headers]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  });

  const mealsSheet = ss.getSheetByName('Meals');
  if (mealsSheet.getLastRow() === 1) {
    const days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
    const now = new Date().toISOString();
    mealsSheet.getRange(2, 1, days.length, 4).setValues(days.map(d => [d, '', '', now]));
  }
}

// ==================== API ENDPOINTS ====================
function doGet(e) {
  if (!isAuthorized_(e)) return jsonResponse_({ error: 'Unauthorized' });

  const payload = {
    updatedAt: new Date().toISOString(),
    events: getMergedEvents_(),
    chores: readTab_('Chores'),
    packing: readTab_('Packing'),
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
      case 'toggleChore':
        updateRowById_('Chores', body.id, { done: Boolean(body.done), updatedAt: now });
        break;
      case 'resetChores':
        resetColumn_('Chores', 'done', false);
        break;
      case 'addChore':
        appendRow_('Chores', {
          id: body.id || Utilities.getUuid(),
          title: body.title,
          assignee: body.assignee || 'Family',
          done: false,
          stars: Number(body.stars || 1),
          updatedAt: now
        });
        break;
      case 'togglePacking':
        updateRowById_('Packing', body.id, { packed: Boolean(body.packed), updatedAt: now });
        break;
      case 'addPacking':
        appendRow_('Packing', {
          id: body.id || Utilities.getUuid(),
          listName: body.listName || 'General',
          item: body.item,
          packed: false,
          updatedAt: now
        });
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

// ==================== SHEET HELPERS ====================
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
  updateRowByKey_(tabName, 'id', id, updates);
}

function updateRowByKey_(tabName, keyCol, keyVal, updates) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const keyIdx = headers.indexOf(keyCol);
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
  const allowedTabs = ['Chores', 'Packing', 'Groceries', 'Notes'];
  if (!allowedTabs.includes(tabName)) return;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  const data = sheet.getDataRange().getValues();
  const idIdx = data[0].indexOf('id');
  for (let r = data.length - 1; r >= 1; r--) {
    if (String(data[r][idIdx]) === String(id)) {
      sheet.deleteRow(r + 1);
      return;
    }
  }
}

function resetColumn_(tabName, colName, value) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const cIdx = headers.indexOf(colName);
  if (cIdx === -1) return;
  sheet.getRange(2, cIdx + 1, lastRow - 1, 1).setValue(value);
}

function upsertNote_(note, now) {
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
