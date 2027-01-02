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

  // Optional: paste your school's Nutrislice menu webpage URL inside Apps Script ONLY
  // (e.g. 'https://YOUR_DISTRICT.nutrislice.com/menu/YOUR_SCHOOL/lunch')
  // Leave blank to configure it from the dashboard Settings modal instead.
  NUTRISLICE_MENU_URL: '',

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
  Meals:        ['day', 'meal', 'notes', 'metaJson', 'updatedAt'],
  Recipes:      ['id', 'title', 'url', 'ingredientsJson', 'notes', 'favorite', 'updatedAt'],
  SchoolMenus:  ['date', 'main', 'sides', 'noSchool', 'source', 'updatedAt'],
  LunchChoices: ['date', 'daughter', 'son', 'daughterPacked', 'sonPacked', 'updatedAt'],
  Notes:        ['id', 'title', 'body', 'color', 'pinned', 'itemsJson', 'updatedAt'],
  Maintenance:  ['id', 'title', 'category', 'notes', 'lastDone', 'nextDue', 'metaJson', 'updatedAt'],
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
    mealsSheet.getRange(2, 1, days.length, 5).setValues(days.map(d => [d, '', '', '{}', now]));
  }
}

// Run this once in the Apps Script Editor to authorize UrlFetchApp (external requests)
// and verify your Nutrislice menu pull in the Execution Log.
function authorizeAndTestNutrislice() {
  const url = String(CONFIG.NUTRISLICE_MENU_URL || '').trim();
  if (!url || url.includes('YOUR_')) {
    // Still touch UrlFetchApp with a harmless public check so Google prompts for UrlFetch permission
    UrlFetchApp.fetch('https://api.open-meteo.com/v1/forecast?latitude=35.2271&longitude=-80.8431&current=temperature_2m', { muteHttpExceptions: true });
    Logger.log('UrlFetchApp permission authorized! Paste your Nutrislice URL in CONFIG.NUTRISLICE_MENU_URL or in Dashboard Settings.');
    return;
  }
  const menus = fetchNutrisliceForDates_(url, null, new Date().toISOString());
  Logger.log('Fetched ' + menus.length + ' menu days: ' + JSON.stringify(menus, null, 2));
}

// ==================== API ENDPOINTS ====================
function doGet(e) {
  if (!isAuthorized_(e)) return jsonResponse_({ error: 'Unauthorized' });

  // Opportunistically refresh Nutrislice menu at most once every 6 hours if configured in CONFIG
  if (CONFIG.NUTRISLICE_MENU_URL && !String(CONFIG.NUTRISLICE_MENU_URL).includes('YOUR_')) {
    try {
      const cache = CacheService.getScriptCache();
      if (!cache.get('nutrislice_synced_v1')) {
        fetchNutrisliceForDates_(CONFIG.NUTRISLICE_MENU_URL, null, new Date().toISOString());
        cache.put('nutrislice_synced_v1', '1', 21600);
      }
    } catch (err) {
      // Never block dashboard sync if school menu host is temporarily unreachable
    }
  }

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
    meals: readTab_('Meals').map(m => ({
      ...m,
      day: normalizeDateOrDayKey_(m.day),
      meta: safeParseJson_(m.metaJson, {})
    })),
    recipes: readRecipesForGet_(),
    schoolMenus: readTab_('SchoolMenus').map(sm => ({
      date: formatSheetDateKey_(sm.date),
      main: String(sm.main || ''),
      sides: String(sm.sides || ''),
      noSchool: isTruthy_(sm.noSchool),
      source: String(sm.source || ''),
      updatedAt: sm.updatedAt || ''
    })).filter(sm => Boolean(sm.date)),
    lunchChoices: readTab_('LunchChoices').map(lc => ({
      date: formatSheetDateKey_(lc.date),
      daughter: String(lc.daughter || ''),
      son: String(lc.son || ''),
      daughterPacked: isTruthy_(lc.daughterPacked),
      sonPacked: isTruthy_(lc.sonPacked),
      updatedAt: lc.updatedAt || ''
    })).filter(lc => Boolean(lc.date)),
    notes: readTab_('Notes').map(n => ({
      ...n,
      items: safeParseJson_(n.itemsJson, [])
    })),
    maintenance: readTab_('Maintenance').map(m => ({
      id: String(m.id || ''),
      title: String(m.title || ''),
      category: String(m.category || 'General'),
      notes: String(m.notes || ''),
      lastDone: formatSheetDateKey_(m.lastDone),
      nextDue: formatSheetDateKey_(m.nextDue),
      meta: safeParseJson_(m.metaJson, {}),
      updatedAt: m.updatedAt || ''
    })).filter(m => Boolean(m.title))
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
    let extra = {};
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
        upsertMeal_(body, now);
        break;
      case 'saveRecipe':
        extra.recipe = upsertRecipe_(body.recipe || body, now);
        break;
      case 'importRecipeUrl': {
        const parsedRecipe = importRecipeFromUrl_(body.url);
        if (body.save === false) {
          extra.recipe = parsedRecipe;
        } else {
          const savedRec = upsertRecipe_(parsedRecipe, now);
          extra.recipe = savedRec;
          extra.summary = 'Saved "' + savedRec.title + '" (' + (savedRec.ingredients || []).length + ' ingredients) to Family Recipes!';
        }
        break;
      }
      case 'saveSchoolMenuBatch':
        upsertSchoolMenuBatch_(body.menus || [], now);
        break;
      case 'fetchNutrisliceMenu': {
        const targetUrl = String(body.menuUrl || CONFIG.NUTRISLICE_MENU_URL || '').trim();
        if (!targetUrl || targetUrl.includes('YOUR_')) {
          return jsonResponse_({ error: 'No Nutrislice menu URL configured.' });
        }
        const fetched = fetchNutrisliceForDates_(targetUrl, body.dates || null, now);
        extra.menus = fetched;
        break;
      }
      case 'saveLunchChoice':
        upsertLunchChoice_(body, now);
        break;
      case 'saveNote':
        upsertNote_(body.note, now);
        break;
      case 'saveMaintenance':
        upsertMaintenance_(body.item || body, now);
        break;
      case 'saveEventMeta':
        upsertEventMeta_(body, now);
        break;
      default:
        return jsonResponse_({ error: 'Unknown action: ' + body.action });
    }
    return jsonResponse_({ ok: true, updatedAt: now, ...extra });
  } catch (err) {
    return jsonResponse_({ error: String(err && err.message ? err.message : err) });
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

// ==================== NUTRISLICE MENU IMPORT ====================
function parseNutrisliceUrl_(rawUrl) {
  let url = String(rawUrl || '').trim();
  if (!url) return null;
  if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
  // Direct API URL: https://{district}.api.nutrislice.com/menu/api/weeks/school/{school}/menu-type/{menuType}/...
  let m = url.match(/^https?:\/\/([a-z0-9-]+)\.api\.nutrislice\.com\/menu\/api\/weeks\/school\/([a-z0-9-]+)\/menu-type\/([a-z0-9-]+)/i);
  if (m) {
    return { district: m[1].toLowerCase(), school: m[2].toLowerCase(), menuType: m[3].toLowerCase() };
  }
  // Standard web URL: https://{district}.nutrislice.com/menu/{school}/{menuType}[/{date}]
  m = url.match(/^https?:\/\/([a-z0-9-]+)\.(?:api\.)?nutrislice\.com\/(?:print-menu|menu)\/([a-z0-9-]+)\/([a-z0-9-]+)/i);
  if (m && m[2].toLowerCase() !== 'api') {
    return { district: m[1].toLowerCase(), school: m[2].toLowerCase(), menuType: m[3].toLowerCase() };
  }
  return null;
}

function fetchNutrisliceForDates_(menuUrl, datesArg, now) {
  const parsedUrl = parseNutrisliceUrl_(menuUrl);
  if (!parsedUrl) {
    throw new Error('Could not parse Nutrislice URL. Use format https://DISTRICT.nutrislice.com/menu/SCHOOL/MENU-TYPE');
  }

  let anchorDates = [];
  if (Array.isArray(datesArg) && datesArg.length) {
    anchorDates = datesArg.map(d => String(d).trim()).filter(Boolean);
  } else {
    const today = new Date();
    const tz = Session.getScriptTimeZone() || 'America/New_York';
    for (let w = 0; w < 3; w++) {
      const d = new Date(today.getTime() + w * 7 * 86400000);
      anchorDates.push(Utilities.formatDate(d, tz, 'yyyy-MM-dd'));
    }
  }

  const byDate = {};
  let okCount = 0;
  let lastHttpErr = '';
  anchorDates.forEach(dateStr => {
    const parts = dateStr.split('-');
    if (parts.length !== 3) return;
    const apiUrl = 'https://' + parsedUrl.district + '.api.nutrislice.com/menu/api/weeks/school/' +
      encodeURIComponent(parsedUrl.school) + '/menu-type/' + encodeURIComponent(parsedUrl.menuType) +
      '/' + parts[0] + '/' + parts[1] + '/' + parts[2] + '/?format=json';
    const resp = UrlFetchApp.fetch(apiUrl, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        'Accept': 'application/json',
        'User-Agent': 'Mozilla/5.0 (compatible; FamilyDashboard/1.0)'
      }
    });
    const code = resp.getResponseCode();
    if (code !== 200) {
      lastHttpErr = 'HTTP ' + code + ' for ' + parsedUrl.school + '/' + parsedUrl.menuType;
      return;
    }
    okCount++;
    const json = safeParseJson_(resp.getContentText(), null);
    if (!json || !Array.isArray(json.days)) return;
    parseNutrisliceWeekJson_(json).forEach(entry => {
      byDate[entry.date] = entry;
    });
  });

  if (okCount === 0 && lastHttpErr) {
    throw new Error('Nutrislice request failed (' + lastHttpErr + '). Check your school & menu-type URL.');
  }

  const menus = Object.values(byDate).sort((a, b) => a.date.localeCompare(b.date));
  if (menus.length) {
    upsertSchoolMenuBatch_(menus, now);
  }
  return menus;
}

function isNutrisliceNoise_(name, section) {
  const n = String(name || '').toLowerCase();
  const s = String(section || '').toLowerCase();
  if (/milk|condiment|beverage|drink/.test(s)) return true;
  if (/\bmilk\b/.test(n) && !/milkshake/.test(n)) return true;
  if (/^(ketchup|mustard|mayonnaise|mayo|ranch|dressing|bbq sauce|hot sauce|syrup|butter|margarine|sour cream|taco sauce|salsa packet)\b/.test(n)) return true;
  return false;
}

function parseNutrisliceWeekJson_(json) {
  const parsedDays = [];
  const entreeFreq = {};
  const sideFreq = {};
  let schoolDayCount = 0;

  (json.days || []).forEach(day => {
    if (!day || !day.date) return;
    const items = Array.isArray(day.menu_items) ? day.menu_items : [];
    if (!items.length) return;

    let currentSection = '';
    let holidayText = '';
    const entrees = [];
    const sides = [];
    const fallbackFoods = [];

    items.forEach(item => {
      if (!item) return;
      if (item.is_section_title) {
        currentSection = String(item.text || '').trim();
        return;
      }
      if (item.is_holiday) {
        holidayText = String(item.text || 'No School').trim();
        return;
      }
      if (!item.food && item.text) {
        const txt = String(item.text).trim();
        if (/no school|holiday|break|workday|closed|teacher/i.test(txt)) {
          holidayText = holidayText || txt;
        }
        return;
      }
      if (!item.food || !item.food.name) return;
      const name = String(item.food.name).trim();
      const cat = String(item.food.food_category || '').toLowerCase();
      if (!name || isNutrisliceNoise_(name, currentSection)) return;
      if (cat === 'milk' || cat === 'beverage' || cat === 'condiment') return;

      if (fallbackFoods.indexOf(name) === -1) fallbackFoods.push(name);

      const secLower = currentSection.toLowerCase();
      const isEntreeCat = /entree|main|pizza|sandwich|hot/.test(cat) || /entree|main|lunch|choice|hot|featured/.test(secLower);
      const isSideCat = /side|veg|fruit|salad|grain|bread|dessert/.test(cat) || /side|veg|fruit|salad|grain|extra/.test(secLower);

      if (isEntreeCat && !isSideCat) {
        if (entrees.indexOf(name) === -1) entrees.push(name);
      } else if (isSideCat) {
        if (sides.indexOf(name) === -1) sides.push(name);
      }
    });

    if (holidayText && !entrees.length && !fallbackFoods.length) {
      parsedDays.push({ date: String(day.date), holidayText: holidayText, entrees: [], sides: [], fallbackFoods: [] });
      return;
    }

    const baseEntrees = entrees.length ? entrees : fallbackFoods;
    if (!baseEntrees.length && !sides.length) return;

    schoolDayCount++;
    baseEntrees.forEach(n => { entreeFreq[n] = (entreeFreq[n] || 0) + 1; });
    sides.forEach(n => { sideFreq[n] = (sideFreq[n] || 0) + 1; });
    parsedDays.push({ date: String(day.date), holidayText: '', entrees: baseEntrees, sides: sides });
  });

  // Items appearing on >=4 days of a 4-5 day school week are standing daily alternates (e.g. Yogurt Bag, Hummus, Raisels)
  const repeatThreshold = schoolDayCount >= 4 ? 4 : 99;
  const out = [];
  parsedDays.forEach(pd => {
    if (pd.holidayText) {
      out.push({ date: pd.date, main: pd.holidayText, sides: '', noSchool: true, source: 'nutrislice' });
      return;
    }
    const rotatingEntrees = pd.entrees.filter(n => (entreeFreq[n] || 0) < repeatThreshold);
    const pickedEntrees = (rotatingEntrees.length ? rotatingEntrees : pd.entrees).slice(0, 4);

    const rotatingSides = pd.sides.filter(n => pickedEntrees.indexOf(n) === -1 && (sideFreq[n] || 0) < repeatThreshold);
    const allSides = pd.sides.filter(n => pickedEntrees.indexOf(n) === -1);
    const pickedSides = (rotatingSides.length ? rotatingSides : allSides).slice(0, 4);

    out.push({
      date: pd.date,
      main: pickedEntrees.join(' / '),
      sides: pickedSides.join(', '),
      noSchool: false,
      source: 'nutrislice'
    });
  });
  return out;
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
  const target = normalizeDateOrDayKey_(keyVal);
  for (let r = 1; r < data.length; r++) {
    if (normalizeDateOrDayKey_(data[r][keyIdx]) === target) {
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
  const allowedTabs = ['Chores', 'Packing', 'PackingLists', 'Groceries', 'Recipes', 'Notes', 'Maintenance'];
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

function upsertMeal_(body, now) {
  ensureTab_('Meals', SHEET_SCHEMA.Meals);
  const key = normalizeDateOrDayKey_(body.day);
  if (!key) return;
  const updates = {
    meal: body.meal || '',
    notes: body.notes || '',
    metaJson: JSON.stringify(body.meta || {}),
    updatedAt: now
  };
  if (!updateRowByKey_('Meals', 'day', key, updates)) {
    appendRow_('Meals', { day: "'" + key, ...updates });
  }
}

function readRecipesForGet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Recipes');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const idIdx = headers.indexOf('id');
  const titleIdx = headers.indexOf('title');
  const urlIdx = headers.indexOf('url');
  const ingIdx = headers.indexOf('ingredientsJson');
  const notesIdx = headers.indexOf('notes');
  const favIdx = headers.indexOf('favorite');
  const updIdx = headers.indexOf('updatedAt');
  const out = [];

  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const title = titleIdx !== -1 ? String(row[titleIdx] || '').trim() : '';
    if (!title) continue;
    let id = idIdx !== -1 ? String(row[idIdx] || '').trim() : '';
    if (!id) {
      id = Utilities.getUuid();
      if (idIdx !== -1) {
        try { sheet.getRange(r + 1, idIdx + 1).setValue(id); } catch (e) {}
      }
    }
    out.push({
      id: id,
      title: title,
      url: urlIdx !== -1 ? String(row[urlIdx] || '').trim() : '',
      ingredients: parseRecipeIngredientsCell_(ingIdx !== -1 ? row[ingIdx] : ''),
      notes: notesIdx !== -1 ? String(row[notesIdx] || '').trim() : '',
      favorite: favIdx !== -1 ? isTruthy_(row[favIdx]) : false,
      updatedAt: updIdx !== -1 ? (row[updIdx] || '') : ''
    });
  }
  return out;
}

function parseRecipeIngredientsCell_(raw) {
  if (!raw) return [];
  let parsed = null;
  if (Array.isArray(raw)) {
    parsed = raw;
  } else if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return [];
    if (trimmed.charAt(0) === '[' || trimmed.charAt(0) === '{') {
      try {
        const j = JSON.parse(trimmed);
        if (Array.isArray(j)) parsed = j;
      } catch (e) {}
    }
    if (!parsed) {
      // Support human-readable lists added manually or by Gemini (newlines, semicolons, or commas)
      const parts = /[\r\n;]/.test(trimmed)
        ? trimmed.split(/[\r\n;]+/)
        : trimmed.split(',');
      parsed = parts;
    }
  } else {
    return [];
  }

  const out = [];
  for (let i = 0; i < parsed.length; i++) {
    const item = parsed[i];
    if (item && typeof item === 'object') {
      const textVal = String(item.item || item.name || item.text || '').trim();
      if (!textVal) continue;
      const qtyVal = String(item.qty || '').trim();
      const label = qtyVal && textVal.toLowerCase().indexOf(qtyVal.toLowerCase()) === -1
        ? (qtyVal + ' ' + textVal)
        : textVal;
      out.push({
        item: label,
        category: String(item.category || '').trim()
      });
    } else if (typeof item === 'string') {
      const cleaned = item.replace(/^[\s\-*•·\u2022]+/, '').replace(/^\d+[.)]\s+/, '').trim();
      if (!cleaned) continue;
      out.push({ item: cleaned, category: '' });
    }
  }
  return out;
}

function upsertRecipe_(recipe, now) {
  ensureTab_('Recipes', SHEET_SCHEMA.Recipes);
  const id = String(recipe.id || '').trim() || Utilities.getUuid();
  const title = String(recipe.title || 'Recipe').trim() || 'Recipe';
  const url = String(recipe.url || '').trim();
  const ingredients = parseRecipeIngredientsCell_(recipe.ingredients !== undefined ? recipe.ingredients : recipe.ingredientsJson);
  const notes = String(recipe.notes || '').trim();
  const favorite = Boolean(recipe.favorite);
  const updates = {
    title: title,
    url: url,
    ingredientsJson: JSON.stringify(ingredients),
    notes: notes,
    favorite: favorite,
    updatedAt: now
  };
  if (!recipe.id || !updateRowById_('Recipes', id, updates)) {
    appendRow_('Recipes', { id: id, ...updates });
  }
  return {
    id: id,
    title: title,
    url: url,
    ingredients: ingredients,
    notes: notes,
    favorite: favorite,
    updatedAt: now
  };
}

function importRecipeFromUrl_(rawUrl) {
  let url = String(rawUrl || '').trim();
  if (!url) throw new Error('Please provide a recipe URL.');
  if (!/^https?:\/\//i.test(url)) {
    if (/^[a-z0-9.-]+\.[a-z]{2,}/i.test(url)) {
      url = 'https://' + url;
    } else {
      throw new Error('Recipe URL must start with http:// or https://');
    }
  }
  const resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
      'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8'
    }
  });
  const code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('Website returned HTTP ' + code + '. Some sites block automated fetches — try pasting the recipe text instead.');
  }
  const html = resp.getContentText() || '';
  return extractRecipeFromHtml_(html, url);
}

function extractRecipeFromHtml_(html, url) {
  const scriptRe = /<script\b[^>]*type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi;
  const candidates = [];
  let m;

  while ((m = scriptRe.exec(html)) !== null) {
    const rawJson = (m[1] || '').trim();
    if (!rawJson) continue;
    try {
      const parsed = JSON.parse(rawJson);
      collectSchemaRecipes_(parsed, candidates);
    } catch (e) {
      // Retry after stripping invalid control chars inside JSON-LD blocks
      try {
        const cleaned = rawJson.replace(/[\u0000-\u0019]+/g, ' ');
        collectSchemaRecipes_(JSON.parse(cleaned), candidates);
      } catch (e2) {}
    }
  }

  let best = null;
  for (let i = 0; i < candidates.length; i++) {
    const c = candidates[i];
    if (!best) {
      best = c;
    } else {
      const cIng = Array.isArray(c.recipeIngredient) ? c.recipeIngredient.length : 0;
      const bIng = Array.isArray(best.recipeIngredient) ? best.recipeIngredient.length : 0;
      if (cIng > bIng) best = c;
    }
  }

  if (best) {
    const title = decodeHtmlEntities_(String(best.name || best.headline || '')).trim() || extractFallbackTitle_(html) || 'Imported Recipe';
    const rawIngs = best.recipeIngredient || best.ingredients || [];
    const ingList = Array.isArray(rawIngs) ? rawIngs : [rawIngs];
    const ingredients = [];
    for (let j = 0; j < ingList.length; j++) {
      const txt = decodeHtmlEntities_(String(ingList[j] || '')).replace(/\s+/g, ' ').trim();
      if (txt) ingredients.push({ item: txt, category: '' });
    }

    const metaParts = [];
    const prep = parseIsoDuration_(best.prepTime);
    const cook = parseIsoDuration_(best.cookTime);
    const total = parseIsoDuration_(best.totalTime);
    if (total) {
      metaParts.push('Total: ' + total);
    } else {
      if (prep) metaParts.push('Prep: ' + prep);
      if (cook) metaParts.push('Cook: ' + cook);
    }
    if (best.recipeYield) {
      const y = Array.isArray(best.recipeYield) ? best.recipeYield[0] : best.recipeYield;
      const yClean = decodeHtmlEntities_(String(y || '')).trim();
      if (yClean) metaParts.push('Serves: ' + yClean);
    }

    return {
      id: '',
      title: title,
      url: url,
      ingredients: ingredients,
      notes: metaParts.join(' · '),
      favorite: false
    };
  }

  const fallbackTitle = extractFallbackTitle_(html) || 'Saved Recipe';
  return {
    id: '',
    title: fallbackTitle,
    url: url,
    ingredients: [],
    notes: 'Link saved (site did not publish structured recipe ingredients — add or paste ingredients anytime).',
    favorite: false
  };
}

function collectSchemaRecipes_(node, out) {
  if (!node || typeof node !== 'object') return;
  if (Array.isArray(node)) {
    for (let i = 0; i < node.length; i++) collectSchemaRecipes_(node[i], out);
    return;
  }
  const t = node['@type'];
  let isRecipe = false;
  if (typeof t === 'string') {
    isRecipe = /(^|\/)recipe$/i.test(t.trim());
  } else if (Array.isArray(t)) {
    isRecipe = t.some(x => typeof x === 'string' && /(^|\/)recipe$/i.test(x.trim()));
  }
  if (isRecipe) out.push(node);
  if (node['@graph']) collectSchemaRecipes_(node['@graph'], out);
  if (node.mainEntity) collectSchemaRecipes_(node.mainEntity, out);
}

function extractFallbackTitle_(html) {
  const og = html.match(/<meta[^>]+property=["']og:title["'][^>]+content=["']([^"']+)["']/i)
    || html.match(/<meta[^>]+content=["']([^"']+)["'][^>]+property=["']og:title["']/i);
  if (og && og[1]) return decodeHtmlEntities_(og[1]).trim();
  const t = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  if (t && t[1]) return decodeHtmlEntities_(t[1]).replace(/\s+/g, ' ').trim();
  return '';
}

function parseIsoDuration_(val) {
  if (!val) return '';
  const s = String(val).trim().toUpperCase();
  const m = s.match(/^P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/);
  if (!m) return '';
  const days = parseInt(m[1] || '0', 10);
  const hrs = parseInt(m[2] || '0', 10) + (days * 24);
  const mins = parseInt(m[3] || '0', 10);
  const parts = [];
  if (hrs > 0) parts.push(hrs + (hrs === 1 ? ' hr' : ' hrs'));
  if (mins > 0) parts.push(mins + ' min');
  return parts.join(' ');
}

function decodeHtmlEntities_(str) {
  if (!str) return '';
  return String(str)
    .replace(/&amp;/gi, '&')
    .replace(/&quot;/gi, '"')
    .replace(/&#0*39;|&apos;/gi, "'")
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&frac12;/gi, '1/2')
    .replace(/&frac14;/gi, '1/4')
    .replace(/&frac34;/gi, '3/4')
    .replace(/&frac13;/gi, '1/3')
    .replace(/&frac23;/gi, '2/3')
    .replace(/&ndash;/gi, '-')
    .replace(/&mdash;/gi, ' - ')
    .replace(/&deg;/gi, '°')
    .replace(/&#x([0-9a-f]+);/gi, (_, hex) => {
      try { return String.fromCodePoint(parseInt(hex, 16)); } catch (e) { return ''; }
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      try { return String.fromCodePoint(parseInt(dec, 10)); } catch (e) { return ''; }
    });
}

function upsertSchoolMenuBatch_(menus, now) {
  if (!Array.isArray(menus) || !menus.length) return;
  ensureTab_('SchoolMenus', SHEET_SCHEMA.SchoolMenus);
  menus.forEach(item => {
    const dateKey = formatSheetDateKey_(item.date);
    if (!dateKey) return;
    const updates = {
      main: String(item.main || '').trim(),
      sides: String(item.sides || '').trim(),
      noSchool: Boolean(item.noSchool),
      source: String(item.source || 'manual'),
      updatedAt: now
    };
    if (!updateRowByKey_('SchoolMenus', 'date', dateKey, updates)) {
      appendRow_('SchoolMenus', { date: "'" + dateKey, ...updates });
    }
  });
}

function upsertLunchChoice_(body, now) {
  ensureTab_('LunchChoices', SHEET_SCHEMA.LunchChoices);
  const dateKey = formatSheetDateKey_(body.date);
  if (!dateKey) return;
  const updates = {
    daughter: String(body.daughter || '').trim(),
    son: String(body.son || '').trim(),
    daughterPacked: Boolean(body.daughterPacked),
    sonPacked: Boolean(body.sonPacked),
    updatedAt: now
  };
  if (!updateRowByKey_('LunchChoices', 'date', dateKey, updates)) {
    appendRow_('LunchChoices', { date: "'" + dateKey, ...updates });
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

function upsertMaintenance_(item, now) {
  ensureTab_('Maintenance', SHEET_SCHEMA.Maintenance);
  const lastDone = formatSheetDateKey_(item.lastDone);
  const nextDue = formatSheetDateKey_(item.nextDue);
  const updates = {
    title: String(item.title || '').trim() || 'Maintenance Task',
    category: String(item.category || 'Inside').trim(),
    notes: String(item.notes || '').trim(),
    lastDone: lastDone ? ("'" + lastDone) : '',
    nextDue: nextDue ? ("'" + nextDue) : '',
    metaJson: JSON.stringify(item.meta || {}),
    updatedAt: now
  };
  if (!item.id || !updateRowById_('Maintenance', item.id, updates)) {
    appendRow_('Maintenance', { id: item.id || Utilities.getUuid(), ...updates });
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

function formatSheetDateKey_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    const tz = Session.getScriptTimeZone() || 'America/New_York';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val).trim().replace(/^'/, '');
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : '';
}

function normalizeDateOrDayKey_(val) {
  const d = formatSheetDateKey_(val);
  if (d) return d;
  return String(val || '').trim().replace(/^'/, '');
}

function isTruthy_(val) {
  return val === true || val === 'true' || val === 'TRUE' || val === 1 || val === '1';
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
