/**
 * Christmas Day Games Manager — Google Apps Script backend
 *
 * 1. Paste this entire file into Code.gs in the Apps Script project.
 * 2. Run setup() once and approve permissions.
 * 3. In Project Settings > Script Properties, add GAMES_ADMIN_PIN with a private PIN.
 * 4. Deploy > Manage deployments > Edit > New version > Deploy.
 *
 * The GitHub Pages frontend uses JSONP requests to this web app.
 */
const DB_PROPERTY = 'GAMES_DATABASE_ID';
const ADMIN_PIN_PROPERTY = 'GAMES_ADMIN_PIN';
const SHEET_NAME = 'Games';
const HEADERS = ['Game ID','Game Name','Created By','Description','Instructions','Number of Players','Equipment Needed','Duration (minutes)','Status','Date Created'];

function getGamesSheet() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(DB_PROPERTY);
  let ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (err) { id = ''; }
  }
  if (!id) {
    ss = SpreadsheetApp.create('Christmas Day Games Database');
    props.setProperty(DB_PROPERTY, ss.getId());
  }
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function setup() {
  const sheet = getGamesSheet();
  Logger.log('Database ready: ' + sheet.getParent().getUrl());
  return sheet.getParent().getUrl();
}

function setAdminPin() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.prompt('Set organiser PIN', 'Choose a private PIN for approving and deleting games.', ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton() !== ui.Button.OK) return;
  const pin = result.getResponseText().trim();
  if (pin.length < 6) throw new Error('Use a PIN or passphrase with at least 6 characters.');
  PropertiesService.getScriptProperties().setProperty(ADMIN_PIN_PROPERTY, pin);
  ui.alert('Organiser PIN saved in Script Properties.');
}

function jsonp_(data, callback) {
  const safeCallback = /^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback || '') ? callback : '';
  const json = JSON.stringify(data);
  if (!safeCallback) {
    return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(safeCallback + '(' + json.replace(/</g, '\\u003c') + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = p.callback || '';
  try {
    const action = p.action || 'getApprovedGames';
    let result;
    if (action === 'getApprovedGames') {
      result = { ok: true, games: readGames_().filter(g => g.status === 'Approved') };
    } else if (action === 'submitGame') {
      result = submitGame_(p);
    } else if (action === 'getGames') {
      requireAdmin_(p.pin);
      result = { ok: true, games: readGames_() };
    } else if (action === 'updateStatus') {
      requireAdmin_(p.pin);
      result = updateStatus_(p.gameId, p.status);
    } else if (action === 'deleteGame') {
      requireAdmin_(p.pin);
      result = deleteGame_(p.gameId);
    } else {
      throw new Error('Unknown action.');
    }
    return jsonp_(result, callback);
  } catch (err) {
    return jsonp_({ ok: false, error: err.message || 'Server error.' }, callback);
  }
}

function submitGame_(p) {
  const name = String(p.name || '').trim();
  const createdBy = String(p.createdBy || '').trim();
  const description = String(p.description || '').trim();
  if (!name || !createdBy || !description) throw new Error('Please complete the game name, your name and description.');
  if (name.length > 100 || createdBy.length > 60 || description.length > 1000) throw new Error('One of the fields is too long.');
  const sheet = getGamesSheet();
  const id = Utilities.getUuid();
  sheet.appendRow([
    id, name, createdBy, description,
    String(p.instructions || '').slice(0,2000),
    String(p.players || '').slice(0,40),
    String(p.equipment || '').slice(0,300),
    String(p.duration || '').slice(0,10),
    'Pending', new Date()
  ]);
  return { ok: true, id: id };
}

function readGames_() {
  const sheet = getGamesSheet();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(row => row[0]).map(row => ({
    id: String(row[0]),
    name: String(row[1] || ''),
    createdBy: String(row[2] || ''),
    description: String(row[3] || ''),
    instructions: String(row[4] || ''),
    players: String(row[5] || ''),
    equipment: String(row[6] || ''),
    duration: String(row[7] || ''),
    status: String(row[8] || 'Pending'),
    created: row[9] instanceof Date ? row[9].toISOString() : String(row[9] || '')
  })).reverse();
}

function requireAdmin_(pin) {
  const saved = PropertiesService.getScriptProperties().getProperty(ADMIN_PIN_PROPERTY);
  if (!saved) throw new Error('Organiser PIN has not been set. Add GAMES_ADMIN_PIN in Project Settings > Script Properties.');
  if (!pin || String(pin) !== saved) throw new Error('Incorrect organiser PIN.');
}

function updateStatus_(gameId, status) {
  if (!['Pending','Approved','Rejected'].includes(status)) throw new Error('Invalid game status.');
  const sheet = getGamesSheet();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(gameId)) {
      sheet.getRange(i + 1, 9).setValue(status);
      return { ok: true };
    }
  }
  throw new Error('Game not found.');
}

function deleteGame_(gameId) {
  const sheet = getGamesSheet();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(gameId)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  throw new Error('Game not found.');
}
