const DB_PROPERTY = 'GAMES_DATABASE_ID';
const ADMIN_PIN = '123';
const SHEET_NAME = 'Games';
const RESULTS_SHEET_NAME = 'Results';
const RESULTS_HEADERS = ['Result ID','Game ID','Game Name','Winner / Team','Score / Outcome','Notes','Date Created'];
const HEADERS = ['Game ID','Game Name','Added By','Description','Instructions','Number of Players','Equipment Needed','Duration (minutes)','Status','Date Created'];

const GAME_STATUSES = ['Planned','Ready','Playing','Completed'];

function getGamesSheet() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(DB_PROPERTY);
  let ss;

  if (id) {
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (error) {
      id = '';
    }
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
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }

  return sheet;
}

function setup() {
  const sheet = getGamesSheet();
  const url = sheet.getParent().getUrl();
  Logger.log('Database ready: ' + url);
  return url;
}

function jsonp_(data, callback) {
  const valid = /^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback || '');
  const json = JSON.stringify(data).replace(/</g, '\\u003c');

  if (!valid) {
    return ContentService.createTextOutput(json)
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(callback + '(' + json + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = p.callback || '';

  try {
    // Accept both the current `action` parameter and older `command` / `cmd` clients.
    const action = String(p.action || p.command || p.cmd || 'getGames').trim();
    let result;

    requireAdmin_(p.pin);

    if (action === 'getGames') {
      result = { ok: true, games: readGames_() };
    } else if (action === 'addGame') {
      result = addGame_(p);
    } else if (action === 'updateStatus') {
      result = updateStatus_(p.gameId, p.status);
    } else if (action === 'getResults') {
      result = { ok: true, results: readResults_(p.gameId) };
    } else if (action === 'saveResult') {
      result = saveResult_(p);
    } else if (action === 'deleteGame') {
      result = deleteGame_(p.gameId);
    } else {
      throw new Error('Unknown command: ' + action + '. Supported commands: getGames, addGame, updateStatus, getResults, saveResult, deleteGame.');
    }

    return jsonp_(result, callback);
  } catch (error) {
    return jsonp_({
      ok: false,
      error: error.message || 'Server error.'
    }, callback);
  }
}

function requireAdmin_(pin) {
  if (String(pin || '') !== ADMIN_PIN) {
    throw new Error('Incorrect organiser PIN.');
  }
}

function addGame_(p) {
  const name = String(p.name || '').trim();
  const description = String(p.description || '').trim();

  if (!name) throw new Error('Enter a game name.');
  if (name.length > 100) throw new Error('Game name is too long.');
  if (description.length > 1000) throw new Error('Description is too long.');

  const sheet = getGamesSheet();
  const id = Utilities.getUuid();

  sheet.appendRow([
    id,
    name,
    String(p.addedBy || 'Organiser').slice(0, 60),
    description,
    String(p.instructions || '').slice(0, 2000),
    String(p.players || '').slice(0, 40),
    String(p.equipment || '').slice(0, 300),
    String(p.duration || '').slice(0, 10),
    'Planned',
    new Date()
  ]);

  return { ok: true, id: id };
}

function readGames_() {
  const sheet = getGamesSheet();
  const values = sheet.getDataRange().getValues();

  if (values.length < 2) return [];

  return values.slice(1)
    .filter(function(row) { return row[0]; })
    .map(function(row) {
      let status = String(row[8] || 'Planned');
      if (status === 'Approved' || status === 'Pending') status = 'Planned';

      return {
        id: String(row[0]),
        name: String(row[1] || ''),
        addedBy: String(row[2] || ''),
        description: String(row[3] || ''),
        instructions: String(row[4] || ''),
        players: String(row[5] || ''),
        equipment: String(row[6] || ''),
        duration: String(row[7] || ''),
        status: status,
        created: row[9] instanceof Date ? row[9].toISOString() : String(row[9] || '')
      };
    })
    .reverse();
}

function updateStatus_(gameId, status) {
  if (GAME_STATUSES.indexOf(status) === -1) {
    throw new Error('Choose Planned, Ready, Playing or Completed.');
  }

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


function getResultsSheet_() {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(DB_PROPERTY));
  let sheet = ss.getSheetByName(RESULTS_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(RESULTS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(RESULTS_HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, RESULTS_HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function saveResult_(p) {
  const gameId = String(p.gameId || '').trim();
  const winner = String(p.winner || '').trim().slice(0, 100);
  const score = String(p.score || '').trim().slice(0, 100);
  const notes = String(p.notes || '').trim().slice(0, 1000);
  if (!gameId) throw new Error('Choose a game first.');
  if (!winner && !score && !notes) throw new Error('Enter a winner, score or notes before saving.');
  const games = readGames_();
  const game = games.find(item => item.id === gameId);
  if (!game) throw new Error('Game not found.');
  getResultsSheet_().appendRow([Utilities.getUuid(), gameId, game.name, winner, score, notes, new Date()]);
  return { ok: true };
}

function readResults_(gameId) {
  const sheet = getResultsSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(row => String(row[1]) === String(gameId)).map(row => ({
    id: String(row[0]), gameId: String(row[1]), gameName: String(row[2] || ''),
    winner: String(row[3] || ''), score: String(row[4] || ''), notes: String(row[5] || ''),
    created: row[6] instanceof Date ? row[6].toISOString() : String(row[6] || '')
  })).reverse();
}
