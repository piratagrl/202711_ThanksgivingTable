/**
 * Google Apps Script backend for "Set Your Own Thanksgiving Table"
 * Attach this script to the Google Sheet where Virtual Friendsgiving Showcase
 * entries should be stored.
 */

var SHEET_NAME = 'Friendsgiving Showcase';

function doGet() {
  var lockDate = new Date(2027, 11, 1, 0, 0, 0);
  if (new Date().getTime() >= lockDate.getTime()) {
    return HtmlService.createHtmlOutputFromFile('construction')
      .setTitle('Table Cleared — See You Next Season!')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Set Your Own Thanksgiving Table')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getOrCreateShowcaseSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'ID',
      'Author Name',
      'Tradition Note',
      'Thankful For',
      'Created At',
      'Table Scene JSON'
    ]);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getFriendsgivingEntries() {
  var sheet = getOrCreateShowcaseSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  var values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var entries = [];

  for (var i = values.length - 1; i >= 0; i--) {
    var row = values[i];
    if (!row[0] || !row[5]) continue;
    try {
      entries.push({
        id: String(row[0]),
        authorName: String(row[1] || 'Friend'),
        traditionNote: String(row[2] || ''),
        thankfulText: String(row[3] || ''),
        createdAt: String(row[4] || ''),
        scene: JSON.parse(String(row[5]))
      });
    } catch (err) {
      // Skip malformed rows gracefully
    }
  }

  return entries;
}

function saveFriendsgivingEntry(entry) {
  if (!entry || !entry.authorName || !entry.scene) {
    throw new Error('Name and table spread are required.');
  }

  var sheet = getOrCreateShowcaseSheet_();
  var id = entry.id || ('fg-' + new Date().getTime());
  var createdAt = entry.createdAt || new Date().toISOString();

  sheet.appendRow([
    id,
    String(entry.authorName).slice(0, 60),
    String(entry.traditionNote || '').slice(0, 120),
    String(entry.thankfulText || '').slice(0, 100),
    createdAt,
    JSON.stringify(entry.scene)
  ]);

  try {
    PropertiesService.getUserProperties().setProperty(
      'submittedTable',
      JSON.stringify({
        unlocked: true,
        playerName: String(entry.authorName).slice(0, 60)
      })
    );
  } catch (err) {
    // Ignore if user properties are unavailable
  }

  return {
    id: id,
    authorName: String(entry.authorName).slice(0, 60),
    traditionNote: String(entry.traditionNote || '').slice(0, 120),
    thankfulText: String(entry.thankfulText || '').slice(0, 100),
    createdAt: createdAt,
    scene: entry.scene
  };
}

function getUserUnlockStatus() {
  try {
    var raw = PropertiesService.getUserProperties().getProperty('submittedTable');
    if (raw) {
      var parsed = JSON.parse(raw);
      return {
        unlocked: Boolean(parsed && parsed.unlocked),
        playerName: String((parsed && parsed.playerName) || '')
      };
    }
  } catch (err) {
    // Ignore if user properties are unavailable
  }
  return { unlocked: false, playerName: '' };
}

var LEADERBOARD_SHEET_NAME = 'The Big Gobblers';

function getOrCreateLeaderboardSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(LEADERBOARD_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(LEADERBOARD_SHEET_NAME);
    sheet.appendRow([
      'ID',
      'Player Name',
      'Game',
      'Score',
      'Phase',
      'Created At'
    ]);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getBigGobblersLeaderboard() {
  var sheet = getOrCreateLeaderboardSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  var values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var entries = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0] || !row[2]) continue;
    entries.push({
      id: String(row[0]),
      playerName: String(row[1] || 'Friend'),
      game: String(row[2]) === 'hunt' ? 'hunt' : 'invaders',
      score: Number(row[3]) || 0,
      phase: Number(row[4]) || 1,
      createdAt: String(row[5] || '')
    });
  }

  entries.sort(function (a, b) {
    return b.score - a.score || b.phase - a.phase;
  });

  return entries;
}

function saveBigGobblersScore(entry) {
  if (!entry || !entry.game) {
    throw new Error('Game and score are required.');
  }

  var sheet = getOrCreateLeaderboardSheet_();
  var id = entry.id || ('bg-' + new Date().getTime());
  var createdAt = entry.createdAt || new Date().toISOString();
  var playerName = String(entry.playerName || 'Friend').slice(0, 60);
  var game = entry.game === 'hunt' ? 'hunt' : 'invaders';
  var score = Math.max(0, Math.round(Number(entry.score) || 0));
  var phase = Math.max(1, Math.round(Number(entry.phase) || 1));

  sheet.appendRow([id, playerName, game, score, phase, createdAt]);

  return {
    id: id,
    playerName: playerName,
    game: game,
    score: score,
    phase: phase,
    createdAt: createdAt
  };
}
