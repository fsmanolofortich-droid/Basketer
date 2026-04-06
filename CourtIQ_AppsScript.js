// ============================================================
// CourtIQ — Basketball Player Profiling System
// Google Apps Script Web App Backend
// ============================================================
// SETUP INSTRUCTIONS:
//  1. Open Google Sheets — create a new spreadsheet
//  2. Name the first sheet: "Players"
//  3. In Google Sheets, click Extensions → Apps Script
//  4. Paste this entire file into the editor
//  5. Save, then Deploy → New deployment → Web App
//  6. Set "Who has access" to "Anyone" (or your domain)
//  7. Copy the Web App URL and paste it into CourtIQ
// ============================================================

const SHEET_NAME = "Players";
const SPREADSHEET_ID = ""; // Optional: leave blank to use active spreadsheet

// Column headers — must match spreadsheet column order exactly
const COLUMNS = [
  "ID", "Name", "Age", "Height", "Weight", "Position",
  "Jersey", "Team", "PhotoUrl",
  "PPG", "APG", "RPG", "SPG", "BPG",
  "FG", "3PT", "FT",
  "Shooting", "Defense", "Passing", "Speed", "Strength", "IQ",
  "Timestamp"
];

// ─── HELPERS ──────────────────────────────────────────────────────────────────

function getSheet() {
  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(COLUMNS);
    sheet.getRange(1, 1, 1, COLUMNS.length)
      .setBackground("#0d1420")
      .setFontColor("#00f0a0")
      .setFontWeight("bold");
  }
  return sheet;
}

function rowToPlayer(row) {
  return {
    id:        row[0],
    name:      row[1],
    age:       row[2],
    height:    row[3],
    weight:    row[4],
    position:  row[5],
    jersey:    row[6],
    team:      row[7],
    photoUrl:  row[8],
    ppg:       row[9],
    apg:       row[10],
    rpg:       row[11],
    spg:       row[12],
    bpg:       row[13],
    fg:        row[14],
    pt3:       row[15],
    ft:        row[16],
    shooting:  row[17],
    defense:   row[18],
    passing:   row[19],
    speed:     row[20],
    strength:  row[21],
    iq:        row[22],
    timestamp: row[23],
  };
}

function playerToRow(p) {
  return [
    p.id        || generateId(),
    p.name      || "",
    p.age       || "",
    p.height    || "",
    p.weight    || "",
    p.position  || "",
    p.jersey    || "",
    p.team      || "",
    p.photoUrl  || "",
    p.ppg       || 0,
    p.apg       || 0,
    p.rpg       || 0,
    p.spg       || 0,
    p.bpg       || 0,
    p.fg        || 0,
    p.pt3       || 0,
    p.ft        || 0,
    p.shooting  || 50,
    p.defense   || 50,
    p.passing   || 50,
    p.speed     || 50,
    p.strength  || 50,
    p.iq        || 50,
    p.timestamp || new Date().toISOString(),
  ];
}

function generateId() {
  return "p_" + Date.now() + "_" + Math.random().toString(36).slice(2, 7);
}

function jsonResponse(data, status) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function corsHeaders() {
  // Apps Script handles CORS — no extra headers needed for public deployments
}

// ─── GET ───────────────────────────────────────────────────────────────────────
// Returns all players as JSON array
// URL: ?action=getPlayers  OR just GET to the web app URL

function doGet(e) {
  try {
    const sheet = getSheet();
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return jsonResponse([]); // Only headers

    const players = data.slice(1)         // Skip header row
      .filter(row => row[0] !== "")        // Skip empty rows
      .map(row => rowToPlayer(row));

    return jsonResponse(players);
  } catch(err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

// ─── POST (Add Player) ────────────────────────────────────────────────────────

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action || (body.id && isExistingPlayer(body.id) ? "update" : "add");

    if (action === "update" || body._method === "PUT") {
      return handleUpdate(body);
    }
    if (action === "delete" || body._method === "DELETE") {
      return handleDelete(body.id);
    }
    return handleAdd(body);
  } catch(err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

// ─── PUT (Update Player) ──────────────────────────────────────────────────────
// Note: Apps Script doesn't natively support PUT/DELETE HTTP methods
// The frontend sends PUT/DELETE — Apps Script receives them as POST in some setups
// For reliability, we also handle via ?action= param in doGet

function doPut(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    return handleUpdate(body);
  } catch(err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

function doDelete(e) {
  try {
    const id = e.parameter.id;
    return handleDelete(id);
  } catch(err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

// ─── CRUD HANDLERS ────────────────────────────────────────────────────────────

function handleAdd(player) {
  const sheet = getSheet();
  if (!player.id) player.id = generateId();
  if (!player.timestamp) player.timestamp = new Date().toISOString();
  sheet.appendRow(playerToRow(player));
  return jsonResponse({ success: true, id: player.id, message: "Player added" });
}

function handleUpdate(player) {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === player.id) {
      player.timestamp = new Date().toISOString();
      const row = playerToRow(player);
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      return jsonResponse({ success: true, message: "Player updated" });
    }
  }
  // Player not found — add as new
  return handleAdd(player);
}

function handleDelete(id) {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.deleteRow(i + 1);
      return jsonResponse({ success: true, message: "Player deleted" });
    }
  }
  return jsonResponse({ success: false, message: "Player not found" });
}

function isExistingPlayer(id) {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  return data.slice(1).some(row => row[0] === id);
}

// ─── BONUS: INITIALIZE SHEET WITH SAMPLE DATA ────────────────────────────────
// Run this function manually once to seed sample data

function seedSampleData() {
  const samples = [
    {
      name: "James Carter", age: 24, height: 196, weight: 92,
      position: "SG", jersey: 23, team: "Davao Dragons",
      photoUrl: "",
      ppg: 22.4, apg: 4.1, rpg: 5.2, spg: 1.8, bpg: 0.4,
      fg: 46.2, pt3: 38.1, ft: 87.5,
      shooting: 88, defense: 72, passing: 75, speed: 84, strength: 70, iq: 82,
    },
    {
      name: "Marcus Rivera", age: 28, height: 210, weight: 115,
      position: "C", jersey: 5, team: "Manila Mavericks",
      photoUrl: "",
      ppg: 14.2, apg: 1.8, rpg: 11.3, spg: 0.9, bpg: 2.4,
      fg: 55.1, pt3: 28.0, ft: 72.1,
      shooting: 62, defense: 90, passing: 55, speed: 58, strength: 95, iq: 80,
    },
    {
      name: "Kyle Torres", age: 21, height: 185, weight: 80,
      position: "PG", jersey: 3, team: "Davao Dragons",
      photoUrl: "",
      ppg: 18.7, apg: 9.2, rpg: 3.4, spg: 2.1, bpg: 0.2,
      fg: 44.8, pt3: 41.2, ft: 91.0,
      shooting: 82, defense: 68, passing: 95, speed: 90, strength: 65, iq: 93,
    },
  ];

  samples.forEach(p => handleAdd(p));
  Logger.log("Sample data seeded successfully!");
}

// ─── BONUS: AUTO-HEADERS SETUP ────────────────────────────────────────────────
// Run this once to format the sheet headers

function setupSheetHeaders() {
  const sheet = getSheet();
  const headerRange = sheet.getRange(1, 1, 1, COLUMNS.length);
  headerRange.setValues([COLUMNS]);
  headerRange.setBackground("#0d1420");
  headerRange.setFontColor("#00f0a0");
  headerRange.setFontWeight("bold");
  headerRange.setFontFamily("Courier New");
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 160); // ID
  sheet.setColumnWidth(2, 200); // Name
  Logger.log("Sheet headers configured!");
}
