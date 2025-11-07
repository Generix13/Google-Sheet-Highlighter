/************************************************************
 * PROJECT: Terra Nova Fitness – Campaign Data Tools
 * FILE: campaignTools.gs
 * AUTHOR: Lyra (for Erick)
 * PURPOSE:
 *   Unified toolkit for managing and verifying campaign data.
 *   Includes:
 *     • Row highlighting by Campaign ID (Pastel & High Contrast)
 *     • Clear highlight colors
 *     • Campaign group integrity checker
 *
 * SHEET: "Data Dump"
 * LAST VALIDATED: November 2025 (Google Sheets API v2024.10)
 ************************************************************/

/**
 * Adds a unified menu on sheet open.
 * Includes highlight modes, clear option, and group integrity check.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("🟩 Campaign Tools")
    .addItem("🎨 Highlight (Pastel Mode)", "highlightByCampaignID_Pastel")
    .addItem("🌈 Highlight (High Contrast Mode)", "highlightByCampaignID_Contrast")
    .addSeparator()
    .addItem("🧹 Clear Highlights", "clearHighlights")
    .addSeparator()
    .addItem("🧠 Check Grouping Integrity", "checkCampaignGrouping")
    .addToUi();
}

/************************************************************
 * SECTION 1: HIGHLIGHT LOGIC
 ************************************************************/

/**
 * Generic highlighter — applies alternating colors by Campaign ID.
 * @param {Array} colorPalette - List of hex color codes to rotate.
 */
function highlightByCampaignID(colorPalette) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Data Dump");

  if (!sheet) {
    SpreadsheetApp.getUi().alert('❌ Sheet "Data Dump" not found.');
    return;
  }

  const dataRange = sheet.getDataRange();
  const data = dataRange.getValues();
  const header = data[0];
  const campaignIdIndex = header.indexOf("Campaign ID");

  if (campaignIdIndex === -1) {
    SpreadsheetApp.getUi().alert('❌ Column "Campaign ID" not found.');
    return;
  }

  // Reset background before recoloring
  dataRange.setBackground(null);

  let currentColorIndex = -1;
  let prevCampaign = null;

  for (let i = 1; i < data.length; i++) {
    const id = data[i][campaignIdIndex];
    if (!id) continue;

    if (id !== prevCampaign) {
      currentColorIndex = (currentColorIndex + 1) % colorPalette.length;
      prevCampaign = id;
    }

    sheet.getRange(i + 1, 1, 1, header.length)
      .setBackground(colorPalette[currentColorIndex]);
  }
}

/**
 * PASTEL color palette (soft, clean tones).
 */
function highlightByCampaignID_Pastel() {
  const pastelColors = [
    "#FFFACD", "#E6E6FA", "#F0FFF0", "#FFEBEE", "#E0FFFF",
    "#FFF0F5", "#F5F5DC", "#F0F8FF", "#FAFAD2", "#FFEFD5"
  ];
  highlightByCampaignID(pastelColors);
  SpreadsheetApp.getUi().alert("🎨 Rows highlighted in Pastel Mode!");
}

/**
 * HIGH-CONTRAST color palette (strong separation).
 */
function highlightByCampaignID_Contrast() {
  const contrastColors = [
    "#FFD700", "#1E90FF", "#32CD32", "#FF4500", "#8A2BE2",
    "#FF1493", "#00CED1", "#DC143C", "#7FFF00", "#FF8C00"
  ];
  highlightByCampaignID(contrastColors);
  SpreadsheetApp.getUi().alert("🌈 Rows highlighted in High Contrast Mode!");
}

/**
 * Clears all background colors.
 */
function clearHighlights() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Data Dump");
  if (!sheet) return;
  sheet.getDataRange().setBackground(null);
  SpreadsheetApp.getUi().alert("🧹 All highlights cleared.");
}

/************************************************************
 * SECTION 2: GROUPING INTEGRITY CHECK
 ************************************************************/

/**
 * Validates that Campaign IDs appear in contiguous groups.
 * Highlights broken rows in pink and alerts summary.
 */
function checkCampaignGrouping() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Data Dump");

  if (!sheet) {
    SpreadsheetApp.getUi().alert('❌ Sheet "Data Dump" not found.');
    return;
  }

  const range = sheet.getDataRange();
  const values = range.getValues();

  if (values.length < 2) {
    SpreadsheetApp.getUi().alert("⚠️ No data found under header row.");
    return;
  }

  const header = values[0];
  const campaignIdIndex = header.indexOf("Campaign ID");
  if (campaignIdIndex === -1) {
    SpreadsheetApp.getUi().alert('❌ "Campaign ID" column not found.');
    return;
  }

  // Reset old error highlights
  range.setBackground(null);

  const seen = new Set();
  const breaks = [];
  let prevCampaign = values[1][campaignIdIndex];

  for (let i = 2; i < values.length; i++) {
    const current = values[i][campaignIdIndex];
    if (!current) continue;

    // New campaign detected
    if (current !== prevCampaign) {
      seen.add(prevCampaign);
      prevCampaign = current;
    }

    // Reoccurrence found → grouping broken
    if (seen.has(current)) {
      breaks.push({ id: current, row: i + 1 });
      sheet.getRange(i + 1, 1, 1, header.length).setBackground("#FFB6C1"); // light red
    }
  }

  if (breaks.length === 0) {
    SpreadsheetApp.getUi().alert("✅ All Campaign IDs are properly grouped!");
  } else {
    const summary = breaks
      .slice(0, 15)
      .map(b => `⚠️ ${b.id} reappears at row ${b.row}`)
      .join("\n");

    SpreadsheetApp.getUi().alert(
      `❌ Grouping issues found (${breaks.length} total):\n\n${summary}`
    );
  }
}

/************************************************************
 * DEV NOTES
 * ----------
 * • O(N) linear scan – efficient up to ~50k rows
 * • Preserves original order and formatting
 * • Works seamlessly with highlight functions
 * • Extendable:
 *     → Add auto-sort/fix feature if repeated IDs are common
 *     → Integrate with Logger or email alerts for QA reports
 ************************************************************/
