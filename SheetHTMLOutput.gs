// SheetHTMLOutput.gs | v1.8

/**
 * Layout of the Stats_HTML tab, shared by every script in this project.
 * Column numbers are 1-based (A = 1 ... E = 5). If a column ever moves on the
 * sheet, change its number here and nowhere else.
 *   A = key | B = value | C = sync flag | D = description | E = notes
 */
const CONFIG = {
  STATS_SHEET: 'Stats_HTML',
  COL: { KEY: 1, VALUE: 2, SYNC: 3, DESCRIPTION: 4, NOTES: 5 },
  SYNC_COLOR: '#E6FFE6'
};

/**
 * Web App entry point — opens Sheet.html in a full-screen browser tab.
 * Sheet.html fetches live data on load via getSheetData().
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Sheet')
    .setTitle('Dungeon Crawler Carl - Character Sheet')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Tells whether a Sync cell counts as "on".
 * A ticked checkbox (TRUE) counts, as does the text Yes or Y in any capitals.
 * Anything else (blank, FALSE, No) is off. The highlighting rule built by
 * applySyncHighlighting() uses the same test, so keep the two in step.
 * The trailing underscore keeps this private: the HTML page cannot call it.
 *
 * @param {*} cell Value (or display text) from the Sync column.
 * @return {boolean} True when the field should sync with the HTML page.
 */
function isSyncOn_(cell) {
  const text = String(cell === undefined || cell === null ? '' : cell).trim().toLowerCase();
  return text === 'true' || text === 'yes' || text === 'y';
}

/**
 * Reads all character data from the three HTML export tabs:
 * Stats_HTML, SkillsSpells_HTML, and Inventory_HTML.
 * Stats_HTML supplies each field's value (column B) and its Sync flag (column C).
 *
 * @return {{fields: Object<string, string>, syncKeys: string[], skills: Object[], inventory: Object[]}}
 *   fields: key -> display value. syncKeys: keys whose Sync flag is on, which the
 *   page unlocks for editing and saves back. skills / inventory: table rows.
 */
function getSheetData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = {
    fields: {},
    syncKeys: [],
    skills: [],
    inventory: []
  };

  // 1. Read key-value fields and their Sync flags from "Stats_HTML"
  const statsSheet = ss.getSheetByName(CONFIG.STATS_SHEET);
  if (statsSheet) {
    const rows = statsSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) { // Skip Row 1 headers
      const key = String(rows[i][CONFIG.COL.KEY - 1]).trim();
      if (key) {
        data.fields[key] = rows[i][CONFIG.COL.VALUE - 1];
        if (isSyncOn_(rows[i][CONFIG.COL.SYNC - 1])) {
          data.syncKeys.push(key);
        }
      }
    }
  }

  // 2. Read Skills & Spells from "SkillsSpells_HTML"
  const skillsSheet = ss.getSheetByName('SkillsSpells_HTML');
  if (skillsSheet) {
    const rows = skillsSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i].some(cell => String(cell).trim() !== '')) {
        data.skills.push({
          name: rows[i][0] || '',
          rank: rows[i][1] || '',
          statMod: rows[i][2] || '',
          checkType: rows[i][3] || '',
          notes: rows[i][4] || ''
        });
      }
    }
  }

  // 3. Read Inventory from "Inventory_HTML"
  const invSheet = ss.getSheetByName('Inventory_HTML');
  if (invSheet) {
    const rows = invSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i].some(cell => String(cell).trim() !== '')) {
        data.inventory.push({
          item: rows[i][0] || '',
          qty: rows[i][1] || '',
          notes: rows[i][2] || ''
        });
      }
    }
  }

  return data;
}

/**
 * Saves one field from the HTML page into Stats_HTML (column B), but only when
 * that field's Sync flag (column C) is on. Handles checkboxes (true/false),
 * numbers and text. Sheets reads the saved value as if it had been typed into
 * the cell, so a Plain text cell format is how you keep text like 007 as typed.
 *
 * @param {string} key Field key, matching column A of Stats_HTML.
 * @param {boolean|number|string} value New value from the page.
 * @return {{success: boolean, key: (string|undefined), value: (*|undefined), error: (string|undefined)}}
 *   success is true when the cell was written; otherwise error says why not.
 */
function updateField(key, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const statsSheet = ss.getSheetByName(CONFIG.STATS_SHEET);
  if (!statsSheet) return { success: false, error: CONFIG.STATS_SHEET + ' tab not found' };

  const lastRow = statsSheet.getLastRow();
  if (lastRow < 2) return { success: false, error: CONFIG.STATS_SHEET + ' is empty' };

  const targetKey = String(key).trim();
  // Read key (A) through sync flag (C) in one batch, staying inside the sheet's real width
  const numCols = Math.min(CONFIG.COL.SYNC, statsSheet.getMaxColumns());
  const rows = statsSheet.getRange(2, 1, lastRow - 1, numCols).getValues();

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][CONFIG.COL.KEY - 1]).trim() === targetKey) {
      if (!isSyncOn_(rows[i][CONFIG.COL.SYNC - 1])) {
        return { success: false, error: 'Sync is off for ' + targetKey };
      }
      statsSheet.getRange(i + 2, CONFIG.COL.VALUE).setValue(value);
      return { success: true, key: targetKey, value: value };
    }
  }

  return { success: false, error: 'Key not found in ' + CONFIG.STATS_SHEET + ': ' + targetKey };
}

// EOF: SheetHTMLOutput.gs
