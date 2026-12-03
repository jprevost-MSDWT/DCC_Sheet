// SheetHTMLOutput.gs | v1.7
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
 * Reads all character data from the three HTML export tabs:
 * Stats_HTML, SkillsSpells_HTML, and Inventory_HTML.
 */
function getSheetData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = {
    fields: {},
    skills: [],
    inventory: []
  };

  // 1. Read single key-value fields from "Stats_HTML"
  const statsSheet = ss.getSheetByName('Stats_HTML');
  if (statsSheet) {
    const rows = statsSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) { // Skip Row 1 headers
      const key = String(rows[i][0]).trim();
      if (key) {
        data.fields[key] = rows[i][1];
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
 * Updates a single field in Stats_HTML when toggled on the HTML sheet
 * (used for HP, Pet HP, and Mount HP checkboxes).
 */
function updateField(key, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const statsSheet = ss.getSheetByName('Stats_HTML');
  if (!statsSheet) return { success: false, error: 'Stats_HTML tab not found' };

  const lastRow = statsSheet.getLastRow();
  if (lastRow < 2) return { success: false, error: 'Stats_HTML is empty' };

  const targetKey = String(key).trim();
  const keys = statsSheet.getRange(2, 1, lastRow - 1, 1).getValues();

  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === targetKey) {
      statsSheet.getRange(i + 2, 2).setValue(value);
      return { success: true, key: targetKey, value: value };
    }
  }

  return { success: false, error: 'Key not found in Stats_HTML: ' + targetKey };
}

