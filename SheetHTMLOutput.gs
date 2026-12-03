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

/**
 * Utility: Scans Sheet.html and outputs a ready-to-copy 4-column table
 * to "HTML_Keys_Check" while preserving any existing values/formulas in Stats_HTML.
 * Run manually from the Apps Script toolbar whenever you update Sheet.html.
 */
function extractKeysFromSheetHtml() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const html = HtmlService.createHtmlOutputFromFile('Sheet').getContent();

  // 1. Preserve existing values/formulas from Stats_HTML
  const existingValues = {};
  const statsSheet = ss.getSheetByName('Stats_HTML');
  if (statsSheet && statsSheet.getLastRow() > 1) {
    const numRows = statsSheet.getLastRow() - 1;
    const keysCol = statsSheet.getRange(2, 1, numRows, 1).getValues();
    const valsCol = statsSheet.getRange(2, 2, numRows, 1).getValues();
    const formulasCol = statsSheet.getRange(2, 2, numRows, 1).getFormulas();

    for (let i = 0; i < numRows; i++) {
      const k = String(keysCol[i][0]).trim();
      if (k) {
        existingValues[k] = formulasCol[i][0] || valsCol[i][0];
      }
    }
  }

  const getAttr = (attrs, name) => {
    const m = attrs.match(new RegExp(`\\b${name}=["']([^"']+)["']`, 'i'));
    return m ? m[1].trim() : '';
  };

  const formatLabel = (key) =>
    key.replace(/[_-]+/g, ' ').replace(/\b\w/g, (c) => c.toUpperCase());

  // 2. Scan Sheet.html for input, textarea, select, and data-field elements (e.g. hp_mod spans)
  const seen = new Set();
  const rows = [];
  const tagRegex = /<(input|textarea|select|span|div|img)\b([^>]*)>/gi;

  let match;
  while ((match = tagRegex.exec(html)) !== null) {
    const tag = match[1].toLowerCase();
    const attrs = match[2];
    const inputType = getAttr(attrs, 'type').toLowerCase();

    if (['button', 'submit', 'reset', 'file'].includes(inputType)) continue;

    let key = '';
    if (['input', 'textarea', 'select'].includes(tag)) {
      key = getAttr(attrs, 'data-field') || getAttr(attrs, 'name') || getAttr(attrs, 'id');
    } else {
      // For span/div/img, only capture explicit data-field bindings
      key = getAttr(attrs, 'data-field');
    }

    if (!key || seen.has(key)) continue;
    seen.add(key);

    let fieldType = 'Text';
    if (tag === 'textarea') fieldType = 'Multi-line Text';
    else if (tag === 'select') fieldType = 'Dropdown';
    else if (inputType === 'checkbox') fieldType = 'Checkbox (TRUE/FALSE)';
    else if (inputType === 'number') fieldType = 'Number';
    else if (tag === 'span' || tag === 'div') fieldType = 'Display Text (Repeated)';
    else if (tag === 'img') fieldType = 'Image URL';

    let value = '';
    if (Object.prototype.hasOwnProperty.call(existingValues, key)) {
      value = existingValues[key];
    } else if (inputType === 'checkbox') {
      value = false;
    }

    const hint =
      getAttr(attrs, 'aria-label') ||
      getAttr(attrs, 'placeholder') ||
      getAttr(attrs, 'title') ||
      formatLabel(key);

    rows.push([key, value, fieldType, hint]);
  }

  // 3. Output the full table to HTML_Keys_Check
  let outSheet = ss.getSheetByName('HTML_Keys_Check') || ss.insertSheet('HTML_Keys_Check');
  outSheet.clear();

  const headers = [['Field', 'Value', 'Input Type', 'Description']];
  outSheet.getRange(1, 1, 1, 4).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#2C3E50')
    .setFontColor('#FFFFFF');

  if (rows.length > 0) {
    outSheet.getRange(2, 1, rows.length, 4).setValues(rows);
    outSheet.getRange(2, 1, rows.length, 1).setFontFamily('Consolas');
    outSheet.getRange(2, 2, rows.length, 1).setBackground('#FFFDF5');
  }

  outSheet.setFrozenRows(1);
  outSheet.autoResizeColumns(1, 4);
}
