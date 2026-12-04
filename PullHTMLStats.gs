// PullHTMLStats.gs 1.02

/**
 * Utility: scans Sheet.html for every field it uses and writes a ready-to-copy
 * table to "HTML_Keys_Check". Columns A-E match Stats_HTML (Field, Value, Sync,
 * Description, Notes) so they can be pasted straight in; column F (Input Type)
 * is reference only. Anything already typed into Stats_HTML for a field (value,
 * formula, Sync, Description, Notes) is carried over, so re-running never wipes it.
 * A Description with nothing typed yet starts as a suggestion built from the
 * HTML (aria-label / placeholder / title / alt, or the field name).
 * Run manually from the Apps Script toolbar whenever you update Sheet.html.
 *
 * @return {void}
 */
function extractKeysFromSheetHtml() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const html = HtmlService.createHtmlOutputFromFile('Sheet').getContent();

  // 1. Read what is already in Stats_HTML (value or formula, Sync, Description,
  //    Notes) so nothing typed there gets lost
  const existing = {};
  const statsSheet = ss.getSheetByName(CONFIG.STATS_SHEET);
  if (statsSheet && statsSheet.getLastRow() > 1) {
    const numRows = statsSheet.getLastRow() - 1;
    const numCols = Math.min(CONFIG.COL.NOTES, statsSheet.getMaxColumns());
    const cells = statsSheet.getRange(2, 1, numRows, numCols).getValues();
    const formulasCol = statsSheet.getRange(2, CONFIG.COL.VALUE, numRows, 1).getFormulas();

    for (let i = 0; i < numRows; i++) {
      const k = String(cells[i][CONFIG.COL.KEY - 1]).trim();
      if (k) {
        existing[k] = {
          value: formulasCol[i][0] || cells[i][CONFIG.COL.VALUE - 1],
          sync: cells[i][CONFIG.COL.SYNC - 1],
          description: cells[i][CONFIG.COL.DESCRIPTION - 1],
          notes: cells[i][CONFIG.COL.NOTES - 1]
        };
      }
    }
  }

  // Helper to read an HTML attribute from a tag
  const getAttr = (attrs, name) => {
    const m = attrs.match(new RegExp(`\\b${name}=["']([^"']+)["']`, 'i'));
    return m ? m[1].trim() : '';
  };

  // Helper to turn "str_mod" into "Str Mod" if no label/placeholder exists
  const formatLabel = (key) =>
    key.replace(/[_-]+/g, ' ').replace(/\b\w/g, (c) => c.toUpperCase());

  // 2. Scan Sheet.html for form controls AND any element carrying data-field
  const seen = new Set();
  const rows = [];
  const tagRegex = /<([a-z][a-z0-9]*)\b([^>]*)>/gi;

  let match;
  while ((match = tagRegex.exec(html)) !== null) {
    const tag = match[1].toLowerCase();
    const attrs = match[2];
    const dataField = getAttr(attrs, 'data-field');
    const isControl = ['input', 'textarea', 'select'].includes(tag);

    // Keep form controls, or any element explicitly bound via data-field
    if (!isControl && !dataField) continue;

    const inputType = getAttr(attrs, 'type').toLowerCase();

    // Skip non-data UI controls
    if (['button', 'submit', 'reset', 'file'].includes(inputType)) continue;

    // Same attribute priority used by Sheet.html
    const key = dataField || getAttr(attrs, 'name') || getAttr(attrs, 'id');
    if (!key || seen.has(key)) continue;
    seen.add(key);

    // Determine field type
    let fieldType = 'Text';
    if (tag === 'textarea') fieldType = 'Multi-line Text';
    else if (tag === 'select') fieldType = 'Dropdown';
    else if (tag === 'img') fieldType = 'Image URL';
    else if (!isControl) fieldType = 'Text (display only)';
    else if (inputType === 'checkbox') fieldType = 'Checkbox (TRUE/FALSE)';
    else if (inputType === 'number') fieldType = 'Number';

    const old = existing[key] || {};

    // Value: keep what is in the sheet, otherwise set a sensible default
    let value = '';
    if (old.value !== undefined) {
      value = old.value;
    } else if (inputType === 'checkbox') {
      value = false;
    }

    // Sync: keep what is in the sheet; new or blank fields start switched off
    const sync = (old.sync === undefined || old.sync === '') ? false : old.sync;

    // Notes: keep what is in the sheet
    const notes = old.notes === undefined ? '' : old.notes;

    // Build a readable suggestion from aria-label/placeholder/title/alt or key name
    let hint =
      getAttr(attrs, 'aria-label') ||
      getAttr(attrs, 'placeholder') ||
      getAttr(attrs, 'title') ||
      getAttr(attrs, 'alt') ||
      formatLabel(key);

    // Image fields hold a URL, so say so in the description
    if (tag === 'img' && !/\burl\b/i.test(hint)) {
      hint += ' URL';
    }

    // Description: keep what is typed in the sheet, otherwise start from the suggestion
    const oldDescription = old.description === undefined ? '' : String(old.description).trim();
    const description = oldDescription ? old.description : hint;

    rows.push([key, value, sync, description, notes, fieldType]);
  }

  // 3. Output the full table to HTML_Keys_Check
  let outSheet = ss.getSheetByName('HTML_Keys_Check') || ss.insertSheet('HTML_Keys_Check');
  outSheet.clear();

  const headers = [['Field', 'Value', 'Sync', 'Description', 'Notes', 'Input Type']];
  outSheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#2C3E50')
    .setFontColor('#FFFFFF');

  if (rows.length > 0) {
    outSheet.getRange(2, 1, rows.length, headers[0].length).setValues(rows);
    outSheet.getRange(2, 1, rows.length, 1).setFontFamily('Consolas');
    outSheet.getRange(2, 2, rows.length, 1).setBackground('#FFFDF5');
  }

  outSheet.setFrozenRows(1);
  outSheet.autoResizeColumns(1, headers[0].length);
}

/**
 * Utility: colors the Field and Value cells on Stats_HTML green whenever the
 * row's Sync flag (column C) is on, so you can see at a glance which fields
 * sync with the HTML page. It is one conditional-format rule, so the color
 * follows the flag by itself; nothing needs re-running when a flag changes.
 * Safe to run more than once: it replaces only its own rule and leaves any
 * other formatting rules on the tab alone.
 * Run manually from the Apps Script toolbar (once is enough).
 *
 * @return {void}
 */
function applySyncHighlighting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const statsSheet = ss.getSheetByName(CONFIG.STATS_SHEET);
  if (!statsSheet) throw new Error(CONFIG.STATS_SHEET + ' tab not found');

  // Same test as isSyncOn_(): TRUE, Yes or Y in any capitals
  const syncCol = '$' + String.fromCharCode(64 + CONFIG.COL.SYNC) + '2';
  const syncText = 'LOWER(TRIM(' + syncCol + '&""))';
  const formula = '=OR(' + syncText + '="true",' + syncText + '="yes",' + syncText + '="y")';

  // Color the Field and Value cells, from row 2 (row 1 is headers) to the bottom
  const range = statsSheet.getRange(2, CONFIG.COL.KEY, Math.max(statsSheet.getMaxRows() - 1, 1), CONFIG.COL.VALUE);

  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula)
    .setBackground(CONFIG.SYNC_COLOR)
    .setRanges([range])
    .build();

  // Drop an earlier copy of this same rule, keep every other rule
  const kept = statsSheet.getConditionalFormatRules().filter(existingRule => {
    const condition = existingRule.getBooleanCondition();
    return !(condition &&
      condition.getCriteriaType() === SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA &&
      condition.getCriteriaValues()[0] === formula);
  });

  kept.push(rule);
  statsSheet.setConditionalFormatRules(kept);
}

// EOF: PullHTMLStats.gs
