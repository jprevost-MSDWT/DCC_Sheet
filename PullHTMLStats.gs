
// PullHTMLStats.gs 1.01



function extractKeysFromSheetHtml() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const html = HtmlService.createHtmlOutputFromFile('Sheet').getContent();

  // 1. Read any existing values/formulas from Stats_HTML so nothing gets lost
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

    // Pull existing value/formula if present, otherwise set a sensible default
    let value = '';
    if (Object.prototype.hasOwnProperty.call(existingValues, key)) {
      value = existingValues[key];
    } else if (inputType === 'checkbox') {
      value = false;
    }

    // Build a readable description from aria-label/placeholder/title/alt or key name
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
