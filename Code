function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Sheet Menu')
    .addItem('Open HTML window', 'showHtmlPage')
    .addItem('Open in new tab', 'openMyLink')
    .addToUi();
}

function showHtmlPage() {
  var html = HtmlService.createHtmlOutputFromFile('Sheet')
    .setWidth(1200)
    .setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'DCC Character Sheet');
}


function showHtmlPage2() {
  var html = HtmlService.createHtmlOutputFromFile('CharacterSheet-Fillable')
    .setWidth(1200)
    .setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'DCC ALT Sheet');
}


//////////////////////////////////////////////////////

function openMyLink() {
  const url = 'https://script.google.com/macros/s/AKfycby3beLXwuiBvXIMqHKzleLhxIvBfOBMifwtHMkqyFIJ87Ap5KsgaAGCRUr_UntTOMI/exec'; // Replace with your target URL
  
  const html = HtmlService.createHtmlOutput(
    `<script>
      window.open('${url}', '_blank');
      google.script.host.close();
    </script>`
  )
  .setWidth(10)
  .setHeight(10);

  SpreadsheetApp.getUi().showModalDialog(html, 'Opening link...');
}
