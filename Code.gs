function setupScript() {
  return;
}

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActive();
  ui.createMenu('Auto Tools Panel')
      .addItem('Initialize Setup', 'initializeSystem')
      .addSeparator()
      .addSubMenu(ui.createMenu('Data Processor')
      .addItem('Activate Script', 'setupScript')
      .addSeparator()
      .addItem('Create Base Sheets', 'createBaseSheets')
      .addSeparator()
      .addItem('Transform Data Format', 'generateDatabase'))
      .addSeparator()
      .addItem('Import Data Helper', 'helperImportRange')
      .addSeparator()
      .addSubMenu(ui.createMenu('Time Calculations')
      .addItem('TAT (Working Hours)', 'calcTATWorking')
      .addSeparator()
      .addItem('TAT (Days)', 'calcTATDays')
      .addSeparator()
      .addItem('Lead Time Formula', 'calcLeadTime')
      .addSeparator()
      .addItem('Set Fixed Time', 'setFixedTime')
      .addSeparator()
      .addItem('Show TAT if NO', 'showIfNo')
      .addSeparator()
      .addItem('Show TAT if YES', 'showIfYes')
      .addSeparator()            
      .addItem('Capture Actual Time', 'captureActualTime')
      .addSeparator()
      .addItem('Delay Tracker', 'trackDelay')
      .addSeparator()
      .addItem('Lookup Builder', 'buildVlookup'))
      .addToUi();
}

/* ---------------- IMPORT RANGE ---------------- */
function helperImportRange() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var url = ui.prompt('Enter Source Spreadsheet URL').getResponseText();
  var tab = ui.prompt('Enter Sheet Name').getResponseText();
  var range = ui.prompt('Enter Data Range').getResponseText();

  ss.getCurrentCell().setFormula('=importrange("' + url + '","' + tab + '!' + range + '")');
}

/* ---------------- INITIAL SETUP ---------------- */
function initializeSystem() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var startTime = ui.prompt('Opening Time').getResponseText();
  var endTime = ui.prompt('Closing Time').getResponseText();

  enableIteration();

  ss.getRange('A1').setFormula('=NOW()');
  ss.getRange('C1').setValue(startTime);
  ss.getRange('D1').setValue(endTime);
  ss.getRange('B1').setFormula('=' + endTime + '/24-' + startTime + '/24');

  ss.hideRows(1);
}

/* ---------------- VLOOKUP ---------------- */
function buildVlookup() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var dep = ui.prompt('Dependent Range').getResponseText();
  var key = ui.prompt('Unique Key Range').getResponseText();
  var step = ui.prompt('Step Code Cell').getResponseText();

  ss.getCurrentCell().setFormula(
    '=ARRAYFORMULA(IF(ISBLANK(' + dep + '),"",IFNA(VLOOKUP(' + key + '&' + step + ',{Data!A:A&Data!B:B,Data!C:C},2,FALSE),"")))'
  );
}

/* ---------------- TAT WORKING HOURS ---------------- */
function calcTATWorking() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var fromDate = ui.prompt('Date Cell').getResponseText();
  var tat = ui.prompt('TAT Cell').getResponseText();

  ss.getCurrentCell().setFormula(
    '=IF(' + fromDate + ',' + fromDate + '+' + tat + ',"")'
  );
}

/* ---------------- TAT DAYS ---------------- */
function calcTATDays() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var fromDate = ui.prompt('Date Cell').getResponseText();
  var days = ui.prompt('Days').getResponseText();

  ss.getCurrentCell().setFormula(
    '=IF(' + fromDate + ',WORKDAY(' + fromDate + ',' + days + '),"")'
  );
}

/* ---------------- LEAD TIME ---------------- */
function calcLeadTime() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var fromDate = ui.prompt('Date Cell').getResponseText();
  var lead = ui.prompt('Lead Time').getResponseText();

  ss.getCurrentCell().setFormula(
    '=IF(' + lead + ',' + fromDate + '+' + lead + ',"")'
  );
}

/* ---------------- FIXED TIME ---------------- */
function setFixedTime() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var date = ui.prompt('Date Cell').getResponseText();
  var time = ui.prompt('Time (in fraction e.g. 0.5)').getResponseText();

  ss.getCurrentCell().setFormula(
    '=IF(' + date + ',' + date + '+' + time + ',"")'
  );
}

/* ---------------- ACTUAL TIME ---------------- */
function captureActualTime() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var status = ui.prompt('Status Cell').getResponseText();
  var cell = ss.getCurrentCell().getA1Notation();

  ss.getCurrentCell().setFormula(
    '=IF(' + cell + ',' + cell + ',IF(' + status + '<>"",$A$1,""))'
  );
}

/* ---------------- DELAY ---------------- */
function trackDelay() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var planned = ui.prompt('Planned Cell').getResponseText();
  var actual = ui.prompt('Actual Cell').getResponseText();

  ss.getCurrentCell().setFormula(
    '=IF(' + planned + ',IF(' + actual + '<>"",' + actual + '-' + planned + ',NOW()-' + planned + '),"")'
  );
}

/* ---------------- CONDITIONS ---------------- */
function showIfNo() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var status = ui.prompt('Status Cell').getResponseText();
  var formula = ss.getCurrentCell().getFormula().substr(1);

  ss.getCurrentCell().setFormula('=IF(' + status + '="No",' + formula + ',"")');
}

function showIfYes() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var status = ui.prompt('Status Cell').getResponseText();
  var formula = ss.getCurrentCell().getFormula().substr(1);

  ss.getCurrentCell().setFormula('=IF(' + status + '="Yes",' + formula + ',"")');
}

/* ---------------- ITERATION ---------------- */
function enableIteration() {
  var ss = SpreadsheetApp.getActive();
  ss.setIterativeCalculationEnabled(true);
  ss.setMaxIterativeCalculationCycles(1);
}

/* ---------------- SHEET SETUP ---------------- */
function createBaseSheets() {
  var ss = SpreadsheetApp.getActive();

  if (!ss.getSheetByName("DB_Format")) {
    var sheet = ss.insertSheet("DB_Format");
    sheet.appendRow(["Key","Planned","Step","How","Link","PC"]);
  }

  if (!ss.getSheetByName("Steps Directory")) {
    var sheet2 = ss.insertSheet("Steps Directory");
    sheet2.appendRow(["Step","How","Code","Range","Key","Query"]);
  }
}

/* ---------------- DATABASE ---------------- */
function generateDatabase() {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName("DB_Format");

  sheet.getRange("A2").setFormula('=SORT(A2:F,1,TRUE)');
}
