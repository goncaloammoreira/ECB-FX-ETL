// This script fetches daily and historical exchange rates from the ECB's official XML feeds
// and appends the new data to a Google Sheet.

/*Author: @goncaloammoreira */

/**
 * Creates a custom menu in the Google Sheet's toolbar.
 * This function is automatically triggered when the spreadsheet is opened.
 */
function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('Exchange Rates 💰')
      .addItem('Fetch Last Rates', 'appendEcbDailyData')
      .addToUi();
  Logger.log('onOpen function completed. Custom menu created.');
}

/**
 * A helper function to normalize any date value to a YYYY-MM-DD string
 * for reliable comparison. It can handle Date objects, YYYY-MM-DD strings,
 * and DD/MM/YYYY strings.
 * @param {any} dateValue The value to normalize.
 * @return {string} The normalized date string in 'YYYY-MM-DD' format.
 */
function normalizeDateForComparison(dateValue) {
  Logger.log(`[normalizeDateForComparison] Input value: "${dateValue}" (Type: ${typeof dateValue})`);
  
  if (dateValue instanceof Date) {
    Logger.log('[normalizeDateForComparison] Input is a Date object. Using UTC date components to avoid timezone shift.');
    const year = dateValue.getUTCFullYear();
    const month = (dateValue.getUTCMonth() + 1).toString().padStart(2, '0');
    const day = dateValue.getUTCDate().toString().padStart(2, '0');
    const formattedDate = `${year}-${month}-${day}`;
    Logger.log(`[normalizeDateForComparison] Extracted UTC components: Year=${year}, Month=${month}, Day=${day}.`);
    Logger.log(`[normalizeDateForComparison] Output normalized date: "${formattedDate}"`);
    return formattedDate;
  } else if (typeof dateValue === 'string') {
    const dmyParts = dateValue.trim().split('/');
    if (dmyParts.length === 3) {
      // It's a DD/MM/YYYY string from the sheet.
      Logger.log('[normalizeDateForComparison] Parsing DD/MM/YYYY string.');
      const dateObject = new Date(dmyParts[2], dmyParts[1] - 1, dmyParts[0]);
      if (dateObject && !isNaN(dateObject.getTime())) {
        const formattedDate = Utilities.formatDate(dateObject, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        Logger.log(`[normalizeDateForComparison] Output normalized date: "${formattedDate}"`);
        return formattedDate;
      }
    } else {
      // Assume it's already in YYYY-MM-DD format from the ECB feed or the sheet.
      Logger.log('[normalizeDateForComparison] Assuming YYYY-MM-DD string format.');
      Logger.log(`[normalizeDateForComparison] Output normalized date: "${dateValue}"`);
      return dateValue.trim();
    }
  }
  
  Logger.log('[normalizeDateForComparison] Invalid date value, returning empty string.');
  return '';
}

/**
 * A helper function to format a date string or object as DD/MM/YYYY for the spreadsheet.
 * @param {any} dateValue The date to format.
 * @return {string} The formatted date string in 'DD/MM/YYYY' format.
 */
function formatDateForSheet(dateValue) {
  Logger.log(`[formatDateForSheet] Input value: "${dateValue}" (Type: ${typeof dateValue})`);
  let dateObject;
  if (dateValue instanceof Date) {
    dateObject = dateValue;
    Logger.log('[formatDateForSheet] Input is a Date object.');
  } else if (typeof dateValue === 'string') {
    const ymdParts = dateValue.trim().split('-');
    if (ymdParts.length === 3) {
      Logger.log('[formatDateForSheet] Parsing YYYY-MM-DD string.');
      dateObject = new Date(ymdParts[0], ymdParts[1] - 1, ymdParts[2]);
    } else {
      // It's already in DD/MM/YYYY format, so just return it.
      Logger.log('[formatDateForSheet] Date is already in DD/MM/YYYY format, returning as is.');
      return dateValue.trim();
    }
  }
  
  if (dateObject && !isNaN(dateObject.getTime())) {
    const formattedDate = Utilities.formatDate(dateObject, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    Logger.log(`[formatDateForSheet] Output formatted date: "${formattedDate}"`);
    return formattedDate;
  }
  Logger.log('[formatDateForSheet] Invalid date value, returning empty string.');
  return '';
}

/**
 * Fetches the daily exchange rate data from the ECB's official feed.
 * It includes a check to prevent adding duplicate data.
 */
function appendEcbDailyData() {
  Logger.log('*** Starting appendEcbDailyData() function ***');
  try {
    const DAILY_DATA_URL = 'https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml';
    const SHEET_NAME = 'Extracted Data';

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
      Logger.log(`Sheet "${SHEET_NAME}" not found, a new one was created.`);
    }
    
    const lastRow = sheet.getLastRow();
    Logger.log(`Last row of sheet: ${lastRow}`);

    // Fetch the daily XML date first
    Logger.log(`Fetching daily XML data from: ${DAILY_DATA_URL}`);
    const response = UrlFetchApp.fetch(DAILY_DATA_URL);
    const xmlData = response.getContentText();
    const document = XmlService.parse(xmlData);
    const root = document.getRootElement();
    const ns = XmlService.getNamespace('http://www.ecb.int/vocabulary/2002-08-01/eurofxref');
    const cubeNode = root.getChild('Cube', ns);
    const timeCubeNode = cubeNode.getChild('Cube', ns);

    const newDateFromXml = timeCubeNode.getAttribute('time').getValue();
    Logger.log(`Date from XML: "${newDateFromXml}"`);
    const normalizedNewDate = normalizeDateForComparison(newDateFromXml);
    Logger.log(`Normalized date for comparison: "${normalizedNewDate}"`);

    // First, check for a quick duplicate match with the most recent row (A2)
    if (lastRow > 1) {
      Logger.log('Checking only the most recent date in the sheet for a quick duplicate check.');
      const mostRecentDate = sheet.getRange('A2').getDisplayValue();
      const normalizedMostRecentDate = normalizeDateForComparison(mostRecentDate);
      
      if (normalizedMostRecentDate === normalizedNewDate) {
        const msg = `No new data was added. The daily rate for "${formatDateForSheet(newDateFromXml)}" already exists in the sheet.`;
        Logger.log(`Quick duplicate detected! The date "${normalizedNewDate}" already exists in the most recent row.`);
        try {
          SpreadsheetApp.getUi().alert(msg);
        } catch (e) {
          Logger.log(`Could not display UI alert: ${e.toString()}`);
        }
        return;
      }
    }

    // If no quick match, read all existing dates to check for missing historical data
    const existingDates = new Set();
    if (lastRow > 1) {
      Logger.log('No quick match found. Reading all existing dates from the sheet for a full duplicate check.');
      const datesFromSheet = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
      datesFromSheet.forEach(dateValue => {
        const normalizedDate = normalizeDateForComparison(dateValue);
        if (normalizedDate) {
          existingDates.add(normalizedDate);
        }
      });
      Logger.log(`Found ${existingDates.size} unique existing dates from a full scan.`);
    }

    // Final check for duplicates before proceeding
    if (existingDates.has(normalizedNewDate)) {
        const msg = `No new data was added. The daily rate for "${formatDateForSheet(newDateFromXml)}" already exists in the sheet.`;
        Logger.log(`Full duplicate check detected! The date "${normalizedNewDate}" already exists.`);
        try {
          SpreadsheetApp.getUi().alert(msg);
        } catch (e) {
          Logger.log(`Could not display UI alert: ${e.toString()}`);
        }
        return;
    }

    Logger.log(`No duplicate found. Proceeding to add data for "${normalizedNewDate}".`);
    const currencies = timeCubeNode.getChildren('Cube', ns);
    
    const newDateForSheet = formatDateForSheet(newDateFromXml);
    let newRow = [newDateForSheet];
    let headerRow = [];

    if (lastRow === 0 || sheet.getRange(1, 1).getValue() !== 'Date') {
      const newHeader = ['Date'].concat(currencies.map(c => c.getAttribute('currency').getValue()));
      sheet.appendRow(newHeader);
      headerRow = newHeader;
      Logger.log("Header row written to the sheet.");
    } else {
      headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      Logger.log("Using existing header row.");
    }

    const rates = {};
    currencies.forEach(currencyElement => {
      const currency = currencyElement.getAttribute('currency').getValue();
      const rate = parseFloat(currencyElement.getAttribute('rate').getValue());
      rates[currency] = rate;
    });

    for (let i = 1; i < headerRow.length; i++) {
      const currency = headerRow[i];
      const rate = rates[currency] !== undefined ? rates[currency] : 'N/A';
      newRow.push(rate);
    }
    Logger.log("New row data prepared.");

    // Correct way to insert a new row and set its values
    sheet.insertRowBefore(2);
    sheet.getRange(2, 1, 1, newRow.length).setValues([newRow]);
    Logger.log('New row inserted at the top of the sheet.');

  } catch (e) {
    Logger.log(`An error occurred: ${e.toString()}`);
    // Fallback to logging the error if a UI alert can't be shown
    try {
      SpreadsheetApp.getUi().alert(`An error occurred: ${e.toString()}`);
    } catch (uiException) {
      Logger.log('Failed to show UI alert, error was logged instead.');
    }
  }
}

/**
 * Fetches and appends historical daily exchange rate data.
 * This function should be run manually once to populate the sheet with past data.
 * It is optimized to handle a large number of rows by adding them in a batch.
 */
function fetchAndAppendHistoricalData() {
  Logger.log('*** Starting fetchAndAppendHistoricalData() function ***');
  try {
    const HISTORICAL_DATA_URL = 'https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist.xml';
    const SHEET_NAME = 'Extracted Data';

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
      Logger.log(`Sheet "${SHEET_NAME}" not found, a new one was created.`);
    }
    
    const lastRow = sheet.getLastRow();
    Logger.log(`Last row of sheet: ${lastRow}`);

    const existingDates = new Set();
    if (lastRow > 1) {
      Logger.log('Reading existing dates from the sheet for duplicate checking.');
      const datesFromSheet = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
      datesFromSheet.forEach(dateValue => {
        const normalizedDate = normalizeDateForComparison(dateValue);
        if (normalizedDate) {
          existingDates.add(normalizedDate);
        }
      });
      Logger.log(`Found ${existingDates.size} unique existing dates.`);
    }
    
    Logger.log(`Fetching historical XML data from: ${HISTORICAL_DATA_URL}`);
    const response = UrlFetchApp.fetch(HISTORICAL_DATA_URL);
    const xmlData = response.getContentText();
    const document = XmlService.parse(xmlData);
    const root = document.getRootElement();
    const ns = XmlService.getNamespace('http://www.ecb.int/vocabulary/2002-08-01/eurofxref');
    const cubeNodes = root.getChild('Cube', ns).getChildren('Cube', ns);
    const newRows = [];
    let headerRow = [];

    if (cubeNodes.length > 0) {
      const firstDataPoint = cubeNodes[0].getChildren('Cube', ns);
      headerRow = ['Date'].concat(firstDataPoint.map(c => c.getAttribute('currency').getValue()));
      if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).getValue() !== 'Date') {
        sheet.appendRow(newHeader);
        Logger.log("Header row written based on historical data.");
      } else {
        headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        Logger.log("Using existing header row.");
      }
    }

    Logger.log(`Processing ${cubeNodes.length} historical dates...`);

    cubeNodes.forEach(timeCubeNode => {
      const dateFromXml = timeCubeNode.getAttribute('time').getValue();
      const normalizedDate = normalizeDateForComparison(dateFromXml);
      
      if (!existingDates.has(normalizedDate)) {
        const currencies = timeCubeNode.getChildren('Cube', ns);
        const rates = {};
        currencies.forEach(currencyElement => {
          const currency = currencyElement.getAttribute('currency').getValue();
          const rate = parseFloat(currencyElement.getAttribute('rate').getValue());
          rates[currency] = rate;
        });

        const newDateForSheet = formatDateForSheet(dateFromXml);
        const newRow = [newDateForSheet];
        for (let i = 1; i < headerRow.length; i++) {
          const currency = headerRow[i];
          const rate = rates[currency] !== undefined ? rates[currency] : 'N/A';
          newRow.push(rate);
        }
        newRows.push(newRow);
        Logger.log(`Adding data for date: "${newDateForSheet}" (Normalized: "${normalizedDate}")`);
      } else {
        Logger.log(`Skipping date "${dateFromXml}" as it already exists in the sheet.`);
      }
    });

    if (newRows.length > 0) {
      Logger.log(`Batching ${newRows.length} new rows to be added.`);
      // Insert new rows at the top of the sheet, just below the header
      sheet.insertRowsBefore(2, newRows.length);
      sheet.getRange(2, 1, newRows.length, newRows[0].length).setValues(newRows);
      const msg = `Historical data update complete! Successfully appended ${newRows.length} new historical rows.`;
      Logger.log(`Successfully appended ${newRows.length} new historical rows.`);
      try {
        SpreadsheetApp.getUi().alert(msg);
      } catch (e) {
        Logger.log(`Could not display UI alert: ${e.toString()}`);
      }
    } else {
      const msg = "No new historical data was added, as the dates already exist in the sheet.";
      Logger.log(msg);
      try {
        SpreadsheetApp.getUi().alert(msg);
      } catch (e) {
        Logger.log(`Could not display UI alert: ${e.toString()}`);
      }
    }

  } catch (e) {
    Logger.log(`An error occurred: ${e.toString()}`);
    // Fallback to logging the error if a UI alert can't be shown
    try {
      SpreadsheetApp.getUi().alert(`An error occurred: ${e.toString()}`);
    } catch (uiException) {
      Logger.log('Failed to show UI alert, error was logged instead.');
    }
  }
}
