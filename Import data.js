function myFunction() {
  const sourceID = "1xXAz0NDWl1HC_Am2oY--X8maVxSrZ7pbBaj2BbhjLiA";
  const destID = "11rkYtFYiiDVPmD0RVlTpDvTNkznt0xSwopxGNigAS_Q";

  // Open destination spreadsheet
  const destinationSS = SpreadsheetApp.openById(destID);

  // Get the latest sheet by date in its name
  const sheets = destinationSS.getSheets();
  let latestDate = null;
  let destSheetName = null;

  sheets.forEach(sheet => {
    const date = parseDateFromSheetName(sheet.getName());
    if (date && (!latestDate || date > latestDate)) {
      latestDate = date;
      destSheetName = sheet.getName();
    }
  });

  if (!destSheetName) {
    SpreadsheetApp.getActiveSpreadsheet().toast("❌ No valid date sheet found!", "Error", 4);
    return;
  }

  // Mapping table: [sourceSheet, sourceRange, destinationStartCell]
  const transfers = [
    ["De-shell ", "CJ69", "B3"],
    ["De-shell ", "CJ71", "B4"],

    ["T&I Dryer ", "HB33", "B6"],
    ["T&I Dryer ", "HB34", "B25"],
    ["T&I Dryer ", "HB35", "B20"],
    ["T&I Dryer ", "HB37", "C8"],

    ["T&I mini Dryer ", "HB34", "C25"],
    ["T&I mini Dryer ", "HB35", "C20"],

    ["Old dryer", "HY57", "C20"],

    ["Milk ext", "FQ117", "B22"],

    ["Expel ", "IL50", "B9"],
    ["Expel ", "IM50", "B26"],
    ["Expel ", "IL49", "B23"],
    ["Expel ", "IM49", "B24"],
    ["Expel ", "IL51", "B18"],
    ["Expel ", "IM51", "B19"],
    ["Expel ", "IL48", "B10"],
    ["Expel ", "IM48", "B27"],

    ["Chips Dryer  ", "DU22", "B8"]
  ];

  // Loop through mapping table and transfer data
  transfers.forEach(row => {
    importRange(sourceID, row[0], row[1], destID, destSheetName, row[2]);
  });

  SpreadsheetApp.getActiveSpreadsheet().toast("✅ Data Imported Successfully!", "Import Complete", 4);
}

// Helper: parse sheet name like "March 13" into a Date object
function parseDateFromSheetName(name) {
  try {
    const date = new Date(name + " " + new Date().getFullYear());
    return isNaN(date.getTime()) ? null : date;
  } catch (e) {
    return null;
  }
}

function importRange(sourceID, sourceSheetName, sourceRangeA1, destinationID, destinationSheetName, destinationStartCell) {
  const sourceSS = SpreadsheetApp.openById(sourceID);
  const sourceSheet = sourceSS.getSheetByName(sourceSheetName);
  const sourceRange = sourceSheet.getRange(sourceRangeA1);
  const sourceValues = sourceRange.getValues();

  const destinationSS = SpreadsheetApp.openById(destinationID);
  const destinationSheet = destinationSS.getSheetByName(destinationSheetName);
  const destStart = destinationSheet.getRange(destinationStartCell);

  const destRow = destStart.getRow();
  const destCol = destStart.getColumn();
  const numRows = sourceValues.length;
  const numCols = sourceValues[0].length;

  const destRange = destinationSheet.getRange(destRow, destCol, numRows, numCols);
  destRange.setValues(sourceValues);
}