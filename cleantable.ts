// --- Configuration: set these to your workbook's sheet names in your Excel copy ---
const SOURCE_SHEET_NAME = "IoT Alert data - PASTE HERE";
const DEST_SHEET_NAME = "Monthly raw alert data";

function main(workbook: ExcelScript.Workbook) {
  // 1. Get both worksheets
  let sourceSheet = workbook.getWorksheet(SOURCE_SHEET_NAME);
  let destSheet = workbook.getWorksheet(DEST_SHEET_NAME);
  if (!sourceSheet || !destSheet) {
    console.log("One of the sheets is missing.");
    return;
  }
  // 2. Get the target table in the Monthly tab
  let destTable = destSheet.getTables()[0];
  if (!destTable) {
    console.log(`No table found on the ${DEST_SHEET_NAME} tab.`);
    return;
  }
  // 3. Get used range on source sheet
  let sourceUsedRange = sourceSheet.getUsedRange();
  if (!sourceUsedRange) return;
  let sourceRowCount = sourceUsedRange.getRowCount();
  if (sourceRowCount <= 1) return; // Only header exists
  // 4. Get all data from source (excluding headers)
  let sourceRange = sourceSheet.getRange(`A2:L${sourceRowCount}`);
  let sourceValues = sourceRange.getValues();
  // 5. Track IDs using a combined Set
  let existingIds = new Set<string>();
  // Read historical IDs from the destination table
  let destRange = destTable.getRangeBetweenHeaderAndTotal();
  if (destRange) {
    let destValues = destRange.getValues();
    for (let row of destValues) {
      if (row && row[0] !== undefined && row[0] !== "") {
        existingIds.add(row[0].toString().trim());
      }
    }
  }
  // 6. Filter source data to keep ONLY the first instance of a unique ID
  let rowsToAppend: (string | number | boolean)[][] = [];
  for (let row of sourceValues) {
    if (!row || row[0] === undefined || row[0] === "") {
      continue; // Skip blank or invalid rows
    }
    let eventId = row[0].toString().trim();
    // CRITICAL FIX: If ID is not in the set, add it to rowsToAppend AND add it to existingIds
    // This instantly blocks internal duplicates within the exact same batch run.
    if (!existingIds.has(eventId)) {
      rowsToAppend.push(row);
      existingIds.add(eventId);
    }
  }
  // 7. Append unique data to the destination table if any exists
  if (rowsToAppend.length > 0) {
    destTable.addRows(-1, rowsToAppend);
  }
  // 8. Clear the source sheet data (keeping headers intact)
  sourceRange.clear(ExcelScript.ClearApplyTo.contents);
}
