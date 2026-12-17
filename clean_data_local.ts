/**
 * CleanData.ts — Office Script
 *
 * Run this from the "Automate" tab in Excel (Windows, Mac, or Excel on the web)
 * after opening/pasting the downloaded CSV into a sheet.
 *
 * What it does:
 *   1. Removes all rows where "Source" = EXCLUDED_SOURCE (set below)
 *   2. Splits the "Date" column on "T":
 *        - date part stays in "Date"
 *        - time part goes into a new "Time" column, with every "Z" removed
 *
 * After running, the active sheet is cleaned in place — just select the
 * range and copy/paste into your online workbook.
 *
 * Before running, set EXCLUDED_SOURCE to the real value in your own copy of
 * this script inside Excel. Keep the real value out of this repository.
 */

// --- Configuration: replace the placeholder in your Excel copy only ---
const EXCLUDED_SOURCE = "<SOURCE_TO_EXCLUDE>";

function main(workbook: ExcelScript.Workbook) {
    const sheet = workbook.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();

    if (!usedRange) {
        console.log("No data found on this sheet.");
        return;
    }

    const values = usedRange.getValues() as string[][];

    if (values.length < 2) {
        console.log("No data rows found.");
        return;
    }

    const header = values[0].map((h) => String(h).trim());
    const sourceCol = header.indexOf("Source");
    const dateCol = header.indexOf("Date");

    if (sourceCol === -1) {
        console.log("Could not find a 'Source' column in row 1.");
        return;
    }
    if (dateCol === -1) {
        console.log("Could not find a 'Date' column in row 1.");
        return;
    }

    // --- Step 1: remove rows where Source = EXCLUDED_SOURCE ---
    const dataRows = values.slice(1);
    const filteredRows = dataRows.filter(
        (row) => String(row[sourceCol]).trim() !== EXCLUDED_SOURCE
    );

    // --- Step 2 & 3: split Date into Date + Time (Z stripped) ---
    const newHeader = [...header, "Time"];
    const newRows = filteredRows.map((row) => {
        const fullVal = String(row[dateCol] ?? "").trim();
        let datePart = fullVal;
        let timePart = "";

        const tPos = fullVal.indexOf("T");
        if (tPos !== -1) {
            datePart = fullVal.substring(0, tPos);
            timePart = fullVal.substring(tPos + 1);
        }

        timePart = timePart.split("Z").join(""); // remove every "Z"

        const newRow = [...row];
        newRow[dateCol] = datePart;
        newRow.push(timePart);
        return newRow;
    });

    const outRows = [newHeader, ...newRows];

    // --- Write results back to the sheet ---
    // Clear the old used range first (old data may have had more/fewer columns)
    usedRange.clear(ExcelScript.ClearApplyTo.contents);

    const numRows = outRows.length;
    const numCols = newHeader.length;
    const targetRange = sheet
        .getRangeByIndexes(0, 0, numRows, numCols);
    targetRange.setValues(outRows);

    // Auto-fit columns for readability
    sheet.getUsedRange().getFormat().autofitColumns();

    console.log(
        `Done. Input rows: ${dataRows.length}, ` +
        `Removed: ${dataRows.length - filteredRows.length} (Source = "${EXCLUDED_SOURCE}"), ` +
        `Output rows: ${filteredRows.length}`
    );
}
