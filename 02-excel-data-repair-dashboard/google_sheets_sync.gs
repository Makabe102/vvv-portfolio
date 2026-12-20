/**
 * Google Sheets Automated Cleanup & Formula Repair Utility
 * Adds a custom menu inside Google Sheets to clean text-formatted currency,
 * remove duplicate order IDs, and rebuild live Net Profit & Margin formulas.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("KPI Tools")
    .addItem("Clean Data & Repair Formulas", "cleanAndRepairSheet")
    .addToUi();
}

function cleanAndRepairSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Clean_Transactions") || ss.getActiveSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const seen = new Set();
  const cleaned = [data[0]];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const orderId = String(row[0] || "").trim().toUpperCase();
    if (!orderId || seen.has(orderId)) continue;
    seen.add(orderId);

    const status = String(row[5] || "").trim().toLowerCase();
    const parseNum = (v) => Number(String(v).replace(/[^0-9.\-]/g, "")) || 0;
    const rev = status === "paid" ? parseNum(row[6]) : 0;
    const exp = status === "paid" ? parseNum(row[7]) : 0;

    cleaned.push([orderId, row[1], row[2], String(row[3]).trim(), String(row[4]).trim(), status === "paid" ? "Paid" : "Refunded", rev, exp, "", ""]);
  }

  sheet.clearContents();
  sheet.getRange(1, 1, cleaned.length, cleaned[0].length).setValues(cleaned);

  // Restore live recalculating formulas for Profit (I) and Margin (J)
  for (let r = 2; r <= cleaned.length; r++) {
    sheet.getRange(r, 9).setFormula(`=G${r}-H${r}`);
    sheet.getRange(r, 10).setFormula(`=IFERROR(I${r}/G${r},0)`);
  }
  sheet.getRange(2, 7, cleaned.length - 1, 3).setNumberFormat("$#,##0.00");
  sheet.getRange(2, 10, cleaned.length - 1, 1).setNumberFormat("0.0%");
  SpreadsheetApp.getActive().toast(`Cleaned ${cleaned.length - 1} unique rows and repaired all formulas.`);
}
