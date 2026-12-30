/** Sorts candidates by position, then highest score. */
function sortApplications(sheet) {
  const lock = LockService.getScriptLock(); // same lock as the HR email handler
  lock.waitLock(30000);
  try {
    const { map, totalCols } = getHeaderMap(sheet);
    const count = getNextApplicationRow(sheet) - 2;
    if (count < 2) return;
    sheet.getRange(2, 1, count, totalCols).sort([
      { column: map[CONFIG.APP_HEADERS.POSITION] + 1, ascending: true },
      { column: map[CONFIG.APP_HEADERS.AI_SCORE] + 1, ascending: false }
    ]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}


/** Run by hand to sort the rows already in the sheet. */
function sortNow() {
  sortApplications(getRequiredSheet(
    SpreadsheetApp.getActiveSpreadsheet(), CONFIG.SHEETS.APPLICATIONS));
}
