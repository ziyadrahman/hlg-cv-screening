
/**
 * Retrieves a sheet by name or throws an actionable error.
 */
function getRequiredSheet(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    const available = ss.getSheets()
      .map(s => s.getName())
      .join(', ');

    throw new Error(
      `Sheet "${sheetName}" not found. Available sheets: ${available}`
    );
  }

  return sheet;
}


/**
 * Builds a header map using row 1.
 */
function getHeaderMap(sheet) {
  const lastCol = sheet.getLastColumn();

  if (lastCol === 0) {
    throw new Error(
      `Sheet "${sheet.getName()}" has no header row.`
    );
  }

  const headers = sheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0];

  const map = {};

  headers.forEach((header, idx) => {
    const key = String(header || '').trim();

    if (key) {
      map[key] = idx;
    }
  });

  return {
    map: map,
    totalCols: lastCol
  };
}


/**
 * Converts a row array into an object using headers.
 */
function rowToObject(headerMap, rowValues) {
  const obj = {};

  Object.keys(headerMap).forEach(header => {
    obj[header] = rowValues[headerMap[header]];
  });

  return obj;
}


/**
 * Finds the next available application row.
 *
 * Only Candidate Name, Email and Position determine
 * whether a row contains an actual application.
 *
 * Formulas, dropdowns and formatting in other columns
 * are ignored.
 */
function getNextApplicationRow(sheet) {
  const { map } = getHeaderMap(sheet);

  const requiredHeaders = [
    CONFIG.APP_HEADERS.CANDIDATE_NAME,
    CONFIG.APP_HEADERS.EMAIL,
    CONFIG.APP_HEADERS.POSITION
  ];

  requiredHeaders.forEach(header => {
    if (map[header] === undefined) {
      throw new Error(
        `Missing required application header: ${header}`
      );
    }
  });

  const nameCol = map[CONFIG.APP_HEADERS.CANDIDATE_NAME] + 1;
  const emailCol = map[CONFIG.APP_HEADERS.EMAIL] + 1;
  const positionCol = map[CONFIG.APP_HEADERS.POSITION] + 1;

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return 2;
  }

  const rowCount = lastRow - 1;

  const names = sheet
    .getRange(2, nameCol, rowCount, 1)
    .getValues();

  const emails = sheet
    .getRange(2, emailCol, rowCount, 1)
    .getValues();

  const positions = sheet
    .getRange(2, positionCol, rowCount, 1)
    .getValues();

  // Find the last row containing an actual candidate.
  let lastCandidateRow = 1;

  for (let i = 0; i < rowCount; i++) {
    const hasCandidate =
      String(names[i][0] || '').trim() !== '' ||
      String(emails[i][0] || '').trim() !== '' ||
      String(positions[i][0] || '').trim() !== '';

    if (hasCandidate) {
      lastCandidateRow = i + 2;
    }
  }

  return lastCandidateRow + 1;
}


/**
 * Appends an application to the next available candidate row.
 *
 * Preserves existing formatting and dropdown validation
 * by copying them from the previous candidate row.
 *
 * Does not overwrite existing candidate records.
 */
function appendObjectAsRow(sheet, dataObj) {
  const lock = LockService.getDocumentLock();

  lock.waitLock(30000);

  try {
    const { map, totalCols } = getHeaderMap(sheet);

    const targetRow = getNextApplicationRow(sheet);

    // Ensure the target row exists.
    if (targetRow > sheet.getMaxRows()) {
      sheet.insertRowsAfter(
        sheet.getMaxRows(),
        targetRow - sheet.getMaxRows()
      );
    }

    // Copy formatting and data validation from previous row.
    if (targetRow > 2) {
      sheet.getRange(targetRow - 1, 1, 1, totalCols)
        .copyTo(
          sheet.getRange(targetRow, 1, 1, totalCols),
          SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
          false
        );

      sheet.getRange(targetRow - 1, 1, 1, totalCols)
        .copyTo(
          sheet.getRange(targetRow, 1, 1, totalCols),
          SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,
          false
        );
    }

    // Build candidate data row.
    const row = new Array(totalCols).fill('');

    Object.keys(dataObj).forEach(key => {
      if (Object.prototype.hasOwnProperty.call(map, key)) {
        row[map[key]] =
          dataObj[key] !== undefined && dataObj[key] !== null
            ? dataObj[key]
            : '';
      }
    });

    // Write candidate information.
    sheet.getRange(targetRow, 1, 1, totalCols)
      .setValues([row]);

    console.log(
      `Application written successfully to row ${targetRow}.`
    );

    return targetRow;

  } finally {
    lock.releaseLock();
  }
}


/**
 * Normalizes text for duplicate comparison.
 */
function normalizeText(value) {
  return String(value || '')
    .trim()
    .toLowerCase();
}


/**
 * Checks duplicate applications using email + position.
 */
function isDuplicateApplication(
  applicationsSheet,
  email,
  position
) {
  const lastRow = applicationsSheet.getLastRow();

  if (lastRow < 2) {
    return false;
  }

  const { map, totalCols } =
    getHeaderMap(applicationsSheet);

  const emailIdx = map[CONFIG.APP_HEADERS.EMAIL];
  const posIdx = map[CONFIG.APP_HEADERS.POSITION];

  if (emailIdx === undefined || posIdx === undefined) {
    throw new Error(
      'Applications sheet is missing Email or Position headers.'
    );
  }

  const targetEmail = normalizeText(email);
  const targetPos = normalizeText(position);

  if (!targetEmail || !targetPos) {
    return false;
  }

  const rows = applicationsSheet
    .getRange(2, 1, lastRow - 1, totalCols)
    .getValues();

  return rows.some(row =>
    normalizeText(row[emailIdx]) === targetEmail &&
    normalizeText(row[posIdx]) === targetPos
  );
}


/**
 * Retrieves the matching Job Description.
 */
function getJobDescriptionByPosition(jdSheet, position) {
  const lastRow = jdSheet.getLastRow();

  if (lastRow < 2) {
    return null;
  }

  const { map, totalCols } = getHeaderMap(jdSheet);

  const rows = jdSheet
    .getRange(2, 1, lastRow - 1, totalCols)
    .getValues();

  const targetPos = normalizeText(position);

  for (let i = 0; i < rows.length; i++) {
    const record = rowToObject(map, rows[i]);

    if (
      normalizeText(record[CONFIG.JD_HEADERS.POSITION]) ===
      targetPos
    ) {
      return {
        position: String(
          record[CONFIG.JD_HEADERS.POSITION] || ''
        ).trim(),

        experience: String(
          record[CONFIG.JD_HEADERS.EXPERIENCE] || ''
        ).trim(),

        education: String(
          record[CONFIG.JD_HEADERS.EDUCATION] || ''
        ).trim(),

        mustHave: String(
          record[CONFIG.JD_HEADERS.MUST_HAVE] || ''
        ).trim(),

        goodToHave: String(
          record[CONFIG.JD_HEADERS.GOOD_TO_HAVE] || ''
        ).trim()
      };
    }
  }

  return null;
}
