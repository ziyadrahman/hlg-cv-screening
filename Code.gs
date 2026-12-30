/** HLG AI CV SCREENING: form submission workflow. */

function onFormSubmitHandler(e) {

  if (!e || !e.range) {
    console.warn('Missing form submission event.');
    return;
  }

  let applicationsSheet = null;
  let applicationIdentity = null;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const responseSheet = e.range.getSheet();

    applicationsSheet = getRequiredSheet(ss, CONFIG.SHEETS.APPLICATIONS);
    const jdSheet = getRequiredSheet(ss, CONFIG.SHEETS.JOB_DESCRIPTIONS);

    // Read submitted form data.
    const { map: formMap } = getHeaderMap(responseSheet);
    const submission = rowToObject(formMap, e.range.getValues()[0]);
    const read = header => String(submission[header] || '').trim();

    const candidateName = read(CONFIG.FORM_HEADERS.FULL_NAME);
    const email = read(CONFIG.FORM_HEADERS.EMAIL);
    const position = read(CONFIG.FORM_HEADERS.POSITION);
    const cvLink = read(CONFIG.FORM_HEADERS.UPLOAD_CV);

    console.log(`Processing "${candidateName}" (${position})`);

    if (!candidateName || !email || !position || !cvLink) {
      throw new Error('Required candidate information is missing.');
    }

    const isDuplicate = isDuplicateApplication(applicationsSheet, email, position);
    const jobDescription = getJobDescriptionByPosition(jdSheet, position);

    // Save the application before AI processing.
    const appRecord = {};
    appRecord[CONFIG.APP_HEADERS.CANDIDATE_NAME] = candidateName;
    appRecord[CONFIG.APP_HEADERS.EMAIL] = email;
    appRecord[CONFIG.APP_HEADERS.POSITION] = position;
    appRecord[CONFIG.APP_HEADERS.CV_LINK] = cvLink;
    appRecord[CONFIG.APP_HEADERS.HR_DECISION] = 'Pending';
    appRecord[CONFIG.APP_HEADERS.DUPLICATE] = isDuplicate ? 'Yes' : 'No';
    appRecord[CONFIG.APP_HEADERS.STATUS] = isDuplicate
      ? 'Duplicate - Pending Review'
      : 'Pending AI Screening';
    appRecord[CONFIG.APP_HEADERS.ERROR] = '';

    appendObjectAsRow(applicationsSheet, appRecord);
    applicationIdentity = { email: email, position: position, cvLink: cvLink };

    if (isDuplicate) {
      console.log('Duplicate application. AI screening skipped.');
      return;
    }

    if (!jobDescription) {
      throw new Error(`No Job Description found for "${position}".`);
    }

    // Step 1: read the CV.
    const extraction = extractCvTextFromUrl(cvLink);
    if (!extraction.success) {
      throw new Error('CV extraction failed: ' + extraction.error);
    }

    // Step 2: score it.
    const evaluation = evaluateCandidateWithGemini(extraction.text, jobDescription);

    // Step 3: write the results.
    const aiRecord = {};
    aiRecord[CONFIG.APP_HEADERS.PHONE] = evaluation.phone;
    aiRecord[CONFIG.APP_HEADERS.EXPERIENCE] = evaluation.years_of_experience;
    aiRecord[CONFIG.APP_HEADERS.SKILLS] = evaluation.key_skills;
    aiRecord[CONFIG.APP_HEADERS.AI_SCORE] = evaluation.ai_score;
    aiRecord[CONFIG.APP_HEADERS.STRENGTHS] = evaluation.strengths;
    aiRecord[CONFIG.APP_HEADERS.MISSING_REQUIREMENTS] = evaluation.missing_requirements;
    aiRecord[CONFIG.APP_HEADERS.CATEGORY] = evaluation.category;
    aiRecord[CONFIG.APP_HEADERS.AI_REASON] = evaluation.ai_reason;
    aiRecord[CONFIG.APP_HEADERS.STATUS] = 'AI Screening Completed';
    aiRecord[CONFIG.APP_HEADERS.ERROR] = '';

    updateApplicationRecord(applicationsSheet, applicationIdentity, aiRecord);
    console.log(`AI screening completed for "${candidateName}".`);

  } catch (err) {

    console.error('Application processing failed: ' + err.message);

    // Keep the application and record the failure in its row.
    if (applicationsSheet && applicationIdentity) {
      try {
        const errorRecord = {};
        errorRecord[CONFIG.APP_HEADERS.STATUS] = 'AI Screening Failed';
        errorRecord[CONFIG.APP_HEADERS.ERROR] = String(err.message).substring(0, 1000);
        updateApplicationRecord(applicationsSheet, applicationIdentity, errorRecord);
      } catch (updateError) {
        console.error('Could not record the error: ' + updateError.message);
      }
    }

  } finally {
    // Runs after success, failure or duplicate.
    if (applicationIdentity) sortApplications(applicationsSheet);
  }
}


/** Updates one application without overwriting other columns. */
function updateApplicationRecord(sheet, identity, data) {

  // Stops a sort from moving rows while we write.
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();

    if (lastRow < 2) {
      throw new Error('Applications sheet has no candidate records.');
    }

    const headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
    const emailColumn = headers.indexOf(CONFIG.APP_HEADERS.EMAIL) + 1;
    const positionColumn = headers.indexOf(CONFIG.APP_HEADERS.POSITION) + 1;
    const cvColumn = headers.indexOf(CONFIG.APP_HEADERS.CV_LINK) + 1;

    if (!emailColumn || !positionColumn || !cvColumn) {
      throw new Error('Required application headers are missing.');
    }

    const values = sheet.getRange(2, 1, lastRow - 1, lastColumn).getDisplayValues();
    let targetRow = -1;

    for (let i = values.length - 1; i >= 0; i--) {
      const row = values[i];
      if (
        row[emailColumn - 1].trim() === identity.email &&
        row[positionColumn - 1].trim() === identity.position &&
        row[cvColumn - 1].trim() === identity.cvLink
      ) {
        targetRow = i + 2;
        break;
      }
    }

    if (targetRow === -1) {
      throw new Error('Could not locate the application row to update.');
    }

    Object.keys(data).forEach(header => {
      const column = headers.indexOf(header) + 1;
      if (!column) {
        throw new Error(`Applications column not found: ${header}`);
      }
      sheet.getRange(targetRow, column).setValue(data[header]);
    });

  } finally {
    SpreadsheetApp.flush(); // save the changes before unlocking
    lock.releaseLock();
  }
}


/** Run once to install the form submission trigger. */
function installTriggers() {

  const handler = 'onFormSubmitHandler';
  const exists = ScriptApp.getProjectTriggers()
    .some(t => t.getHandlerFunction() === handler);

  if (exists) {
    console.log('Form submission trigger already exists.');
    return;
  }

  ScriptApp.newTrigger(handler)
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onFormSubmit()
    .create();

  console.log('Form submission trigger installed.');
}


/** Run to check the sheets and API key. */
function verifySetup() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(CONFIG.SHEETS).forEach(key => {
    getHeaderMap(getRequiredSheet(ss, CONFIG.SHEETS[key]));
  });

  const apiKey = PropertiesService.getScriptProperties()
    .getProperty(CONFIG.SCRIPT_PROPERTIES.GEMINI_API_KEY);

  if (!apiKey) {
    console.warn('Gemini API key is missing.');
  } else {
    console.log('Gemini API key is configured.');
  }

  console.log('Setup verification completed.');
}
