/** Sends the matching email when HR picks a decision. */
function onHrDecisionEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.SHEETS.APPLICATIONS) return;
  if (e.range.getRow() < 2) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const headers = sheet
      .getRange(1, 1, 1, sheet.getLastColumn())
      .getValues()[0]
      .map(h => String(h).trim());

    const decisionCol = headers.indexOf(CONFIG.APP_HEADERS.HR_DECISION) + 1;
    if (e.range.getColumn() !== decisionCol) return;

    const row = e.range.getRow();

    const getValue = header => {
      const col = headers.indexOf(header);
      return col === -1 ? '' : sheet.getRange(row, col + 1).getValue();
    };

    const setValue = (header, value) => {
      const col = headers.indexOf(header);
      if (col !== -1) sheet.getRange(row, col + 1).setValue(value);
    };

    const decision = String(e.range.getValue()).trim();
    const email = String(getValue(CONFIG.APP_HEADERS.EMAIL)).trim();
    const name = String(getValue(CONFIG.APP_HEADERS.CANDIDATE_NAME)).trim();
    const position = String(getValue(CONFIG.APP_HEADERS.POSITION)).trim();
    const duplicate = String(getValue(CONFIG.APP_HEADERS.DUPLICATE)).trim();

    if (!['Shortlist', 'Reject', 'Request Info'].includes(decision)) return;
    if (duplicate.toLowerCase() === 'yes') return;

    // The cell note remembers which emails this candidate already received.
    const sentCell = sheet.getRange(
      row, headers.indexOf(CONFIG.APP_HEADERS.EMAIL_SENT_AT) + 1);
    const sent = sentCell.getNote();
    if (sent.includes(decision)) return;

    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      setValue(CONFIG.APP_HEADERS.ERROR, 'Invalid or missing candidate email.');
      return;
    }

    const templates = {
      'Shortlist': {
        subject: `Application Update – ${position}`,
        body: `Dear ${name || 'Candidate'},

Thank you for applying for the ${position} position.

We are pleased to inform you that your application has been shortlisted for the next stage of our recruitment process.

Our HR team will share further details regarding the next steps.

Best regards,
HR Team
HLG Business Solutions`
      },
      'Reject': {
        subject: `Application Update – ${position}`,
        body: `Dear ${name || 'Candidate'},

Thank you for your interest in the ${position} position at HLG Business Solutions.

After reviewing your application, we regret to inform you that we will not be progressing with your application at this time.

We appreciate your interest and wish you success in your career.

Best regards,
HR Team
HLG Business Solutions`
      },
      'Request Info': {
        subject: `Additional Information Required – ${position}`,
        body: `Dear ${name || 'Candidate'},

Thank you for applying for the ${position} position at HLG Business Solutions.

We would like to request some additional information regarding your application.

Please reply to this email with the relevant details requested by our HR team.

Thank you for your cooperation.

Best regards,
HR Team
HLG Business Solutions`
      }
    };

    const template = templates[decision];

    try {
      MailApp.sendEmail({
        to: email,
        subject: template.subject,
        body: template.body,
        name: 'HLG Business Solutions HR'
      });

      sentCell.setNote(sent + decision + ';');
      setValue(CONFIG.APP_HEADERS.EMAIL_SENT_AT, new Date());
      setValue(CONFIG.APP_HEADERS.STATUS, 'HR Email Sent');
      setValue(CONFIG.APP_HEADERS.ERROR, '');

    } catch (error) {
      setValue(CONFIG.APP_HEADERS.STATUS, 'HR Email Failed');
      setValue(CONFIG.APP_HEADERS.ERROR, error.message);
      console.error(error);
    }

  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}


/** Run once to install the HR decision trigger. */
function installHrDecisionTrigger() {
  const exists = ScriptApp.getProjectTriggers()
    .some(t => t.getHandlerFunction() === 'onHrDecisionEdit');

  if (exists) {
    console.log('HR decision trigger already installed.');
    return;
  }

  ScriptApp.newTrigger('onHrDecisionEdit')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();

  console.log('HR decision email trigger installed.');
}
