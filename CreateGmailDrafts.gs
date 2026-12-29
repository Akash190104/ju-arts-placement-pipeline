/**
 * ============================================================================
 * Jadavpur University — Faculty of Arts
 * Campus Recruitment Gmail Draft Automation (Google Apps Script)
 * ============================================================================
 *
 * SETUP INSTRUCTIONS (Zero API Keys Required):
 * 1. Upload `University_Recruiters_Master.xlsx` to Google Drive and open it in
 *    Google Sheets (File -> Save as Google Sheets).
 * 2. In Google Sheets, click: Extensions -> Apps Script.
 * 3. Delete any placeholder code in `Code.gs` and paste this entire file.
 * 4. Click Save (Ctrl+S / Cmd+S), name the project "JU Arts Placement Drafts",
 *    and reload the Google Sheet.
 * 5. A new menu "Placement Outreach" will appear in the top toolbar:
 *      - Dry Run — Preview Eligible Rows
 *      - Generate Gmail Drafts (All Eligible Rows)
 *      - Create Draft for Selected Row Only
 * 6. On first run, Google will ask you to authorize spreadsheet & Gmail draft
 *    permissions for your own Google account.
 *
 * SAFETY GUARANTEE:
 * - This script ONLY creates drafts using `GmailApp.createDraft(...)`.
 * - It NEVER dispatches or transmits any email automatically.
 * - Coordinators review, refine, and dispatch every draft manually from
 *   Gmail -> Drafts.
 * ============================================================================
 */

const CONFIG = {
  SHEET_NAME: 'Master_Tracker',
  UNIVERSITY_NAME: 'Jadavpur University — Faculty of Arts',
  PLACEMENT_CELL_TITLE: 'Training & Placement Cell, Faculty of Arts, Jadavpur University',
  PLACEMENT_OFFICER: 'Mr. Subhendu Kundu',
  PLACEMENT_EMAILS: 'officer.placement@jadavpuruniversity.in | cpc.ju@jadavpuruniversity.in | juafsu.placement@gmail.com',
  PLACEMENT_ADDRESS: 'Placement Office, First Floor, TEQIP, Jadavpur University, Kolkata – 700032',
  UNIVERSITY_WEBSITE: 'https://jadavpuruniversity.in',
  FACULTY_BROCHURE_URL: 'https://drive.google.com/file/d/1NrrrjrBipnxgJlXFYegf845CYBSmXtHa/view',
  UNIVERSITY_RANKING_LINE: 'NIRF Ranked #1 State Public University | #9 University | #18 Overall',
  MAX_DRAFTS_PER_RUN: 40,
  STATUS_CREATED: 'Draft Created in Gmail',
  STATUS_SENT: 'Sent',
  SKIP_STATUSES: ['Draft Created in Gmail', 'Sent'],
  FLUSH_INTERVAL: 5,
  PREVIEW_MAX_ITEMS: 15,
};

/**
 * Exact header names from `Master_Tracker` row 1.
 * All column indices are resolved dynamically at runtime by matching these names.
 */
const HEADERS = {
  JOB_ID: 'Job_ID',
  COMPANY_NAME: 'Company_Name',
  JOB_TITLE: 'Job_Title',
  LOCATION_WORK_MODE: 'Location_Work_Mode',
  PRIMARY_DEPARTMENT: 'Primary_Department',
  SECONDARY_DEPARTMENTS: 'Secondary_Departments',
  MATCHED_SYLLABUS_SKILLS: 'Matched_Syllabus_Skills',
  DEPT_GOOGLE_DOC_LINK: 'Dept_Google_Doc_Link',
  HR_CONTACT_NAME: 'HR_Contact_Name',
  HR_EMAIL: 'HR_Email',
  EMAIL_DRAFT_STATUS: 'Email_Draft_Status',
  LAST_UPDATED_DATE: 'Last_Updated_Date',
};

const REQUIRED_HEADERS = [
  HEADERS.COMPANY_NAME,
  HEADERS.JOB_TITLE,
  HEADERS.PRIMARY_DEPARTMENT,
  HEADERS.HR_EMAIL,
  HEADERS.EMAIL_DRAFT_STATUS,
  HEADERS.LAST_UPDATED_DATE,
];

const PLACEHOLDER_TEXT_SET = {
  '': true,
  '-': true,
  '--': true,
  'n/a': true,
  'na': true,
  'none': true,
  'nil': true,
  'null': true,
  'unknown': true,
  'tbd': true,
  'not available': true,
  'not specified': true,
};

const EMAIL_VALIDATION_REGEX =
  /^[a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?(?:\.[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?)*\.[a-zA-Z]{2,}$/;

/**
 * Runs automatically when the Google Sheet opens and installs the custom menu.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Placement Outreach')
    .addItem('Generate Gmail Drafts (All Eligible Rows)', 'createRecruiterGmailDrafts')
    .addItem('Dry Run — Preview Eligible Rows', 'previewEligibleDrafts')
    .addItem('Create Draft for Selected Row Only', 'createDraftForActiveRow')
    .addToUi();
}

/**
 * Batch action: Creates personalized Gmail drafts for all eligible rows in
 * `Master_Tracker` up to `CONFIG.MAX_DRAFTS_PER_RUN`, updating each processed
 * row's `Email_Draft_Status` and `Last_Updated_Date` immediately.
 */
function createRecruiterGmailDrafts() {
  const sheet = getMasterSheet_();
  if (!sheet) {
    return;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    showAlert_(
      'No Lead Rows Found',
      'The "' + CONFIG.SHEET_NAME + '" sheet has no recruiter rows below the header row.'
    );
    return;
  }

  const colMap = resolveColumnMap_(data[0]);
  if (!colMap) {
    return;
  }

  const skipStatusSet = buildSkipStatusSet_();
  const statusColNum = colMap[HEADERS.EMAIL_DRAFT_STATUS] + 1;
  const dateColNum = colMap[HEADERS.LAST_UPDATED_DATE] + 1;
  const todayStamp = formatTodayDate_();

  let createdCount = 0;
  let skippedAlreadyProcessed = 0;
  let skippedNoEmail = 0;
  const skippedInvalidEmails = [];
  let remainingEligible = 0;
  const errors = [];

  for (let i = 1; i < data.length; i++) {
    const rowValues = data[i];
    const sheetRowNum = i + 1;
    const record = extractRowRecord_(rowValues, colMap, sheetRowNum);

    if (isBlankLeadRow_(record)) {
      continue;
    }

    if (shouldSkipStatus_(record.emailDraftStatus, skipStatusSet)) {
      skippedAlreadyProcessed++;
      continue;
    }

    const emailParse = parseValidEmails_(record.hrEmail);
    if (emailParse.isEmpty) {
      skippedNoEmail++;
      continue;
    }

    if (emailParse.validEmails.length === 0) {
      skippedInvalidEmails.push(
        formatRowTag_(record) + ': "' + record.hrEmail + '"'
      );
      continue;
    }

    if (createdCount >= CONFIG.MAX_DRAFTS_PER_RUN) {
      remainingEligible++;
      continue;
    }

    const recipient = emailParse.validEmails.join(', ');
    const emailPayload = buildOutreachEmail_(record);

    try {
      GmailApp.createDraft(recipient, emailPayload.subject, emailPayload.plainBody, {
        htmlBody: emailPayload.htmlBody,
      });

      sheet.getRange(sheetRowNum, statusColNum).setValue(CONFIG.STATUS_CREATED);
      sheet.getRange(sheetRowNum, dateColNum).setValue(todayStamp);
      createdCount++;

      if (createdCount % CONFIG.FLUSH_INTERVAL === 0) {
        SpreadsheetApp.flush();
      }
    } catch (err) {
      const msg = err && err.message ? err.message : String(err);
      errors.push(formatRowTag_(record) + ' (' + recipient + '): ' + msg);
      Logger.log('Draft creation failed for row ' + sheetRowNum + ': ' + msg);
    }
  }

  SpreadsheetApp.flush();

  const summaryLines = [
    'Gmail Draft Generation Complete (' + CONFIG.SHEET_NAME + ')',
    '',
    '• Drafts Created in Gmail: ' + createdCount,
    '• Skipped (Already Drafted / Sent): ' + skippedAlreadyProcessed,
    '• Skipped (No HR Email): ' + skippedNoEmail,
    '• Skipped (Invalid HR Email): ' + skippedInvalidEmails.length,
  ];

  if (remainingEligible > 0) {
    summaryLines.push(
      '• Remaining Eligible (Deferred by ' +
        CONFIG.MAX_DRAFTS_PER_RUN +
        '-Draft Batch Limit): ' +
        remainingEligible
    );
    summaryLines.push(
      '  -> Re-run "Generate Gmail Drafts (All Eligible Rows)" to process the next batch.'
    );
  }

  if (skippedInvalidEmails.length > 0) {
    summaryLines.push('');
    summaryLines.push('Sample Invalid HR Email Rows (please verify):');
    const maxInvalidToShow = Math.min(skippedInvalidEmails.length, 6);
    for (let k = 0; k < maxInvalidToShow; k++) {
      summaryLines.push('  - ' + skippedInvalidEmails[k]);
    }
    if (skippedInvalidEmails.length > maxInvalidToShow) {
      summaryLines.push(
        '  ...and ' + (skippedInvalidEmails.length - maxInvalidToShow) + ' more.'
      );
    }
  }

  if (errors.length > 0) {
    summaryLines.push('');
    summaryLines.push('Errors Encountered (' + errors.length + '):');
    const maxErrorsToShow = Math.min(errors.length, 5);
    for (let e = 0; e < maxErrorsToShow; e++) {
      summaryLines.push('  - ' + errors[e]);
    }
    if (errors.length > maxErrorsToShow) {
      summaryLines.push('  ...and ' + (errors.length - maxErrorsToShow) + ' more (see Apps Script Logs).');
    }
  }

  if (createdCount > 0) {
    summaryLines.push('');
    summaryLines.push(
      'Next Step: Open Gmail -> Drafts to review and manually dispatch each message.'
    );
  }

  showAlert_('Placement Outreach — Draft Summary', summaryLines.join('\n'));
}

/**
 * Dry-run action: Inspects `Master_Tracker` and previews all eligible rows
 * WITHOUT creating any Gmail drafts or modifying any spreadsheet cells.
 */
function previewEligibleDrafts() {
  const sheet = getMasterSheet_();
  if (!sheet) {
    return;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    showAlert_(
      'Dry Run — No Lead Rows Found',
      'The "' + CONFIG.SHEET_NAME + '" sheet has no recruiter rows below the header row.'
    );
    return;
  }

  const colMap = resolveColumnMap_(data[0]);
  if (!colMap) {
    return;
  }

  const skipStatusSet = buildSkipStatusSet_();
  let totalActiveRows = 0;
  let skippedAlreadyProcessed = 0;
  let skippedNoEmail = 0;
  const skippedInvalidEmails = [];
  const eligibleRows = [];

  for (let i = 1; i < data.length; i++) {
    const record = extractRowRecord_(data[i], colMap, i + 1);
    if (isBlankLeadRow_(record)) {
      continue;
    }
    totalActiveRows++;

    if (shouldSkipStatus_(record.emailDraftStatus, skipStatusSet)) {
      skippedAlreadyProcessed++;
      continue;
    }

    const emailParse = parseValidEmails_(record.hrEmail);
    if (emailParse.isEmpty) {
      skippedNoEmail++;
      continue;
    }

    if (emailParse.validEmails.length === 0) {
      skippedInvalidEmails.push(
        formatRowTag_(record) + ': "' + record.hrEmail + '"'
      );
      continue;
    }

    eligibleRows.push({
      record: record,
      recipient: emailParse.validEmails.join(', '),
    });
  }

  const willProcessNextRun = Math.min(eligibleRows.length, CONFIG.MAX_DRAFTS_PER_RUN);
  const deferredCount = Math.max(0, eligibleRows.length - CONFIG.MAX_DRAFTS_PER_RUN);

  const lines = [
    'Dry Run Preview — NO drafts were created and NO cells were modified.',
    '',
    '• Active Lead Rows Scanned: ' + totalActiveRows,
    '• Eligible Rows Ready for Drafts: ' + eligibleRows.length,
    '  (Next batch will process up to ' + willProcessNextRun + ' of ' + eligibleRows.length + ')',
    '• Skipped (Already Drafted / Sent): ' + skippedAlreadyProcessed,
    '• Skipped (No HR Email): ' + skippedNoEmail,
    '• Skipped (Invalid HR Email): ' + skippedInvalidEmails.length,
  ];

  if (deferredCount > 0) {
    lines.push(
      '• Deferred Beyond Batch Cap (' + CONFIG.MAX_DRAFTS_PER_RUN + '/run): ' + deferredCount
    );
  }

  if (eligibleRows.length > 0) {
    const sampleEmail = buildOutreachEmail_(eligibleRows[0].record);
    lines.push('');
    lines.push('Sample Subject (First Eligible Row):');
    lines.push('  ' + sampleEmail.subject);
    lines.push('');
    lines.push('Eligible Rows Preview:');

    const showCount = Math.min(eligibleRows.length, CONFIG.PREVIEW_MAX_ITEMS);
    for (let j = 0; j < showCount; j++) {
      const item = eligibleRows[j];
      const r = item.record;
      const deptText = r.primaryDepartment || 'Faculty of Arts';
      const titleText = r.jobTitle || 'General Hiring';
      lines.push(
        '  ' +
          (j + 1) +
          '. ' +
          formatRowTag_(r) +
          ' — ' +
          titleText +
          ' [' +
          deptText +
          '] -> ' +
          item.recipient
      );
    }

    if (eligibleRows.length > showCount) {
      lines.push('  ...and ' + (eligibleRows.length - showCount) + ' more eligible row(s).');
    }
  } else {
    lines.push('');
    lines.push('No rows are currently eligible for draft creation.');
  }

  if (skippedInvalidEmails.length > 0) {
    lines.push('');
    lines.push('Invalid HR Emails Detected (fix before running):');
    const maxInvalid = Math.min(skippedInvalidEmails.length, 6);
    for (let k = 0; k < maxInvalid; k++) {
      lines.push('  - ' + skippedInvalidEmails[k]);
    }
    if (skippedInvalidEmails.length > maxInvalid) {
      lines.push('  ...and ' + (skippedInvalidEmails.length - maxInvalid) + ' more.');
    }
  }

  showAlert_('Placement Outreach — Dry Run Preview', lines.join('\n'));
}

/**
 * Single-row action: Creates a personalized Gmail draft ONLY for the currently
 * selected row in `Master_Tracker` and updates its status & timestamp.
 */
function createDraftForActiveRow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheet = ss.getActiveSheet();

  if (!activeSheet || activeSheet.getName() !== CONFIG.SHEET_NAME) {
    showAlert_(
      'Wrong Sheet Selected',
      'Please switch to the "' +
        CONFIG.SHEET_NAME +
        '" tab and click a recruiter row (row 2 or below) before running this action.'
    );
    return;
  }

  const activeRange = activeSheet.getActiveRange();
  if (!activeRange) {
    showAlert_('No Row Selected', 'Please select a data row in "' + CONFIG.SHEET_NAME + '".');
    return;
  }

  const sheetRowNum = activeRange.getRow();
  if (sheetRowNum < 2) {
    showAlert_(
      'Header Row Selected',
      'Row 1 is the header row. Please select a recruiter row (row 2 or below).'
    );
    return;
  }

  const lastCol = activeSheet.getLastColumn();
  if (lastCol < 1) {
    showAlert_('Empty Sheet', 'No columns found in "' + CONFIG.SHEET_NAME + '".');
    return;
  }

  const headerRow = activeSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const colMap = resolveColumnMap_(headerRow);
  if (!colMap) {
    return;
  }

  const rowValues = activeSheet.getRange(sheetRowNum, 1, 1, lastCol).getValues()[0];
  const record = extractRowRecord_(rowValues, colMap, sheetRowNum);

  if (isBlankLeadRow_(record)) {
    showAlert_(
      'Empty Row Selected',
      'Row ' + sheetRowNum + ' does not contain lead data. Please select a populated recruiter row.'
    );
    return;
  }

  const skipStatusSet = buildSkipStatusSet_();
  if (shouldSkipStatus_(record.emailDraftStatus, skipStatusSet)) {
    showAlert_(
      'Row Already Processed',
      formatRowTag_(record) +
        ' currently has Email_Draft_Status = "' +
        record.emailDraftStatus +
        '".\n\nSkipped to prevent duplicate outreach. If you intentionally want a new draft, change Email_Draft_Status to "Not Drafted" or "Draft Ready" and run again.'
    );
    return;
  }

  const emailParse = parseValidEmails_(record.hrEmail);
  if (emailParse.isEmpty) {
    showAlert_(
      'Missing HR Email',
      formatRowTag_(record) +
        ' has an empty HR_Email cell. Please enter a valid recruiter email address first.'
    );
    return;
  }

  if (emailParse.validEmails.length === 0) {
    showAlert_(
      'Invalid HR Email',
      formatRowTag_(record) +
        ' has an invalid HR_Email value: "' +
        record.hrEmail +
        '".\n\nPlease correct the email address and try again.'
    );
    return;
  }

  const recipient = emailParse.validEmails.join(', ');
  const emailPayload = buildOutreachEmail_(record);

  try {
    GmailApp.createDraft(recipient, emailPayload.subject, emailPayload.plainBody, {
      htmlBody: emailPayload.htmlBody,
    });

    const statusColNum = colMap[HEADERS.EMAIL_DRAFT_STATUS] + 1;
    const dateColNum = colMap[HEADERS.LAST_UPDATED_DATE] + 1;

    activeSheet.getRange(sheetRowNum, statusColNum).setValue(CONFIG.STATUS_CREATED);
    activeSheet.getRange(sheetRowNum, dateColNum).setValue(formatTodayDate_());
    SpreadsheetApp.flush();

    showAlert_(
      'Gmail Draft Created',
      [
        'Successfully created a Gmail draft for ' + formatRowTag_(record) + '.',
        '',
        '• To: ' + recipient,
        '• Subject: ' + emailPayload.subject,
        '• Status Updated: ' + CONFIG.STATUS_CREATED,
        '',
        'Open Gmail -> Drafts to review and manually dispatch the email.',
      ].join('\n')
    );
  } catch (err) {
    const msg = err && err.message ? err.message : String(err);
    Logger.log('Single-row draft creation failed for row ' + sheetRowNum + ': ' + msg);
    showAlert_(
      'Draft Creation Failed',
      'Could not create Gmail draft for ' + formatRowTag_(record) + ':\n\n' + msg
    );
  }
}

/* ============================================================================
 * INTERNAL HELPER FUNCTIONS (Hidden from Apps Script Run Menu)
 * ============================================================================
 */

/**
 * Fetches the `Master_Tracker` sheet or alerts if missing.
 * @return {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function getMasterSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    showAlert_(
      'Sheet Not Found',
      'Could not find a sheet named "' +
        CONFIG.SHEET_NAME +
        '".\n\nPlease verify the tab name or update CONFIG.SHEET_NAME at the top of the script.'
    );
    return null;
  }
  return sheet;
}

/**
 * Dynamically maps exact header text in row 1 to 0-based column indices.
 * Alerts and returns null if any core required column is missing.
 * @param {Array<*>} headerRow
 * @return {Object<string, number>|null}
 */
function resolveColumnMap_(headerRow) {
  const colMap = {};
  for (let c = 0; c < headerRow.length; c++) {
    const headerText = cleanString_(headerRow[c]);
    if (headerText && colMap[headerText] === undefined) {
      colMap[headerText] = c;
    }
  }

  const missing = [];
  for (let i = 0; i < REQUIRED_HEADERS.length; i++) {
    const reqHeader = REQUIRED_HEADERS[i];
    if (colMap[reqHeader] === undefined) {
      missing.push(reqHeader);
    }
  }

  if (missing.length > 0) {
    showAlert_(
      'Missing Required Columns',
      'The "' +
        CONFIG.SHEET_NAME +
        '" header row is missing the following required column(s):\n\n• ' +
        missing.join('\n• ') +
        '\n\nPlease ensure row 1 contains the exact Master_Tracker column names.'
    );
    return null;
  }

  return colMap;
}

/**
 * Reads a row array into a structured lead record using dynamic header indices.
 * @param {Array<*>} rowValues
 * @param {Object<string, number>} colMap
 * @param {number} sheetRowNum
 * @return {Object}
 */
function extractRowRecord_(rowValues, colMap, sheetRowNum) {
  return {
    sheetRowNum: sheetRowNum,
    jobId: getCellText_(rowValues, colMap, HEADERS.JOB_ID),
    companyName: getCellText_(rowValues, colMap, HEADERS.COMPANY_NAME),
    jobTitle: getCellText_(rowValues, colMap, HEADERS.JOB_TITLE),
    locationWorkMode: getCellText_(rowValues, colMap, HEADERS.LOCATION_WORK_MODE),
    primaryDepartment: getCellText_(rowValues, colMap, HEADERS.PRIMARY_DEPARTMENT),
    secondaryDepartments: getCellText_(rowValues, colMap, HEADERS.SECONDARY_DEPARTMENTS),
    matchedSyllabusSkills: getCellText_(rowValues, colMap, HEADERS.MATCHED_SYLLABUS_SKILLS),
    deptGoogleDocLink: getCellText_(rowValues, colMap, HEADERS.DEPT_GOOGLE_DOC_LINK),
    hrContactName: getCellText_(rowValues, colMap, HEADERS.HR_CONTACT_NAME),
    hrEmail: getCellText_(rowValues, colMap, HEADERS.HR_EMAIL),
    emailDraftStatus: getCellText_(rowValues, colMap, HEADERS.EMAIL_DRAFT_STATUS),
    lastUpdatedDate: getCellText_(rowValues, colMap, HEADERS.LAST_UPDATED_DATE),
  };
}

/**
 * Safely retrieves a trimmed string cell value via dynamic header map.
 * @param {Array<*>} rowValues
 * @param {Object<string, number>} colMap
 * @param {string} headerName
 * @return {string}
 */
function getCellText_(rowValues, colMap, headerName) {
  const idx = colMap[headerName];
  if (idx === undefined || idx < 0 || idx >= rowValues.length) {
    return '';
  }
  return cleanString_(rowValues[idx]);
}

/**
 * Returns true when a row has no lead identifiers at all (e.g., blank template row).
 * @param {Object} record
 * @return {boolean}
 */
function isBlankLeadRow_(record) {
  return (
    !record.jobId &&
    !record.companyName &&
    !record.jobTitle &&
    !record.hrEmail &&
    !record.primaryDepartment
  );
}

/**
 * Builds a case-insensitive lookup map of statuses that must be skipped.
 * @return {Object<string, boolean>}
 */
function buildSkipStatusSet_() {
  const set = {};
  const list = (CONFIG.SKIP_STATUSES || []).concat([
    CONFIG.STATUS_CREATED,
    CONFIG.STATUS_SENT,
  ]);
  for (let i = 0; i < list.length; i++) {
    const normalized = cleanString_(list[i]).toLowerCase();
    if (normalized) {
      set[normalized] = true;
    }
  }
  return set;
}

/**
 * Checks if a row's Email_Draft_Status matches any configured skip status.
 * @param {string} statusValue
 * @param {Object<string, boolean>} skipStatusSet
 * @return {boolean}
 */
function shouldSkipStatus_(statusValue, skipStatusSet) {
  const normalized = cleanString_(statusValue).toLowerCase();
  return Boolean(normalized && skipStatusSet[normalized]);
}

/**
 * Parses single or multi-address HR_Email values (comma/semicolon/newline/pipe separated),
 * strips optional `mailto:` or `Name <email>` wrappers, validates each email cleanly,
 * and deduplicates valid addresses case-insensitively.
 * @param {string} rawEmailValue
 * @return {{isEmpty: boolean, validEmails: string[], invalidTokens: string[]}}
 */
function parseValidEmails_(rawEmailValue) {
  const cleaned = cleanString_(rawEmailValue);
  if (!cleaned) {
    return { isEmpty: true, validEmails: [], invalidTokens: [] };
  }

  const rawTokens = cleaned.split(/[,;|\n]+/);
  const validEmails = [];
  const invalidTokens = [];
  const seenLower = {};

  for (let i = 0; i < rawTokens.length; i++) {
    let token = cleanString_(rawTokens[i]);
    if (!token) {
      continue;
    }

    // Handle `mailto:name@domain.com`
    token = token.replace(/^mailto:/i, '').trim();

    // Handle `Display Name <name@domain.com>`
    const angleMatch = token.match(/^[^<>]*<([^<>]+)>$/);
    if (angleMatch) {
      token = cleanString_(angleMatch[1]);
    }

    if (isValidEmailAddress_(token)) {
      const lower = token.toLowerCase();
      if (!seenLower[lower]) {
        seenLower[lower] = true;
        validEmails.push(token);
      }
    } else {
      invalidTokens.push(token);
    }
  }

  return {
    isEmpty: false,
    validEmails: validEmails,
    invalidTokens: invalidTokens,
  };
}

/**
 * Validates an email address with strict local-part and domain-label checks.
 * @param {string} email
 * @return {boolean}
 */
function isValidEmailAddress_(email) {
  if (!email || email.length > 254) {
    return false;
  }
  if (!EMAIL_VALIDATION_REGEX.test(email)) {
    return false;
  }
  const parts = email.split('@');
  if (parts.length !== 2) {
    return false;
  }
  const localPart = parts[0];
  if (
    !localPart ||
    localPart.length > 64 ||
    localPart.charAt(0) === '.' ||
    localPart.charAt(localPart.length - 1) === '.' ||
    localPart.indexOf('..') !== -1
  ) {
    return false;
  }
  return true;
}

/**
 * Builds personalized subject, clean plain-text body, and styled HTML body.
 * @param {Object} record
 * @return {{subject: string, plainBody: string, htmlBody: string}}
 */
function buildOutreachEmail_(record) {
  const company = isMeaningfulText_(record.companyName) ? record.companyName : '';
  const jobTitle = isMeaningfulText_(record.jobTitle) ? record.jobTitle : '';
  const locationMode = isMeaningfulText_(record.locationWorkMode)
    ? record.locationWorkMode
    : '';
  const primaryDept = isMeaningfulText_(record.primaryDepartment)
    ? record.primaryDepartment
    : '';
  const secondaryDeptsList = parseDistinctList_(
    record.secondaryDepartments,
    primaryDept
  );
  const matchedSkillsList = parseDistinctList_(record.matchedSyllabusSkills, '');
  const hrContactName = isMeaningfulText_(record.hrContactName)
    ? record.hrContactName
    : '';

  const deptDocUrl = normalizeUrl_(record.deptGoogleDocLink);
  const brochureUrl = normalizeUrl_(CONFIG.FACULTY_BROCHURE_URL);
  const hasDistinctDeptDoc =
    Boolean(deptDocUrl) && !urlsEquivalent_(deptDocUrl, brochureUrl);

  // Greeting
  let greeting = 'Dear Talent Acquisition Team,';
  if (hrContactName) {
    greeting = 'Dear ' + hrContactName + ',';
  } else if (company) {
    greeting = 'Dear ' + company + ' Hiring Team,';
  }

  // Concise, recruiter-friendly subject line
  const subjectDeptTag = primaryDept ? ' (' + primaryDept + ')' : '';
  let subjectRoleTail = '';
  if (jobTitle && company) {
    subjectRoleTail = ' for ' + jobTitle + ' at ' + company;
  } else if (jobTitle) {
    subjectRoleTail = ' for ' + jobTitle;
  } else if (company) {
    subjectRoleTail = ' — ' + company;
  }
  const subject =
    'Campus Recruitment Collaboration: ' +
    CONFIG.UNIVERSITY_NAME +
    subjectDeptTag +
    subjectRoleTail;

  // Dynamic narrative phrasing
  const orgPhrase = company || 'your organization';
  const rolePhrase = jobTitle
    ? jobTitle + (locationMode ? ' (' + locationMode + ')' : '')
    : 'upcoming entry-level and graduate opportunities';
  const primaryDeptPhrase = primaryDept
    ? 'the Department of ' + primaryDept
    : 'our Faculty of Arts departments';
  const secondaryDeptsText = secondaryDeptsList.join(', ');
  const matchedSkillsText = matchedSkillsList.join(', ');

  // --------------------------------------------------------------------------
  // 1. Plain-Text Body
  // --------------------------------------------------------------------------
  const plainLines = [
    greeting,
    '',
    'Greetings from the ' + CONFIG.PLACEMENT_CELL_TITLE + '!',
    '',
    'Jadavpur University (' +
      CONFIG.UNIVERSITY_RANKING_LINE +
      ') is home to one of India\'s most accomplished Humanities, Social Sciences, and Interdisciplinary Arts cohorts. We recently came across your opening for ' +
      rolePhrase +
      ' at ' +
      orgPhrase +
      ' and would be delighted to explore a campus recruitment or internship-to-PPO collaboration with your team.',
    '',
    'Our graduating Undergraduate and Postgraduate students from ' +
      primaryDeptPhrase +
      ' combine rigorous academic training with strong analytical, communication, and execution capabilities well suited for this role.' +
      (secondaryDeptsText
        ? ' Reflecting Jadavpur University\'s interdisciplinary Arts & Social Sciences pipeline, we can also curate cross-eligible candidates from ' +
          secondaryDeptsText +
          ' should you wish to review a wider talent pool.'
        : ''),
    '',
    'Role & Academic Alignment Snapshot:',
    '  - Target Role: ' + rolePhrase,
    '  - Primary Talent Pool: ' + (primaryDept || 'Faculty of Arts'),
  ];

  if (secondaryDeptsText) {
    plainLines.push(
      '  - Interdisciplinary Cross-Eligible Departments: ' + secondaryDeptsText
    );
  }
  if (matchedSkillsText) {
    plainLines.push(
      '  - Relevant Curriculum & Syllabus Skills: ' + matchedSkillsText
    );
  }

  plainLines.push('');
  plainLines.push('Curriculum & Placement Resources:');
  if (hasDistinctDeptDoc) {
    plainLines.push(
      '  - Department Curriculum & Competency Profile (' +
        (primaryDept || 'Department') +
        '): ' +
        deptDocUrl
    );
  }
  if (brochureUrl) {
    plainLines.push(
      '  - Jadavpur University Faculty of Arts Placement Brochure: ' + brochureUrl
    );
  }

  plainLines.push('');
  plainLines.push(
    'We would be glad to share curated student profiles, host a brief introductory call, or coordinate a virtual/on-campus recruitment drive at your convenience. Please feel free to reply with your Job Description (JD), eligibility guidelines, or preferred dates so we can facilitate a seamless hiring process.'
  );
  plainLines.push('');
  plainLines.push('Warm regards,');
  plainLines.push(CONFIG.PLACEMENT_CELL_TITLE);
  plainLines.push('Placement Officer: ' + CONFIG.PLACEMENT_OFFICER);
  plainLines.push('Email: ' + CONFIG.PLACEMENT_EMAILS);
  plainLines.push('Address: ' + CONFIG.PLACEMENT_ADDRESS);
  plainLines.push('Website: ' + CONFIG.UNIVERSITY_WEBSITE);
  plainLines.push(CONFIG.UNIVERSITY_NAME + ' | ' + CONFIG.UNIVERSITY_RANKING_LINE);

  const plainBody = plainLines.join('\n');

  // --------------------------------------------------------------------------
  // 2. Polished HTML Body (all interpolated fields escaped via escapeHtml_)
  // --------------------------------------------------------------------------
  const htmlSnapshotRows = [
    '<tr>' +
      '<td style="padding:4px 10px 4px 0;font-weight:bold;color:#1B365D;vertical-align:top;white-space:nowrap;">Target Role:</td>' +
      '<td style="padding:4px 0;color:#222222;vertical-align:top;">' +
      escapeHtml_(rolePhrase) +
      '</td>' +
      '</tr>',
    '<tr>' +
      '<td style="padding:4px 10px 4px 0;font-weight:bold;color:#1B365D;vertical-align:top;white-space:nowrap;">Primary Talent Pool:</td>' +
      '<td style="padding:4px 0;color:#222222;vertical-align:top;">' +
      escapeHtml_(primaryDept || 'Faculty of Arts') +
      '</td>' +
      '</tr>',
  ];

  if (secondaryDeptsText) {
    htmlSnapshotRows.push(
      '<tr>' +
        '<td style="padding:4px 10px 4px 0;font-weight:bold;color:#1B365D;vertical-align:top;white-space:nowrap;">Interdisciplinary Talent:</td>' +
        '<td style="padding:4px 0;color:#222222;vertical-align:top;">' +
        escapeHtml_(secondaryDeptsText) +
        '</td>' +
        '</tr>'
    );
  }

  if (matchedSkillsText) {
    htmlSnapshotRows.push(
      '<tr>' +
        '<td style="padding:4px 10px 4px 0;font-weight:bold;color:#1B365D;vertical-align:top;white-space:nowrap;">Syllabus-Matched Skills:</td>' +
        '<td style="padding:4px 0;color:#222222;vertical-align:top;">' +
        escapeHtml_(matchedSkillsText) +
        '</td>' +
        '</tr>'
    );
  }

  const htmlLinkItems = [];
  if (hasDistinctDeptDoc) {
    htmlLinkItems.push(
      '<li style="margin:0 0 6px 0;">' +
        '<strong>Department Curriculum &amp; Competency Profile (' +
        escapeHtml_(primaryDept || 'Department') +
        '):</strong> ' +
        '<a href="' +
        escapeHtml_(deptDocUrl) +
        '" style="color:#1155CC;text-decoration:underline;">View Department Profile</a>' +
        '</li>'
    );
  }
  if (brochureUrl) {
    htmlLinkItems.push(
      '<li style="margin:0 0 6px 0;">' +
        '<strong>Jadavpur University Faculty of Arts Placement Brochure:</strong> ' +
        '<a href="' +
        escapeHtml_(brochureUrl) +
        '" style="color:#1155CC;text-decoration:underline;">View Faculty Brochure</a>' +
        '</li>'
    );
  }

  const resourcesHtmlBlock =
    htmlLinkItems.length > 0
      ? '<p style="margin:16px 0 6px 0;font-weight:bold;color:#1B365D;">Curriculum &amp; Placement Resources:</p>' +
        '<ul style="margin:0 0 16px 0;padding-left:20px;">' +
        htmlLinkItems.join('') +
        '</ul>'
      : '';

  const interdisciplinaryHtmlClause = secondaryDeptsText
    ? ' Reflecting Jadavpur University&#39;s interdisciplinary Arts &amp; Social Sciences pipeline, we can also curate cross-eligible candidates from <strong>' +
      escapeHtml_(secondaryDeptsText) +
      '</strong> should you wish to review a wider talent pool.'
    : '';

  const websiteUrl = normalizeUrl_(CONFIG.UNIVERSITY_WEBSITE);
  const websiteHtml = websiteUrl
    ? '<a href="' +
      escapeHtml_(websiteUrl) +
      '" style="color:#1155CC;text-decoration:underline;">' +
      escapeHtml_(CONFIG.UNIVERSITY_WEBSITE) +
      '</a>'
    : escapeHtml_(CONFIG.UNIVERSITY_WEBSITE);

  const htmlBody = [
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.6;color:#222222;max-width:680px;">',
    '<p style="margin:0 0 14px 0;">' + escapeHtml_(greeting) + '</p>',
    '<p style="margin:0 0 14px 0;">Greetings from the <strong>' +
      escapeHtml_(CONFIG.PLACEMENT_CELL_TITLE) +
      '</strong>!</p>',
    '<p style="margin:0 0 14px 0;">Jadavpur University (<strong>' +
      escapeHtml_(CONFIG.UNIVERSITY_RANKING_LINE) +
      '</strong>) is home to one of India&#39;s most accomplished Humanities, Social Sciences, and Interdisciplinary Arts cohorts. We recently came across your opening for <strong>' +
      escapeHtml_(rolePhrase) +
      '</strong> at <strong>' +
      escapeHtml_(orgPhrase) +
      '</strong> and would be delighted to explore a campus recruitment or internship-to-PPO collaboration with your team.</p>',
    '<p style="margin:0 0 16px 0;">Our graduating Undergraduate and Postgraduate students from <strong>' +
      escapeHtml_(primaryDeptPhrase) +
      '</strong> combine rigorous academic training with strong analytical, communication, and execution capabilities well suited for this role.' +
      interdisciplinaryHtmlClause +
      '</p>',
    '<div style="margin:0 0 16px 0;padding:12px 16px;background-color:#F4F7FB;border-left:4px solid #1B365D;border-radius:2px;">',
    '<div style="font-weight:bold;color:#1B365D;margin:0 0 8px 0;font-size:13px;text-transform:uppercase;letter-spacing:0.4px;">Role &amp; Academic Alignment Snapshot</div>',
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;font-size:13.5px;line-height:1.5;width:100%;">',
    htmlSnapshotRows.join(''),
    '</table>',
    '</div>',
    resourcesHtmlBlock,
    '<p style="margin:0 0 18px 0;">We would be glad to share curated student profiles, host a brief introductory call, or coordinate a virtual or on-campus recruitment drive at your convenience. Please feel free to reply with your Job Description (JD), eligibility guidelines, or preferred dates so we can facilitate a seamless hiring process.</p>',
    '<div style="margin-top:20px;padding-top:14px;border-top:1px solid #D9E1F2;font-size:13px;line-height:1.55;color:#333333;">',
    '<p style="margin:0 0 6px 0;">Warm regards,</p>',
    '<p style="margin:0 0 4px 0;font-weight:bold;color:#1B365D;font-size:14px;">' +
      escapeHtml_(CONFIG.PLACEMENT_CELL_TITLE) +
      '</p>',
    '<p style="margin:0 0 3px 0;"><strong>Placement Officer:</strong> ' +
      escapeHtml_(CONFIG.PLACEMENT_OFFICER) +
      '</p>',
    '<p style="margin:0 0 3px 0;"><strong>Email:</strong> ' +
      formatEmailsAsHtml_(CONFIG.PLACEMENT_EMAILS) +
      '</p>',
    '<p style="margin:0 0 3px 0;"><strong>Address:</strong> ' +
      escapeHtml_(CONFIG.PLACEMENT_ADDRESS) +
      '</p>',
    '<p style="margin:0 0 6px 0;"><strong>Website:</strong> ' + websiteHtml + '</p>',
    '<p style="margin:6px 0 0 0;font-size:12px;color:#556270;">' +
      escapeHtml_(CONFIG.UNIVERSITY_NAME) +
      ' &nbsp;|&nbsp; ' +
      escapeHtml_(CONFIG.UNIVERSITY_RANKING_LINE) +
      '</p>',
    '</div>',
    '</div>',
  ].join('\n');

  return {
    subject: subject,
    plainBody: plainBody,
    htmlBody: htmlBody,
  };
}

/**
 * Formats a pipe-separated list of placement emails as clickable HTML mailto links.
 * @param {string} emailsString
 * @return {string}
 */
function formatEmailsAsHtml_(emailsString) {
  const parts = cleanString_(emailsString).split('|');
  const rendered = [];

  for (let i = 0; i < parts.length; i++) {
    const email = cleanString_(parts[i]);
    if (!email) {
      continue;
    }
    if (isValidEmailAddress_(email)) {
      rendered.push(
        '<a href="mailto:' +
          escapeHtml_(email) +
          '" style="color:#1155CC;text-decoration:none;">' +
          escapeHtml_(email) +
          '</a>'
      );
    } else {
      rendered.push(escapeHtml_(email));
    }
  }

  return rendered.join(' &nbsp;|&nbsp; ');
}

/**
 * Parses a comma-separated list, trims entries, removes placeholders/duplicates,
 * and optionally excludes a matching primary label (case-insensitive).
 * @param {string} rawList
 * @param {string} excludeItem
 * @return {string[]}
 */
function parseDistinctList_(rawList, excludeItem) {
  const cleaned = cleanString_(rawList);
  if (!cleaned) {
    return [];
  }

  const excludeLower = cleanString_(excludeItem).toLowerCase();
  const tokens = cleaned.split(',');
  const result = [];
  const seen = {};

  for (let i = 0; i < tokens.length; i++) {
    const item = cleanString_(tokens[i]);
    if (!isMeaningfulText_(item)) {
      continue;
    }
    const lower = item.toLowerCase();
    if ((excludeLower && lower === excludeLower) || seen[lower]) {
      continue;
    }
    seen[lower] = true;
    result.push(item);
  }

  return result;
}

/**
 * Validates and trims an HTTP/HTTPS URL, returning empty string if invalid
 * (protects against blank cells or spreadsheet formula errors like #N/A).
 * @param {string} value
 * @return {string}
 */
function normalizeUrl_(value) {
  const cleaned = cleanString_(value);
  if (!cleaned) {
    return '';
  }
  if (!/^https?:\/\/\S+$/i.test(cleaned)) {
    return '';
  }
  return cleaned;
}

/**
 * Compares two URLs while ignoring trivial trailing slashes and Drive share query flags.
 * @param {string} urlA
 * @param {string} urlB
 * @return {boolean}
 */
function urlsEquivalent_(urlA, urlB) {
  if (!urlA || !urlB) {
    return false;
  }
  return canonicalizeUrlForCompare_(urlA) === canonicalizeUrlForCompare_(urlB);
}

/**
 * Produces a normalized comparison key for deduplicating Drive/brochure URLs.
 * @param {string} url
 * @return {string}
 */
function canonicalizeUrlForCompare_(url) {
  return cleanString_(url)
    .replace(/\?usp=(?:sharing|drive_link|drivesdk)$/i, '')
    .replace(/\/+$/, '')
    .replace(/^(https?:\/\/[^/]+)/i, function (match) {
      return match.toLowerCase();
    });
}

/**
 * Escapes all HTML-sensitive characters to prevent broken markup or injection.
 * @param {*} value
 * @return {string}
 */
function escapeHtml_(value) {
  const str = value === null || value === undefined ? '' : String(value);
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Returns a trimmed string from any spreadsheet cell value.
 * @param {*} value
 * @return {string}
 */
function cleanString_(value) {
  if (value === null || value === undefined) {
    return '';
  }
  return String(value).trim();
}

/**
 * Returns false for empty strings and common placeholder tokens (N/A, -, Unknown).
 * @param {string} value
 * @return {boolean}
 */
function isMeaningfulText_(value) {
  const cleaned = cleanString_(value);
  if (!cleaned) {
    return false;
  }
  return !PLACEHOLDER_TEXT_SET[cleaned.toLowerCase()];
}

/**
 * Formats a concise human-readable row label for summaries and alerts.
 * @param {Object} record
 * @return {string}
 */
function formatRowTag_(record) {
  const parts = ['Row ' + record.sheetRowNum];
  if (record.jobId) {
    parts.push(record.jobId);
  }
  if (record.companyName) {
    parts.push(record.companyName);
  }
  return parts.join(' | ');
}

/**
 * Returns today's date in YYYY-MM-DD using the script's configured time zone.
 * @return {string}
 */
function formatTodayDate_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/**
 * Displays a modal UI alert when inside Google Sheets, with safe log fallback.
 * @param {string} title
 * @param {string} message
 */
function showAlert_(title, message) {
  Logger.log('[' + title + ']\n' + message);
  try {
    const ui = SpreadsheetApp.getUi();
    ui.alert(title, message, ui.ButtonSet.OK);
  } catch (err) {
    Logger.log('UI alert skipped (non-interactive context): ' + err);
  }
}
