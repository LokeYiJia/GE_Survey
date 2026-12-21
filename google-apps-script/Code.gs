const LEADS_GATHERING_CONFIG = {
  spreadsheetId: '1PWhuDutSTs1Bg2lirVozX75ToFkvvnQBhF0Lmethncw',
  sheetName: 'GE General Form',
  sheetId: 1141860031,
  reportSheetNames: [
    'GDG Form',
    'GE General Form',
    'Baby Fair Survey',
    'Hospital Survey',
    'Wedding Expo Survey',
  ],
  scriptBuild: '2026-12-21-single-submit-v8',
  timeZone: 'Asia/Kuala_Lumpur',
  expectedHeaders: [
    'Date',
    'Roadshow Location',
    'Roadshow State',
    'Full Name',
    'Mobile Number',
    'IC Num (last 4 digits)',
    'Agent Name',
    'Agent ID',
    'Agent Email',
    'GM Name',
    'Current Insurance Company',
    'Age Band',
    'Marital Status',
    'Employment Type',
    'Monthly Income',
    'Existing Insurance Plan',
    'Financial Priorities in the next 12 months',
    'Presentation Done',
    'Potential Follow Up',
    'On the Spot Close Case',
    'ANP',
    'Submission Timestamp',
    'Submission ID',
    'Email Sent Timestamp',
  ],
  baseColumnKeys: [
    'date',
    'roadshowLocation',
    'roadshowState',
    'fullName',
    'mobileNumber',
    'icLast4',
    'agentName',
    'agentId',
    'agentEmail',
    'gmName',
    'currentInsuranceCompany',
    'ageBand',
    'maritalStatus',
    'employmentType',
    'monthlyPersonalIncome',
    'existingInsurancePlans',
    'financialPriorities',
  ],
  outcomeColumnKeys: [
    'presentationDone',
    'potentialFollowUp',
    'onTheSpotCloseCase',
    'anp',
  ],
};

function getLeadsGatheringSpreadsheet_() {
  return SpreadsheetApp.openById(LEADS_GATHERING_CONFIG.spreadsheetId);
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Agent Reports')
    .addItem('Send unsent agent reports now', 'sendAgentReports')
    .addSeparator()
    .addItem('Install/reinstall daily midnight sending', 'installDailyAgentReportTrigger')
    .addToUi();
}

// These must be the only global doPost/doGet functions in the Apps Script
// project. Remove the old wrappers that call LeadlaneScript directly.
function doPost(e) {
  const route = String(e && e.parameter && e.parameter.route || '').trim();
  if (route === 'general') return handleGeneralSurveyPost_(e);
  // Older survey clients did not include a route. Survey write actions
  // must never be passed to Leadlane's account/lookup API.
  if (route === '') {
    try {
      const data = JSON.parse(e && e.postData && e.postData.contents || '{}');
      if (data && ['submit', 'create', 'complete'].indexOf(data.action) !== -1) {
        return handleGeneralSurveyPost_(e);
      }
    } catch (error) {
      return jsonResponse({ success: false, error: 'Invalid JSON request body' });
    }
  }
  if (route === '' || route === 'leadlane') {
    if (typeof LeadlaneScript !== 'undefined') return LeadlaneScript.handlePost(e);
    // Also support installing this file as a standalone survey project.
    if (route === '') return handleGeneralSurveyPost_(e);
  }
  return jsonResponse({ success: false, error: 'Unknown or unavailable webhook route' });
}

function doGet(e) {
  const route = String(e && e.parameter && e.parameter.route || '').trim();
  if (route === 'general') return generalSurveyHealth_();
  if (route === '' || route === 'leadlane') {
    if (typeof LeadlaneScript !== 'undefined') return LeadlaneScript.handleGet(e);
    if (route === '') return generalSurveyHealth_();
  }
  return jsonResponse({ success: false, error: 'Unknown or unavailable webhook route' });
}

// Identifies this deployment when its /exec?route=general URL is opened.
// It contains no submission data or secrets.
function generalSurveyHealth_() {
  try {
    getGeneralSurveySheet_();
    return jsonResponse({
      success: true,
      service: 'GE Survey Lead Submission',
      build: LEADS_GATHERING_CONFIG.scriptBuild,
      destinationSheet: LEADS_GATHERING_CONFIG.sheetName,
    });
  } catch (error) {
    return generalSurveyError_(error);
  }
}

function handleGeneralSurveyPost_(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ success: false, error: 'Missing request body' });
    }

    const data = JSON.parse(e.postData.contents);
    if (!data || typeof data !== 'object' || Array.isArray(data)) {
      throw new Error('Invalid payload');
    }
    if (['submit', 'create', 'complete'].indexOf(data.action) === -1) {
      throw new Error('Invalid submission action');
    }
    // Reject incomplete popup answers before a complete submission can write.
    if (data.action === 'submit' || data.action === 'complete') validateOutcomes(data);
    // Both stages operate on this same workbook/tab under the same lock.
    // Every successful response follows a flush and a read-back from Sheets.
    lock.waitLock(10000);
    const sheet = getGeneralSurveySheet_();
    const columns = getColumnIndexes_();
    if (data.action === 'create' || data.action === 'submit') {
      const submissionId = Utilities.getUuid();
      const submissionTimestamp = Utilities.formatDate(
        new Date(), LEADS_GATHERING_CONFIG.timeZone, 'yyyy-MM-dd HH:mm:ss'
      );
      const row = LEADS_GATHERING_CONFIG.baseColumnKeys.map(function (key) {
        // Preserve identifiers as text without changing a table column's format.
        if (['mobileNumber', 'icLast4', 'agentId'].indexOf(key) !== -1) {
          const text = data[key] == null ? '' : String(data[key]);
          return text ? "'" + text : '';
        }
        return safeCell(data[key]);
      }).concat(
        LEADS_GATHERING_CONFIG.outcomeColumnKeys.map(function (key) {
          if (data.action === 'create') return '';
          return key === 'anp' ? (data.anp === '' ? '' : Number(data.anp)) : safeCell(data[key]);
        }),
        [submissionTimestamp, submissionId, '']
      );
      const rowNumber = sheet.getLastRow() + 1;
      if (rowNumber > sheet.getMaxRows()) {
        sheet.insertRowsAfter(sheet.getMaxRows(), rowNumber - sheet.getMaxRows());
      }
      // Typed Google Sheets table columns own their formats. Write values only.
      sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();
      // R:W contains all four outcomes, timestamp and ID: verify in one read.
      const saved = sheet.getRange(rowNumber, columns['Presentation Done'] + 1, 1, 6).getValues()[0];
      const savedId = String(saved[5] || '').trim();
      if (savedId !== submissionId) throw new Error('Submission ID was not saved. Contact the administrator before submitting again.');
      const storedTimestamp = saved[4];
      // Some Sheets column types coerce date strings into Date values.
      const savedTimestamp = storedTimestamp instanceof Date
        ? Utilities.formatDate(storedTimestamp, LEADS_GATHERING_CONFIG.timeZone, 'yyyy-MM-dd HH:mm:ss')
        : String(storedTimestamp || '').trim();
      if (savedTimestamp !== submissionTimestamp) {
        throw new Error('The row was created but its Submission Timestamp could not be verified. Contact the administrator before submitting again.');
      }
      if (data.action === 'submit' && !generalSurveyOutcomesMatch_(row.slice(17, 21), saved.slice(0, 4))) {
        throw new Error('The row was created but its popup answers could not be verified. Contact the administrator before submitting again.');
      }
      return jsonResponse({ success: true, submissionId: savedId });
    }

    const submissionId = String(data.submissionId || '').trim().toLowerCase();
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(submissionId)) {
      throw new Error('Invalid submission ID');
    }
    const rowNumber = findGeneralSurveyRow_(sheet, columns, submissionId);
    if (!rowNumber) {
      throw new Error('Saved submission not found in GE General Form. The original row may have been removed or created by a different deployment. No popup answers were written.');
    }
    const outcomeRow = LEADS_GATHERING_CONFIG.outcomeColumnKeys.map(function (key) {
      if (key === 'anp') return data.anp === '' ? '' : Number(data.anp);
      return safeCell(data[key]);
    });
    const outcomeRange = sheet.getRange(rowNumber, columns['Presentation Done'] + 1, 1, outcomeRow.length);
    const savedOutcomes = outcomeRange.getValues()[0];
    const alreadySent = String(sheet.getRange(rowNumber, columns['Email Sent Timestamp'] + 1)
      .getDisplayValues()[0][0] || '').trim() !== '';
    const unchanged = generalSurveyOutcomesMatch_(outcomeRow, savedOutcomes);
    if (alreadySent && !unchanged) throw new Error('This submission has already been emailed. Contact the administrator to change its answers.');
    // Repeating a successful completion is safe and does not create another lead.
    if (!unchanged) outcomeRange.setValues([outcomeRow]);
    SpreadsheetApp.flush();
    const persisted = outcomeRange.getValues()[0];
    if (!generalSurveyOutcomesMatch_(outcomeRow, persisted)) {
      throw new Error('Popup answers could not be verified in Google Sheets. Please retry Confirm & Submit.');
    }
    return jsonResponse({ success: true });
  } catch (error) {
    return generalSurveyError_(error);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function generalSurveyOutcomesMatch_(expected, actual) {
  return expected.every(function (value, index) {
    if (typeof value === 'number') return actual[index] !== '' && Number(actual[index]) === value;
    return value === actual[index];
  });
}

function getGeneralSurveySheet_() {
  const sheet = getLeadsGatheringSpreadsheet_().getSheetById(LEADS_GATHERING_CONFIG.sheetId);
  if (!sheet || sheet.getName() !== LEADS_GATHERING_CONFIG.sheetName) {
    throw new Error('Expected destination tab GE General Form was not found. Check the spreadsheet and tab configuration.');
  }
  verifyHeaders_(sheet);
  return sheet;
}

function findGeneralSurveyRow_(sheet, columns, submissionId) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return 0;
  const ids = sheet.getRange(2, columns['Submission ID'] + 1, count, 1).getDisplayValues();
  let found = 0;
  ids.forEach(function (values, index) {
    if (String(values[0] || '').trim().toLowerCase() !== submissionId) return;
    if (found) throw new Error('Duplicate Submission ID in GE General Form. Contact the administrator.');
    found = index + 2;
  });
  return found;
}

function generalSurveyError_(error) {
  console.error(error);
  return jsonResponse({
    success: false,
    error: '[' + LEADS_GATHERING_CONFIG.scriptBuild + '] '
      + (error && error.message ? String(error.message) : String(error)),
  });
}

// Manual failsafe called from the Agent Reports menu.
function sendAgentReports() {
  runAgentReports_(false);
}

// Silent entry point called by the time-based trigger.
function sendAgentReportsDaily() {
  runAgentReports_(true);
}

function runAgentReports_(silent) {
  const ui = silent ? null : SpreadsheetApp.getUi();
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);
    const spreadsheet = getLeadsGatheringSpreadsheet_();
    const sheets = LEADS_GATHERING_CONFIG.reportSheetNames.map(function (sheetName) {
      const sheet = spreadsheet.getSheetByName(sheetName);
      if (!sheet) throw new Error('Configured report tab not found: ' + sheetName);
      return sheet;
    });
    const groups = {};
    let incompleteCount = 0;
    let invalidEmailCount = 0;
    let compatibleTabCount = 0;

    sheets.forEach(function (sheet) {
      const reportInfo = getReportInfo_(sheet);
      if (!reportInfo) {
        throw new Error(
          'Configured report tab "' + sheet.getName()
            + '" is missing one or more required agent-report headers.'
        );
      }
      compatibleTabCount++;

      const lastRow = sheet.getLastRow();
      if (lastRow < 2) return;

      const rows = sheet
        .getRange(2, 1, lastRow - 1, reportInfo.headers.length)
        .getDisplayValues();

      rows.forEach(function (values, index) {
        const closeCase = reportCell_(values, reportInfo.columns, 'On the Spot Close Case').trim();
        const paDurationColumn = reportInfo.columns[normalizeHeader_('3 month / 6 month PA?')];
        const paDurationComplete = paDurationColumn == null
          || String(values[paDurationColumn] || '').trim() !== '';
        const alreadySent = reportCell_(values, reportInfo.columns, 'Email Sent Timestamp').trim() !== '';
        const completed = reportCell_(values, reportInfo.columns, 'Presentation Done').trim() !== ''
          && reportCell_(values, reportInfo.columns, 'Potential Follow Up').trim() !== ''
          && closeCase !== ''
          && paDurationComplete;

        if (alreadySent) return;
        if (!completed) {
          incompleteCount++;
          return;
        }

        const agentEmail = reportCell_(values, reportInfo.columns, 'Agent Email')
          .trim()
          .toLowerCase();
        if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(agentEmail)) {
          invalidEmailCount++;
          return;
        }

        if (!groups[agentEmail]) groups[agentEmail] = [];
        groups[agentEmail].push({
          sheet: sheet,
          sheetName: sheet.getName(),
          rowNumber: index + 2,
          values: values,
          headers: reportInfo.headers,
          columns: reportInfo.columns,
          roadshowLocation: reportCell_(values, reportInfo.columns, 'Roadshow Location').trim()
            || 'Unspecified Roadshow',
          sentTimestampColumn: reportInfo.columns[normalizeHeader_('Email Sent Timestamp')],
        });
      });
    });

    if (compatibleTabCount === 0) {
      throw new Error(
        'No compatible survey tabs were found. A report tab must contain Agent Email, '
          + 'Presentation Done, Potential Follow Up, On the Spot Close Case, '
          + 'and Email Sent Timestamp headers.'
      );
    }

    const recipients = Object.keys(groups);
    if (recipients.length === 0) {
      showAgentReportMessage_(
        ui,
        'Agent Reports',
        'No completed, unsent submissions were found.'
          + formatSkippedRows_(incompleteCount, invalidEmailCount)
      );
      return;
    }

    const remainingQuota = MailApp.getRemainingDailyQuota();
    if (remainingQuota < recipients.length) {
      throw new Error(
        'Not enough email quota. ' + recipients.length
          + ' agent reports are ready, but only ' + remainingQuota + ' recipients remain today.'
      );
    }

    const sentAt = new Date();
    let totalLeads = 0;
    recipients.forEach(function (agentEmail) {
      const leads = groups[agentEmail];
      const report = buildAgentReport_(agentEmail, leads);
      MailApp.sendEmail({
        to: agentEmail,
        subject: 'Great Eastern Lead Report - ' + leads.length
          + (leads.length === 1 ? ' lead' : ' leads'),
        body: report.text,
        htmlBody: report.html,
        name: 'Great Eastern Survey',
      });

      leads.forEach(function (lead) {
        lead.sheet.getRange(lead.rowNumber, lead.sentTimestampColumn + 1)
          .setValue(sentAt);
      });
      SpreadsheetApp.flush();
      totalLeads += leads.length;
    });

    SpreadsheetApp.flush();
    showAgentReportMessage_(
      ui,
      'Agent Reports Sent',
      'Sent ' + recipients.length + ' agent email(s) containing ' + totalLeads + ' lead(s).'
        + '\nScanned ' + compatibleTabCount + ' compatible survey tab(s).'
        + formatSkippedRows_(incompleteCount, invalidEmailCount)
    );
  } catch (error) {
    console.error(error && error.stack ? error.stack : error);
    if (silent) throw error;
    showAgentReportMessage_(
      ui,
      'Agent Reports Failed',
      error && error.message ? error.message : 'Unable to send agent reports.'
    );
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function showAgentReportMessage_(ui, title, message) {
  if (ui) {
    ui.alert(title, message, ui.ButtonSet.OK);
  } else {
    console.log(title + ': ' + message);
  }
}

function installDailyAgentReportTrigger() {
  const handlerName = 'sendAgentReportsDaily';

  // Delete existing copies first so reinstalling cannot cause duplicate sends.
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .everyDays(1)
    .atHour(0)
    .nearMinute(0)
    .inTimezone('Asia/Kuala_Lumpur')
    .create();

  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'Daily Agent Reports',
    'Automatic sending is scheduled for approximately 12:00 AM daily (Malaysia time).',
    ui.ButtonSet.OK
  );
}

function buildAgentReport_(agentEmail, leads) {
  const generatedAt = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd HH:mm:ss'
  );
  const excludedHeaders = [
    normalizeHeader_('Agent Email'),
    normalizeHeader_('Submission ID'),
    normalizeHeader_('Email Sent Timestamp'),
  ];
  const roadshows = {};
  leads.forEach(function (lead) {
    if (!roadshows[lead.roadshowLocation]) roadshows[lead.roadshowLocation] = [];
    roadshows[lead.roadshowLocation].push(lead);
  });
  const textLines = [
    'Hello,',
    '',
    'Here are ' + leads.length + (leads.length === 1 ? ' lead' : ' leads')
      + ' assigned to ' + agentEmail + '.',
    '',
  ];
  const roadshowTables = Object.keys(roadshows).sort().map(function (roadshowLocation) {
    const roadshowLeads = roadshows[roadshowLocation];
    const seenHeaders = {};
    const reportHeaders = [];
    roadshowLeads.forEach(function (lead) {
      lead.headers.forEach(function (header) {
        const normalized = normalizeHeader_(header);
        if (!normalized || excludedHeaders.indexOf(normalized) !== -1 || seenHeaders[normalized]) return;
        seenHeaders[normalized] = true;
        reportHeaders.push({ label: header, normalized: normalized });
      });
    });

    textLines.push('Roadshow: ' + roadshowLocation);
    textLines.push(
      ['Lead', 'Survey'].concat(reportHeaders.map(function (header) { return header.label; })).join('\t')
    );
    const headerLabels = ['Lead', 'Survey'].concat(reportHeaders.map(function (header) {
      return header.label;
    }));
    const headerCells = headerLabels.map(function (label) {
      return '<th style="padding:8px 10px;text-align:left;vertical-align:top;white-space:nowrap;'
        + 'background:#102746;color:#ffffff;border:1px solid #d9dde3">'
        + escapeHtml_(label) + '</th>';
    }).join('');

    const htmlRows = roadshowLeads.map(function (lead, index) {
      const rowValues = reportHeaders.map(function (header) {
        const columnIndex = lead.columns[header.normalized];
        return columnIndex == null ? '' : lead.values[columnIndex];
      });
      const displayedValues = [index + 1, lead.sheetName].concat(rowValues);
      textLines.push(displayedValues.map(plainTextCell_).join('\t'));
      const cells = displayedValues.map(function (value) {
        return '<td style="padding:8px 10px;text-align:left;vertical-align:top;'
          + 'border:1px solid #d9dde3">' + escapeHtml_(value) + '</td>';
      }).join('');
      return '<tr style="background:' + (index % 2 === 0 ? '#ffffff' : '#f7f8fa') + '">'
        + cells + '</tr>';
    }).join('');
    textLines.push('');

    return '<h3 style="margin:28px 0 10px;color:#102746">Roadshow: '
      + escapeHtml_(roadshowLocation) + '</h3>'
      + '<div style="width:100%;overflow-x:auto"><table style="border-collapse:collapse;min-width:1600px">'
      + '<thead><tr>' + headerCells + '</tr></thead><tbody>' + htmlRows + '</tbody></table></div>';
  }).join('');

  textLines.push('', 'Report generated: ' + generatedAt);

  return {
    text: textLines.join('\n'),
    html: '<div style="font-family:Arial,Helvetica,sans-serif;color:#172033">'
      + '<p>Hello,</p><p>Here are <strong>' + leads.length
      + (leads.length === 1 ? ' lead' : ' leads') + '</strong> assigned to '
      + escapeHtml_(agentEmail) + '.</p>' + roadshowTables
      + '<p style="margin-top:24px;color:#5c667a">Report generated: '
      + escapeHtml_(generatedAt) + '</p></div>',
  };
}

function getReportInfo_(sheet) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) return null;

  const headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0].map(function (header) {
    return String(header || '').trim();
  });
  const columns = headers.reduce(function (indexes, header, index) {
    const normalized = normalizeHeader_(header);
    if (normalized && indexes[normalized] == null) indexes[normalized] = index;
    return indexes;
  }, {});
  const requiredHeaders = [
    'Agent Email',
    'Presentation Done',
    'Potential Follow Up',
    'On the Spot Close Case',
    'Email Sent Timestamp',
  ];
  const compatible = requiredHeaders.every(function (header) {
    return columns[normalizeHeader_(header)] != null;
  });

  return compatible ? { headers: headers, columns: columns } : null;
}

function reportCell_(values, columns, header) {
  const index = columns[normalizeHeader_(header)];
  return index == null ? '' : String(values[index] || '');
}

function normalizeHeader_(header) {
  return String(header == null ? '' : header).trim().toLowerCase().replace(/\s+/g, ' ');
}

function verifyHeaders_(sheet) {
  const headers = sheet.getRange(1, 1, 1, LEADS_GATHERING_CONFIG.expectedHeaders.length).getDisplayValues()[0];
  const mismatches = LEADS_GATHERING_CONFIG.expectedHeaders.reduce(function (results, expected, index) {
    if (headers[index] !== expected) {
      results.push(
        'Column ' + (index + 1) + ': expected "' + expected
        + '", found "' + (headers[index] || '(blank)') + '"'
      );
    }
    return results;
  }, []);
  if (mismatches.length) throw new Error('Sheet header mismatch. ' + mismatches.join('; '));
}

function getColumnIndexes_() {
  return LEADS_GATHERING_CONFIG.expectedHeaders.reduce(function (indexes, header, index) {
    indexes[header] = index;
    return indexes;
  }, {});
}

function plainTextCell_(value) {
  return String(value == null ? '' : value).replace(/[\t\r\n]+/g, ' ');
}

function escapeHtml_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatSkippedRows_(incompleteCount, invalidEmailCount) {
  const messages = [];
  if (incompleteCount) messages.push(incompleteCount + ' incomplete row(s) skipped');
  if (invalidEmailCount) messages.push(invalidEmailCount + ' row(s) with invalid Agent Email skipped');
  return messages.length ? '\n\n' + messages.join('; ') + '.' : '';
}

function validateOutcomes(data) {
  ['presentationDone', 'potentialFollowUp', 'onTheSpotCloseCase'].forEach(function (key) {
    if (data[key] !== 'Yes' && data[key] !== 'No') {
      throw new Error(key + ' must be Yes or No');
    }
  });

  const anp = data.anp == null ? '' : String(data.anp).trim();
  if (data.onTheSpotCloseCase === 'Yes' && !/^\d+(?:\.\d{1,2})?$/.test(anp)) {
    throw new Error('ANP must be a number with no more than two decimal places');
  }
  data.anp = data.onTheSpotCloseCase === 'No' ? '' : anp;
}

// Prevent user-supplied values from being interpreted as spreadsheet formulas.
function safeCell(value) {
  const text = value == null ? '' : String(value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
