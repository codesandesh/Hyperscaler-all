/**
 * CMS-GoogleSheets-Setup.gs
 * Hyperscaler Platform 2 – CMS Module 1
 *
 * HOW TO USE:
 * 1. Open a new Google Sheet
 * 2. Extensions → Apps Script → paste this file → Save
 * 3. Run: setupCMSWorkspace()
 * 4. A "🚀 CMS Controls" menu will appear on every open
 */

// ─── SHEET NAMES ─────────────────────────────────────────────────────────────
const SHEETS = {
  CALENDAR : 'Content Calendar',
  LOG      : 'Publish Log',
  SETTINGS : 'Settings',
};

// ─── STATUS VALUES ────────────────────────────────────────────────────────────
const STATUS = {
  DRAFT      : 'Draft',
  PENDING    : 'Pending',
  PUBLISHING : 'Publishing',
  PUBLISHED  : 'Published',
  FAILED     : 'Failed',
  SKIPPED    : 'Skipped',
};

// ─── CONTENT CALENDAR COLUMN MAP (1-based) ───────────────────────────────────
const CC = {
  ROW_ID        : 1,   // A
  STATUS        : 2,   // B
  TITLE         : 3,   // C
  SCHED_DATE    : 4,   // D
  SCHED_TIME    : 5,   // E
  TIMEZONE      : 6,   // F
  POST_FB       : 7,   // G  ← checkbox
  POST_IG       : 8,   // H  ← checkbox
  POST_LI       : 9,   // I  ← checkbox
  POST_TW       : 10,  // J  ← checkbox
  FB_CAPTION    : 11,  // K
  IG_CAPTION    : 12,  // L
  LI_CAPTION    : 13,  // M
  TW_CAPTION    : 14,  // N
  IG_HASHTAGS   : 15,  // O
  TW_HASHTAGS   : 16,  // P
  LI_HASHTAGS   : 17,  // Q
  FB_HASHTAGS   : 18,  // R
  MEDIA_FILE    : 19,  // S  ← filename in Drive (e.g. product.mp4)
  MEDIA_TYPE    : 20,  // T
  FIRST_COMMENT : 21,  // U
  FB_POST_ID    : 22,  // V  ← auto-filled by n8n
  IG_POST_ID    : 23,  // W  ← auto-filled by n8n
  LI_POST_ID    : 24,  // X  ← auto-filled by n8n
  TW_POST_ID    : 25,  // Y  ← auto-filled by n8n
  PUBLISHED_AT  : 26,  // Z  ← auto-filled by n8n
  ERRORS        : 27,  // AA ← auto-filled by n8n
  CREATED_BY    : 28,  // AB
  NOTES         : 29,  // AC
};

const CC_TOTAL_COLS = 29;

// ─── PUBLISH LOG COLUMN MAP (1-based) ────────────────────────────────────────
const PL = {
  TIMESTAMP   : 1,  // A
  ROW_ID      : 2,  // B
  TITLE       : 3,  // C
  PLATFORM    : 4,  // D
  STATUS      : 5,  // E
  POST_ID     : 6,  // F
  ERROR       : 7,  // G
  TRIGGERED   : 8,  // H
};

// ═════════════════════════════════════════════════════════════════════════════
// MAIN ENTRY POINT
// ═════════════════════════════════════════════════════════════════════════════
function setupCMSWorkspace() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  createSettingsSheet(ss);
  createContentCalendarSheet(ss);
  createPublishLogSheet(ss);
  removeDefaultSheet(ss);
  installTriggers();

  ss.setActiveSheet(ss.getSheetByName(SHEETS.CALENDAR));
  SpreadsheetApp.flush();

  SpreadsheetApp.getUi().alert(
    '✅  CMS Workspace is ready!\n\n' +
    'Steps:\n' +
    '1. Go to the Settings tab → fill in your n8n Webhook URL and Drive Folder ID\n' +
    '2. Add content rows in the Content Calendar tab\n' +
    '3. Set Status to "Pending" when a row is ready to be scheduled\n' +
    '4. The daily auto-check will post anything due, or use the CMS Controls menu to post manually'
  );
}

// ═════════════════════════════════════════════════════════════════════════════
// CONTENT CALENDAR SHEET
// ═════════════════════════════════════════════════════════════════════════════
function createContentCalendarSheet(ss) {
  let sheet = ss.getSheetByName(SHEETS.CALENDAR);
  if (sheet) ss.deleteSheet(sheet);
  sheet = ss.insertSheet(SHEETS.CALENDAR, 0);

  const headers = [
    'Row ID',           // A
    'Status',           // B
    'Title',            // C
    'Schedule Date',    // D
    'Schedule Time',    // E
    'Timezone',         // F
    'Facebook',         // G
    'Instagram',        // H
    'LinkedIn',         // I
    'Twitter / X',      // J
    'FB Caption',       // K
    'IG Caption',       // L
    'LI Caption',       // M
    'TW Caption (≤280)',// N
    'IG Hashtags',      // O
    'TW Hashtags',      // P
    'LI Hashtags',      // Q
    'FB Hashtags',      // R
    'Media File Name',  // S
    'Media Type',       // T
    'First Comment / CTA', // U
    'FB Post ID',       // V
    'IG Post ID',       // W
    'LI Post ID',       // X
    'TW Post ID',       // Y
    'Published At',     // Z
    'Errors',           // AA
    'Created By',       // AB
    'Notes',            // AC
  ];

  // Header row
  const hRange = sheet.getRange(1, 1, 1, headers.length);
  hRange.setValues([headers])
        .setBackground('#1a1a2e')
        .setFontColor('#e0e0e0')
        .setFontWeight('bold')
        .setFontSize(10)
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle')
        .setBorder(true, true, true, true, true, true, '#0f3460', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sheet.setRowHeight(1, 36);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(3);

  // Column widths
  const widths = {
    1: 140, 2: 105, 3: 200, 4: 120, 5: 100, 6: 140,
    7: 90,  8: 90,  9: 90,  10: 90,
    11: 290, 12: 290, 13: 290, 14: 250,
    15: 200, 16: 160, 17: 160, 18: 160,
    19: 190, 20: 100, 21: 210,
    22: 150, 23: 150, 24: 200, 25: 150,
    26: 170, 27: 260, 28: 130, 29: 220,
  };
  Object.entries(widths).forEach(([c, w]) => sheet.setColumnWidth(Number(c), w));
  sheet.setRowHeights(2, 998, 42);

  addCCValidation(sheet);
  addCCFormatting(sheet);

  // Protect auto-filled result columns (V–AA = 22–27) with warning
  const resultRange = sheet.getRange(2, 22, 999, 6);
  resultRange.protect()
    .setDescription('Auto-filled by n8n – edit with caution')
    .setWarningOnly(true);

  // Row banding
  const band = sheet.getRange(2, 1, 998, headers.length).applyRowBanding();
  band.setFirstRowColor('#ffffff');
  band.setSecondRowColor('#f4f6fb');
  band.setFooterRowColor(null);

  addSampleRow(sheet);
  return sheet;
}

function addCCValidation(sheet) {
  const R = 999;

  // B: Status
  sheet.getRange(2, CC.STATUS, R, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(Object.values(STATUS), true)
      .setHelpText('Select post status')
      .setAllowInvalid(false).build()
  );

  // F: Timezone
  sheet.getRange(2, CC.TIMEZONE, R, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([
        'Asia/Kathmandu','UTC','America/New_York','America/Chicago',
        'America/Los_Angeles','America/Toronto','Europe/London',
        'Europe/Paris','Europe/Berlin','Asia/Kolkata','Asia/Dubai',
        'Asia/Singapore','Asia/Tokyo','Asia/Seoul','Australia/Sydney',
      ], true)
      .setAllowInvalid(false).build()
  );

  // G–J: Checkboxes (Facebook, Instagram, LinkedIn, Twitter)
  sheet.getRange(2, CC.POST_FB, R, 4).setDataValidation(
    SpreadsheetApp.newDataValidation().requireCheckbox().build()
  );

  // T: Media Type
  sheet.getRange(2, CC.MEDIA_TYPE, R, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['image', 'video', 'none'], true)
      .setAllowInvalid(false).build()
  );

  // D: Date format
  sheet.getRange(2, CC.SCHED_DATE, R, 1).setNumberFormat('yyyy-mm-dd');
  // E: Time format
  sheet.getRange(2, CC.SCHED_TIME, R, 1).setNumberFormat('hh:mm');
  // Z: Published At
  sheet.getRange(2, CC.PUBLISHED_AT, R, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

  // K–N: Caption columns – wrap text
  sheet.getRange(2, CC.FB_CAPTION, R, 4).setWrap(true).setVerticalAlignment('top');
  // AA: Errors – wrap
  sheet.getRange(2, CC.ERRORS, R, 1).setWrap(true).setVerticalAlignment('top');
}

function addCCFormatting(sheet) {
  const range = sheet.getRange(2, 1, 998, CC_TOTAL_COLS);
  const rules = [
    // Published → green
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$B2="Published"')
      .setBackground('#d4edda').setFontColor('#155724')
      .setRanges([range]).build(),
    // Failed → red
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$B2="Failed"')
      .setBackground('#f8d7da').setFontColor('#721c24')
      .setRanges([range]).build(),
    // Publishing → amber
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$B2="Publishing"')
      .setBackground('#fff3cd').setFontColor('#856404')
      .setRanges([range]).build(),
    // Pending → blue
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$B2="Pending"')
      .setBackground('#cce5ff').setFontColor('#004085')
      .setRanges([range]).build(),
    // Draft → grey
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$B2="Draft"')
      .setBackground('#e2e3e5').setFontColor('#383d41')
      .setRanges([range]).build(),
    // Skipped → light grey
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$B2="Skipped"')
      .setBackground('#f8f9fa').setFontColor('#6c757d')
      .setRanges([range]).build(),
  ];
  sheet.setConditionalFormatRules(rules);
}

function addSampleRow(sheet) {
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const dateStr = Utilities.formatDate(tomorrow, Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const row = new Array(CC_TOTAL_COLS).fill('');
  row[CC.ROW_ID       - 1] = generateRowId();
  row[CC.STATUS       - 1] = STATUS.DRAFT;
  row[CC.TITLE        - 1] = 'Sample – Product Launch';
  row[CC.SCHED_DATE   - 1] = dateStr;
  row[CC.SCHED_TIME   - 1] = '10:00';
  row[CC.TIMEZONE     - 1] = 'Asia/Kathmandu';
  row[CC.POST_FB      - 1] = true;
  row[CC.POST_IG      - 1] = true;
  row[CC.POST_LI      - 1] = true;
  row[CC.POST_TW      - 1] = false;
  row[CC.FB_CAPTION   - 1] = 'Big news – our new product is live! Click the link to check it out.';
  row[CC.IG_CAPTION   - 1] = 'New drop 🔥 Tap the link in bio!';
  row[CC.LI_CAPTION   - 1] = 'Excited to announce our latest product. See the details below.';
  row[CC.TW_CAPTION   - 1] = 'Just launched something big 🚀';
  row[CC.IG_HASHTAGS  - 1] = '#launch #newproduct #brand';
  row[CC.TW_HASHTAGS  - 1] = '#launch #brand';
  row[CC.LI_HASHTAGS  - 1] = '#productlaunch #innovation';
  row[CC.FB_HASHTAGS  - 1] = '#launch #brand';
  row[CC.MEDIA_FILE   - 1] = 'product-launch.jpg';
  row[CC.MEDIA_TYPE   - 1] = 'image';
  row[CC.FIRST_COMMENT- 1] = 'Shop now → https://yourwebsite.com';
  row[CC.CREATED_BY   - 1] = 'Admin';
  row[CC.NOTES        - 1] = 'Sample row – delete before going live';

  sheet.getRange(2, 1, 1, CC_TOTAL_COLS).setValues([row]);
}

// ═════════════════════════════════════════════════════════════════════════════
// PUBLISH LOG SHEET
// ═════════════════════════════════════════════════════════════════════════════
function createPublishLogSheet(ss) {
  let sheet = ss.getSheetByName(SHEETS.LOG);
  if (sheet) ss.deleteSheet(sheet);
  sheet = ss.insertSheet(SHEETS.LOG, 1);

  const headers = [
    'Timestamp', 'Row ID', 'Title', 'Platform',
    'Status', 'Post ID', 'Error Message', 'Triggered By',
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground('#16213e').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(10)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.setRowHeight(1, 36);
  sheet.setFrozenRows(1);

  const widths = { 1:170, 2:160, 3:220, 4:110, 5:110, 6:220, 7:340, 8:130 };
  Object.entries(widths).forEach(([c, w]) => sheet.setColumnWidth(Number(c), w));

  sheet.getRange(2, 1, 999, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

  // Conditional formatting on Status column
  const sr = sheet.getRange(2, PL.STATUS, 999, 1);
  sheet.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('success')
      .setBackground('#d4edda').setFontColor('#155724').setRanges([sr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('error')
      .setBackground('#f8d7da').setFontColor('#721c24').setRanges([sr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('skipped')
      .setBackground('#e2e3e5').setFontColor('#6c757d').setRanges([sr]).build(),
  ]);

  const band = sheet.getRange(2, 1, 998, headers.length).applyRowBanding();
  band.setFirstRowColor('#ffffff').setSecondRowColor('#f4f6fb').setFooterRowColor(null);

  return sheet;
}

// ═════════════════════════════════════════════════════════════════════════════
// SETTINGS SHEET
// ═════════════════════════════════════════════════════════════════════════════
function createSettingsSheet(ss) {
  let sheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (sheet) ss.deleteSheet(sheet);
  sheet = ss.insertSheet(SHEETS.SETTINGS, 2);

  sheet.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Description']])
    .setBackground('#0f3460').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(10)
    .setVerticalAlignment('middle');

  sheet.setRowHeight(1, 36);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 320);
  sheet.setColumnWidth(3, 420);

  const settings = [
    ['n8n Webhook URL',        'https://remold-resolute-persevere.ngrok-free.dev/webhook/cms-content-submit', 'Full URL to CMS webhook in n8n'],
    ['Google Drive Folder ID', '13LQJ0WX0rkm0K4-ghyVg4QITjxImh_2R',     'ID of the Drive folder containing media files'],
    ['Google Drive Folder Name','CMS Media',               'Display name of the media folder (for reference)'],
    ['Default Timezone',       'Asia/Kathmandu',           'Timezone used when posting'],
    ['Daily Auto-Check',       'TRUE',                     'Enable automatic daily check (TRUE / FALSE)'],
    ['Retry Failed Posts',     'TRUE',                     'Auto-retry failed posts on next daily check'],
    ['Max Retries',            '3',                        'Max retry attempts per row'],
    ['Sheet ID',               ss.getId(),                 'This spreadsheet ID (auto)'],
    ['Spreadsheet URL',        ss.getUrl(),                'This spreadsheet URL (auto)'],
  ];

  sheet.getRange(2, 1, settings.length, 3).setValues(settings);
  sheet.getRange(2, 2, settings.length, 1).setFontWeight('bold');

  for (let i = 2; i <= settings.length + 1; i++) {
    if (i % 2 === 0) sheet.getRange(i, 1, 1, 3).setBackground('#f4f6fb');
  }

  return sheet;
}

// ═════════════════════════════════════════════════════════════════════════════
// DAILY AUTO-CHECK (called by time-based trigger)
// Reads all Pending rows, sends due ones to n8n webhook
// ═════════════════════════════════════════════════════════════════════════════
function dailyCMSCheck() {
  const ss            = SpreadsheetApp.getActiveSpreadsheet();
  const sheet         = ss.getSheetByName(SHEETS.CALENDAR);
  const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);

  Logger.log('════════════════════════════════════');
  Logger.log('STEP 1 – dailyCMSCheck started: ' + new Date().toISOString());

  const webhookUrl = getSettingValue(settingsSheet, 'n8n Webhook URL');
  const autoCheck  = getSettingValue(settingsSheet, 'Daily Auto-Check');
  Logger.log('STEP 2 – Webhook URL: ' + webhookUrl);
  Logger.log('STEP 2 – Auto-Check enabled: ' + autoCheck);

  if (!webhookUrl || autoCheck !== 'TRUE') {
    Logger.log('STOPPED – Auto-Check is off or webhook URL missing');
    return;
  }

  const data = sheet.getDataRange().getValues();
  const now  = new Date();
  Logger.log('STEP 3 – Total rows in sheet (incl header): ' + data.length);
  let sent = 0, skipped = 0, failed = 0;

  for (let r = 1; r < data.length; r++) {
    const row    = data[r];
    const rowId  = row[CC.ROW_ID - 1];
    const status = row[CC.STATUS - 1];
    const title  = row[CC.TITLE  - 1] || '(no title)';

    if (!rowId) continue;

    Logger.log('── Row ' + (r+1) + ' | ' + rowId + ' | "' + title + '" | Status: ' + status);

    if (status !== STATUS.PENDING) {
      Logger.log('   SKIP – not Pending');
      continue;
    }

    const schedDate = row[CC.SCHED_DATE - 1];
    const schedTime = row[CC.SCHED_TIME - 1];
    if (!schedDate) {
      Logger.log('   SKIP – no schedule date');
      continue;
    }

    const dt = new Date(schedDate);
    if (schedTime) {
      let h = 0, m = 0;
      if (schedTime instanceof Date) {
        h = schedTime.getHours(); m = schedTime.getMinutes();
      } else {
        const parts = String(schedTime).split(':');
        h = parseInt(parts[0], 10); m = parseInt(parts[1], 10);
      }
      dt.setHours(h, m, 0, 0);
    }

    Logger.log('   Scheduled: ' + dt.toISOString() + ' | Now: ' + now.toISOString());

    if (dt > now) {
      Logger.log('   SKIP – not due yet');
      skipped++;
      continue;
    }

    try {
      Logger.log('   STEP 4 – Building payload...');
      const payload = buildPayloadFromRow(row);
      Logger.log('   STEP 4 – Payload built: ' + JSON.stringify(payload));

      Logger.log('   STEP 5 – Sending to n8n: ' + webhookUrl);
      const response = UrlFetchApp.fetch(webhookUrl, {
        method            : 'POST',
        contentType       : 'application/json',
        payload           : JSON.stringify(payload),
        muteHttpExceptions: true,
      });

      const code = response.getResponseCode();
      const body = response.getContentText();
      Logger.log('   STEP 5 – n8n response: HTTP ' + code + ' | Body: ' + body);

      if (code === 200) {
        sheet.getRange(r + 1, CC.STATUS).setValue(STATUS.PUBLISHING);
        sheet.getRange(r + 1, CC.ERRORS).setValue('');
        Logger.log('   SUCCESS – status set to Publishing');
        sent++;
      } else {
        const errMsg = 'HTTP ' + code + ' | ' + body.substr(0, 300);
        sheet.getRange(r + 1, CC.ERRORS).setValue(errMsg);
        sheet.getRange(r + 1, CC.STATUS).setValue(STATUS.FAILED);
        Logger.log('   FAILED – ' + errMsg);
        failed++;
      }
    } catch (err) {
      const errMsg = err.toString();
      sheet.getRange(r + 1, CC.ERRORS).setValue(errMsg);
      sheet.getRange(r + 1, CC.STATUS).setValue(STATUS.FAILED);
      Logger.log('   EXCEPTION – ' + errMsg);
      failed++;
    }

    Utilities.sleep(800);
  }

  Logger.log('════════════════════════════════════');
  Logger.log('DONE – Sent: ' + sent + ' | Not due: ' + skipped + ' | Failed: ' + failed);
}

// ═════════════════════════════════════════════════════════════════════════════
// BUILD PAYLOAD FROM SHEET ROW
// ═════════════════════════════════════════════════════════════════════════════
function buildPayloadFromRow(row) {
  Logger.log('   [buildPayloadFromRow] START');

  const platforms = [];
  if (row[CC.POST_FB - 1] === true) platforms.push('facebook');
  if (row[CC.POST_IG - 1] === true) platforms.push('instagram');
  if (row[CC.POST_LI - 1] === true) platforms.push('linkedin');
  if (row[CC.POST_TW - 1] === true) platforms.push('twitter');
  Logger.log('   [buildPayloadFromRow] Platforms selected: ' + JSON.stringify(platforms));

  if (platforms.length === 0) {
    Logger.log('   [buildPayloadFromRow] WARNING – no platforms checked (Facebook/Instagram/LinkedIn/Twitter all unchecked)');
  }

  const schedDate = row[CC.SCHED_DATE - 1];
  const schedTime = row[CC.SCHED_TIME - 1];
  let scheduleISO = new Date().toISOString();

  if (schedDate) {
    const d = new Date(schedDate);
    if (schedTime) {
      let h = 0, m = 0;
      if (schedTime instanceof Date) {
        h = schedTime.getHours(); m = schedTime.getMinutes();
      } else {
        const p = String(schedTime).split(':');
        h = parseInt(p[0], 10); m = parseInt(p[1], 10);
      }
      d.setHours(h, m, 0, 0);
    }
    scheduleISO = d.toISOString();
  }
  Logger.log('   [buildPayloadFromRow] Schedule ISO: ' + scheduleISO);

  const mediaFile = row[CC.MEDIA_FILE - 1];
  const mediaType = row[CC.MEDIA_TYPE - 1];
  Logger.log('   [buildPayloadFromRow] Media file: "' + mediaFile + '" | type: "' + mediaType + '"');

  let mediaObj = null;
  if (mediaFile && mediaType && mediaType !== 'none') {
    Logger.log('   [buildPayloadFromRow] Resolving Drive URL for: ' + mediaFile);
    const mediaUrl = resolveDriveUrl_(String(mediaFile));
    Logger.log('   [buildPayloadFromRow] Drive URL resolved: ' + (mediaUrl || 'EMPTY – file not found in Drive folder'));
    mediaObj = { fileName: String(mediaFile), url: mediaUrl, type: String(mediaType) };
  } else {
    Logger.log('   [buildPayloadFromRow] No media – text post');
  }

  const payload = {
    rowId       : row[CC.ROW_ID        - 1],
    title       : row[CC.TITLE         - 1] || '',
    platforms,
    captions: {
      facebook  : row[CC.FB_CAPTION    - 1] || '',
      instagram : row[CC.IG_CAPTION    - 1] || '',
      linkedin  : row[CC.LI_CAPTION    - 1] || '',
      twitter   : row[CC.TW_CAPTION    - 1] || '',
    },
    hashtags: {
      facebook  : row[CC.FB_HASHTAGS   - 1] || '',
      instagram : row[CC.IG_HASHTAGS   - 1] || '',
      linkedin  : row[CC.LI_HASHTAGS   - 1] || '',
      twitter   : row[CC.TW_HASHTAGS   - 1] || '',
    },
    media       : mediaObj,
    firstComment: row[CC.FIRST_COMMENT - 1] || '',
    schedule: {
      datetime : scheduleISO,
      timezone : row[CC.TIMEZONE       - 1] || 'UTC',
    },
    source: 'google_sheets',
  };

  Logger.log('   [buildPayloadFromRow] DONE – payload ready');
  return payload;
}

// ═════════════════════════════════════════════════════════════════════════════
// TRIGGERS
// ═════════════════════════════════════════════════════════════════════════════
function installTriggers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Remove any old triggers for these handlers
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['autoGenerateRowId','dailyCMSCheck'].includes(t.getHandlerFunction())) {
      ScriptApp.deleteTrigger(t);
    }
  });

  // onEdit → auto Row ID
  ScriptApp.newTrigger('autoGenerateRowId')
    .forSpreadsheet(ss).onEdit().create();

  // Daily time-based trigger (every hour, checks schedule)
  ScriptApp.newTrigger('dailyCMSCheck')
    .timeBased().everyHours(1).create();
}

// ─── Auto-generate Row ID when a new row is edited ───────────────────────────
function autoGenerateRowId(e) {
  if (!e) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEETS.CALENDAR) return;
  const row = e.range.getRow();
  if (row <= 1) return;

  const idCell = sheet.getRange(row, CC.ROW_ID);
  if (!idCell.getValue()) idCell.setValue(generateRowId());

  const statusCell = sheet.getRange(row, CC.STATUS);
  if (!statusCell.getValue()) statusCell.setValue(STATUS.DRAFT);
}

// ═════════════════════════════════════════════════════════════════════════════
// CUSTOM MENU
// ═════════════════════════════════════════════════════════════════════════════
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚀 CMS Controls')
    .addItem('⚙️  Setup / Reset Workspace',          'setupCMSWorkspace')
    .addSeparator()
    .addItem('▶  Send Selected Rows to n8n Now',     'sendSelectedToN8n')
    .addItem('🔄  Run Daily Check Now',               'dailyCMSCheck')
    .addItem('↻  Retry All Failed Posts',             'retryFailedPosts')
    .addSeparator()
    .addItem('📋  Duplicate Row for Repost',          'duplicateRowForRepost')
    .addItem('🧹  Clear Publish Log',                 'clearPublishLog')
    .addToUi();
}

// ═════════════════════════════════════════════════════════════════════════════
// MANUAL SEND – sends selected rows immediately to n8n
// ═════════════════════════════════════════════════════════════════════════════
function sendSelectedToN8n() {
  const ss            = SpreadsheetApp.getActiveSpreadsheet();
  const sheet         = ss.getSheetByName(SHEETS.CALENDAR);
  const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  const webhookUrl    = getSettingValue(settingsSheet, 'n8n Webhook URL');

  Logger.log('=== sendSelectedToN8n START ===');
  Logger.log('Webhook URL: ' + webhookUrl);

  if (!webhookUrl || webhookUrl.includes('YOUR')) {
    SpreadsheetApp.getUi().alert('❌ Set your n8n Webhook URL in the Settings tab first.');
    return;
  }

  const selection = sheet.getActiveRange();
  const startRow  = selection.getRow();
  const numRows   = selection.getNumRows();

  Logger.log('Selected rows: ' + startRow + ' to ' + (startRow + numRows - 1));

  if (startRow <= 1) {
    SpreadsheetApp.getUi().alert('Select content rows (not the header row).');
    return;
  }

  let sent = 0, errored = 0;
  const errorMessages = [];

  for (let r = startRow; r < startRow + numRows; r++) {
    const row    = sheet.getRange(r, 1, 1, CC_TOTAL_COLS).getValues()[0];
    const status = row[CC.STATUS - 1];
    const rowId  = row[CC.ROW_ID - 1];
    const title  = row[CC.TITLE  - 1] || '(no title)';

    Logger.log('Row ' + r + ' | RowID: ' + rowId + ' | Status: ' + status + ' | Title: ' + title);

    if (!rowId) {
      Logger.log('Row ' + r + ' SKIPPED – no Row ID');
      continue;
    }
    if (status === STATUS.PUBLISHED || status === STATUS.PUBLISHING) {
      Logger.log('Row ' + r + ' SKIPPED – status is ' + status);
      continue;
    }

    try {
      const payload = buildPayloadFromRow(row);
      Logger.log('Row ' + r + ' payload: ' + JSON.stringify(payload));

      const res = UrlFetchApp.fetch(webhookUrl, {
        method            : 'POST',
        contentType       : 'application/json',
        payload           : JSON.stringify(payload),
        muteHttpExceptions: true,
      });

      const code = res.getResponseCode();
      const body = res.getContentText();
      Logger.log('Row ' + r + ' response | HTTP ' + code + ' | Body: ' + body);

      if (code === 200) {
        sheet.getRange(r, CC.STATUS).setValue(STATUS.PUBLISHING);
        sheet.getRange(r, CC.ERRORS).setValue('');
        Logger.log('Row ' + r + ' SUCCESS');
        sent++;
      } else {
        const errMsg = 'HTTP ' + code + ' | ' + body.substr(0, 300);
        sheet.getRange(r, CC.ERRORS).setValue(errMsg);
        sheet.getRange(r, CC.STATUS).setValue(STATUS.FAILED);
        errorMessages.push('Row ' + r + ' (' + title + '): ' + errMsg);
        Logger.log('Row ' + r + ' FAILED: ' + errMsg);
        errored++;
      }
    } catch (err) {
      const errMsg = err.toString();
      sheet.getRange(r, CC.ERRORS).setValue(errMsg);
      sheet.getRange(r, CC.STATUS).setValue(STATUS.FAILED);
      errorMessages.push('Row ' + r + ' (' + title + '): ' + errMsg);
      Logger.log('Row ' + r + ' EXCEPTION: ' + errMsg);
      errored++;
    }

    Utilities.sleep(500);
  }

  Logger.log('=== DONE | Sent: ' + sent + ' | Errors: ' + errored + ' ===');

  const summary = 'Done!\n✅ Sent to n8n: ' + sent + '\n❌ Errors: ' + errored;
  const details = errorMessages.length
    ? '\n\n── Error Details ──\n' + errorMessages.join('\n')
    : '';

  SpreadsheetApp.getUi().alert(summary + details);
}

// ═════════════════════════════════════════════════════════════════════════════
// RETRY FAILED POSTS
// ═════════════════════════════════════════════════════════════════════════════
function retryFailedPosts() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.CALENDAR);
  const data  = sheet.getDataRange().getValues();
  let count   = 0;

  for (let r = 1; r < data.length; r++) {
    if (data[r][CC.STATUS - 1] === STATUS.FAILED) {
      sheet.getRange(r + 1, CC.STATUS).setValue(STATUS.PENDING);
      sheet.getRange(r + 1, CC.ERRORS).setValue('');
      count++;
    }
  }

  SpreadsheetApp.getUi().alert('Marked ' + count + ' failed row(s) as Pending for retry.');
}

// ═════════════════════════════════════════════════════════════════════════════
// DUPLICATE ROW FOR REPOST
// ═════════════════════════════════════════════════════════════════════════════
function duplicateRowForRepost() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.CALENDAR);
  const row   = sheet.getActiveRange().getRow();
  if (row <= 1) { SpreadsheetApp.getUi().alert('Select a content row first.'); return; }

  const original = sheet.getRange(row, 1, 1, CC_TOTAL_COLS).getValues()[0];
  original[CC.ROW_ID       - 1] = generateRowId();
  original[CC.STATUS       - 1] = STATUS.DRAFT;
  original[CC.FB_POST_ID   - 1] = '';
  original[CC.IG_POST_ID   - 1] = '';
  original[CC.LI_POST_ID   - 1] = '';
  original[CC.TW_POST_ID   - 1] = '';
  original[CC.PUBLISHED_AT - 1] = '';
  original[CC.ERRORS       - 1] = '';

  sheet.insertRowAfter(row);
  sheet.getRange(row + 1, 1, 1, CC_TOTAL_COLS).setValues([original]);
  SpreadsheetApp.getUi().alert('Row duplicated below. Update the schedule date/time and set Status to Pending when ready.');
}

// ═════════════════════════════════════════════════════════════════════════════
// CLEAR PUBLISH LOG
// ═════════════════════════════════════════════════════════════════════════════
function clearPublishLog() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Clear Log', 'Delete all rows in Publish Log?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.LOG);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);
  ui.alert('Publish Log cleared.');
}

// ═════════════════════════════════════════════════════════════════════════════
// UTILITIES
// ═════════════════════════════════════════════════════════════════════════════
function generateRowId() {
  return 'CMS-' +
    new Date().getTime().toString(36).toUpperCase() + '-' +
    Math.random().toString(36).substr(2, 5).toUpperCase();
}

function resolveDriveUrl_(fileName) {
  Logger.log('   [resolveDriveUrl_] Looking up: "' + fileName + '"');
  try {
    const ss       = SpreadsheetApp.getActiveSpreadsheet();
    const folderId = getSettingValue(ss.getSheetByName(SHEETS.SETTINGS), 'Google Drive Folder ID');
    Logger.log('   [resolveDriveUrl_] Drive Folder ID: ' + folderId);

    if (!folderId || folderId.includes('YOUR')) {
      Logger.log('   [resolveDriveUrl_] ERROR – Drive Folder ID not set in Settings tab');
      return '';
    }

    const folder = DriveApp.getFolderById(folderId);
    Logger.log('   [resolveDriveUrl_] Folder found: ' + folder.getName());

    const files = folder.getFilesByName(fileName);
    if (!files.hasNext()) {
      Logger.log('   [resolveDriveUrl_] ERROR – File "' + fileName + '" not found in folder "' + folder.getName() + '"');
      return '';
    }

    const file = files.next();
    Logger.log('   [resolveDriveUrl_] File found: ' + file.getName() + ' (ID: ' + file.getId() + ')');

    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const url = 'https://drive.google.com/uc?export=download&id=' + file.getId();
    Logger.log('   [resolveDriveUrl_] Public URL: ' + url);
    return url;

  } catch (e) {
    Logger.log('   [resolveDriveUrl_] EXCEPTION – ' + e.toString());
    return '';
  }
}

function getSettingValue(settingsSheet, key) {
  const data = settingsSheet.getRange(2, 1, 20, 2).getValues();
  for (const [k, v] of data) {
    if (k === key) return String(v);
  }
  return '';
}

function removeDefaultSheet(ss) {
  try {
    const s = ss.getSheetByName('Sheet1');
    if (s) ss.deleteSheet(s);
  } catch(e) {}
}
