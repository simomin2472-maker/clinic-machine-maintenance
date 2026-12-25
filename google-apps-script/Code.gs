/**
 * ============================================================================
 * Clinic Machine Maintenance & Equipment Tracker (CMMS) — Google Apps Script
 * ============================================================================
 * Zero-cost (Rs. 0/month) backend powered by Google Sheets + Drive + MailApp.
 *
 * Key Architecture Guarantees:
 * 1. White-label: Loads Clinic_Title dynamically from Settings (no hardcoded names).
 * 2. IST Authority: All dates/times computed in Asia/Kolkata; text format '@' set
 *    before writing YYYY-MM-DD / YYYY-MM / HH:MM / phones to avoid coercion.
 * 3. Concurrency Safety: All writes protected by LockService.getScriptLock()
 *    with waitLock(15000) and guaranteed release in finally{}.
 * 4. CORS-Safe JSON Responses: ContentService JSON output for GET & POST.
 * 5. Real-Time Cost_Summary Sync: Automatically recomputed inside the lock
 *    after every service log, breakdown report/update, or machine add/edit.
 * 6. Security: Admin_Passcode verified server-side on every admin action;
 *    never exposed in doGet().
 * 7. Email Safety: All MailApp.sendEmail calls wrapped in try/catch; dual
 *    alerts sent to Manager_Email & Doctor_Email (deduplicated, placeholders skipped).
 * ============================================================================
 */

const IST_TZ = 'Asia/Kolkata';
const DRIVE_FOLDER_NAME = 'Clinic_Maintenance_Docs';

const SHEETS = {
  SETTINGS: 'Settings',
  MACHINES: 'Machines',
  SERVICE_LOGS: 'Service_Logs',
  BREAKDOWNS: 'Breakdowns',
  CHECKLIST_TEMPLATES: 'Checklist_Templates',
  CHECKLIST_LOGS: 'Checklist_Logs',
  COST_SUMMARY: 'Cost_Summary',
};

const HEADERS = {
  Settings: ['Key', 'Value', 'Description'],
  Machines: [
    'Machine_ID',
    'Machine_Name',
    'Category',
    'Location_Room',
    'Brand_Model',
    'Serial_Number',
    'Purchase_Date',
    'Purchase_Cost',
    'Status',
    'Service_Interval_Days',
    'Last_Service_Date',
    'Next_Service_Due',
    'AMC_Type',
    'AMC_Start_Date',
    'AMC_Expiry_Date',
    'AMC_Annual_Cost',
    'Vendor_Name',
    'Vendor_Phone',
    'Vendor_Email',
    'Track_Shots',
    'Current_Shots',
    'Max_Shot_Limit',
    'Last_Checklist_Date',
    'Notes',
    'Updated_At',
  ],
  Service_Logs: [
    'Log_ID',
    'Timestamp_IST',
    'Service_Date',
    'Month',
    'Machine_ID',
    'Machine_Name',
    'Category',
    'Service_Type',
    'Technician_Vendor',
    'Performed_By_Staff',
    'Shot_Count_Reading',
    'Reset_Shots',
    'Cost_INR',
    'Next_Service_Due',
    'Photo_URL',
    'Notes',
  ],
  Breakdowns: [
    'Ticket_ID',
    'Reported_At_IST',
    'Reported_Date',
    'Month',
    'Machine_ID',
    'Machine_Name',
    'Category',
    'Location_Room',
    'Severity',
    'Reported_By',
    'Issue_Description',
    'Photo_URL',
    'Status',
    'Vendor_Notified',
    'Resolved_Date',
    'Resolved_At_IST',
    'Downtime_Hours',
    'Repair_Cost_INR',
    'Resolution_Notes',
  ],
  Checklist_Templates: [
    'Template_ID',
    'Frequency',
    'Scope',
    'Item_Order',
    'Checklist_Item',
    'Active',
  ],
  Checklist_Logs: [
    'Check_ID',
    'Timestamp_IST',
    'Check_Date',
    'Month',
    'Frequency',
    'Machine_ID',
    'Machine_Name',
    'Performed_By',
    'Total_Items',
    'Passed_Items',
    'Failed_Items',
    'Overall_Status',
    'Items_Detail_JSON',
    'Notes',
  ],
  Cost_Summary: [
    'Machine_ID',
    'Machine_Name',
    'Category',
    'Location_Room',
    'Status',
    'Total_Services',
    'Service_Cost_INR',
    'Total_Breakdowns',
    'Open_Breakdowns',
    'Repair_Cost_INR',
    'AMC_Annual_Cost_INR',
    'Total_Maintenance_Spend_INR',
    'Total_Downtime_Hours',
    'Last_Service_Date',
    'Next_Service_Due',
    'AMC_Expiry_Date',
    'Last_Synced_IST',
  ],
};

// Columns (1-based) that must ALWAYS be written as plain text '@'
const TEXT_COLS = {
  Settings: [1, 2, 3],
  Machines: [1, 6, 7, 11, 12, 14, 15, 18, 23, 25],
  Service_Logs: [1, 2, 3, 4, 5, 14],
  Breakdowns: [1, 2, 3, 4, 5, 15, 16],
  Checklist_Templates: [1, 2, 3, 5, 6],
  Checklist_Logs: [1, 2, 3, 4, 5, 6],
  Cost_Summary: [1, 14, 15, 16, 17],
};

const DEFAULT_SETTINGS = [
  ['Clinic_Title', 'Clinic Equipment & Maintenance', 'Displayed as the app and email header title'],
  ['Manager_Email', 'replace-with-manager@gmail.com', 'Clinic Manager email for maintenance and breakdown alerts'],
  ['Doctor_Email', 'replace-with-doctor@gmail.com', 'Doctor / Owner email for maintenance and breakdown alerts (e.g., dryakshoza@gmail.com)'],
  ['Admin_Passcode', '123456', 'Server-verified passcode for the Admin Panel'],
  ['Service_Reminder_Days', '7', 'Days before Next_Service_Due to show Due Soon / send reminder'],
  ['AMC_Reminder_Days', '30', 'Days before AMC_Expiry_Date to flag AMC expiring soon'],
  ['Overdue_Escalation_Days', '2', 'Days past Next_Service_Due to mark alert as Escalated'],
  ['Shot_Alert_Percent', '90', 'Percentage of Max_Shot_Limit that triggers a shot-limit alert'],
  ['Docs_Folder_ID', '', 'Auto-filled Google Drive folder ID for Clinic_Maintenance_Docs'],
];

// ============================================================================
// 1-CLICK INITIALIZER
// ============================================================================

/**
 * Run once from Apps Script editor to initialize Drive folder, 7 sheets,
 * starter sample machines & checklists, Cost_Summary, and daily 9:00 AM IST trigger.
 */
function setupMachineMaintenance() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ss.setSpreadsheetTimeZone(IST_TZ);

    // 1. Ensure Google Drive folder exists
    const folderId = ensureDriveFolder_();

    // 2. Ensure all 7 sheets exist with styled frozen headers
    Object.keys(HEADERS).forEach((name) => {
      ensureSheetWithHeader_(ss, name, HEADERS[name]);
    });

    // 3. Populate Settings (preserving existing values if already configured)
    const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
    ensureDefaultSettings_(settingsSheet, folderId);

    // 4. Seed sample dermatology machines if Machines tab is empty
    const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
    if (machinesSheet.getLastRow() <= 1) {
      seedSampleMachines_(machinesSheet);
    }

    // 5. Seed Daily/Weekly OT & Clinical checklist templates if empty
    const tmplSheet = ss.getSheetByName(SHEETS.CHECKLIST_TEMPLATES);
    if (tmplSheet.getLastRow() <= 1) {
      seedChecklistTemplates_(tmplSheet);
    }

    // 6. Sync Cost_Summary immediately
    syncCostSummary_(ss);

    // 7. Configure daily 9:00 AM IST trigger for runDailyMaintenanceCheck
    setupDailyTrigger_();

    Logger.log('setupMachineMaintenance() completed successfully. Drive Folder ID: ' + folderId);
    return { ok: true, folderId: folderId };
  } finally {
    lock.releaseLock();
  }
}

function ensureDriveFolder_() {
  const existing = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (existing.hasNext()) {
    return existing.next().getId();
  }
  const created = DriveApp.createFolder(DRIVE_FOLDER_NAME);
  return created.getId();
}

function ensureSheetWithHeader_(ss, sheetName, headerRow) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    const range = sheet.getRange(1, 1, 1, headerRow.length);
    range.setValues([headerRow]);
    range
      .setBackground('#0F766E')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 32);
    // Auto-resize columns cleanly
    for (let c = 1; c <= headerRow.length; c++) {
      sheet.setColumnWidth(c, c === 2 ? 200 : 145);
    }
  } else {
    // Ensure header row has styling and frozen row even if sheet existed
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureDefaultSettings_(settingsSheet, folderId) {
  const existingData = readSheetObjects_(settingsSheet);
  const existingMap = {};
  existingData.rows.forEach((row) => {
    const k = String(row.Key || '').trim();
    if (k) existingMap[k] = row;
  });

  const rowsToAppend = [];
  DEFAULT_SETTINGS.forEach((entry) => {
    const key = entry[0];
    let val = entry[1];
    const desc = entry[2];
    if (key === 'Docs_Folder_ID') {
      val = folderId;
    }
    if (!existingMap[key]) {
      rowsToAppend.push([key, val, desc]);
    } else if (key === 'Docs_Folder_ID' && !String(existingMap[key].Value || '').trim()) {
      updateSettingValue_(settingsSheet, 'Docs_Folder_ID', folderId);
    }
  });

  if (rowsToAppend.length > 0) {
    const startRow = settingsSheet.getLastRow() + 1;
    writeRowsSafe_(settingsSheet, startRow, rowsToAppend, TEXT_COLS.Settings);
  }
}

function seedSampleMachines_(machinesSheet) {
  const now = getNowIst_();
  const rows = [
    [
      'MCH001',
      'Q-Switched Nd:YAG Laser',
      'Clinical / Aesthetic',
      'Laser Room 1',
      'MedLaser Q-Pro 1064/532',
      'SN-NDY-2025-01',
      addDaysIst_(now.date, -365),
      850000,
      'Operational',
      90,
      addDaysIst_(now.date, -75),
      addDaysIst_(now.date, 15),
      'AMC',
      addDaysIst_(now.date, -300),
      addDaysIst_(now.date, 65),
      45000,
      'Demo Laser MedTech',
      '919000000001',
      'service@example.com',
      'YES',
      820000,
      1000000,
      now.date,
      'Check chiller distilled water weekly.',
      now.timestamp,
    ],
    [
      'MCH002',
      'Diode Laser Hair Reduction',
      'Clinical / Aesthetic',
      'Laser Room 2',
      'Diode808 ProMax',
      'SN-DIO-2025-02',
      addDaysIst_(now.date, -400),
      1100000,
      'Operational',
      90,
      addDaysIst_(now.date, -85),
      addDaysIst_(now.date, 5),
      'CMC',
      addDaysIst_(now.date, -340),
      addDaysIst_(now.date, 25),
      60000,
      'Demo Aesthetic Care',
      '919000000002',
      'support@example.com',
      'YES',
      920000,
      1000000,
      now.date,
      'Sapphire cooling tip inspection before every session.',
      now.timestamp,
    ],
    [
      'MCH003',
      'Class-B Vacuum Autoclave',
      'Surgical / OT',
      'Sterilization & OT Bay',
      'SteriMed B-23L',
      'SN-ACL-2025-03',
      addDaysIst_(now.date, -250),
      165000,
      'Operational',
      30,
      addDaysIst_(now.date, -26),
      addDaysIst_(now.date, 4),
      'Warranty',
      addDaysIst_(now.date, -250),
      addDaysIst_(now.date, 115),
      0,
      'Demo SteriEquip',
      '919000000003',
      'ot-support@example.com',
      'NO',
      0,
      0,
      now.date,
      'Daily Bowie-Dick & biological spore test log required.',
      now.timestamp,
    ],
    [
      'MCH004',
      'RF Electrocautery Unit',
      'Surgical / OT',
      'Minor OT Room',
      'SurgiRF 4MHz',
      'SN-RFU-2025-04',
      addDaysIst_(now.date, -500),
      125000,
      'Operational',
      180,
      addDaysIst_(now.date, -120),
      addDaysIst_(now.date, 60),
      'AMC',
      addDaysIst_(now.date, -200),
      addDaysIst_(now.date, 165),
      12000,
      'Demo Surgical Systems',
      '919000000004',
      'surgical@example.com',
      'NO',
      0,
      0,
      now.date,
      'Verify neutral plate cable continuity before procedures.',
      now.timestamp,
    ],
  ];
  writeRowsSafe_(machinesSheet, 2, rows, TEXT_COLS.Machines);
}

function seedChecklistTemplates_(tmplSheet) {
  const items = [
    ['CHK-T01', 'Daily', 'Surgical / OT', 1, 'Autoclave chamber clean, distilled water filled & Bowie-Dick/cycle gauge verified', 'YES'],
    ['CHK-T02', 'Daily', 'Surgical / OT', 2, 'OT Suction pressure, Oxygen cylinder gauge & emergency lighting checked', 'YES'],
    ['CHK-T03', 'Daily', 'Surgical / OT', 3, 'Electrocautery / RF handpiece & neutral grounding pad cables intact', 'YES'],
    ['CHK-T04', 'Daily', 'Clinical / Aesthetic', 4, 'Laser chiller water level & temperature within range (18-22 C)', 'YES'],
    ['CHK-T05', 'Daily', 'Clinical / Aesthetic', 5, 'Laser handpiece optics / sapphire tip clean and free of cracks/burns', 'YES'],
    ['CHK-T06', 'Daily', 'All Machines', 6, 'UPS / voltage stabilizer output normal & emergency stop buttons tested', 'YES'],
    ['CHK-T07', 'Weekly', 'Clinical / Aesthetic', 1, 'Flush/top-up laser distilled water & clean air intake dust filters', 'YES'],
    ['CHK-T08', 'Weekly', 'Clinical / Aesthetic', 2, 'Record shot counts across all lasers/IPLs and inspect protective eyewear', 'YES'],
    ['CHK-T09', 'Weekly', 'Surgical / OT', 3, 'Autoclave door gasket wipe, drain filter clean & biological spore test logged', 'YES'],
    ['CHK-T10', 'Weekly', 'All Machines', 4, 'Inspect power cords, foot pedals, and backup battery health across rooms', 'YES'],
  ];
  writeRowsSafe_(tmplSheet, 2, items, TEXT_COLS.Checklist_Templates);
}

function setupDailyTrigger_() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === 'runDailyMaintenanceCheck') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('runDailyMaintenanceCheck')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();
}

// ============================================================================
// HTTP ENTRYPOINTS (doGet / doPost)
// ============================================================================

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = getSettingsMap_(ss);
    const now = getNowIst_();

    const machines = readMachines_(ss);
    const serviceLogs = readServiceLogs_(ss);
    const breakdowns = readBreakdowns_(ss);
    const checklistTemplates = readChecklistTemplates_(ss);
    const checklistLogs = readChecklistLogs_(ss);
    const costSummary = readCostSummary_(ss);

    // NEVER expose Admin_Passcode or private admin emails in public doGet
    const settingsPublic = {
      Clinic_Title: settings.Clinic_Title || 'Clinic Equipment & Maintenance',
      Service_Reminder_Days: toNum_(settings.Service_Reminder_Days, 7),
      AMC_Reminder_Days: toNum_(settings.AMC_Reminder_Days, 30),
      Overdue_Escalation_Days: toNum_(settings.Overdue_Escalation_Days, 2),
      Shot_Alert_Percent: toNum_(settings.Shot_Alert_Percent, 90),
    };

    return jsonResponse_({
      ok: true,
      clinicTitle: settingsPublic.Clinic_Title,
      settingsPublic: settingsPublic,
      machines: machines,
      serviceLogs: serviceLogs,
      breakdowns: breakdowns,
      checklistTemplates: checklistTemplates,
      checklistLogs: checklistLogs,
      costSummary: costSummary,
      serverTimeIst: now.timestamp,
      serverDateIst: now.date,
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  let payload = {};
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    payload = JSON.parse(raw);
  } catch (parseErr) {
    return jsonResponse_({ ok: false, error: 'Invalid JSON request body.' });
  }

  const action = String(payload.action || '').trim();
  if (!action) {
    return jsonResponse_({ ok: false, error: 'Missing action.' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = getSettingsMap_(ss);

    // Public staff actions
    if (action === 'logService') {
      return jsonResponse_(handleLogService_(ss, settings, payload));
    }
    if (action === 'reportBreakdown') {
      return jsonResponse_(handleReportBreakdown_(ss, settings, payload));
    }
    if (action === 'updateBreakdown') {
      return jsonResponse_(handleUpdateBreakdown_(ss, settings, payload));
    }
    if (action === 'submitChecklist') {
      return jsonResponse_(handleSubmitChecklist_(ss, settings, payload));
    }
    if (action === 'update_shots') {
      return jsonResponse_(handleUpdateShots_(ss, settings, payload));
    }

    // Admin actions: verify passcode server-side on EVERY request
    const adminActions = [
      'adminLogin',
      'adminSaveMachine',
      'adminDeleteMachine',
      'adminSaveSettings',
      'adminSaveChecklistTemplate',
      'adminDeleteChecklistTemplate',
      'adminSyncCosts',
      'adminRunDailyCheckNow',
    ];
    if (adminActions.indexOf(action) !== -1) {
      const provided = String(payload.passcode || '').trim();
      const expected = String(settings.Admin_Passcode || '').trim();
      if (!expected || provided !== expected) {
        return jsonResponse_({ ok: false, authError: true, error: 'Invalid admin passcode.' });
      }

      if (action === 'adminLogin') {
        return jsonResponse_({
          ok: true,
          adminSettings: sanitizeAdminSettings_(settings),
          costSummary: readCostSummary_(ss),
        });
      }
      if (action === 'adminSaveMachine') {
        return jsonResponse_(handleAdminSaveMachine_(ss, payload));
      }
      if (action === 'adminDeleteMachine') {
        return jsonResponse_(handleAdminDeleteMachine_(ss, payload));
      }
      if (action === 'adminSaveSettings') {
        return jsonResponse_(handleAdminSaveSettings_(ss, payload));
      }
      if (action === 'adminSaveChecklistTemplate') {
        return jsonResponse_(handleAdminSaveChecklistTemplate_(ss, payload));
      }
      if (action === 'adminDeleteChecklistTemplate') {
        return jsonResponse_(handleAdminDeleteChecklistTemplate_(ss, payload));
      }
      if (action === 'adminSyncCosts') {
        const synced = syncCostSummary_(ss);
        return jsonResponse_({ ok: true, costSummary: synced, message: 'Cost summary synced.' });
      }
      if (action === 'adminRunDailyCheckNow') {
        const report = runDailyMaintenanceCheck_({ forceSend: true, ss: ss });
        return jsonResponse_({ ok: true, report: report });
      }
    }

    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================================
// WRITE HANDLERS (ALL CALLED INSIDE SCRIPT LOCK)
// ============================================================================

function handleLogService_(ss, settings, payload) {
  const now = getNowIst_();
  const machineId = String(payload.machineId || '').trim().toUpperCase();
  if (!machineId) throw new Error('Machine ID is required.');

  const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
  const machineObj = findRowByKey_(machinesSheet, 'Machine_ID', machineId);
  if (!machineObj) throw new Error('Machine not found: ' + machineId);

  const serviceDate = normalizeDateStr_(payload.serviceDate) || now.date;
  const monthStr = serviceDate.slice(0, 7);
  const serviceType = String(payload.serviceType || 'Preventive Maintenance (PM)').trim();
  const techVendor = String(payload.technicianVendor || machineObj.row.Vendor_Name || '').trim();
  const staffName = String(payload.performedByStaff || '').trim();
  const resetShots = String(payload.resetShots || 'NO').toUpperCase() === 'YES' ? 'YES' : 'NO';
  const shotReading = payload.shotCountReading !== undefined && payload.shotCountReading !== ''
    ? Math.max(0, Number(payload.shotCountReading) || 0)
    : '';
  const costInr = Math.max(0, Number(payload.costInr) || 0);
  const intervalDays = Math.max(1, toNum_(machineObj.row.Service_Interval_Days, 90));
  const nextDue = normalizeDateStr_(payload.nextServiceDue) || addDaysIst_(serviceDate, intervalDays);
  const notes = String(payload.notes || '').trim();

  let photoUrl = '';
  if (payload.photoBase64) {
    photoUrl = savePhotoToDrive_(settings.Docs_Folder_ID, payload.photoBase64, 'SRV_' + machineId + '_' + serviceDate);
  }

  const logId = generateId_('SRV', now.date);
  const srvSheet = ss.getSheetByName(SHEETS.SERVICE_LOGS);
  const rowVals = [
    logId,
    now.timestamp,
    serviceDate,
    monthStr,
    machineId,
    machineObj.row.Machine_Name,
    machineObj.row.Category,
    serviceType,
    techVendor,
    staffName,
    shotReading,
    resetShots,
    costInr,
    nextDue,
    photoUrl,
    notes,
  ];
  appendRowSafe_(srvSheet, rowVals, TEXT_COLS.Service_Logs);

  // Update Machine record
  const mRow = machineObj.row;
  const updatedShots = resetShots === 'YES'
    ? 0
    : (shotReading !== '' ? shotReading : toNum_(mRow.Current_Shots, 0));

  // Keep Breakdown / Down if there is still an open breakdown, otherwise Operational
  const hasOpenBreakdown = readBreakdowns_(ss).some(
    (b) => b.Machine_ID === machineId && b.Status !== 'Resolved'
  );
  const newStatus = hasOpenBreakdown ? mRow.Status : 'Operational';

  updateMachineCells_(machinesSheet, machineObj.rowIndex, {
    Last_Service_Date: serviceDate,
    Next_Service_Due: nextDue,
    Current_Shots: updatedShots,
    Status: newStatus,
    Updated_At: now.timestamp,
  });

  const costSummary = syncCostSummary_(ss);
  return {
    ok: true,
    logId: logId,
    photoUrl: photoUrl,
    machines: readMachines_(ss),
    serviceLogs: readServiceLogs_(ss),
    costSummary: costSummary,
  };
}

function handleReportBreakdown_(ss, settings, payload) {
  const now = getNowIst_();
  const machineId = String(payload.machineId || '').trim().toUpperCase();
  if (!machineId) throw new Error('Machine ID is required.');

  const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
  const machineObj = findRowByKey_(machinesSheet, 'Machine_ID', machineId);
  if (!machineObj) throw new Error('Machine not found: ' + machineId);

  const severity = String(payload.severity || 'Critical - Machine Down').trim();
  const reportedBy = String(payload.reportedBy || '').trim();
  const issueDesc = String(payload.issueDescription || '').trim();
  if (!issueDesc) throw new Error('Issue description is required.');

  let photoUrl = '';
  if (payload.photoBase64) {
    photoUrl = savePhotoToDrive_(settings.Docs_Folder_ID, payload.photoBase64, 'BRK_' + machineId + '_' + now.date);
  }

  const ticketId = generateId_('BRK', now.date);
  const brkSheet = ss.getSheetByName(SHEETS.BREAKDOWNS);
  const rowVals = [
    ticketId,
    now.timestamp,
    now.date,
    now.month,
    machineId,
    machineObj.row.Machine_Name,
    machineObj.row.Category,
    machineObj.row.Location_Room,
    severity,
    reportedBy,
    issueDesc,
    photoUrl,
    'Open',
    String(payload.vendorNotified || 'NO').toUpperCase() === 'YES' ? 'YES' : 'NO',
    '',
    '',
    0,
    0,
    '',
  ];
  appendRowSafe_(brkSheet, rowVals, TEXT_COLS.Breakdowns);

  // Update machine status
  const newMachineStatus = severity.indexOf('Critical') === 0
    ? 'Breakdown / Down'
    : 'Under Maintenance';
  updateMachineCells_(machinesSheet, machineObj.rowIndex, {
    Status: newMachineStatus,
    Updated_At: now.timestamp,
  });

  const costSummary = syncCostSummary_(ss);

  // Immediate dual email alert (safe try/catch)
  const clinicTitle = settings.Clinic_Title || 'Clinic Equipment & Maintenance';
  const subject = '[' + clinicTitle + '] BREAKDOWN ALERT: ' + machineObj.row.Machine_Name + ' (' + machineId + ')';
  const htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:600px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">' +
      '<div style="background:#dc2626;color:#fff;padding:16px 20px;">' +
        '<h2 style="margin:0;font-size:18px;">Equipment Breakdown Reported</h2>' +
        '<p style="margin:4px 0 0;font-size:13px;opacity:0.9;">' + escHtml_(clinicTitle) + ' • ' + escHtml_(now.timestamp) + ' IST</p>' +
      '</div>' +
      '<div style="padding:18px 20px;color:#1e293b;font-size:14px;line-height:1.5;">' +
        '<p><strong>Ticket ID:</strong> ' + escHtml_(ticketId) + '</p>' +
        '<p><strong>Machine:</strong> ' + escHtml_(machineObj.row.Machine_Name) + ' (' + escHtml_(machineId) + ')</p>' +
        '<p><strong>Category / Room:</strong> ' + escHtml_(machineObj.row.Category) + ' • ' + escHtml_(machineObj.row.Location_Room) + '</p>' +
        '<p><strong>Severity:</strong> <span style="color:#dc2626;font-weight:bold;">' + escHtml_(severity) + '</span></p>' +
        '<p><strong>Reported By:</strong> ' + escHtml_(reportedBy || 'Staff') + '</p>' +
        '<p><strong>Issue:</strong><br/>' + escHtml_(issueDesc) + '</p>' +
        '<p><strong>Vendor:</strong> ' + escHtml_(machineObj.row.Vendor_Name || '-') + ' (' + escHtml_(machineObj.row.Vendor_Phone || '-') + ')</p>' +
        (photoUrl ? '<p><a href="' + photoUrl + '">View Breakdown Photo</a></p>' : '') +
      '</div>' +
    '</div>';
  const emailResult = sendDualAlertEmail_(settings, subject, htmlBody);

  return {
    ok: true,
    ticketId: ticketId,
    photoUrl: photoUrl,
    emailSent: emailResult.sent,
    machines: readMachines_(ss),
    breakdowns: readBreakdowns_(ss),
    costSummary: costSummary,
  };
}

function handleUpdateBreakdown_(ss, settings, payload) {
  const now = getNowIst_();
  const ticketId = String(payload.ticketId || '').trim();
  if (!ticketId) throw new Error('Ticket ID is required.');

  const brkSheet = ss.getSheetByName(SHEETS.BREAKDOWNS);
  const found = findRowByKey_(brkSheet, 'Ticket_ID', ticketId);
  if (!found) throw new Error('Breakdown ticket not found: ' + ticketId);

  const row = found.row;
  const newStatus = String(payload.status || row.Status).trim();
  const vendorNotified = payload.vendorNotified !== undefined
    ? (String(payload.vendorNotified).toUpperCase() === 'YES' ? 'YES' : 'NO')
    : row.Vendor_Notified;

  const updates = {
    Status: newStatus,
    Vendor_Notified: vendorNotified,
  };

  if (newStatus === 'Resolved') {
    const resolvedDate = normalizeDateStr_(payload.resolvedDate) || now.date;
    const resolvedAtIst = resolvedDate === now.date ? now.timestamp : resolvedDate + ' ' + now.time + ':00';
    const downtimeHrs = diffHoursIst_(row.Reported_At_IST, resolvedAtIst);
    updates.Resolved_Date = resolvedDate;
    updates.Resolved_At_IST = resolvedAtIst;
    updates.Downtime_Hours = downtimeHrs;
    updates.Repair_Cost_INR = Math.max(0, Number(payload.repairCostInr) || 0);
    updates.Resolution_Notes = String(payload.resolutionNotes || '').trim();
  } else {
    if (payload.resolutionNotes !== undefined) {
      updates.Resolution_Notes = String(payload.resolutionNotes || '').trim();
    }
  }

  updateRowCellsByHeader_(brkSheet, found.rowIndex, HEADERS.Breakdowns, updates, TEXT_COLS.Breakdowns);

  // Sync machine status if resolved and no other open breakdowns exist for this machine
  const machineId = row.Machine_ID;
  const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
  const machineObj = findRowByKey_(machinesSheet, 'Machine_ID', machineId);
  if (machineObj) {
    const allBreakdowns = readBreakdowns_(ss);
    const remainingOpen = allBreakdowns.filter((b) => b.Machine_ID === machineId && b.Status !== 'Resolved');
    if (remainingOpen.length === 0 && newStatus === 'Resolved') {
      updateMachineCells_(machinesSheet, machineObj.rowIndex, {
        Status: 'Operational',
        Updated_At: now.timestamp,
      });
    }
  }

  const costSummary = syncCostSummary_(ss);

  // Send resolution notice for Critical breakdowns
  if (newStatus === 'Resolved' && String(row.Severity || '').indexOf('Critical') === 0) {
    const clinicTitle = settings.Clinic_Title || 'Clinic Equipment & Maintenance';
    const subject = '[' + clinicTitle + '] RESOLVED: ' + row.Machine_Name + ' (' + machineId + ')';
    const htmlBody =
      '<div style="font-family:Arial,sans-serif;max-width:600px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">' +
        '<div style="background:#0f766e;color:#fff;padding:16px 20px;">' +
          '<h2 style="margin:0;font-size:18px;">Breakdown Resolved — Machine Operational</h2>' +
          '<p style="margin:4px 0 0;font-size:13px;opacity:0.9;">' + escHtml_(clinicTitle) + ' • ' + escHtml_(now.timestamp) + ' IST</p>' +
        '</div>' +
        '<div style="padding:18px 20px;color:#1e293b;font-size:14px;line-height:1.5;">' +
          '<p><strong>Ticket ID:</strong> ' + escHtml_(ticketId) + '</p>' +
          '<p><strong>Machine:</strong> ' + escHtml_(row.Machine_Name) + ' (' + escHtml_(machineId) + ')</p>' +
          '<p><strong>Downtime:</strong> ' + escHtml_(String(updates.Downtime_Hours)) + ' hrs</p>' +
          '<p><strong>Repair Cost:</strong> Rs. ' + escHtml_(String(updates.Repair_Cost_INR)) + '</p>' +
          '<p><strong>Resolution Notes:</strong> ' + escHtml_(updates.Resolution_Notes || '-') + '</p>' +
        '</div>' +
      '</div>';
    sendDualAlertEmail_(settings, subject, htmlBody);
  }

  return {
    ok: true,
    machines: readMachines_(ss),
    breakdowns: readBreakdowns_(ss),
    costSummary: costSummary,
  };
}

function handleSubmitChecklist_(ss, settings, payload) {
  const now = getNowIst_();
  const frequency = String(payload.frequency || 'Daily').trim();
  const machineId = String(payload.machineId || 'ALL').trim();
  const machineName = String(payload.machineName || 'Clinic / OT General').trim();
  const performedBy = String(payload.performedBy || '').trim();
  const items = Array.isArray(payload.items) ? payload.items : [];
  if (!performedBy) throw new Error('Staff name is required.');
  if (items.length === 0) throw new Error('Checklist items cannot be empty.');

  let passed = 0;
  let failed = 0;
  items.forEach((it) => {
    if (it.status === 'FAIL') failed++;
    else if (it.status === 'PASS') passed++;
  });
  const overallStatus = failed > 0 ? 'ATTENTION NEEDED' : 'PASS';

  const checkId = generateId_('CHK', now.date);
  const chkSheet = ss.getSheetByName(SHEETS.CHECKLIST_LOGS);
  const rowVals = [
    checkId,
    now.timestamp,
    now.date,
    now.month,
    frequency,
    machineId,
    machineName,
    performedBy,
    items.length,
    passed,
    failed,
    overallStatus,
    JSON.stringify(items),
    String(payload.notes || '').trim(),
  ];
  appendRowSafe_(chkSheet, rowVals, TEXT_COLS.Checklist_Logs);

  // Update Last_Checklist_Date on matching machine(s)
  const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
  if (machineId !== 'ALL' && machineId !== 'ALL-OT' && machineId !== 'ALL-CLINICAL') {
    const mObj = findRowByKey_(machinesSheet, 'Machine_ID', machineId);
    if (mObj) {
      updateMachineCells_(machinesSheet, mObj.rowIndex, {
        Last_Checklist_Date: now.date,
        Updated_At: now.timestamp,
      });
    }
  }

  // Send dual email if any checklist item FAILED
  if (failed > 0) {
    const clinicTitle = settings.Clinic_Title || 'Clinic Equipment & Maintenance';
    const failedLines = items
      .filter((i) => i.status === 'FAIL')
      .map((i) => '<li><strong>' + escHtml_(i.label) + '</strong>' + (i.note ? ': ' + escHtml_(i.note) : '') + '</li>')
      .join('');
    const subject = '[' + clinicTitle + '] Checklist Flag (' + failed + ' Failed) — ' + frequency;
    const htmlBody =
      '<div style="font-family:Arial,sans-serif;max-width:600px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">' +
        '<div style="background:#d97706;color:#fff;padding:16px 20px;">' +
          '<h2 style="margin:0;font-size:18px;">Equipment Checklist Flagged Attention</h2>' +
          '<p style="margin:4px 0 0;font-size:13px;">' + escHtml_(clinicTitle) + ' • ' + escHtml_(now.timestamp) + ' IST</p>' +
        '</div>' +
        '<div style="padding:18px 20px;color:#1e293b;font-size:14px;">' +
          '<p><strong>Scope:</strong> ' + escHtml_(machineName) + ' (' + escHtml_(frequency) + ')</p>' +
          '<p><strong>Performed By:</strong> ' + escHtml_(performedBy) + '</p>' +
          '<p><strong>Failed Items (' + failed + '):</strong></p><ul>' + failedLines + '</ul>' +
        '</div>' +
      '</div>';
    sendDualAlertEmail_(settings, subject, htmlBody);
  }

  return {
    ok: true,
    checkId: checkId,
    machines: readMachines_(ss),
    checklistLogs: readChecklistLogs_(ss),
  };
}

function handleUpdateShots_(ss, settings, payload) {
  const now = getNowIst_();
  const machineId = String(payload.machineId || '').trim().toUpperCase();
  if (!machineId) throw new Error('Machine ID is required.');

  const newShots = Number(payload.shots);
  if (isNaN(newShots) || newShots < 0 || !isFinite(newShots)) {
    throw new Error('Please enter a valid non-negative shot count.');
  }
  const roundedShots = Math.round(newShots);

  const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
  const machineObj = findRowByKey_(machinesSheet, 'Machine_ID', machineId);
  if (!machineObj) throw new Error('Machine not found: ' + machineId);

  const currentShots = toNum_(machineObj.row.Current_Shots, 0);
  if (roundedShots < currentShots && !payload.confirmLower) {
    return {
      ok: false,
      lowerReadingError: true,
      currentShots: currentShots,
      error: 'New shot reading (' + roundedShots + ') is lower than current shots (' + currentShots + '). Confirm if correcting the counter.',
    };
  }

  // Update ONLY Current_Shots and Updated_At (preserve Last_Service_Date & Next_Service_Due)
  updateMachineCells_(machinesSheet, machineObj.rowIndex, {
    Current_Shots: roundedShots,
    Updated_At: now.timestamp,
  });

  const maxLimit = toNum_(machineObj.row.Max_Shot_Limit, 0);
  const shotThresh = toNum_(settings.Shot_Alert_Percent, 90);
  const shotPercent = maxLimit > 0 ? Math.round((roundedShots / maxLimit) * 100) : 0;
  const shotAlert = maxLimit > 0 && shotPercent >= shotThresh;

  return {
    ok: true,
    machineId: machineId,
    currentShots: roundedShots,
    shotPercent: shotPercent,
    shotAlert: shotAlert,
    machines: readMachines_(ss),
  };
}

// ============================================================================
// ADMIN HANDLERS (ALL PASSCODE-VERIFIED)
// ============================================================================

function handleAdminSaveMachine_(ss, payload) {
  const now = getNowIst_();
  const m = payload.machine || {};
  const machineId = String(m.Machine_ID || '').trim().toUpperCase();
  const machineName = String(m.Machine_Name || '').trim();
  if (!machineId || !machineName) {
    throw new Error('Machine ID and Machine Name are required.');
  }

  const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
  const existing = findRowByKey_(machinesSheet, 'Machine_ID', machineId);
  if (payload.mode === 'create' && existing) {
    throw new Error('Machine ID already exists: ' + machineId);
  }

  const intervalDays = Math.max(1, toNum_(m.Service_Interval_Days, 90));
  const lastService = normalizeDateStr_(m.Last_Service_Date);
  let nextDue = normalizeDateStr_(m.Next_Service_Due);
  if (!nextDue && lastService) {
    nextDue = addDaysIst_(lastService, intervalDays);
  } else if (!nextDue) {
    nextDue = addDaysIst_(now.date, intervalDays);
  }

  const rowObj = {
    Machine_ID: machineId,
    Machine_Name: machineName,
    Category: String(m.Category || 'Clinical / Aesthetic').trim(),
    Location_Room: String(m.Location_Room || '').trim(),
    Brand_Model: String(m.Brand_Model || '').trim(),
    Serial_Number: String(m.Serial_Number || '').trim(),
    Purchase_Date: normalizeDateStr_(m.Purchase_Date),
    Purchase_Cost: Math.max(0, Number(m.Purchase_Cost) || 0),
    Status: String(m.Status || 'Operational').trim(),
    Service_Interval_Days: intervalDays,
    Last_Service_Date: lastService,
    Next_Service_Due: nextDue,
    AMC_Type: String(m.AMC_Type || 'None').trim(),
    AMC_Start_Date: normalizeDateStr_(m.AMC_Start_Date),
    AMC_Expiry_Date: normalizeDateStr_(m.AMC_Expiry_Date),
    AMC_Annual_Cost: Math.max(0, Number(m.AMC_Annual_Cost) || 0),
    Vendor_Name: String(m.Vendor_Name || '').trim(),
    Vendor_Phone: String(m.Vendor_Phone || '').trim(),
    Vendor_Email: String(m.Vendor_Email || '').trim(),
    Track_Shots: String(m.Track_Shots || 'NO').toUpperCase() === 'YES' ? 'YES' : 'NO',
    Current_Shots: Math.max(0, Number(m.Current_Shots) || 0),
    Max_Shot_Limit: Math.max(0, Number(m.Max_Shot_Limit) || 0),
    Last_Checklist_Date: normalizeDateStr_(m.Last_Checklist_Date || (existing ? existing.row.Last_Checklist_Date : '')),
    Notes: String(m.Notes || '').trim(),
    Updated_At: now.timestamp,
  };

  const rowArray = HEADERS.Machines.map((col) => rowObj[col]);
  if (existing) {
    writeRowsSafe_(machinesSheet, existing.rowIndex, [rowArray], TEXT_COLS.Machines);
  } else {
    appendRowSafe_(machinesSheet, rowArray, TEXT_COLS.Machines);
  }

  const costSummary = syncCostSummary_(ss);
  return {
    ok: true,
    machines: readMachines_(ss),
    costSummary: costSummary,
  };
}

function handleAdminDeleteMachine_(ss, payload) {
  const machineId = String(payload.machineId || '').trim().toUpperCase();
  if (!machineId) throw new Error('Machine ID is required.');
  const machinesSheet = ss.getSheetByName(SHEETS.MACHINES);
  const existing = findRowByKey_(machinesSheet, 'Machine_ID', machineId);
  if (payload.mode === 'create' && existing) {
    throw new Error('Machine ID already exists: ' + machineId);
  }
  if (!existing) throw new Error('Machine not found: ' + machineId);

  machinesSheet.deleteRow(existing.rowIndex);
  const costSummary = syncCostSummary_(ss);
  return {
    ok: true,
    machines: readMachines_(ss),
    costSummary: costSummary,
  };
}

function handleAdminSaveSettings_(ss, payload) {
  const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  const s = payload.settings || {};

  const editableKeys = [
    'Clinic_Title',
    'Manager_Email',
    'Doctor_Email',
    'Service_Reminder_Days',
    'AMC_Reminder_Days',
    'Overdue_Escalation_Days',
    'Shot_Alert_Percent',
  ];

  editableKeys.forEach((key) => {
    if (s[key] !== undefined) {
      updateSettingValue_(settingsSheet, key, String(s[key]).trim());
    }
  });

  if (s.New_Admin_Passcode && String(s.New_Admin_Passcode).trim().length >= 4) {
    updateSettingValue_(settingsSheet, 'Admin_Passcode', String(s.New_Admin_Passcode).trim());
  }

  const updated = getSettingsMap_(ss);
  return {
    ok: true,
    clinicTitle: updated.Clinic_Title || 'Clinic Equipment & Maintenance',
    adminSettings: sanitizeAdminSettings_(updated),
  };
}

function handleAdminSaveChecklistTemplate_(ss, payload) {
  const tmpl = payload.template || {};
  const sheet = ss.getSheetByName(SHEETS.CHECKLIST_TEMPLATES);
  let templateId = String(tmpl.Template_ID || '').trim().toUpperCase();
  if (!templateId) {
    templateId = 'CHK-T' + String(sheet.getLastRow() + 10).padStart(2, '0');
  }
  const existing = findRowByKey_(sheet, 'Template_ID', templateId);
  const rowVals = [
    templateId,
    String(tmpl.Frequency || 'Daily').trim(),
    String(tmpl.Scope || 'All Machines').trim(),
    Math.max(1, toNum_(tmpl.Item_Order, 1)),
    String(tmpl.Checklist_Item || '').trim(),
    String(tmpl.Active || 'YES').toUpperCase() === 'NO' ? 'NO' : 'YES',
  ];
  if (!rowVals[4]) throw new Error('Checklist item text is required.');

  if (existing) {
    writeRowsSafe_(sheet, existing.rowIndex, [rowVals], TEXT_COLS.Checklist_Templates);
  } else {
    appendRowSafe_(sheet, rowVals, TEXT_COLS.Checklist_Templates);
  }

  return {
    ok: true,
    checklistTemplates: readChecklistTemplates_(ss),
  };
}

function handleAdminDeleteChecklistTemplate_(ss, payload) {
  const templateId = String(payload.templateId || '').trim().toUpperCase();
  const sheet = ss.getSheetByName(SHEETS.CHECKLIST_TEMPLATES);
  const existing = findRowByKey_(sheet, 'Template_ID', templateId);
  if (!existing) throw new Error('Checklist template not found.');
  sheet.deleteRow(existing.rowIndex);
  return {
    ok: true,
    checklistTemplates: readChecklistTemplates_(ss),
  };
}

// ============================================================================
// REAL-TIME COST_SUMMARY AUTO-SYNC (RUNS INSIDE LOCK)
// ============================================================================

function syncCostSummary_(ss) {
  const now = getNowIst_();
  const machines = readMachines_(ss);
  const serviceLogs = readServiceLogs_(ss);
  const breakdowns = readBreakdowns_(ss);

  const srvAgg = {};
  serviceLogs.forEach((s) => {
    const id = s.Machine_ID;
    if (!srvAgg[id]) srvAgg[id] = { count: 0, cost: 0 };
    srvAgg[id].count += 1;
    srvAgg[id].cost += toNum_(s.Cost_INR, 0);
  });

  const brkAgg = {};
  breakdowns.forEach((b) => {
    const id = b.Machine_ID;
    if (!brkAgg[id]) brkAgg[id] = { total: 0, open: 0, cost: 0, downtime: 0 };
    brkAgg[id].total += 1;
    if (b.Status !== 'Resolved') brkAgg[id].open += 1;
    brkAgg[id].cost += toNum_(b.Repair_Cost_INR, 0);
    brkAgg[id].downtime += toNum_(b.Downtime_Hours, 0);
  });

  let sumServices = 0;
  let sumSrvCost = 0;
  let sumBreakdowns = 0;
  let sumOpenBrk = 0;
  let sumRepairCost = 0;
  let sumAmcCost = 0;
  let sumMaintSpend = 0;
  let sumDowntime = 0;

  const rows = machines.map((m) => {
    const s = srvAgg[m.Machine_ID] || { count: 0, cost: 0 };
    const b = brkAgg[m.Machine_ID] || { total: 0, open: 0, cost: 0, downtime: 0 };
    const amcCost = toNum_(m.AMC_Annual_Cost, 0);
    const totalMaint = Math.round((s.cost + b.cost) * 100) / 100;
    const downtimeRounded = Math.round(b.downtime * 10) / 10;

    sumServices += s.count;
    sumSrvCost += s.cost;
    sumBreakdowns += b.total;
    sumOpenBrk += b.open;
    sumRepairCost += b.cost;
    sumAmcCost += amcCost;
    sumMaintSpend += totalMaint;
    sumDowntime += downtimeRounded;

    return [
      m.Machine_ID,
      m.Machine_Name,
      m.Category,
      m.Location_Room,
      m.Status,
      s.count,
      s.cost,
      b.total,
      b.open,
      b.cost,
      amcCost,
      totalMaint,
      downtimeRounded,
      m.Last_Service_Date || '',
      m.Next_Service_Due || '',
      m.AMC_Expiry_Date || '',
      now.timestamp,
    ];
  });

  if (rows.length > 0) {
    rows.push([
      'TOTAL',
      'All Machines (' + machines.length + ')',
      '-',
      '-',
      '-',
      sumServices,
      Math.round(sumSrvCost * 100) / 100,
      sumBreakdowns,
      sumOpenBrk,
      Math.round(sumRepairCost * 100) / 100,
      Math.round(sumAmcCost * 100) / 100,
      Math.round(sumMaintSpend * 100) / 100,
      Math.round(sumDowntime * 10) / 10,
      '',
      '',
      '',
      now.timestamp,
    ]);
  }

  const sheet = ensureSheetWithHeader_(ss, SHEETS.COST_SUMMARY, HEADERS.Cost_Summary);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, HEADERS.Cost_Summary.length).clearContent();
  }
  if (rows.length > 0) {
    writeRowsSafe_(sheet, 2, rows, TEXT_COLS.Cost_Summary);
    // Bold the TOTAL row
    const totalRowIdx = 1 + rows.length;
    sheet.getRange(totalRowIdx, 1, 1, HEADERS.Cost_Summary.length).setFontWeight('bold').setBackground('#F1F5F9');
  }

  return readCostSummary_(ss);
}

// ============================================================================
// DAILY 9:00 AM IST AUTOMATED ALERT TRIGGER
// ============================================================================

/**
 * Triggered daily at 9:00 AM IST. Evaluates overdue/upcoming services,
 * AMC expiry, laser shot-limit thresholds, open breakdowns, and checklist status.
 */
function runDailyMaintenanceCheck() {
  return runDailyMaintenanceCheck_({ forceSend: false });
}

function runDailyMaintenanceCheck_(opts) {
  const options = opts || {};
  const ss = options.ss || SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettingsMap_(ss);
  const now = getNowIst_();

  const serviceReminderDays = toNum_(settings.Service_Reminder_Days, 7);
  const amcReminderDays = toNum_(settings.AMC_Reminder_Days, 30);
  const escalationDays = toNum_(settings.Overdue_Escalation_Days, 2);
  const shotAlertPct = toNum_(settings.Shot_Alert_Percent, 90);

  const machines = readMachines_(ss).filter((m) => m.Status !== 'Retired');
  const breakdowns = readBreakdowns_(ss).filter((b) => b.Status !== 'Resolved');
  const checklistLogs = readChecklistLogs_(ss);

  const overdueServices = [];
  const upcomingServices = [];
  const amcAlerts = [];
  const shotAlerts = [];

  machines.forEach((m) => {
    if (m.Next_Service_Due) {
      const daysUntil = diffDaysIst_(now.date, m.Next_Service_Due);
      if (daysUntil < 0) {
        const daysOverdue = Math.abs(daysUntil);
        overdueServices.push({
          machine: m,
          daysOverdue: daysOverdue,
          escalated: daysOverdue >= escalationDays,
        });
      } else if (daysUntil <= serviceReminderDays) {
        upcomingServices.push({ machine: m, daysUntil: daysUntil });
      }
    }

    if (m.AMC_Expiry_Date && m.AMC_Type !== 'None') {
      const amcDays = diffDaysIst_(now.date, m.AMC_Expiry_Date);
      if (amcDays <= amcReminderDays) {
        amcAlerts.push({ machine: m, daysLeft: amcDays });
      }
    }

    if (m.Track_Shots === 'YES' && toNum_(m.Max_Shot_Limit, 0) > 0) {
      const pct = Math.round((toNum_(m.Current_Shots, 0) / toNum_(m.Max_Shot_Limit, 1)) * 100);
      if (pct >= shotAlertPct) {
        shotAlerts.push({ machine: m, percent: pct });
      }
    }
  });

  const yesterdayIst = addDaysIst_(now.date, -1);
  const yesterdayChecklistDone = checklistLogs.some((c) => c.Check_Date === yesterdayIst && c.Frequency === 'Daily');
  const todayChecklistDone = checklistLogs.some((c) => c.Check_Date === now.date && c.Frequency === 'Daily');

  const totalAlerts =
    overdueServices.length +
    upcomingServices.length +
    amcAlerts.length +
    shotAlerts.length +
    breakdowns.length;

  const clinicTitle = settings.Clinic_Title || 'Clinic Equipment & Maintenance';
  let emailResult = { sent: false, reason: 'no_alerts' };

  if (totalAlerts > 0 || options.forceSend) {
    const sections = [];

    if (breakdowns.length > 0) {
      sections.push(
        '<h3 style="color:#dc2626;margin:16px 0 6px;">Open Breakdowns (' + breakdowns.length + ')</h3><ul>' +
        breakdowns.map((b) =>
          '<li><strong>' + escHtml_(b.Machine_Name) + ' (' + escHtml_(b.Machine_ID) + ')</strong> — ' +
          escHtml_(b.Severity) + ' [' + escHtml_(b.Status) + '] • Reported ' + escHtml_(b.Reported_Date) +
          '<br/><span style="color:#475569;">' + escHtml_(b.Issue_Description) + '</span></li>'
        ).join('') + '</ul>'
      );
    }

    if (overdueServices.length > 0) {
      sections.push(
        '<h3 style="color:#b91c1c;margin:16px 0 6px;">Overdue Preventive Services (' + overdueServices.length + ')</h3><ul>' +
        overdueServices.map((o) =>
          '<li><strong>' + escHtml_(o.machine.Machine_Name) + ' (' + escHtml_(o.machine.Machine_ID) + ')</strong> — ' +
          (o.escalated ? '<strong style="color:#dc2626;">[ESCALATED] </strong>' : '') +
          o.daysOverdue + ' day(s) overdue (Due: ' + escHtml_(o.machine.Next_Service_Due) + ') • Vendor: ' +
          escHtml_(o.machine.Vendor_Name || '-') + ' (' + escHtml_(o.machine.Vendor_Phone || '-') + ')</li>'
        ).join('') + '</ul>'
      );
    }

    if (upcomingServices.length > 0) {
      sections.push(
        '<h3 style="color:#d97706;margin:16px 0 6px;">Upcoming Services Within ' + serviceReminderDays + ' Days (' + upcomingServices.length + ')</h3><ul>' +
        upcomingServices.map((u) =>
          '<li><strong>' + escHtml_(u.machine.Machine_Name) + ' (' + escHtml_(u.machine.Machine_ID) + ')</strong> — Due in ' +
          u.daysUntil + ' day(s) (' + escHtml_(u.machine.Next_Service_Due) + ')</li>'
        ).join('') + '</ul>'
      );
    }

    if (shotAlerts.length > 0) {
      sections.push(
        '<h3 style="color:#7c3aed;margin:16px 0 6px;">Laser / Shot Limit Alerts (&ge;' + shotAlertPct + '%)</h3><ul>' +
        shotAlerts.map((s) =>
          '<li><strong>' + escHtml_(s.machine.Machine_Name) + ' (' + escHtml_(s.machine.Machine_ID) + ')</strong> — ' +
          s.percent + '% used (' + Number(s.machine.Current_Shots).toLocaleString('en-IN') + ' / ' +
          Number(s.machine.Max_Shot_Limit).toLocaleString('en-IN') + ' shots)</li>'
        ).join('') + '</ul>'
      );
    }

    if (amcAlerts.length > 0) {
      sections.push(
        '<h3 style="color:#0369a1;margin:16px 0 6px;">AMC / Warranty Expiring Within ' + amcReminderDays + ' Days</h3><ul>' +
        amcAlerts.map((a) =>
          '<li><strong>' + escHtml_(a.machine.Machine_Name) + ' (' + escHtml_(a.machine.Machine_ID) + ')</strong> — ' +
          escHtml_(a.machine.AMC_Type) + (a.daysLeft < 0 ? ' EXPIRED ' + Math.abs(a.daysLeft) + ' day(s) ago' : ' expires in ' + a.daysLeft + ' day(s)') +
          ' (' + escHtml_(a.machine.AMC_Expiry_Date) + ')</li>'
        ).join('') + '</ul>'
      );
    }

    if (sections.length === 0) {
      sections.push('<p style="color:#0f766e;font-weight:bold;">All equipment services, AMCs, shot counts, and breakdowns are clear as of today.</p>');
    }

    const checklistBanner =
      '<p style="background:#f8fafc;border-left:4px solid #0f766e;padding:10px 12px;margin-top:14px;">' +
      '<strong>Daily OT &amp; Equipment Checklist:</strong> ' +
      'Today (' + now.date + '): ' + (todayChecklistDone ? 'Completed' : 'Pending') + ' | ' +
      'Yesterday (' + yesterdayIst + '): ' + (yesterdayChecklistDone ? 'Completed' : 'Not Logged') +
      '</p>';

    const subject = '[' + clinicTitle + '] Daily Maintenance Digest (' + now.date + ') — ' + totalAlerts + ' Alert(s)';
    const htmlBody =
      '<div style="font-family:Arial,sans-serif;max-width:650px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">' +
        '<div style="background:#0f766e;color:#fff;padding:16px 20px;">' +
          '<h2 style="margin:0;font-size:18px;">' + escHtml_(clinicTitle) + ' — Daily 9:00 AM Check</h2>' +
          '<p style="margin:4px 0 0;font-size:13px;opacity:0.9;">Date: ' + escHtml_(now.date) + ' IST • Active Machines: ' + machines.length + '</p>' +
        '</div>' +
        '<div style="padding:18px 20px;color:#1e293b;font-size:14px;line-height:1.5;">' +
          sections.join('') +
          checklistBanner +
        '</div>' +
      '</div>';

    emailResult = sendDualAlertEmail_(settings, subject, htmlBody);
  }

  return {
    dateIst: now.date,
    totalAlerts: totalAlerts,
    overdueCount: overdueServices.length,
    upcomingCount: upcomingServices.length,
    amcAlertCount: amcAlerts.length,
    shotAlertCount: shotAlerts.length,
    openBreakdownsCount: breakdowns.length,
    emailResult: emailResult,
  };
}

// ============================================================================
// EMAIL & GOOGLE DRIVE HELPERS
// ============================================================================

function sendDualAlertEmail_(settings, subject, htmlBody) {
  const candidates = [settings.Manager_Email, settings.Doctor_Email];
  const seen = {};
  const recipients = [];

  candidates.forEach((raw) => {
    const email = String(raw || '').trim();
    if (!email) return;
    if (email.indexOf('@') === -1) return;
    if (email.toLowerCase().indexOf('replace-with-') !== -1) return;
    const lower = email.toLowerCase();
    if (!seen[lower]) {
      seen[lower] = true;
      recipients.push(email);
    }
  });

  if (recipients.length === 0) {
    Logger.log('No valid Manager_Email or Doctor_Email configured; skipping MailApp.sendEmail.');
    return { sent: false, reason: 'no_valid_recipients' };
  }

  try {
    MailApp.sendEmail({
      to: recipients.join(','),
      subject: subject,
      htmlBody: htmlBody,
    });
    return { sent: true, recipients: recipients };
  } catch (err) {
    Logger.log('MailApp.sendEmail failed: ' + (err.message || err));
    return { sent: false, error: err.message || String(err) };
  }
}

function savePhotoToDrive_(folderId, base64DataUrl, fileNamePrefix) {
  try {
    let folder = null;
    if (folderId) {
      try {
        folder = DriveApp.getFolderById(folderId);
      } catch (e) {
        folder = null;
      }
    }
    if (!folder) {
      const fId = ensureDriveFolder_();
      folder = DriveApp.getFolderById(fId);
    }

    let mimeType = 'image/jpeg';
    let base64Body = String(base64DataUrl || '');
    const match = base64Body.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
    if (match) {
      mimeType = match[1];
      base64Body = match[2];
    }

    const bytes = Utilities.base64Decode(base64Body);
    const ext = mimeType.indexOf('png') !== -1 ? 'png' : 'jpg';
    const blob = Utilities.newBlob(bytes, mimeType, fileNamePrefix + '_' + Date.now() + '.' + ext);
    const file = folder.createFile(blob);

    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      // Domain policy may disallow public sharing; URL still works for signed-in clinic users
      Logger.log('Drive share warning: ' + shareErr);
    }
    return file.getUrl();
  } catch (err) {
    Logger.log('savePhotoToDrive_ error: ' + (err.message || err));
    return '';
  }
}

// ============================================================================
// SHEET READ / WRITE / NORMALIZATION HELPERS (IST + '@' TEXT SAFE)
// ============================================================================

function getSettingsMap_(ss) {
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (!sheet) return {};
  const { rows } = readSheetObjects_(sheet);
  const map = {};
  rows.forEach((r) => {
    const k = String(r.Key || '').trim();
    if (k) map[k] = r.Value !== undefined && r.Value !== null ? String(r.Value).trim() : '';
  });
  return map;
}

function sanitizeAdminSettings_(settings) {
  return {
    Clinic_Title: settings.Clinic_Title || 'Clinic Equipment & Maintenance',
    Manager_Email: settings.Manager_Email || '',
    Doctor_Email: settings.Doctor_Email || '',
    Service_Reminder_Days: toNum_(settings.Service_Reminder_Days, 7),
    AMC_Reminder_Days: toNum_(settings.AMC_Reminder_Days, 30),
    Overdue_Escalation_Days: toNum_(settings.Overdue_Escalation_Days, 2),
    Shot_Alert_Percent: toNum_(settings.Shot_Alert_Percent, 90),
    Docs_Folder_ID: settings.Docs_Folder_ID || '',
  };
}

function updateSettingValue_(settingsSheet, key, value) {
  const found = findRowByKey_(settingsSheet, 'Key', key);
  if (found) {
    const cell = settingsSheet.getRange(found.rowIndex, 2);
    cell.setNumberFormat('@');
    cell.setValue(String(value));
  } else {
    appendRowSafe_(settingsSheet, [key, String(value), ''], TEXT_COLS.Settings);
  }
}

function readMachines_(ss) {
  const sheet = ss.getSheetByName(SHEETS.MACHINES);
  if (!sheet) return [];
  const { rows } = readSheetObjects_(sheet);
  return rows
    .filter((r) => String(r.Machine_ID || '').trim() !== '')
    .map((r) => ({
      Machine_ID: String(r.Machine_ID).trim(),
      Machine_Name: String(r.Machine_Name || '').trim(),
      Category: String(r.Category || '').trim(),
      Location_Room: String(r.Location_Room || '').trim(),
      Brand_Model: String(r.Brand_Model || '').trim(),
      Serial_Number: String(r.Serial_Number || '').trim(),
      Purchase_Date: normalizeDateStr_(r.Purchase_Date),
      Purchase_Cost: toNum_(r.Purchase_Cost, 0),
      Status: String(r.Status || 'Operational').trim(),
      Service_Interval_Days: toNum_(r.Service_Interval_Days, 90),
      Last_Service_Date: normalizeDateStr_(r.Last_Service_Date),
      Next_Service_Due: normalizeDateStr_(r.Next_Service_Due),
      AMC_Type: String(r.AMC_Type || 'None').trim(),
      AMC_Start_Date: normalizeDateStr_(r.AMC_Start_Date),
      AMC_Expiry_Date: normalizeDateStr_(r.AMC_Expiry_Date),
      AMC_Annual_Cost: toNum_(r.AMC_Annual_Cost, 0),
      Vendor_Name: String(r.Vendor_Name || '').trim(),
      Vendor_Phone: String(r.Vendor_Phone || '').trim(),
      Vendor_Email: String(r.Vendor_Email || '').trim(),
      Track_Shots: String(r.Track_Shots || 'NO').toUpperCase() === 'YES' ? 'YES' : 'NO',
      Current_Shots: toNum_(r.Current_Shots, 0),
      Max_Shot_Limit: toNum_(r.Max_Shot_Limit, 0),
      Last_Checklist_Date: normalizeDateStr_(r.Last_Checklist_Date),
      Notes: String(r.Notes || '').trim(),
      Updated_At: normalizeTimestampStr_(r.Updated_At),
    }));
}

function readServiceLogs_(ss) {
  const sheet = ss.getSheetByName(SHEETS.SERVICE_LOGS);
  if (!sheet) return [];
  const { rows } = readSheetObjects_(sheet);
  return rows
    .filter((r) => String(r.Log_ID || '').trim() !== '')
    .map((r) => ({
      Log_ID: String(r.Log_ID).trim(),
      Timestamp_IST: normalizeTimestampStr_(r.Timestamp_IST),
      Service_Date: normalizeDateStr_(r.Service_Date),
      Month: normalizeMonthStr_(r.Month),
      Machine_ID: String(r.Machine_ID || '').trim(),
      Machine_Name: String(r.Machine_Name || '').trim(),
      Category: String(r.Category || '').trim(),
      Service_Type: String(r.Service_Type || '').trim(),
      Technician_Vendor: String(r.Technician_Vendor || '').trim(),
      Performed_By_Staff: String(r.Performed_By_Staff || '').trim(),
      Shot_Count_Reading: r.Shot_Count_Reading === '' ? '' : toNum_(r.Shot_Count_Reading, 0),
      Reset_Shots: String(r.Reset_Shots || 'NO').toUpperCase(),
      Cost_INR: toNum_(r.Cost_INR, 0),
      Next_Service_Due: normalizeDateStr_(r.Next_Service_Due),
      Photo_URL: String(r.Photo_URL || '').trim(),
      Notes: String(r.Notes || '').trim(),
    }))
    .reverse();
}

function readBreakdowns_(ss) {
  const sheet = ss.getSheetByName(SHEETS.BREAKDOWNS);
  if (!sheet) return [];
  const { rows } = readSheetObjects_(sheet);
  return rows
    .filter((r) => String(r.Ticket_ID || '').trim() !== '')
    .map((r) => ({
      Ticket_ID: String(r.Ticket_ID).trim(),
      Reported_At_IST: normalizeTimestampStr_(r.Reported_At_IST),
      Reported_Date: normalizeDateStr_(r.Reported_Date),
      Month: normalizeMonthStr_(r.Month),
      Machine_ID: String(r.Machine_ID || '').trim(),
      Machine_Name: String(r.Machine_Name || '').trim(),
      Category: String(r.Category || '').trim(),
      Location_Room: String(r.Location_Room || '').trim(),
      Severity: String(r.Severity || '').trim(),
      Reported_By: String(r.Reported_By || '').trim(),
      Issue_Description: String(r.Issue_Description || '').trim(),
      Photo_URL: String(r.Photo_URL || '').trim(),
      Status: String(r.Status || 'Open').trim(),
      Vendor_Notified: String(r.Vendor_Notified || 'NO').toUpperCase(),
      Resolved_Date: normalizeDateStr_(r.Resolved_Date),
      Resolved_At_IST: normalizeTimestampStr_(r.Resolved_At_IST),
      Downtime_Hours: toNum_(r.Downtime_Hours, 0),
      Repair_Cost_INR: toNum_(r.Repair_Cost_INR, 0),
      Resolution_Notes: String(r.Resolution_Notes || '').trim(),
    }))
    .reverse();
}

function readChecklistTemplates_(ss) {
  const sheet = ss.getSheetByName(SHEETS.CHECKLIST_TEMPLATES);
  if (!sheet) return [];
  const { rows } = readSheetObjects_(sheet);
  return rows
    .filter((r) => String(r.Template_ID || '').trim() !== '')
    .map((r) => ({
      Template_ID: String(r.Template_ID).trim(),
      Frequency: String(r.Frequency || 'Daily').trim(),
      Scope: String(r.Scope || 'All Machines').trim(),
      Item_Order: toNum_(r.Item_Order, 1),
      Checklist_Item: String(r.Checklist_Item || '').trim(),
      Active: String(r.Active || 'YES').toUpperCase() === 'NO' ? 'NO' : 'YES',
    }))
    .sort((a, b) => a.Item_Order - b.Item_Order);
}

function readChecklistLogs_(ss) {
  const sheet = ss.getSheetByName(SHEETS.CHECKLIST_LOGS);
  if (!sheet) return [];
  const { rows } = readSheetObjects_(sheet);
  return rows
    .filter((r) => String(r.Check_ID || '').trim() !== '')
    .map((r) => ({
      Check_ID: String(r.Check_ID).trim(),
      Timestamp_IST: normalizeTimestampStr_(r.Timestamp_IST),
      Check_Date: normalizeDateStr_(r.Check_Date),
      Month: normalizeMonthStr_(r.Month),
      Frequency: String(r.Frequency || 'Daily').trim(),
      Machine_ID: String(r.Machine_ID || '').trim(),
      Machine_Name: String(r.Machine_Name || '').trim(),
      Performed_By: String(r.Performed_By || '').trim(),
      Total_Items: toNum_(r.Total_Items, 0),
      Passed_Items: toNum_(r.Passed_Items, 0),
      Failed_Items: toNum_(r.Failed_Items, 0),
      Overall_Status: String(r.Overall_Status || 'PASS').trim(),
      Items_Detail_JSON: String(r.Items_Detail_JSON || '[]'),
      Notes: String(r.Notes || '').trim(),
    }))
    .reverse();
}

function readCostSummary_(ss) {
  const sheet = ss.getSheetByName(SHEETS.COST_SUMMARY);
  if (!sheet) return [];
  const { rows } = readSheetObjects_(sheet);
  return rows
    .filter((r) => String(r.Machine_ID || '').trim() !== '')
    .map((r) => ({
      Machine_ID: String(r.Machine_ID).trim(),
      Machine_Name: String(r.Machine_Name || '').trim(),
      Category: String(r.Category || '').trim(),
      Location_Room: String(r.Location_Room || '').trim(),
      Status: String(r.Status || '').trim(),
      Total_Services: toNum_(r.Total_Services, 0),
      Service_Cost_INR: toNum_(r.Service_Cost_INR, 0),
      Total_Breakdowns: toNum_(r.Total_Breakdowns, 0),
      Open_Breakdowns: toNum_(r.Open_Breakdowns, 0),
      Repair_Cost_INR: toNum_(r.Repair_Cost_INR, 0),
      AMC_Annual_Cost_INR: toNum_(r.AMC_Annual_Cost_INR, 0),
      Total_Maintenance_Spend_INR: toNum_(r.Total_Maintenance_Spend_INR, 0),
      Total_Downtime_Hours: toNum_(r.Total_Downtime_Hours, 0),
      Last_Service_Date: normalizeDateStr_(r.Last_Service_Date),
      Next_Service_Due: normalizeDateStr_(r.Next_Service_Due),
      AMC_Expiry_Date: normalizeDateStr_(r.AMC_Expiry_Date),
      Last_Synced_IST: normalizeTimestampStr_(r.Last_Synced_IST),
    }));
}

function readSheetObjects_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return { headers: [], rows: [] };
  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map((h) => String(h || '').trim());
  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const obj = {};
    let hasAny = false;
    for (let c = 0; c < headers.length; c++) {
      const val = values[r][c];
      if (val !== '' && val !== null && val !== undefined) hasAny = true;
      obj[headers[c]] = val;
    }
    if (hasAny) rows.push(obj);
  }
  return { headers: headers, rows: rows };
}

function findRowByKey_(sheet, keyColName, keyValue) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return null;
  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map((h) => String(h || '').trim());
  const keyIdx = headers.indexOf(keyColName);
  if (keyIdx === -1) return null;

  const target = String(keyValue || '').trim().toUpperCase();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][keyIdx] || '').trim().toUpperCase() === target) {
      const obj = {};
      headers.forEach((h, idx) => {
        obj[h] = values[r][idx];
      });
      return { rowIndex: r + 1, row: obj, headers: headers };
    }
  }
  return null;
}

function writeRowsSafe_(sheet, startRow, rows, textCols) {
  if (!rows || rows.length === 0) return;
  const numRows = rows.length;
  const numCols = rows[0].length;
  (textCols || []).forEach((colIdx) => {
    if (colIdx >= 1 && colIdx <= numCols) {
      sheet.getRange(startRow, colIdx, numRows, 1).setNumberFormat('@');
    }
  });
  sheet.getRange(startRow, 1, numRows, numCols).setValues(rows);
}

function appendRowSafe_(sheet, rowValues, textCols) {
  const targetRow = sheet.getLastRow() + 1;
  writeRowsSafe_(sheet, targetRow, [rowValues], textCols);
}

function updateMachineCells_(machinesSheet, rowIndex, updates) {
  updateRowCellsByHeader_(machinesSheet, rowIndex, HEADERS.Machines, updates, TEXT_COLS.Machines);
}

function updateRowCellsByHeader_(sheet, rowIndex, headers, updates, textCols) {
  Object.keys(updates).forEach((colName) => {
    const idx = headers.indexOf(colName);
    if (idx !== -1) {
      const colNum = idx + 1;
      const cell = sheet.getRange(rowIndex, colNum);
      if (textCols && textCols.indexOf(colNum) !== -1) {
        cell.setNumberFormat('@');
      }
      cell.setValue(updates[colName]);
    }
  });
}

// ============================================================================
// IST DATE & FORMATTING UTILITIES
// ============================================================================

function getNowIst_() {
  const d = new Date();
  return {
    date: Utilities.formatDate(d, IST_TZ, 'yyyy-MM-dd'),
    month: Utilities.formatDate(d, IST_TZ, 'yyyy-MM'),
    time: Utilities.formatDate(d, IST_TZ, 'HH:mm'),
    timestamp: Utilities.formatDate(d, IST_TZ, 'yyyy-MM-dd HH:mm:ss'),
  };
}

function normalizeDateStr_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, IST_TZ, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (!s) return '';
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (m) return m[1];
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, IST_TZ, 'yyyy-MM-dd');
  }
  return s;
}

function normalizeTimestampStr_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, IST_TZ, 'yyyy-MM-dd HH:mm:ss');
  }
  return String(val).trim();
}

function normalizeMonthStr_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, IST_TZ, 'yyyy-MM');
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{4}-\d{2})/);
  return m ? m[1] : s;
}

function addDaysIst_(dateStr, days) {
  const parts = String(dateStr || '').split('-').map(Number);
  if (parts.length !== 3 || isNaN(parts[0])) return '';
  const utc = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + Number(days || 0)));
  return Utilities.formatDate(utc, 'UTC', 'yyyy-MM-dd');
}

function diffDaysIst_(fromDateStr, toDateStr) {
  const a = String(fromDateStr || '').split('-').map(Number);
  const b = String(toDateStr || '').split('-').map(Number);
  if (a.length !== 3 || b.length !== 3) return 0;
  const t1 = Date.UTC(a[0], a[1] - 1, a[2]);
  const t2 = Date.UTC(b[0], b[1] - 1, b[2]);
  return Math.round((t2 - t1) / 86400000);
}

function diffHoursIst_(fromTs, toTs) {
  if (!fromTs || !toTs) return 0;
  const parseIst = (s) => {
    const clean = String(s).trim().replace(' ', 'T');
    const iso = clean.indexOf('+') === -1 ? clean + '+05:30' : clean;
    const d = new Date(iso);
    return isNaN(d.getTime()) ? null : d.getTime();
  };
  const t1 = parseIst(fromTs);
  const t2 = parseIst(toTs);
  if (!t1 || !t2 || t2 < t1) return 0;
  return Math.round(((t2 - t1) / 3600000) * 10) / 10;
}

function generateId_(prefix, dateStr) {
  const compact = String(dateStr || '').replace(/-/g, '');
  const rand = Math.floor(1000 + Math.random() * 9000);
  return prefix + '-' + compact + '-' + rand;
}

function toNum_(val, fallback) {
  if (val === '' || val === null || val === undefined) return fallback;
  const n = Number(val);
  return isNaN(n) ? fallback : n;
}

function escHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
