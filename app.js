/**
 * Clinic Machine Maintenance & Equipment Tracker (CMMS) — Modular Frontend
 * Zero-cost static web app powered by Google Apps Script + Sheets + Drive.
 */
(() => {
  'use strict';

  const SESSION_KEY_PASSCODE = 'cmms_admin_passcode';
  const SESSION_KEY_UNLOCKED = 'cmms_admin_unlocked';

  const state = {
    configured: typeof APPS_SCRIPT_URL === 'string' && APPS_SCRIPT_URL.trim().length > 0,
    clinicTitle: 'Clinic Equipment & Maintenance',
    settingsPublic: {
      Service_Reminder_Days: 7,
      AMC_Reminder_Days: 30,
      Overdue_Escalation_Days: 2,
      Shot_Alert_Percent: 90,
    },
    adminSettings: null,
    machines: [],
    serviceLogs: [],
    breakdowns: [],
    checklistTemplates: [],
    checklistLogs: [],
    costSummary: [],
    serverDateIst: '',
    serverTimeIst: '',
    activeTab: 'dashboard',
    directMachineId: null,
    checklistFreq: 'Daily',
    checklistResponses: {},
    srvPhotoBase64: '',
    brkPhotoBase64: '',
    adminUnlocked: false,
    adminPasscode: '',
    adminSubTab: 'machines',
    qrPrintSingleId: null,
    lastBrkWaContext: null,
  };

  // ==========================================================================
  // INITIALIZATION & DATA LOADING
  // ==========================================================================

  document.addEventListener('DOMContentLoaded', () => {
    bindEvents();
    const params = new URLSearchParams(window.location.search);
    const mParam = params.get('machine');
    if (mParam) {
      state.directMachineId = mParam.trim().toUpperCase();
    }

    const savedPass = sessionStorage.getItem(SESSION_KEY_PASSCODE);
    const savedFlag = sessionStorage.getItem(SESSION_KEY_UNLOCKED);
    if (savedPass && savedFlag === '1') {
      state.adminPasscode = savedPass;
    }

    loadBootstrapData();
  });

  function getTodayIstStr() {
    if (state.serverDateIst) return state.serverDateIst;
    return new Intl.DateTimeFormat('en-CA', {
      timeZone: 'Asia/Kolkata',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
    }).format(new Date());
  }

  async function loadBootstrapData() {
    const banner = document.getElementById('setupBanner');
    const loader = document.getElementById('globalLoading');

    if (!state.configured) {
      banner.classList.remove('hidden');
      loadLocalPreviewData();
      renderAll();
      return;
    }

    banner.classList.add('hidden');
    loader.classList.remove('hidden');
    try {
      const res = await fetch(APPS_SCRIPT_URL.trim(), { method: 'GET', redirect: 'follow' });
      const data = await res.json();
      if (!data.ok) throw new Error(data.error || 'Failed to load backend data.');

      applyBootstrapPayload(data);

      // Re-verify existing sessionStorage admin session if present
      if (state.adminPasscode && !state.adminUnlocked) {
        await verifyAdminSessionSilently();
      }
      renderAll();
    } catch (err) {
      showToast('Could not load data: ' + err.message, 'error');
    } finally {
      loader.classList.add('hidden');
    }
  }

  function applyBootstrapPayload(data) {
    state.clinicTitle = data.clinicTitle || 'Clinic Equipment & Maintenance';
    state.settingsPublic = data.settingsPublic || state.settingsPublic;
    state.machines = Array.isArray(data.machines) ? data.machines : [];
    state.serviceLogs = Array.isArray(data.serviceLogs) ? data.serviceLogs : [];
    state.breakdowns = Array.isArray(data.breakdowns) ? data.breakdowns : [];
    state.checklistTemplates = Array.isArray(data.checklistTemplates) ? data.checklistTemplates : [];
    state.checklistLogs = Array.isArray(data.checklistLogs) ? data.checklistLogs : [];
    state.costSummary = Array.isArray(data.costSummary) ? data.costSummary : [];
    state.serverDateIst = data.serverDateIst || getTodayIstStr();
    state.serverTimeIst = data.serverTimeIst || '';
  }

  function loadLocalPreviewData() {
    const today = getTodayIstStr();
    state.clinicTitle = 'Clinic Equipment & Maintenance';
    state.serverDateIst = today;
    state.serverTimeIst = today + ' 09:00:00';
    state.machines = [
      {
        Machine_ID: 'MCH001',
        Machine_Name: 'Q-Switched Nd:YAG Laser',
        Category: 'Clinical / Aesthetic',
        Location_Room: 'Laser Room 1',
        Brand_Model: 'MedLaser Q-Pro 1064/532',
        Serial_Number: 'SN-NDY-2025-01',
        Status: 'Operational',
        Service_Interval_Days: 90,
        Last_Service_Date: addDaysStr(today, -75),
        Next_Service_Due: addDaysStr(today, 15),
        AMC_Type: 'AMC',
        AMC_Expiry_Date: addDaysStr(today, 65),
        AMC_Annual_Cost: 45000,
        Vendor_Name: 'Demo Laser MedTech',
        Vendor_Phone: '919000000001',
        Track_Shots: 'YES',
        Current_Shots: 820000,
        Max_Shot_Limit: 1000000,
        Notes: 'Sample preview machine (connect Apps Script in config.js).',
      },
      {
        Machine_ID: 'MCH002',
        Machine_Name: 'Diode Laser Hair Reduction',
        Category: 'Clinical / Aesthetic',
        Location_Room: 'Laser Room 2',
        Brand_Model: 'Diode808 ProMax',
        Serial_Number: 'SN-DIO-2025-02',
        Status: 'Operational',
        Service_Interval_Days: 90,
        Last_Service_Date: addDaysStr(today, -86),
        Next_Service_Due: addDaysStr(today, 4),
        AMC_Type: 'CMC',
        AMC_Expiry_Date: addDaysStr(today, 22),
        AMC_Annual_Cost: 60000,
        Vendor_Name: 'Demo Aesthetic Care',
        Vendor_Phone: '919000000002',
        Track_Shots: 'YES',
        Current_Shots: 920000,
        Max_Shot_Limit: 1000000,
        Notes: 'Shot alert preview at 92%.',
      },
      {
        Machine_ID: 'MCH003',
        Machine_Name: 'Class-B Vacuum Autoclave',
        Category: 'Surgical / OT',
        Location_Room: 'Sterilization & OT Bay',
        Brand_Model: 'SteriMed B-23L',
        Serial_Number: 'SN-ACL-2025-03',
        Status: 'Operational',
        Service_Interval_Days: 30,
        Last_Service_Date: addDaysStr(today, -32),
        Next_Service_Due: addDaysStr(today, -2),
        AMC_Type: 'Warranty',
        AMC_Expiry_Date: addDaysStr(today, 110),
        AMC_Annual_Cost: 0,
        Vendor_Name: 'Demo SteriEquip',
        Vendor_Phone: '919000000003',
        Track_Shots: 'NO',
        Current_Shots: 0,
        Max_Shot_Limit: 0,
        Notes: 'Overdue service preview.',
      },
    ];
    state.checklistTemplates = [
      { Template_ID: 'CHK-T01', Frequency: 'Daily', Scope: 'Surgical / OT', Item_Order: 1, Checklist_Item: 'Autoclave water level & cycle pressure verified', Active: 'YES' },
      { Template_ID: 'CHK-T02', Frequency: 'Daily', Scope: 'Clinical / Aesthetic', Item_Order: 2, Checklist_Item: 'Laser chiller temp (18-22 C) & handpiece optics checked', Active: 'YES' },
      { Template_ID: 'CHK-T03', Frequency: 'Weekly', Scope: 'All Machines', Item_Order: 1, Checklist_Item: 'Flush laser distilled water & clean intake dust filters', Active: 'YES' },
    ];
  }

  async function postApi(payload) {
    if (!state.configured) {
      throw new Error('APPS_SCRIPT_URL is blank in config.js. Follow SETUP.md to connect backend.');
    }
    const res = await fetch(APPS_SCRIPT_URL.trim(), {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload),
      redirect: 'follow',
    });
    const data = await res.json();
    if (!data.ok) {
      if (data.authError) {
        lockAdminSession();
      }
      throw new Error(data.error || 'Request failed.');
    }
    return data;
  }

  async function verifyAdminSessionSilently() {
    try {
      const data = await postApi({ action: 'adminLogin', passcode: state.adminPasscode });
      state.adminUnlocked = true;
      state.adminSettings = data.adminSettings;
      if (data.costSummary) state.costSummary = data.costSummary;
    } catch (_) {
      lockAdminSession();
    }
  }

  function lockAdminSession() {
    state.adminUnlocked = false;
    state.adminPasscode = '';
    state.adminSettings = null;
    sessionStorage.removeItem(SESSION_KEY_PASSCODE);
    sessionStorage.removeItem(SESSION_KEY_UNLOCKED);
    renderAdminPanel();
    updateHeader();
  }

  // ==========================================================================
  // EVENT BINDING
  // ==========================================================================

  function bindEvents() {
    // Tab navigation (desktop + mobile)
    document.querySelectorAll('[data-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.directMachineId = null;
        clearMachineQueryParam();
        switchTab(btn.getAttribute('data-tab'));
      });
    });

    document.getElementById('refreshBtn').addEventListener('click', () => loadBootstrapData());

    // Help guide toggle
    const helpBtn = document.getElementById('helpToggleBtn');
    const helpPanel = document.getElementById('helpGuidePanel');
    helpBtn.addEventListener('click', () => {
      const willOpen = helpPanel.classList.contains('hidden');
      helpPanel.classList.toggle('hidden', !willOpen);
      helpBtn.setAttribute('aria-expanded', String(willOpen));
    });
    document.getElementById('closeHelpGuideBtn').addEventListener('click', () => {
      helpPanel.classList.add('hidden');
      helpBtn.setAttribute('aria-expanded', 'false');
    });

    // Update Shots modal
    document.getElementById('closeShotsModal').addEventListener('click', () => {
      document.getElementById('updateShotsModal').classList.add('hidden');
    });
    document.getElementById('cancelShotsModal').addEventListener('click', () => {
      document.getElementById('updateShotsModal').classList.add('hidden');
    });
    document.getElementById('updateShotsForm').addEventListener('submit', onSubmitUpdateShots);

    // Post-breakdown WhatsApp button
    document.getElementById('brkPostWaBtn').addEventListener('click', () => {
      if (!state.lastBrkWaContext) return;
      openVendorWhatsApp(state.lastBrkWaContext.machineId, state.lastBrkWaContext.detailText, state.lastBrkWaContext.ticketId);
    });

    // Dashboard filters
    document.getElementById('dashSearch').addEventListener('input', renderDashboard);
    document.getElementById('dashCategoryFilter').addEventListener('change', renderDashboard);
    document.getElementById('dashStatusFilter').addEventListener('change', renderDashboard);

    // Service form
    document.getElementById('srvMachineId').addEventListener('change', onServiceMachineChange);
    document.getElementById('srvDate').addEventListener('change', onServiceMachineChange);
    document.getElementById('srvHistoryFilter').addEventListener('change', renderServiceLogs);
    document.getElementById('srvPhotoInput').addEventListener('change', (e) => handlePhotoSelect(e, 'srv'));
    document.getElementById('srvPhotoClear').addEventListener('click', () => clearPhoto('srv'));
    document.getElementById('serviceForm').addEventListener('submit', onSubmitService);

    // Breakdown form & filters
    document.getElementById('brkFilterStatus').addEventListener('change', renderBreakdownsList);
    document.getElementById('brkPhotoInput').addEventListener('change', (e) => handlePhotoSelect(e, 'brk'));
    document.getElementById('brkPhotoClear').addEventListener('click', () => clearPhoto('brk'));
    document.getElementById('breakdownForm').addEventListener('submit', onSubmitBreakdown);

    // Resolve modal
    document.getElementById('closeResolveModal').addEventListener('click', () => {
      document.getElementById('resolveModal').classList.add('hidden');
    });
    document.getElementById('resolveBreakdownForm').addEventListener('submit', onSubmitResolveBreakdown);

    // Checklist
    document.querySelectorAll('.chk-freq-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.checklistFreq = btn.getAttribute('data-freq');
        state.checklistResponses = {};
        renderChecklistTab();
      });
    });
    document.getElementById('chkScopeMachine').addEventListener('change', () => {
      state.checklistResponses = {};
      renderChecklistItems();
    });
    document.getElementById('chkMarkAllPassBtn').addEventListener('click', markAllChecklistPass);
    document.getElementById('checklistForm').addEventListener('submit', onSubmitChecklist);

    // Admin login/logout & sub-tabs
    document.getElementById('adminLoginForm').addEventListener('submit', onAdminLogin);
    document.getElementById('adminLogoutBtn').addEventListener('click', () => {
      lockAdminSession();
      showToast('Admin panel locked.', 'info');
    });
    document.querySelectorAll('.admin-sub-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.adminSubTab = btn.getAttribute('data-admin-sub');
        renderAdminSubTabs();
      });
    });

    // Admin actions
    document.getElementById('addMachineBtn').addEventListener('click', () => openMachineModal(null));
    document.getElementById('closeMachineModal').addEventListener('click', () => document.getElementById('machineModal').classList.add('hidden'));
    document.getElementById('cancelMachineModal').addEventListener('click', () => document.getElementById('machineModal').classList.add('hidden'));
    document.getElementById('machineForm').addEventListener('submit', onSaveMachine);

    document.getElementById('addChecklistTmplBtn').addEventListener('click', () => openTmplModal(null));
    document.getElementById('closeTmplModal').addEventListener('click', () => document.getElementById('tmplModal').classList.add('hidden'));
    document.getElementById('tmplForm').addEventListener('submit', onSaveTmpl);

    document.getElementById('forceSyncCostBtn').addEventListener('click', onForceSyncCosts);
    document.getElementById('adminSettingsForm').addEventListener('submit', onSaveSettings);
    document.getElementById('runDailyCheckNowBtn').addEventListener('click', onRunDailyCheckNow);

    // CSV exports
    document.querySelectorAll('.csv-export-btn').forEach((btn) => {
      btn.addEventListener('click', () => exportCsvDataset(btn.getAttribute('data-export')));
    });

    // QR Print Modal
    document.getElementById('openQrPrintBtn').addEventListener('click', () => openQrPrintModal(null));
    document.getElementById('closeQrPrintModal').addEventListener('click', () => {
      document.getElementById('qrPrintModal').classList.add('hidden');
    });
    document.getElementById('qrPrintFilter').addEventListener('change', renderQrStickers);
    document.getElementById('doPrintQrBtn').addEventListener('click', () => window.print());
  }

  // ==========================================================================
  // NAVIGATION & HEADER RENDERING
  // ==========================================================================

  function switchTab(tabName) {
    state.activeTab = tabName;
    document.querySelectorAll('.tab-panel').forEach((p) => p.classList.add('hidden'));
    const qrView = document.getElementById('qrDirectView');

    if (state.directMachineId) {
      qrView.classList.remove('hidden');
    } else {
      qrView.classList.add('hidden');
      const target = document.getElementById('tab-' + tabName);
      if (target) target.classList.remove('hidden');
    }

    document.querySelectorAll('.nav-tab').forEach((b) => {
      const isActive = !state.directMachineId && b.getAttribute('data-tab') === tabName;
      b.classList.toggle('tab-btn-active', isActive);
    });
    document.querySelectorAll('.mobile-nav-btn').forEach((b) => {
      const isActive = !state.directMachineId && b.getAttribute('data-tab') === tabName;
      b.classList.toggle('mobile-nav-active', isActive);
      b.classList.toggle('text-slate-500', !isActive);
    });
  }

  function renderAll() {
    updateHeader();
    populateMachineDropdowns();
    renderDashboard();
    renderServiceLogs();
    renderBreakdownsList();
    renderChecklistTab();
    renderAdminPanel();

    if (state.directMachineId) {
      renderDirectMachineView(state.directMachineId);
    }
    switchTab(state.activeTab);
  }

  function updateHeader() {
    document.getElementById('docTitle').textContent = state.clinicTitle;
    document.getElementById('headerClinicTitle').textContent = state.clinicTitle;
    document.getElementById('headerSyncMeta').textContent = state.serverTimeIst
      ? 'IST Sync: ' + state.serverTimeIst
      : 'CMMS • Preview Mode';

    const openCount = state.breakdowns.filter((b) => b.Status !== 'Resolved').length;
    ['desktopBrkBadge', 'mobileBrkBadge'].forEach((id) => {
      const el = document.getElementById(id);
      if (openCount > 0) {
        el.textContent = openCount;
        el.classList.remove('hidden');
      } else {
        el.classList.add('hidden');
      }
    });

    const adminBadge = document.getElementById('adminHeaderBadge');
    adminBadge.classList.toggle('hidden', !state.adminUnlocked);
    adminBadge.classList.toggle('sm:inline-flex', state.adminUnlocked);
  }

  function populateMachineDropdowns() {
    const activeMachines = state.machines.filter((m) => m.Status !== 'Retired');
    const optionsHtml = activeMachines.length
      ? activeMachines.map((m) => `<option value="${esc(m.Machine_ID)}">${esc(m.Machine_ID)} — ${esc(m.Machine_Name)} (${esc(m.Location_Room)})</option>`).join('')
      : '<option value="">No active machines</option>';

    const srvSelect = document.getElementById('srvMachineId');
    const prevSrv = srvSelect.value;
    srvSelect.innerHTML = optionsHtml;
    if (prevSrv && activeMachines.some((m) => m.Machine_ID === prevSrv)) srvSelect.value = prevSrv;

    const brkSelect = document.getElementById('brkMachineId');
    const prevBrk = brkSelect.value;
    brkSelect.innerHTML = optionsHtml;
    if (prevBrk && activeMachines.some((m) => m.Machine_ID === prevBrk)) brkSelect.value = prevBrk;

    const histSelect = document.getElementById('srvHistoryFilter');
    const prevHist = histSelect.value || 'ALL';
    histSelect.innerHTML = '<option value="ALL">All Machines</option>' +
      state.machines.map((m) => `<option value="${esc(m.Machine_ID)}">${esc(m.Machine_ID)} — ${esc(m.Machine_Name)}</option>`).join('');
    histSelect.value = prevHist;

    const chkSelect = document.getElementById('chkScopeMachine');
    const prevChk = chkSelect.value || 'ALL-OT';
    chkSelect.innerHTML =
      '<option value="ALL-OT">Surgical / OT General Round</option>' +
      '<option value="ALL-CLINICAL">Clinical / Aesthetic General Round</option>' +
      '<option value="ALL">All Clinic Equipment</option>' +
      activeMachines.map((m) => `<option value="${esc(m.Machine_ID)}">${esc(m.Machine_ID)} — ${esc(m.Machine_Name)}</option>`).join('');
    chkSelect.value = prevChk;

    // Default service date to today IST
    const srvDateEl = document.getElementById('srvDate');
    if (!srvDateEl.value) srvDateEl.value = getTodayIstStr();
    onServiceMachineChange();
  }

  // ==========================================================================
  // MACHINE HEALTH & STATUS EVALUATION
  // ==========================================================================

  function evaluateMachineAlerts(m) {
    const today = getTodayIstStr();
    const srvWin = Number(state.settingsPublic.Service_Reminder_Days) || 7;
    const amcWin = Number(state.settingsPublic.AMC_Reminder_Days) || 30;
    const shotThresh = Number(state.settingsPublic.Shot_Alert_Percent) || 90;

    let serviceState = 'OK';
    let serviceDays = null;
    if (m.Next_Service_Due) {
      serviceDays = diffDaysStr(today, m.Next_Service_Due);
      if (serviceDays < 0) serviceState = 'OVERDUE';
      else if (serviceDays <= srvWin) serviceState = 'DUE_SOON';
    }

    let amcState = 'OK';
    let amcDays = null;
    if (m.AMC_Type && m.AMC_Type !== 'None' && m.AMC_Expiry_Date) {
      amcDays = diffDaysStr(today, m.AMC_Expiry_Date);
      if (amcDays < 0) amcState = 'EXPIRED';
      else if (amcDays <= amcWin) amcState = 'EXPIRING';
    }

    let shotPercent = 0;
    let shotAlert = false;
    if (m.Track_Shots === 'YES' && Number(m.Max_Shot_Limit) > 0) {
      shotPercent = Math.round((Number(m.Current_Shots) / Number(m.Max_Shot_Limit)) * 100);
      shotAlert = shotPercent >= shotThresh;
    }

    const isDown = m.Status === 'Breakdown / Down' || m.Status === 'Under Maintenance';
    const hasAlert = isDown || serviceState !== 'OK' || amcState !== 'OK' || shotAlert;

    return { serviceState, serviceDays, amcState, amcDays, shotPercent, shotAlert, isDown, hasAlert };
  }

  // ==========================================================================
  // TAB 1: DASHBOARD
  // ==========================================================================

  function renderDashboard() {
    const active = state.machines.filter((m) => m.Status !== 'Retired');
    const openBreakdowns = state.breakdowns.filter((b) => b.Status !== 'Resolved');

    let downCount = 0;
    let serviceAlertCount = 0;
    let amcOrShotCount = 0;
    let clinicalCount = 0;
    let otCount = 0;

    active.forEach((m) => {
      if (m.Category === 'Surgical / OT' || m.Category === 'Sterilization') otCount++;
      else clinicalCount++;
      const evalA = evaluateMachineAlerts(m);
      if (evalA.isDown) downCount++;
      if (evalA.serviceState !== 'OK') serviceAlertCount++;
      if (evalA.amcState !== 'OK' || evalA.shotAlert) amcOrShotCount++;
    });

    document.getElementById('dashboardKpis').innerHTML = `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
        <div class="text-xs font-semibold text-slate-500">Active Equipment</div>
        <div class="text-2xl font-extrabold text-slate-900 mt-1">${active.length}</div>
        <div class="text-[11px] text-slate-500 mt-1">${clinicalCount} Clinical • ${otCount} OT/Sterile</div>
      </div>
      <div class="bg-white rounded-2xl border ${downCount > 0 ? 'border-red-300 bg-red-50/40' : 'border-slate-200'} p-4 shadow-sm">
        <div class="text-xs font-semibold text-slate-500">Machine Down / Open Faults</div>
        <div class="text-2xl font-extrabold ${downCount > 0 || openBreakdowns.length > 0 ? 'text-red-600' : 'text-teal-700'} mt-1">${openBreakdowns.length}</div>
        <div class="text-[11px] text-slate-500 mt-1">${downCount} machine(s) impacted</div>
      </div>
      <div class="bg-white rounded-2xl border ${serviceAlertCount > 0 ? 'border-amber-300 bg-amber-50/40' : 'border-slate-200'} p-4 shadow-sm">
        <div class="text-xs font-semibold text-slate-500">Services Due / Overdue</div>
        <div class="text-2xl font-extrabold ${serviceAlertCount > 0 ? 'text-amber-700' : 'text-teal-700'} mt-1">${serviceAlertCount}</div>
        <div class="text-[11px] text-slate-500 mt-1">Within ${esc(String(state.settingsPublic.Service_Reminder_Days))}d window</div>
      </div>
      <div class="bg-white rounded-2xl border ${amcOrShotCount > 0 ? 'border-purple-300 bg-purple-50/40' : 'border-slate-200'} p-4 shadow-sm">
        <div class="text-xs font-semibold text-slate-500">AMC &amp; Shot Alerts</div>
        <div class="text-2xl font-extrabold ${amcOrShotCount > 0 ? 'text-purple-700' : 'text-teal-700'} mt-1">${amcOrShotCount}</div>
        <div class="text-[11px] text-slate-500 mt-1">AMC ≤${esc(String(state.settingsPublic.AMC_Reminder_Days))}d or ≥${esc(String(state.settingsPublic.Shot_Alert_Percent))}% shots</div>
      </div>
    `;

    // Active Breakdowns Strip
    const strip = document.getElementById('activeBreakdownsStrip');
    if (openBreakdowns.length > 0) {
      strip.classList.remove('hidden');
      strip.innerHTML = `
        <div class="bg-red-50 border border-red-200 rounded-2xl p-4 space-y-2.5">
          <div class="flex items-center justify-between">
            <h3 class="text-sm font-bold text-red-900">Active Breakdowns Requiring Attention (${openBreakdowns.length})</h3>
            <button type="button" onclick="window.__cmmsGoTab('breakdowns')" class="text-xs font-bold text-red-700 hover:underline">Manage All →</button>
          </div>
          <div class="grid grid-cols-1 md:grid-cols-2 gap-2.5">
            ${openBreakdowns.slice(0, 4).map((b) => {
              const waDetail = `Breakdown Ticket ${b.Ticket_ID} (${b.Severity}): ${b.Issue_Description}`;
              return `
                <div class="bg-white rounded-xl border border-red-200 p-3 flex items-start justify-between gap-3">
                  <div class="min-w-0">
                    <div class="text-xs font-bold text-slate-900 truncate">${esc(b.Machine_Name)} (${esc(b.Machine_ID)})</div>
                    <div class="text-[11px] text-red-700 font-semibold">${esc(b.Severity)} • ${esc(b.Status)}</div>
                    <div class="text-xs text-slate-600 line-clamp-1 mt-0.5">${esc(b.Issue_Description)}</div>
                  </div>
                  <div class="flex flex-col gap-1 shrink-0">
                    <button type="button" onclick="window.__cmmsOpenWhatsApp('${esc(b.Machine_ID)}', '${escJs(waDetail)}', '${esc(b.Ticket_ID)}')" class="px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-bold text-center">WhatsApp</button>
                    <button type="button" onclick="window.__cmmsOpenResolve('${esc(b.Ticket_ID)}')" class="px-2.5 py-1 rounded-lg bg-slate-800 text-white text-[11px] font-bold">Resolve</button>
                  </div>
                </div>
              `;
            }).join('')}
          </div>
        </div>
      `;
    } else {
      strip.classList.add('hidden');
      strip.innerHTML = '';
    }

    // Filtered Machine Cards
    const q = (document.getElementById('dashSearch').value || '').trim().toLowerCase();
    const cat = document.getElementById('dashCategoryFilter').value;
    const statusFilter = document.getElementById('dashStatusFilter').value;

    const filtered = state.machines.filter((m) => {
      if (cat !== 'ALL' && m.Category !== cat) return false;
      const evalA = evaluateMachineAlerts(m);
      if (statusFilter === 'ACTIVE' && m.Status === 'Retired') return false;
      else if (statusFilter === 'ALERTS' && (m.Status === 'Retired' || !evalA.hasAlert)) return false;
      else if (!['ACTIVE', 'ALERTS'].includes(statusFilter) && m.Status !== statusFilter) return false;

      if (q) {
        const hay = [m.Machine_ID, m.Machine_Name, m.Location_Room, m.Brand_Model, m.Serial_Number, m.Vendor_Name].join(' ').toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const grid = document.getElementById('machinesGrid');
    if (filtered.length === 0) {
      grid.innerHTML = `
        <div class="col-span-full bg-white rounded-2xl border border-slate-200 p-8 text-center text-sm text-slate-500">
          No machines match your current filter.
        </div>
      `;
      return;
    }

    grid.innerHTML = filtered.map((m) => renderMachineCardHtml(m)).join('');
  }

  function renderMachineCardHtml(m) {
    const evalA = evaluateMachineAlerts(m);
    const statusPill = getMachineStatusPill(m.Status);
    const srvPill = evalA.serviceState === 'OVERDUE'
      ? `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-red-100 text-red-700">Overdue ${Math.abs(evalA.serviceDays)}d</span>`
      : evalA.serviceState === 'DUE_SOON'
        ? `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-100 text-amber-800">Due in ${evalA.serviceDays}d</span>`
        : `<span class="text-xs text-slate-600">${esc(m.Next_Service_Due || 'Not set')}</span>`;

    const amcPill = evalA.amcState === 'EXPIRED'
      ? `<span class="text-[11px] font-bold text-red-600">Expired</span>`
      : evalA.amcState === 'EXPIRING'
        ? `<span class="text-[11px] font-bold text-amber-700">Exp in ${evalA.amcDays}d</span>`
        : `<span class="text-xs text-slate-600">${esc(m.AMC_Expiry_Date || '—')}</span>`;

    const shotBlock = m.Track_Shots === 'YES' && Number(m.Max_Shot_Limit) > 0
      ? `
        <div class="pt-1">
          <div class="flex justify-between text-[11px] font-semibold mb-1">
            <span class="${evalA.shotAlert ? 'text-purple-700' : 'text-slate-600'}">Shots Used</span>
            <span class="${evalA.shotAlert ? 'text-purple-700 font-bold' : 'text-slate-700'}">${Number(m.Current_Shots).toLocaleString('en-IN')} / ${Number(m.Max_Shot_Limit).toLocaleString('en-IN')} (${evalA.shotPercent}%)</span>
          </div>
          <div class="w-full h-2 rounded-full bg-slate-100 overflow-hidden">
            <div class="h-full rounded-full ${evalA.shotAlert ? 'bg-purple-600' : 'bg-teal-600'}" style="width:${Math.min(100, evalA.shotPercent)}%"></div>
          </div>
        </div>
      `
      : '';

    const trackShots = m.Track_Shots === 'YES';

    return `
      <div onclick="window.__cmmsOpenDirect('${esc(m.Machine_ID)}')" role="button" tabindex="0"
        onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();window.__cmmsOpenDirect('${esc(m.Machine_ID)}');}"
        class="cursor-pointer bg-white rounded-2xl border ${evalA.isDown ? 'border-red-300' : 'border-slate-200'} p-4 shadow-sm flex flex-col justify-between gap-3 hover:border-teal-500 hover:shadow-md transition">
        <div class="space-y-2.5">
          <div class="flex items-start justify-between gap-2">
            <div class="min-w-0">
              <div class="flex items-center gap-1.5 flex-wrap">
                <span class="text-[11px] font-extrabold px-2 py-0.5 rounded-md bg-slate-100 text-slate-700">${esc(m.Machine_ID)}</span>
                <span class="text-[11px] font-semibold px-2 py-0.5 rounded-md bg-teal-50 text-teal-800">${esc(m.Category)}</span>
              </div>
              <h3 class="text-base font-bold text-slate-900 mt-1 leading-snug">${esc(m.Machine_Name)}</h3>
              <p class="text-xs text-slate-500">${esc(m.Location_Room)} ${m.Brand_Model ? '• ' + esc(m.Brand_Model) : ''}</p>
            </div>
            ${statusPill}
          </div>

          <div class="grid grid-cols-2 gap-2 pt-2 border-t border-slate-100 text-xs">
            <div>
              <div class="text-[11px] text-slate-400 font-medium">Next Service</div>
              <div class="mt-0.5">${srvPill}</div>
            </div>
            <div>
              <div class="text-[11px] text-slate-400 font-medium">${esc(m.AMC_Type || 'AMC')} Expiry</div>
              <div class="mt-0.5">${amcPill}</div>
            </div>
          </div>
          ${shotBlock}
        </div>

        <div class="grid ${trackShots ? 'grid-cols-2 sm:grid-cols-5' : 'grid-cols-4'} gap-1.5 pt-2 border-t border-slate-100">
          <button type="button" onclick="event.stopPropagation(); window.__cmmsOpenDirect('${esc(m.Machine_ID)}')" class="py-1.5 px-2 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-[11px] font-bold">
            View Details
          </button>
          <button type="button" onclick="event.stopPropagation(); window.__cmmsQuickService('${esc(m.Machine_ID)}')" class="py-1.5 px-2 rounded-lg bg-teal-50 hover:bg-teal-100 text-teal-800 text-[11px] font-bold">
            + Service
          </button>
          ${trackShots ? `
            <button type="button" onclick="event.stopPropagation(); window.__cmmsOpenUpdateShots('${esc(m.Machine_ID)}')" class="py-1.5 px-2 rounded-lg bg-purple-50 hover:bg-purple-100 text-purple-800 text-[11px] font-bold">
              Update Shots
            </button>
          ` : ''}
          <button type="button" onclick="event.stopPropagation(); window.__cmmsQuickBreakdown('${esc(m.Machine_ID)}')" class="py-1.5 px-2 rounded-lg bg-red-50 hover:bg-red-100 text-red-700 text-[11px] font-bold">
            Fault
          </button>
          <button type="button" onclick="event.stopPropagation(); window.__cmmsOpenWhatsApp('${esc(m.Machine_ID)}')" class="py-1.5 px-2 rounded-lg bg-emerald-50 hover:bg-emerald-100 text-emerald-700 text-[11px] font-bold text-center">
            WhatsApp
          </button>
        </div>
      </div>
    `;
  }

  // ==========================================================================
  // QR DIRECT-LINK VIEW (?machine=MCH001)
  // ==========================================================================

  function renderDirectMachineView(machineId) {
    const container = document.getElementById('qrDirectView');
    const m = state.machines.find((item) => item.Machine_ID.toUpperCase() === machineId.toUpperCase());

    if (!m) {
      container.innerHTML = `
        <div class="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-3">
          <h2 class="text-lg font-bold text-slate-900">Machine Not Found (${esc(machineId)})</h2>
          <p class="text-sm text-slate-500">This QR code does not match any active equipment ID.</p>
          <button type="button" onclick="window.__cmmsExitDirect()" class="px-4 py-2.5 rounded-xl bg-teal-700 text-white text-sm font-semibold">
            Open Full Dashboard
          </button>
        </div>
      `;
      return;
    }

    const evalA = evaluateMachineAlerts(m);
    const recentServices = state.serviceLogs.filter((s) => s.Machine_ID === m.Machine_ID).slice(0, 5);
    const machineBreakdowns = state.breakdowns.filter((b) => b.Machine_ID === m.Machine_ID);
    const openBrk = machineBreakdowns.filter((b) => b.Status !== 'Resolved');
    const waText = openBrk.length > 0
      ? `Open Breakdown ${openBrk[0].Ticket_ID} (${openBrk[0].Severity}): ${openBrk[0].Issue_Description}`
      : 'Requesting routine service / technical support.';
    const trackShots = m.Track_Shots === 'YES';

    container.innerHTML = `
      <div class="flex flex-wrap items-center justify-between gap-2">
        <button type="button" onclick="window.__cmmsExitDirect()" class="inline-flex items-center gap-1.5 text-xs font-bold text-teal-700 hover:underline">
          ← Back to All Equipment
        </button>
        <div class="flex items-center gap-2">
          <button type="button" onclick="window.__cmmsPrintSingleQr('${esc(m.Machine_ID)}')" class="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-900 text-white text-xs font-bold">
            Print QR
          </button>
          <span class="text-xs font-semibold text-slate-500 hidden sm:inline">Machine Detail View</span>
        </div>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm space-y-4">
        <div class="flex flex-wrap items-start justify-between gap-3">
          <div>
            <div class="flex items-center gap-2">
              <span class="px-2.5 py-0.5 rounded-md bg-slate-800 text-white text-xs font-bold">${esc(m.Machine_ID)}</span>
              <span class="px-2.5 py-0.5 rounded-md bg-teal-50 text-teal-800 text-xs font-semibold">${esc(m.Category)}</span>
            </div>
            <h2 class="text-xl sm:text-2xl font-extrabold text-slate-900 mt-2">${esc(m.Machine_Name)}</h2>
            <p class="text-sm text-slate-600 mt-0.5">${esc(m.Location_Room)} ${m.Brand_Model ? '• ' + esc(m.Brand_Model) : ''} ${m.Serial_Number ? '• S/N: ' + esc(m.Serial_Number) : ''}</p>
          </div>
          ${getMachineStatusPill(m.Status)}
        </div>

        <div class="grid grid-cols-2 sm:grid-cols-4 gap-3 bg-slate-50 rounded-xl p-3.5 text-xs">
          <div>
            <div class="text-slate-400 font-medium">Last Service</div>
            <div class="font-bold text-slate-800 mt-0.5">${esc(m.Last_Service_Date || '—')}</div>
          </div>
          <div>
            <div class="text-slate-400 font-medium">Next Service Due</div>
            <div class="font-bold ${evalA.serviceState === 'OVERDUE' ? 'text-red-600' : evalA.serviceState === 'DUE_SOON' ? 'text-amber-700' : 'text-slate-800'} mt-0.5">
              ${esc(m.Next_Service_Due || '—')}
            </div>
          </div>
          <div>
            <div class="text-slate-400 font-medium">${esc(m.AMC_Type || 'AMC')} Expiry</div>
            <div class="font-bold ${evalA.amcState === 'EXPIRED' ? 'text-red-600' : 'text-slate-800'} mt-0.5">${esc(m.AMC_Expiry_Date || '—')}</div>
          </div>
          <div>
            <div class="text-slate-400 font-medium">Vendor</div>
            <div class="font-bold text-slate-800 mt-0.5">${esc(m.Vendor_Name || '—')}</div>
          </div>
        </div>

        ${trackShots ? `
          <div class="bg-purple-50 border border-purple-200 rounded-xl p-3.5 space-y-2">
            <div class="flex flex-wrap items-center justify-between gap-2 text-xs font-bold text-purple-900">
              <span>Shot Counter Usage</span>
              <div class="flex items-center gap-2">
                <span>${Number(m.Current_Shots).toLocaleString('en-IN')}${Number(m.Max_Shot_Limit) > 0 ? ' / ' + Number(m.Max_Shot_Limit).toLocaleString('en-IN') + ' (' + evalA.shotPercent + '%)' : ' shots'}</span>
                <button type="button" onclick="window.__cmmsOpenUpdateShots('${esc(m.Machine_ID)}')" class="px-2.5 py-1 rounded-lg bg-purple-700 hover:bg-purple-800 text-white text-[11px] font-bold">
                  Update Shots
                </button>
              </div>
            </div>
            ${Number(m.Max_Shot_Limit) > 0 ? `
              <div class="w-full h-2.5 rounded-full bg-purple-200 overflow-hidden">
                <div class="h-full bg-purple-700" style="width:${Math.min(100, evalA.shotPercent)}%"></div>
              </div>
            ` : ''}
          </div>
        ` : ''}

        <!-- 1-Tap Action Buttons -->
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-${trackShots ? '4' : '3'} gap-2.5 pt-1">
          <button type="button" onclick="window.__cmmsQuickService('${esc(m.Machine_ID)}')" class="py-3 px-4 rounded-xl bg-teal-700 hover:bg-teal-800 text-white text-sm font-bold shadow-sm">
            Log Service / PM
          </button>
          ${trackShots ? `
            <button type="button" onclick="window.__cmmsOpenUpdateShots('${esc(m.Machine_ID)}')" class="py-3 px-4 rounded-xl bg-purple-700 hover:bg-purple-800 text-white text-sm font-bold shadow-sm">
              Update Shots
            </button>
          ` : ''}
          <button type="button" onclick="window.__cmmsQuickBreakdown('${esc(m.Machine_ID)}')" class="py-3 px-4 rounded-xl bg-red-600 hover:bg-red-700 text-white text-sm font-bold shadow-sm">
            Report Breakdown
          </button>
          <button type="button" onclick="window.__cmmsOpenWhatsApp('${esc(m.Machine_ID)}', '${escJs(waText)}', '${openBrk.length > 0 ? esc(openBrk[0].Ticket_ID) : ''}')" class="py-3 px-4 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-bold text-center shadow-sm">
            1-Tap WhatsApp Vendor
          </button>
        </div>
      </div>

      ${openBrk.length > 0 ? `
        <div class="bg-red-50 border border-red-200 rounded-2xl p-4 space-y-2">
          <h3 class="text-sm font-bold text-red-900">Open Breakdowns (${openBrk.length})</h3>
          ${openBrk.map((b) => `
            <div class="bg-white rounded-xl border border-red-200 p-3 flex items-center justify-between gap-2">
              <div>
                <div class="text-xs font-bold text-slate-900">${esc(b.Ticket_ID)} • ${esc(b.Severity)}</div>
                <div class="text-xs text-slate-600 mt-0.5">${esc(b.Issue_Description)}</div>
              </div>
              <button type="button" onclick="window.__cmmsOpenResolve('${esc(b.Ticket_ID)}')" class="px-3 py-1.5 rounded-lg bg-slate-800 text-white text-xs font-bold shrink-0">Resolve</button>
            </div>
          `).join('')}
        </div>
      ` : ''}

      <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm space-y-3">
        <h3 class="text-sm font-bold text-slate-900">Recent Service History</h3>
        ${recentServices.length === 0
          ? '<p class="text-xs text-slate-500">No service logs recorded for this machine yet.</p>'
          : recentServices.map((s) => `
              <div class="p-3 rounded-xl border border-slate-100 bg-slate-50 flex items-center justify-between gap-3 text-xs">
                <div>
                  <div class="font-bold text-slate-900">${esc(s.Service_Date)} • ${esc(s.Service_Type)}</div>
                  <div class="text-slate-600 mt-0.5">${esc(s.Technician_Vendor || '-')} • Verified by ${esc(s.Performed_By_Staff || '-')}</div>
                  ${s.Notes ? `<div class="text-slate-500 mt-0.5">${esc(s.Notes)}</div>` : ''}
                </div>
                <div class="text-right shrink-0">
                  <div class="font-bold text-slate-900">₹${Number(s.Cost_INR || 0).toLocaleString('en-IN')}</div>
                  ${s.Photo_URL ? `<a href="${esc(s.Photo_URL)}" target="_blank" rel="noopener noreferrer" class="text-teal-700 font-semibold hover:underline">View Bill</a>` : ''}
                </div>
              </div>
            `).join('')}
      </div>
    `;
  }

  // ==========================================================================
  // TAB 2: LOG SERVICE
  // ==========================================================================

  function onServiceMachineChange() {
    const id = document.getElementById('srvMachineId').value;
    const m = state.machines.find((item) => item.Machine_ID === id);
    if (!m) return;

    const srvDate = document.getElementById('srvDate').value || getTodayIstStr();
    const interval = Number(m.Service_Interval_Days) || 90;
    document.getElementById('srvNextDue').value = addDaysStr(srvDate, interval);

    const vendorInput = document.getElementById('srvVendor');
    if (!vendorInput.value && m.Vendor_Name) vendorInput.value = m.Vendor_Name;

    const shotGroup = document.getElementById('srvShotGroup');
    if (m.Track_Shots === 'YES') {
      shotGroup.classList.remove('hidden');
      document.getElementById('srvShotReading').value = m.Current_Shots || 0;
      document.getElementById('srvShotLimitHint').textContent = m.Max_Shot_Limit
        ? 'Limit: ' + Number(m.Max_Shot_Limit).toLocaleString('en-IN')
        : '';
    } else {
      shotGroup.classList.add('hidden');
      document.getElementById('srvShotReading').value = '';
      document.getElementById('srvResetShots').checked = false;
    }
  }

  async function onSubmitService(e) {
    e.preventDefault();
    const btn = document.getElementById('srvSubmitBtn');
    const machineId = document.getElementById('srvMachineId').value;
    if (!machineId) return showToast('Select a machine first.', 'error');

    btn.disabled = true;
    btn.textContent = 'Saving Service Log...';
    try {
      const data = await postApi({
        action: 'logService',
        machineId: machineId,
        serviceDate: document.getElementById('srvDate').value,
        serviceType: document.getElementById('srvType').value,
        technicianVendor: document.getElementById('srvVendor').value.trim(),
        performedByStaff: document.getElementById('srvStaff').value.trim(),
        shotCountReading: document.getElementById('srvShotReading').value,
        resetShots: document.getElementById('srvResetShots').checked ? 'YES' : 'NO',
        costInr: document.getElementById('srvCost').value || 0,
        nextServiceDue: document.getElementById('srvNextDue').value,
        notes: document.getElementById('srvNotes').value.trim(),
        photoBase64: state.srvPhotoBase64,
      });

      state.machines = data.machines || state.machines;
      state.serviceLogs = data.serviceLogs || state.serviceLogs;
      state.costSummary = data.costSummary || state.costSummary;

      document.getElementById('srvNotes').value = '';
      document.getElementById('srvCost').value = '0';
      document.getElementById('srvResetShots').checked = false;
      clearPhoto('srv');

      showToast('Service logged & Cost Summary synced!', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Save Service Log';
    }
  }

  function renderServiceLogs() {
    const filterId = document.getElementById('srvHistoryFilter').value || 'ALL';
    const logs = state.serviceLogs.filter((s) => filterId === 'ALL' || s.Machine_ID === filterId);
    const list = document.getElementById('serviceLogsList');

    if (logs.length === 0) {
      list.innerHTML = '<p class="text-sm text-slate-500 py-6 text-center">No service logs found.</p>';
      return;
    }

    list.innerHTML = logs.map((s) => `
      <div class="p-3.5 rounded-xl border border-slate-200 bg-slate-50/60 space-y-1.5">
        <div class="flex items-start justify-between gap-2">
          <div>
            <div class="text-xs font-bold text-teal-800">${esc(s.Machine_Name)} (${esc(s.Machine_ID)})</div>
            <div class="text-xs font-semibold text-slate-800">${esc(s.Service_Type)} • ${esc(s.Service_Date)}</div>
          </div>
          <div class="text-right">
            <span class="text-xs font-extrabold text-slate-900">₹${Number(s.Cost_INR || 0).toLocaleString('en-IN')}</span>
            <div class="text-[11px] text-slate-400">${esc(s.Log_ID)}</div>
          </div>
        </div>
        <div class="text-xs text-slate-600 flex flex-wrap gap-x-3 gap-y-1">
          <span>Vendor: <strong>${esc(s.Technician_Vendor || '-')}</strong></span>
          <span>Staff: <strong>${esc(s.Performed_By_Staff || '-')}</strong></span>
          <span>Next Due: <strong>${esc(s.Next_Service_Due || '-')}</strong></span>
          ${s.Shot_Count_Reading !== '' ? `<span>Shots: <strong>${Number(s.Shot_Count_Reading).toLocaleString('en-IN')}</strong>${s.Reset_Shots === 'YES' ? ' (Reset)' : ''}</span>` : ''}
        </div>
        ${s.Notes ? `<p class="text-xs text-slate-600">${esc(s.Notes)}</p>` : ''}
        ${s.Photo_URL ? `<a href="${esc(s.Photo_URL)}" target="_blank" rel="noopener noreferrer" class="inline-block text-xs font-bold text-teal-700 hover:underline">View Service Bill / Report Photo →</a>` : ''}
      </div>
    `).join('');
  }

  // ==========================================================================
  // TAB 3: BREAKDOWNS + 1-TAP WHATSAPP
  // ==========================================================================

  async function onSubmitBreakdown(e) {
    e.preventDefault();
    const btn = document.getElementById('brkSubmitBtn');
    const machineId = document.getElementById('brkMachineId').value;
    const severity = document.getElementById('brkSeverity').value;
    const issueDescription = document.getElementById('brkIssue').value.trim();
    if (!machineId) return showToast('Select a machine first.', 'error');

    btn.disabled = true;
    btn.textContent = 'Submitting Breakdown...';
    try {
      const data = await postApi({
        action: 'reportBreakdown',
        machineId: machineId,
        severity: severity,
        reportedBy: document.getElementById('brkReportedBy').value.trim(),
        issueDescription: issueDescription,
        photoBase64: state.brkPhotoBase64,
      });

      state.machines = data.machines || state.machines;
      state.breakdowns = data.breakdowns || state.breakdowns;
      state.costSummary = data.costSummary || state.costSummary;

      const waCta = document.getElementById('brkPostSubmitWa');
      state.lastBrkWaContext = {
        machineId: machineId,
        ticketId: data.ticketId,
        detailText: `Breakdown Ticket ${data.ticketId} (${severity}): ${issueDescription}`,
      };
      waCta.classList.remove('hidden');

      document.getElementById('brkIssue').value = '';
      clearPhoto('brk');

      showToast(
        data.emailSent
          ? 'Breakdown logged & dual alert email sent!'
          : 'Breakdown logged & Cost Summary synced!',
        'success'
      );
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Submit Breakdown Ticket';
    }
  }

  function renderBreakdownsList() {
    const filter = document.getElementById('brkFilterStatus').value || 'OPEN';
    const items = state.breakdowns.filter((b) => {
      if (filter === 'OPEN') return b.Status !== 'Resolved';
      if (filter === 'Resolved') return b.Status === 'Resolved';
      return true;
    });

    const list = document.getElementById('breakdownsList');
    if (items.length === 0) {
      list.innerHTML = '<p class="text-sm text-slate-500 py-6 text-center">No breakdown tickets in this view.</p>';
      return;
    }

    list.innerHTML = items.map((b) => {
      const isResolved = b.Status === 'Resolved';
      const machine = state.machines.find((m) => m.Machine_ID === b.Machine_ID);
      const waUrl = machine ? buildWhatsAppUrl(machine, `Breakdown Ticket ${b.Ticket_ID} (${b.Severity}): ${b.Issue_Description}`) : '';
      const statusBadge = isResolved
        ? 'bg-teal-100 text-teal-800'
        : b.Severity.startsWith('Critical')
          ? 'bg-red-100 text-red-700'
          : 'bg-amber-100 text-amber-800';

      return `
        <div class="p-4 rounded-xl border ${isResolved ? 'border-slate-200 bg-slate-50/50' : 'border-red-200 bg-red-50/20'} space-y-2.5">
          <div class="flex flex-wrap items-start justify-between gap-2">
            <div>
              <div class="flex items-center gap-2 flex-wrap">
                <span class="text-xs font-extrabold text-slate-900">${esc(b.Ticket_ID)}</span>
                <span class="px-2 py-0.5 rounded-full text-[11px] font-bold ${statusBadge}">${esc(b.Status)}</span>
                <span class="text-[11px] text-slate-500">${esc(b.Reported_At_IST)} IST</span>
              </div>
              <div class="text-sm font-bold text-slate-900 mt-1">${esc(b.Machine_Name)} (${esc(b.Machine_ID)}) • ${esc(b.Location_Room)}</div>
              <div class="text-xs font-semibold text-red-700">${esc(b.Severity)} • Reported by ${esc(b.Reported_By || '-')}</div>
            </div>
          </div>

          <p class="text-xs text-slate-700 bg-white rounded-lg border border-slate-200 p-2.5">${esc(b.Issue_Description)}</p>

          ${b.Photo_URL ? `<a href="${esc(b.Photo_URL)}" target="_blank" rel="noopener noreferrer" class="inline-block text-xs font-bold text-teal-700 hover:underline">View Fault Photo →</a>` : ''}

          ${isResolved ? `
            <div class="text-xs text-slate-600 bg-teal-50/70 rounded-lg p-2.5 border border-teal-200">
              <strong>Resolved ${esc(b.Resolved_Date)}</strong> • Downtime: <strong>${esc(String(b.Downtime_Hours))} hrs</strong> • Repair Cost: <strong>₹${Number(b.Repair_Cost_INR || 0).toLocaleString('en-IN')}</strong>
              ${b.Resolution_Notes ? `<div class="mt-1">${esc(b.Resolution_Notes)}</div>` : ''}
            </div>
          ` : `
            <div class="flex flex-wrap items-center gap-2 pt-1">
              <button type="button" onclick="window.__cmmsOpenWhatsApp('${esc(b.Machine_ID)}', '${escJs(`Breakdown Ticket ${b.Ticket_ID} (${b.Severity}): ${b.Issue_Description}`)}', '${esc(b.Ticket_ID)}')"
                class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold">
                1-Tap WhatsApp Vendor
              </button>
              <select onchange="window.__cmmsChangeBrkStatus('${esc(b.Ticket_ID)}', this.value)" class="px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs bg-white font-semibold">
                <option value="Open" ${b.Status === 'Open' ? 'selected' : ''}>Open</option>
                <option value="Vendor Contacted" ${b.Status === 'Vendor Contacted' ? 'selected' : ''}>Vendor Contacted</option>
                <option value="In Progress" ${b.Status === 'In Progress' ? 'selected' : ''}>In Progress</option>
              </select>
              <button type="button" onclick="window.__cmmsOpenResolve('${esc(b.Ticket_ID)}')" class="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-900 text-white text-xs font-bold ml-auto">
                Resolve Ticket
              </button>
            </div>
          `}
        </div>
      `;
    }).join('');
  }

  function openResolveModal(ticketId) {
    const b = state.breakdowns.find((item) => item.Ticket_ID === ticketId);
    if (!b) return;
    document.getElementById('resolveTicketId').value = ticketId;
    document.getElementById('resolveTicketLabel').textContent = `${b.Ticket_ID} — ${b.Machine_Name} (${b.Machine_ID})`;
    document.getElementById('resolveDate').value = getTodayIstStr();
    document.getElementById('resolveCost').value = '0';
    document.getElementById('resolveNotes').value = '';
    document.getElementById('resolveModal').classList.remove('hidden');
  }

  async function onSubmitResolveBreakdown(e) {
    e.preventDefault();
    const btn = document.getElementById('resolveSubmitBtn');
    btn.disabled = true;
    btn.textContent = 'Resolving...';
    try {
      const data = await postApi({
        action: 'updateBreakdown',
        ticketId: document.getElementById('resolveTicketId').value,
        status: 'Resolved',
        resolvedDate: document.getElementById('resolveDate').value,
        repairCostInr: document.getElementById('resolveCost').value || 0,
        resolutionNotes: document.getElementById('resolveNotes').value.trim(),
      });
      state.machines = data.machines || state.machines;
      state.breakdowns = data.breakdowns || state.breakdowns;
      state.costSummary = data.costSummary || state.costSummary;
      document.getElementById('resolveModal').classList.add('hidden');
      showToast('Breakdown resolved & machine restored to Operational!', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Mark Resolved & Restore Machine';
    }
  }

  // ==========================================================================
  // TAB 4: DAILY / WEEKLY OT & EQUIPMENT CHECKLIST
  // ==========================================================================

  function renderChecklistTab() {
    document.querySelectorAll('.chk-freq-btn').forEach((btn) => {
      const active = btn.getAttribute('data-freq') === state.checklistFreq;
      btn.className = active
        ? 'chk-freq-btn px-3.5 py-1.5 rounded-lg text-xs font-bold bg-white text-teal-700 shadow-sm'
        : 'chk-freq-btn px-3.5 py-1.5 rounded-lg text-xs font-bold text-slate-600';
    });
    renderChecklistItems();
    renderChecklistLogs();
  }

  function getActiveChecklistItems() {
    const scopeVal = document.getElementById('chkScopeMachine').value || 'ALL';
    let targetScope = 'ALL';
    if (scopeVal === 'ALL-OT') targetScope = 'Surgical / OT';
    else if (scopeVal === 'ALL-CLINICAL') targetScope = 'Clinical / Aesthetic';
    else if (scopeVal !== 'ALL') {
      const m = state.machines.find((item) => item.Machine_ID === scopeVal);
      if (m) targetScope = m.Category;
    }

    return state.checklistTemplates.filter((t) => {
      if (t.Active !== 'YES') return false;
      if (t.Frequency !== state.checklistFreq) return false;
      if (targetScope === 'ALL' || t.Scope === 'All Machines') return true;
      return t.Scope === targetScope;
    });
  }

  function renderChecklistItems() {
    const items = getActiveChecklistItems();
    const container = document.getElementById('checklistItemsContainer');
    document.getElementById('chkCountInfo').textContent = `${state.checklistFreq} Inspection • ${items.length} item(s)`;

    if (items.length === 0) {
      container.innerHTML = '<p class="text-xs text-slate-500 py-4 text-center">No active checklist items for this selection.</p>';
      return;
    }

    container.innerHTML = items.map((t) => {
      const resp = state.checklistResponses[t.Template_ID] || { status: '', note: '' };
      return `
        <div class="p-3 rounded-xl border ${resp.status === 'FAIL' ? 'border-red-300 bg-red-50/40' : resp.status === 'PASS' ? 'border-teal-200 bg-teal-50/30' : 'border-slate-200 bg-white'} space-y-2">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <span class="text-[10px] font-bold uppercase tracking-wide text-slate-400">${esc(t.Scope)}</span>
              <div class="text-xs sm:text-sm font-medium text-slate-800">${esc(t.Checklist_Item)}</div>
            </div>
            <div class="flex items-center gap-1.5 shrink-0">
              <button type="button" onclick="window.__cmmsSetChk('${esc(t.Template_ID)}','PASS')"
                class="px-3 py-1.5 rounded-lg text-xs font-bold border ${resp.status === 'PASS' ? 'bg-teal-700 text-white border-teal-700' : 'bg-white text-slate-600 border-slate-300'}">PASS</button>
              <button type="button" onclick="window.__cmmsSetChk('${esc(t.Template_ID)}','FAIL')"
                class="px-3 py-1.5 rounded-lg text-xs font-bold border ${resp.status === 'FAIL' ? 'bg-red-600 text-white border-red-600' : 'bg-white text-slate-600 border-slate-300'}">FAIL</button>
              <button type="button" onclick="window.__cmmsSetChk('${esc(t.Template_ID)}','N/A')"
                class="px-2.5 py-1.5 rounded-lg text-xs font-bold border ${resp.status === 'N/A' ? 'bg-slate-700 text-white border-slate-700' : 'bg-white text-slate-500 border-slate-300'}">N/A</button>
            </div>
          </div>
          ${resp.status === 'FAIL' ? `
            <input type="text" placeholder="Specify issue or action taken..." value="${esc(resp.note || '')}"
              oninput="window.__cmmsSetChkNote('${esc(t.Template_ID)}', this.value)"
              class="w-full px-3 py-1.5 rounded-lg border border-red-300 text-xs bg-white" />
          ` : ''}
        </div>
      `;
    }).join('');
  }

  function markAllChecklistPass() {
    getActiveChecklistItems().forEach((t) => {
      state.checklistResponses[t.Template_ID] = { status: 'PASS', note: '' };
    });
    renderChecklistItems();
  }

  async function onSubmitChecklist(e) {
    e.preventDefault();
    const items = getActiveChecklistItems();
    if (items.length === 0) return showToast('No checklist items to submit.', 'error');

    const payloadItems = [];
    for (const t of items) {
      const resp = state.checklistResponses[t.Template_ID];
      if (!resp || !resp.status) {
        return showToast('Please mark PASS, FAIL, or N/A for all checklist items.', 'error');
      }
      payloadItems.push({
        templateId: t.Template_ID,
        label: t.Checklist_Item,
        status: resp.status,
        note: resp.note || '',
      });
    }

    const selectEl = document.getElementById('chkScopeMachine');
    const machineId = selectEl.value;
    const machineName = selectEl.options[selectEl.selectedIndex]?.text || machineId;
    const btn = document.getElementById('chkSubmitBtn');

    btn.disabled = true;
    btn.textContent = 'Submitting Checklist...';
    try {
      const data = await postApi({
        action: 'submitChecklist',
        frequency: state.checklistFreq,
        machineId: machineId,
        machineName: machineName,
        performedBy: document.getElementById('chkPerformedBy').value.trim(),
        items: payloadItems,
        notes: document.getElementById('chkNotes').value.trim(),
      });
      state.machines = data.machines || state.machines;
      state.checklistLogs = data.checklistLogs || state.checklistLogs;
      state.checklistResponses = {};
      document.getElementById('chkNotes').value = '';
      showToast('Checklist submitted successfully!', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Submit Checklist';
    }
  }

  function renderChecklistLogs() {
    const list = document.getElementById('checklistLogsList');
    if (state.checklistLogs.length === 0) {
      list.innerHTML = '<p class="text-xs text-slate-500 py-6 text-center">No checklists logged yet.</p>';
      return;
    }

    list.innerHTML = state.checklistLogs.slice(0, 30).map((c) => {
      const isOk = c.Overall_Status === 'PASS';
      return `
        <div class="p-3 rounded-xl border border-slate-200 bg-slate-50/70 space-y-1">
          <div class="flex items-center justify-between gap-2">
            <span class="text-xs font-bold text-slate-900">${esc(c.Check_Date)} • ${esc(c.Frequency)}</span>
            <span class="px-2 py-0.5 rounded-full text-[11px] font-bold ${isOk ? 'bg-teal-100 text-teal-800' : 'bg-amber-100 text-amber-800'}">
              ${esc(c.Overall_Status)} (${c.Passed_Items}/${c.Total_Items})
            </span>
          </div>
          <div class="text-xs text-slate-600">${esc(c.Machine_Name)}</div>
          <div class="text-[11px] text-slate-500">By ${esc(c.Performed_By)} • ${esc(c.Timestamp_IST)}</div>
          ${c.Notes ? `<div class="text-xs text-slate-600 italic">${esc(c.Notes)}</div>` : ''}
        </div>
      `;
    }).join('');
  }

  // ==========================================================================
  // TAB 5: PASSCODE-LOCKED ADMIN PANEL
  // ==========================================================================

  async function onAdminLogin(e) {
    e.preventDefault();
    const pass = document.getElementById('adminPasscodeInput').value.trim();
    if (!pass) return;
    const btn = document.getElementById('adminLoginBtn');
    btn.disabled = true;
    btn.textContent = 'Verifying...';
    try {
      const data = await postApi({ action: 'adminLogin', passcode: pass });
      state.adminUnlocked = true;
      state.adminPasscode = pass;
      state.adminSettings = data.adminSettings;
      if (data.costSummary) state.costSummary = data.costSummary;
      sessionStorage.setItem(SESSION_KEY_PASSCODE, pass);
      sessionStorage.setItem(SESSION_KEY_UNLOCKED, '1');
      document.getElementById('adminPasscodeInput').value = '';
      showToast('Admin panel unlocked.', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Unlock Admin Panel';
    }
  }

  function renderAdminPanel() {
    const lockScreen = document.getElementById('adminLockScreen');
    const unlocked = document.getElementById('adminUnlockedContent');

    if (!state.adminUnlocked) {
      lockScreen.classList.remove('hidden');
      unlocked.classList.add('hidden');
      return;
    }

    lockScreen.classList.add('hidden');
    unlocked.classList.remove('hidden');
    renderAdminSubTabs();
    renderAdminMachinesTable();
    renderCostSummary();
    renderAdminChecklistTemplates();
    populateAdminSettingsForm();
  }

  function renderAdminSubTabs() {
    document.querySelectorAll('.admin-sub-btn').forEach((btn) => {
      const active = btn.getAttribute('data-admin-sub') === state.adminSubTab;
      btn.className = active
        ? 'admin-sub-btn px-3.5 py-2 rounded-xl text-xs font-bold bg-teal-700 text-white'
        : 'admin-sub-btn px-3.5 py-2 rounded-xl text-xs font-bold bg-slate-100 text-slate-700';
    });
    document.querySelectorAll('.admin-sub-panel').forEach((p) => p.classList.add('hidden'));
    const activePanel = document.getElementById('admin-sub-' + state.adminSubTab);
    if (activePanel) activePanel.classList.remove('hidden');
  }

  function renderAdminMachinesTable() {
    const wrap = document.getElementById('adminMachinesTable');
    if (state.machines.length === 0) {
      wrap.innerHTML = '<p class="text-xs text-slate-500 py-4">No machines registered yet.</p>';
      return;
    }
    wrap.innerHTML = `
      <table class="min-w-full text-xs text-left border-collapse">
        <thead>
          <tr class="border-b border-slate-200 text-slate-500 uppercase">
            <th class="py-2 pr-3">ID</th>
            <th class="py-2 pr-3">Equipment</th>
            <th class="py-2 pr-3">Category / Room</th>
            <th class="py-2 pr-3">Next Service</th>
            <th class="py-2 pr-3">AMC</th>
            <th class="py-2 pr-3">Status</th>
            <th class="py-2 text-right">Actions</th>
          </tr>
        </thead>
        <tbody class="divide-y divide-slate-100">
          ${state.machines.map((m) => `
            <tr class="hover:bg-slate-50">
              <td class="py-2.5 pr-3 font-bold text-slate-900">${esc(m.Machine_ID)}</td>
              <td class="py-2.5 pr-3">
                <div class="font-bold text-slate-800">${esc(m.Machine_Name)}</div>
                <div class="text-[11px] text-slate-500">${esc(m.Brand_Model || '')} ${m.Serial_Number ? '• ' + esc(m.Serial_Number) : ''}</div>
              </td>
              <td class="py-2.5 pr-3">
                <div>${esc(m.Category)}</div>
                <div class="text-[11px] text-slate-500">${esc(m.Location_Room)}</div>
              </td>
              <td class="py-2.5 pr-3">${esc(m.Next_Service_Due || '—')}</td>
              <td class="py-2.5 pr-3">${esc(m.AMC_Type)} ${m.AMC_Expiry_Date ? '(' + esc(m.AMC_Expiry_Date) + ')' : ''}</td>
              <td class="py-2.5 pr-3">${getMachineStatusPill(m.Status)}</td>
              <td class="py-2.5 text-right whitespace-nowrap space-x-2">
                <button type="button" onclick="window.__cmmsEditMachine('${esc(m.Machine_ID)}')" class="text-teal-700 font-bold hover:underline">Edit</button>
                <button type="button" onclick="window.__cmmsDeleteMachine('${esc(m.Machine_ID)}')" class="text-red-600 font-bold hover:underline">Delete</button>
              </td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;
  }

  function openMachineModal(machineId) {
    const m = machineId ? state.machines.find((x) => x.Machine_ID === machineId) : null;
    document.getElementById('machineModalTitle').textContent = m ? 'Edit Machine: ' + m.Machine_ID : 'Add New Machine';
    document.getElementById('mMode').value = m ? 'edit' : 'create';
    document.getElementById('mId').disabled = Boolean(m);

    if (m) {
      document.getElementById('mId').value = m.Machine_ID;
      document.getElementById('mName').value = m.Machine_Name;
      document.getElementById('mCategory').value = m.Category;
      document.getElementById('mRoom').value = m.Location_Room;
      document.getElementById('mModel').value = m.Brand_Model || '';
      document.getElementById('mSerial').value = m.Serial_Number || '';
      document.getElementById('mPurchaseDate').value = m.Purchase_Date || '';
      document.getElementById('mPurchaseCost').value = m.Purchase_Cost || 0;
      document.getElementById('mStatus').value = m.Status || 'Operational';
      document.getElementById('mInterval').value = m.Service_Interval_Days || 90;
      document.getElementById('mLastService').value = m.Last_Service_Date || '';
      document.getElementById('mNextService').value = m.Next_Service_Due || '';
      document.getElementById('mAmcType').value = m.AMC_Type || 'None';
      document.getElementById('mAmcCost').value = m.AMC_Annual_Cost || 0;
      document.getElementById('mAmcStart').value = m.AMC_Start_Date || '';
      document.getElementById('mAmcExpiry').value = m.AMC_Expiry_Date || '';
      document.getElementById('mVendorName').value = m.Vendor_Name || '';
      document.getElementById('mVendorPhone').value = m.Vendor_Phone || '';
      document.getElementById('mVendorEmail').value = m.Vendor_Email || '';
      document.getElementById('mTrackShots').value = m.Track_Shots || 'NO';
      document.getElementById('mCurrentShots').value = m.Current_Shots || 0;
      document.getElementById('mMaxShots').value = m.Max_Shot_Limit || 0;
      document.getElementById('mNotes').value = m.Notes || '';
    } else {
      document.getElementById('machineForm').reset();
      document.getElementById('mId').value = suggestNextMachineId();
      document.getElementById('mStatus').value = 'Operational';
      document.getElementById('mInterval').value = 90;
      document.getElementById('mNextService').value = addDaysStr(getTodayIstStr(), 90);
    }
    document.getElementById('machineModal').classList.remove('hidden');
  }

  function suggestNextMachineId() {
    let maxNum = 0;
    state.machines.forEach((m) => {
      const match = String(m.Machine_ID).match(/^MCH(\d+)$/i);
      if (match) maxNum = Math.max(maxNum, Number(match[1]));
    });
    return 'MCH' + String(maxNum + 1).padStart(3, '0');
  }

  async function onSaveMachine(e) {
    e.preventDefault();
    const btn = document.getElementById('saveMachineBtn');
    btn.disabled = true;
    btn.textContent = 'Saving...';
    try {
      const machine = {
        Machine_ID: document.getElementById('mId').value.trim().toUpperCase(),
        Machine_Name: document.getElementById('mName').value.trim(),
        Category: document.getElementById('mCategory').value,
        Location_Room: document.getElementById('mRoom').value.trim(),
        Brand_Model: document.getElementById('mModel').value.trim(),
        Serial_Number: document.getElementById('mSerial').value.trim(),
        Purchase_Date: document.getElementById('mPurchaseDate').value,
        Purchase_Cost: document.getElementById('mPurchaseCost').value || 0,
        Status: document.getElementById('mStatus').value,
        Service_Interval_Days: document.getElementById('mInterval').value || 90,
        Last_Service_Date: document.getElementById('mLastService').value,
        Next_Service_Due: document.getElementById('mNextService').value,
        AMC_Type: document.getElementById('mAmcType').value,
        AMC_Annual_Cost: document.getElementById('mAmcCost').value || 0,
        AMC_Start_Date: document.getElementById('mAmcStart').value,
        AMC_Expiry_Date: document.getElementById('mAmcExpiry').value,
        Vendor_Name: document.getElementById('mVendorName').value.trim(),
        Vendor_Phone: document.getElementById('mVendorPhone').value.trim(),
        Vendor_Email: document.getElementById('mVendorEmail').value.trim(),
        Track_Shots: document.getElementById('mTrackShots').value,
        Current_Shots: document.getElementById('mCurrentShots').value || 0,
        Max_Shot_Limit: document.getElementById('mMaxShots').value || 0,
        Notes: document.getElementById('mNotes').value.trim(),
      };
      const data = await postApi({
        action: 'adminSaveMachine',
        passcode: state.adminPasscode,
        mode: document.getElementById('mMode').value,
        machine: machine,
      });
      state.machines = data.machines || state.machines;
      state.costSummary = data.costSummary || state.costSummary;
      document.getElementById('machineModal').classList.add('hidden');
      showToast('Machine saved & Cost Summary synced!', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Save Machine';
    }
  }

  function renderCostSummary() {
    const rows = state.costSummary.filter((r) => r.Machine_ID !== 'TOTAL');
    const totalRow = state.costSummary.find((r) => r.Machine_ID === 'TOTAL');

    const srvSpend = totalRow ? totalRow.Service_Cost_INR : rows.reduce((s, r) => s + Number(r.Service_Cost_INR || 0), 0);
    const repSpend = totalRow ? totalRow.Repair_Cost_INR : rows.reduce((s, r) => s + Number(r.Repair_Cost_INR || 0), 0);
    const amcSpend = totalRow ? totalRow.AMC_Annual_Cost_INR : rows.reduce((s, r) => s + Number(r.AMC_Annual_Cost_INR || 0), 0);
    const downtime = totalRow ? totalRow.Total_Downtime_Hours : rows.reduce((s, r) => s + Number(r.Total_Downtime_Hours || 0), 0);

    document.getElementById('costSummaryKpis').innerHTML = `
      <div class="p-3 rounded-xl bg-slate-50 border border-slate-200">
        <div class="text-[11px] text-slate-500">Service Spend</div>
        <div class="text-lg font-extrabold text-slate-900">₹${Number(srvSpend).toLocaleString('en-IN')}</div>
      </div>
      <div class="p-3 rounded-xl bg-slate-50 border border-slate-200">
        <div class="text-[11px] text-slate-500">Breakdown Repairs</div>
        <div class="text-lg font-extrabold text-red-700">₹${Number(repSpend).toLocaleString('en-IN')}</div>
      </div>
      <div class="p-3 rounded-xl bg-slate-50 border border-slate-200">
        <div class="text-[11px] text-slate-500">Annual AMC Value</div>
        <div class="text-lg font-extrabold text-teal-700">₹${Number(amcSpend).toLocaleString('en-IN')}</div>
      </div>
      <div class="p-3 rounded-xl bg-slate-50 border border-slate-200">
        <div class="text-[11px] text-slate-500">Total Downtime</div>
        <div class="text-lg font-extrabold text-slate-900">${Number(downtime).toLocaleString('en-IN')} hrs</div>
      </div>
    `;

    const wrap = document.getElementById('costSummaryTable');
    if (rows.length === 0) {
      wrap.innerHTML = '<p class="text-xs text-slate-500 py-4">No cost summary rows yet.</p>';
      return;
    }

    wrap.innerHTML = `
      <table class="min-w-full text-xs text-left border-collapse">
        <thead>
          <tr class="border-b border-slate-200 text-slate-500 uppercase">
            <th class="py-2 pr-3">Machine</th>
            <th class="py-2 pr-3">Services</th>
            <th class="py-2 pr-3">Service ₹</th>
            <th class="py-2 pr-3">Faults</th>
            <th class="py-2 pr-3">Repair ₹</th>
            <th class="py-2 pr-3">AMC ₹/yr</th>
            <th class="py-2 pr-3">Total Spend ₹</th>
            <th class="py-2">Downtime</th>
          </tr>
        </thead>
        <tbody class="divide-y divide-slate-100">
          ${rows.map((r) => `
            <tr>
              <td class="py-2 pr-3 font-semibold text-slate-800">${esc(r.Machine_ID)} — ${esc(r.Machine_Name)}</td>
              <td class="py-2 pr-3">${r.Total_Services}</td>
              <td class="py-2 pr-3">₹${Number(r.Service_Cost_INR || 0).toLocaleString('en-IN')}</td>
              <td class="py-2 pr-3">${r.Total_Breakdowns} ${r.Open_Breakdowns > 0 ? `<span class="text-red-600 font-bold">(${r.Open_Breakdowns} open)</span>` : ''}</td>
              <td class="py-2 pr-3">₹${Number(r.Repair_Cost_INR || 0).toLocaleString('en-IN')}</td>
              <td class="py-2 pr-3">₹${Number(r.AMC_Annual_Cost_INR || 0).toLocaleString('en-IN')}</td>
              <td class="py-2 pr-3 font-bold text-slate-900">₹${Number(r.Total_Maintenance_Spend_INR || 0).toLocaleString('en-IN')}</td>
              <td class="py-2">${r.Total_Downtime_Hours} hrs</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;
  }

  async function onForceSyncCosts() {
    try {
      const data = await postApi({ action: 'adminSyncCosts', passcode: state.adminPasscode });
      state.costSummary = data.costSummary || state.costSummary;
      renderCostSummary();
      showToast('Cost_Summary tab synced cleanly!', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  function renderAdminChecklistTemplates() {
    const wrap = document.getElementById('adminChecklistTemplatesTable');
    if (state.checklistTemplates.length === 0) {
      wrap.innerHTML = '<p class="text-xs text-slate-500">No templates configured.</p>';
      return;
    }
    wrap.innerHTML = `
      <table class="min-w-full text-xs text-left border-collapse">
        <thead>
          <tr class="border-b border-slate-200 text-slate-500 uppercase">
            <th class="py-2 pr-3">ID</th>
            <th class="py-2 pr-3">Freq</th>
            <th class="py-2 pr-3">Scope</th>
            <th class="py-2 pr-3">Order</th>
            <th class="py-2 pr-3">Item</th>
            <th class="py-2 pr-3">Active</th>
            <th class="py-2 text-right">Actions</th>
          </tr>
        </thead>
        <tbody class="divide-y divide-slate-100">
          ${state.checklistTemplates.map((t) => `
            <tr>
              <td class="py-2 pr-3 font-bold">${esc(t.Template_ID)}</td>
              <td class="py-2 pr-3">${esc(t.Frequency)}</td>
              <td class="py-2 pr-3">${esc(t.Scope)}</td>
              <td class="py-2 pr-3">${t.Item_Order}</td>
              <td class="py-2 pr-3">${esc(t.Checklist_Item)}</td>
              <td class="py-2 pr-3">${esc(t.Active)}</td>
              <td class="py-2 text-right whitespace-nowrap space-x-2">
                <button type="button" onclick="window.__cmmsEditTmpl('${esc(t.Template_ID)}')" class="text-teal-700 font-bold hover:underline">Edit</button>
                <button type="button" onclick="window.__cmmsDeleteTmpl('${esc(t.Template_ID)}')" class="text-red-600 font-bold hover:underline">Delete</button>
              </td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;
  }

  function openTmplModal(templateId) {
    const t = templateId ? state.checklistTemplates.find((x) => x.Template_ID === templateId) : null;
    document.getElementById('tmplModalTitle').textContent = t ? 'Edit Checklist Item' : 'Add Checklist Item';
    document.getElementById('tId').value = t ? t.Template_ID : '';
    document.getElementById('tFrequency').value = t ? t.Frequency : 'Daily';
    document.getElementById('tScope').value = t ? t.Scope : 'All Machines';
    document.getElementById('tOrder').value = t ? t.Item_Order : state.checklistTemplates.length + 1;
    document.getElementById('tActive').value = t ? t.Active : 'YES';
    document.getElementById('tText').value = t ? t.Checklist_Item : '';
    document.getElementById('tmplModal').classList.remove('hidden');
  }

  async function onSaveTmpl(e) {
    e.preventDefault();
    const btn = document.getElementById('saveTmplBtn');
    btn.disabled = true;
    try {
      const data = await postApi({
        action: 'adminSaveChecklistTemplate',
        passcode: state.adminPasscode,
        template: {
          Template_ID: document.getElementById('tId').value,
          Frequency: document.getElementById('tFrequency').value,
          Scope: document.getElementById('tScope').value,
          Item_Order: document.getElementById('tOrder').value,
          Active: document.getElementById('tActive').value,
          Checklist_Item: document.getElementById('tText').value.trim(),
        },
      });
      state.checklistTemplates = data.checklistTemplates || state.checklistTemplates;
      document.getElementById('tmplModal').classList.add('hidden');
      showToast('Checklist template saved!', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
    }
  }

  function populateAdminSettingsForm() {
    const s = state.adminSettings || {};
    document.getElementById('setClinicTitle').value = s.Clinic_Title || state.clinicTitle || '';
    document.getElementById('setManagerEmail').value = s.Manager_Email || '';
    document.getElementById('setDoctorEmail').value = s.Doctor_Email || '';
    document.getElementById('setServiceDays').value = s.Service_Reminder_Days ?? state.settingsPublic.Service_Reminder_Days ?? 7;
    document.getElementById('setAmcDays').value = s.AMC_Reminder_Days ?? state.settingsPublic.AMC_Reminder_Days ?? 30;
    document.getElementById('setEscalationDays').value = s.Overdue_Escalation_Days ?? state.settingsPublic.Overdue_Escalation_Days ?? 2;
    document.getElementById('setShotPercent').value = s.Shot_Alert_Percent ?? state.settingsPublic.Shot_Alert_Percent ?? 90;
    document.getElementById('setNewPasscode').value = '';
  }

  async function onSaveSettings(e) {
    e.preventDefault();
    const btn = document.getElementById('saveSettingsBtn');
    const newPass = document.getElementById('setNewPasscode').value.trim();
    btn.disabled = true;
    btn.textContent = 'Saving...';
    try {
      const data = await postApi({
        action: 'adminSaveSettings',
        passcode: state.adminPasscode,
        settings: {
          Clinic_Title: document.getElementById('setClinicTitle').value.trim(),
          Manager_Email: document.getElementById('setManagerEmail').value.trim(),
          Doctor_Email: document.getElementById('setDoctorEmail').value.trim(),
          Service_Reminder_Days: document.getElementById('setServiceDays').value,
          AMC_Reminder_Days: document.getElementById('setAmcDays').value,
          Overdue_Escalation_Days: document.getElementById('setEscalationDays').value,
          Shot_Alert_Percent: document.getElementById('setShotPercent').value,
          New_Admin_Passcode: newPass,
        },
      });
      state.clinicTitle = data.clinicTitle || state.clinicTitle;
      state.adminSettings = data.adminSettings || state.adminSettings;
      if (newPass.length >= 4) {
        state.adminPasscode = newPass;
        sessionStorage.setItem(SESSION_KEY_PASSCODE, newPass);
      }
      showToast('Settings saved to Google Sheet!', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Save Settings';
    }
  }

  async function onRunDailyCheckNow() {
    try {
      const data = await postApi({ action: 'adminRunDailyCheckNow', passcode: state.adminPasscode });
      const rep = data.report || {};
      const emailMsg = rep.emailResult && rep.emailResult.sent
        ? 'Email sent to: ' + rep.emailResult.recipients.join(', ')
        : 'Email skipped (' + (rep.emailResult?.reason || rep.emailResult?.error || 'no valid recipients') + ')';
      showToast(`Daily check complete: ${rep.totalAlerts || 0} alert(s). ${emailMsg}`, 'info');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  // ==========================================================================
  // PRINTABLE QR STICKERS & QUICK UPDATE SHOTS
  // ==========================================================================

  function openUpdateShotsModal(machineId) {
    const m = state.machines.find((item) => item.Machine_ID === machineId);
    if (!m) return;
    document.getElementById('shotsModalMachineId').value = m.Machine_ID;
    document.getElementById('shotsModalMachineLabel').textContent = `${m.Machine_ID} — ${m.Machine_Name}`;
    document.getElementById('shotsModalCurrent').textContent =
      `Current Shots: ${Number(m.Current_Shots || 0).toLocaleString('en-IN')}` +
      (Number(m.Max_Shot_Limit) > 0 ? ` / ${Number(m.Max_Shot_Limit).toLocaleString('en-IN')}` : '');
    document.getElementById('shotsModalInput').value = Number(m.Current_Shots || 0);
    document.getElementById('updateShotsModal').classList.remove('hidden');
  }

  async function onSubmitUpdateShots(e) {
    e.preventDefault();
    const machineId = document.getElementById('shotsModalMachineId').value;
    const shots = Number(document.getElementById('shotsModalInput').value);
    const m = state.machines.find((item) => item.Machine_ID === machineId);
    if (!m) return;

    let confirmLower = false;
    const current = Number(m.Current_Shots || 0);
    if (shots < current) {
      const ok = confirm(`New shot count (${shots.toLocaleString('en-IN')}) is lower than current shots (${current.toLocaleString('en-IN')}). Confirm counter correction?`);
      if (!ok) return;
      confirmLower = true;
    }

    const btn = document.getElementById('shotsModalSubmitBtn');
    btn.disabled = true;
    btn.textContent = 'Saving...';
    try {
      const data = await postApi({
        action: 'update_shots',
        machineId: machineId,
        shots: shots,
        confirmLower: confirmLower,
      });
      state.machines = data.machines || state.machines;
      document.getElementById('updateShotsModal').classList.add('hidden');
      showToast(`Shots updated for ${machineId}: ${Number(data.currentShots).toLocaleString('en-IN')}`, 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Save Shots';
    }
  }

  function openQrPrintModal(singleMachineId) {
    const filterEl = document.getElementById('qrPrintFilter');
    // Remove any previous single-machine option
    const prevSingle = filterEl.querySelector('option[data-single="1"]');
    if (prevSingle) prevSingle.remove();

    if (singleMachineId) {
      const opt = document.createElement('option');
      opt.value = 'SINGLE:' + singleMachineId;
      opt.textContent = 'Selected Machine (' + singleMachineId + ')';
      opt.setAttribute('data-single', '1');
      filterEl.prepend(opt);
      filterEl.value = opt.value;
    } else {
      filterEl.value = 'ACTIVE';
    }
    document.getElementById('qrPrintModal').classList.remove('hidden');
    renderQrStickers();
  }

  function renderQrStickers() {
    const filter = document.getElementById('qrPrintFilter').value;
    const machines = state.machines.filter((m) => {
      if (filter.startsWith('SINGLE:')) {
        return m.Machine_ID === filter.slice(7);
      }
      if (m.Status === 'Retired') return false;
      if (filter === 'ACTIVE') return true;
      return m.Category === filter;
    });

    const baseUrl = window.location.origin + window.location.pathname;
    const area = document.getElementById('qrPrintArea');
    if (machines.length === 0) {
      area.innerHTML = '<p class="text-sm text-slate-500 col-span-full text-center py-6">No machines selected.</p>';
      return;
    }

    area.innerHTML = machines.map((m) => {
      const targetUrl = baseUrl + '?machine=' + encodeURIComponent(m.Machine_ID);
      let qrHtml = '';
      if (typeof window.qrcode === 'function') {
        const qr = window.qrcode(0, 'M');
        qr.addData(targetUrl);
        qr.make();
        qrHtml = qr.createSvgTag(4, 2);
      } else {
        qrHtml = `<div class="p-3 border border-dashed border-slate-300 text-[10px] text-slate-500">${esc(targetUrl)}</div>`;
      }

      return `
        <div class="qr-sticker-card border-2 border-slate-800 rounded-xl p-3 flex flex-col items-center text-center bg-white">
          <div class="text-[10px] font-bold uppercase tracking-wider text-teal-800 truncate w-full">${esc(state.clinicTitle)}</div>
          <div class="my-2 flex justify-center">${qrHtml}</div>
          <div class="text-sm font-extrabold text-slate-900">${esc(m.Machine_ID)} — ${esc(m.Machine_Name)}</div>
          <div class="text-[11px] text-slate-600 mt-0.5">${esc(m.Location_Room)} ${m.Serial_Number ? '• S/N: ' + esc(m.Serial_Number) : ''}</div>
          <div class="text-[10px] text-slate-400 mt-1">Scan to Log Service / Report Fault / WhatsApp Vendor</div>
        </div>
      `;
    }).join('');
  }

  // ==========================================================================
  // CSV EXPORTS
  // ==========================================================================

  function exportCsvDataset(kind) {
    const today = getTodayIstStr();
    const map = {
      machines: { filename: `Machines_Inventory_${today}.csv`, rows: state.machines },
      services: { filename: `Service_Logs_${today}.csv`, rows: state.serviceLogs },
      breakdowns: { filename: `Breakdowns_History_${today}.csv`, rows: state.breakdowns },
      checklists: { filename: `Checklist_Logs_${today}.csv`, rows: state.checklistLogs },
      costs: { filename: `Cost_Summary_${today}.csv`, rows: state.costSummary },
    };
    const cfg = map[kind];
    if (!cfg || !cfg.rows || cfg.rows.length === 0) {
      return showToast('No data available to export for this report.', 'info');
    }

    const headers = Object.keys(cfg.rows[0]);
    const escapeCell = (v) => {
      const s = v === null || v === undefined ? '' : String(v);
      return '"' + s.replace(/"/g, '""') + '"';
    };
    const csvLines = [headers.map(escapeCell).join(',')];
    cfg.rows.forEach((row) => {
      csvLines.push(headers.map((h) => escapeCell(row[h])).join(','));
    });

    const blob = new Blob(['\uFEFF' + csvLines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = cfg.filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast('Downloaded ' + cfg.filename, 'success');
  }

  // ==========================================================================
  // PHOTO COMPRESSION & WHATSAPP HELPERS
  // ==========================================================================

  function handlePhotoSelect(event, kind) {
    const file = event.target.files && event.target.files[0];
    if (!file) return;
    compressImageFile(file, 1280, 0.72)
      .then((dataUrl) => {
        if (kind === 'srv') {
          state.srvPhotoBase64 = dataUrl;
          document.getElementById('srvPhotoPreview').src = dataUrl;
          document.getElementById('srvPhotoPreviewWrap').classList.remove('hidden');
        } else {
          state.brkPhotoBase64 = dataUrl;
          document.getElementById('brkPhotoPreview').src = dataUrl;
          document.getElementById('brkPhotoPreviewWrap').classList.remove('hidden');
        }
      })
      .catch((err) => showToast('Image compression failed: ' + err.message, 'error'));
  }

  function clearPhoto(kind) {
    if (kind === 'srv') {
      state.srvPhotoBase64 = '';
      document.getElementById('srvPhotoInput').value = '';
      document.getElementById('srvPhotoPreviewWrap').classList.add('hidden');
    } else {
      state.brkPhotoBase64 = '';
      document.getElementById('brkPhotoInput').value = '';
      document.getElementById('brkPhotoPreviewWrap').classList.add('hidden');
    }
  }

  function compressImageFile(file, maxDim, quality) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Failed to read image file.'));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error('Invalid image file.'));
        img.onload = () => {
          let w = img.width;
          let h = img.height;
          if (w > maxDim || h > maxDim) {
            if (w >= h) {
              h = Math.round((h * maxDim) / w);
              w = maxDim;
            } else {
              w = Math.round((w * maxDim) / h);
              h = maxDim;
            }
          }
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, w, h);
          resolve(canvas.toDataURL('image/jpeg', quality));
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function isValidVendorPhone(rawPhone) {
    const digits = String(rawPhone || '').replace(/\D/g, '');
    if (digits.length < 10) return { ok: false, digits: '' };
    const local10 = digits.length === 12 && digits.startsWith('91') ? digits.slice(2) : digits;
    const dummyList = ['9876543210', '1234567890', '0000000000', '9999999999', '1111111111'];
    if (dummyList.indexOf(local10) !== -1) return { ok: false, digits: '' };
    if (/^(\d)\1{9}$/.test(local10)) return { ok: false, digits: '' };
    if (/^90000000\d\d$/.test(local10)) return { ok: false, digits: '' };
    const finalDigits = digits.length === 10 ? '91' + digits : digits;
    return { ok: true, digits: finalDigits };
  }

  function buildWhatsAppUrl(machine, detailText) {
    const check = isValidVendorPhone(machine.Vendor_Phone);
    if (!check.ok) return '';
    let faultSummary = detailText;
    if (!faultSummary) {
      const openBrk = state.breakdowns.find((b) => b.Machine_ID === machine.Machine_ID && b.Status !== 'Resolved');
      faultSummary = openBrk
        ? `Open Fault ${openBrk.Ticket_ID} (${openBrk.Severity}): ${openBrk.Issue_Description}`
        : 'Please assist with routine service / technical support.';
    }
    const lines = [
      `*${state.clinicTitle}* — Equipment Support`,
      `Machine: ${machine.Machine_Name} (${machine.Machine_ID})`,
      machine.Brand_Model ? `Model: ${machine.Brand_Model}` : '',
      machine.Serial_Number ? `Serial No: ${machine.Serial_Number}` : '',
      `Room: ${machine.Location_Room || '-'}`,
      `Details: ${faultSummary}`,
    ].filter(Boolean);
    return `https://wa.me/${check.digits}?text=${encodeURIComponent(lines.join('\n'))}`;
  }

  function openVendorWhatsApp(machineId, detailText, ticketId) {
    const machine = state.machines.find((m) => m.Machine_ID === machineId);
    if (!machine) return showToast('Machine not found.', 'error');
    const url = buildWhatsAppUrl(machine, detailText || '');
    if (!url) {
      showToast('Please add a real Vendor WhatsApp number in Admin Panel → Edit Machine first.', 'info');
      return;
    }
    window.open(url, '_blank', 'noopener,noreferrer');
    if (ticketId) {
      window.__cmmsMarkVendorNotified(ticketId);
    }
  }

  // ==========================================================================
  // WINDOW ACTION HOOKS & UTILITIES
  // ==========================================================================

  window.__cmmsGoTab = (tab) => {
    state.directMachineId = null;
    clearMachineQueryParam();
    switchTab(tab);
  };
  window.__cmmsOpenDirect = (machineId) => {
    state.directMachineId = machineId;
    setMachineQueryParam(machineId);
    renderDirectMachineView(machineId);
    switchTab('dashboard');
  };
  window.__cmmsPrintSingleQr = (machineId) => openQrPrintModal(machineId);
  window.__cmmsOpenUpdateShots = (machineId) => openUpdateShotsModal(machineId);
  window.__cmmsOpenWhatsApp = (machineId, detailText, ticketId) => openVendorWhatsApp(machineId, detailText, ticketId);
  window.__cmmsExitDirect = () => {
    state.directMachineId = null;
    clearMachineQueryParam();
    switchTab('dashboard');
  };
  window.__cmmsQuickService = (machineId) => {
    state.directMachineId = null;
    clearMachineQueryParam();
    document.getElementById('srvMachineId').value = machineId;
    onServiceMachineChange();
    switchTab('service');
  };
  window.__cmmsQuickBreakdown = (machineId) => {
    state.directMachineId = null;
    clearMachineQueryParam();
    document.getElementById('brkMachineId').value = machineId;
    switchTab('breakdowns');
  };
  window.__cmmsOpenResolve = (ticketId) => openResolveModal(ticketId);
  window.__cmmsMarkVendorNotified = async (ticketId) => {
    if (!state.configured) return;
    try {
      const data = await postApi({ action: 'updateBreakdown', ticketId, vendorNotified: 'YES', status: 'Vendor Contacted' });
      state.breakdowns = data.breakdowns || state.breakdowns;
      renderBreakdownsList();
    } catch (_) {}
  };
  window.__cmmsChangeBrkStatus = async (ticketId, status) => {
    try {
      const data = await postApi({ action: 'updateBreakdown', ticketId, status });
      state.breakdowns = data.breakdowns || state.breakdowns;
      renderAll();
      showToast('Ticket status updated to ' + status, 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  };
  window.__cmmsSetChk = (tmplId, status) => {
    const prev = state.checklistResponses[tmplId] || {};
    state.checklistResponses[tmplId] = { status, note: prev.note || '' };
    renderChecklistItems();
  };
  window.__cmmsSetChkNote = (tmplId, note) => {
    const prev = state.checklistResponses[tmplId] || { status: 'FAIL' };
    state.checklistResponses[tmplId] = { status: prev.status, note };
  };
  window.__cmmsEditMachine = (id) => openMachineModal(id);
  window.__cmmsDeleteMachine = async (id) => {
    if (!confirm(`Delete machine ${id}? (Tip: use Edit -> Status = Retired to keep historical asset details.)`)) return;
    try {
      const data = await postApi({ action: 'adminDeleteMachine', passcode: state.adminPasscode, machineId: id });
      state.machines = data.machines || state.machines;
      state.costSummary = data.costSummary || state.costSummary;
      showToast('Machine deleted & Cost Summary synced.', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    }
  };
  window.__cmmsEditTmpl = (id) => openTmplModal(id);
  window.__cmmsDeleteTmpl = async (id) => {
    if (!confirm(`Delete checklist item ${id}?`)) return;
    try {
      const data = await postApi({ action: 'adminDeleteChecklistTemplate', passcode: state.adminPasscode, templateId: id });
      state.checklistTemplates = data.checklistTemplates || state.checklistTemplates;
      showToast('Checklist item deleted.', 'success');
      renderAll();
    } catch (err) {
      showToast(err.message, 'error');
    }
  };

  function setMachineQueryParam(machineId) {
    const url = new URL(window.location.href);
    url.searchParams.set('machine', machineId);
    window.history.replaceState({}, '', url.toString());
  }

  function clearMachineQueryParam() {
    const url = new URL(window.location.href);
    if (url.searchParams.has('machine')) {
      url.searchParams.delete('machine');
      window.history.replaceState({}, '', url.toString());
    }
  }

  function getMachineStatusPill(status) {
    const map = {
      Operational: 'bg-teal-100 text-teal-800',
      'Under Maintenance': 'bg-amber-100 text-amber-800',
      'Breakdown / Down': 'bg-red-100 text-red-700',
      Retired: 'bg-slate-200 text-slate-600',
    };
    const cls = map[status] || 'bg-slate-100 text-slate-700';
    return `<span class="px-2.5 py-1 rounded-full text-[11px] font-bold shrink-0 ${cls}">${esc(status)}</span>`;
  }

  function addDaysStr(dateStr, days) {
    const p = String(dateStr || '').split('-').map(Number);
    if (p.length !== 3 || isNaN(p[0])) return '';
    const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + Number(days || 0)));
    return d.toISOString().slice(0, 10);
  }

  function diffDaysStr(fromDateStr, toDateStr) {
    const a = String(fromDateStr || '').split('-').map(Number);
    const b = String(toDateStr || '').split('-').map(Number);
    if (a.length !== 3 || b.length !== 3) return 0;
    const t1 = Date.UTC(a[0], a[1] - 1, a[2]);
    const t2 = Date.UTC(b[0], b[1] - 1, b[2]);
    return Math.round((t2 - t1) / 86400000);
  }

  function showToast(message, type) {
    const container = document.getElementById('toastContainer');
    const colors = {
      success: 'bg-teal-800 text-white',
      error: 'bg-red-700 text-white',
      info: 'bg-slate-800 text-white',
    };
    const el = document.createElement('div');
    el.className = `pointer-events-auto px-4 py-3 rounded-xl shadow-lg text-xs sm:text-sm font-semibold ${colors[type] || colors.info}`;
    el.textContent = message;
    container.appendChild(el);
    setTimeout(() => {
      el.remove();
    }, 4500);
  }

  function esc(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function escJs(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/\\/g, '\\\\')
      .replace(/'/g, "\\'")
      .replace(/\r?\n/g, ' ')
      .replace(/</g, '\\x3c')
      .replace(/>/g, '\\x3e')
      .replace(/"/g, '&quot;');
  }
})();
