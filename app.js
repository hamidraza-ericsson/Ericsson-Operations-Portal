// ============================================================================
// ERICSSON OPERATIONS EXECUTIVE PORTAL — MAIN WEB APP CONTROLLER
// ============================================================================

(function () {
  const STORAGE_KEY = 'ericsson_portal_joint_sync_v1';
  const A = window.PortalAnalytics;
  const X = window.PortalExcel;
  const S = window.PortalSecurity;

  // App State
  let state = loadState();
  let activeTab = 'dashboard';
  let selectedTLDetail = null;
  let charts = {};

  // Tracker Filters
  let filters = {
    search: '',
    tl: 'ALL',
    project: 'ALL',
    region: 'ALL',
    sow: 'ALL',
    activityStatus: 'ALL',
    poStatus: 'ALL',
    attendance: 'ALL',
    month: 'ALL',
    health: 'ALL',
    multiCol: 'linkId',
    multiTerms: []
  };

  let alertMonth = '';
  let rosterSearch = '';
  let rosterTeam = 'ALL';
  let tlpoMonth = 'ALL';
  let entrySubTab = 'form';
  let mailPreview = null;
  let mailDefaults = {
    workingDate: new Date().toISOString().slice(0, 10),
    attendance: 'Present',
    workStatus: 'WD',
    activityStatus: 'Incomplete',
    defaultPoStatus: 'Not Received',
    mailFormat: 'Auto',
    rawText: ''
  };
  let resFilterStatus = 'ALL';
  let resFilterTeam = 'ALL';
  let resSearch = '';
  let contactSubTab = 'upper';
  let contactSearch = '';

  function loadState() {
    const seed = window.PORTAL_SEED_DATA || {
      tracker: [], tlDirectory: [], aspRoster: [],
      regionalResources: [], upperHierarchy: [], ericssonContacts: [], delayReasons: []
    };
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (parsed && Array.isArray(parsed.tracker) && parsed.tracker.length > 0) {
          if (!Array.isArray(parsed.regionalResources) || !parsed.regionalResources.length) {
            parsed.regionalResources = JSON.parse(JSON.stringify(seed.regionalResources || []));
          }
          if (!Array.isArray(parsed.upperHierarchy) || !parsed.upperHierarchy.length) {
            parsed.upperHierarchy = JSON.parse(JSON.stringify(seed.upperHierarchy || []));
          }
          if (!Array.isArray(parsed.ericssonContacts) || !parsed.ericssonContacts.length) {
            parsed.ericssonContacts = JSON.parse(JSON.stringify(seed.ericssonContacts || []));
          }
          if (!Array.isArray(parsed.regionalSites)) {
            parsed.regionalSites = [];
          }
          return parsed;
        }
      }
    } catch (e) { /* fallback to seed */ }
    return {
      sourceWorkbook: seed.sourceWorkbook || 'Ericsson Operations Executive Portal Joint Sync.xlsm',
      lastUpdated: seed.extractedAt || new Date().toISOString().slice(0, 16).replace('T', ' '),
      tracker: JSON.parse(JSON.stringify(seed.tracker || [])),
      tlDirectory: JSON.parse(JSON.stringify(seed.tlDirectory || [])),
      aspRoster: JSON.parse(JSON.stringify(seed.aspRoster || [])),
      regionalResources: JSON.parse(JSON.stringify(seed.regionalResources || [])),
      upperHierarchy: JSON.parse(JSON.stringify(seed.upperHierarchy || [])),
      ericssonContacts: JSON.parse(JSON.stringify(seed.ericssonContacts || [])),
      regionalSites: []
    };
  }

  function saveState() {
    state.lastUpdated = new Date().toISOString().slice(0, 16).replace('T', ' ');
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      toast('Local storage full — use Export Excel/JSON to save backup.', 'warn');
    }
    updateBadges();
  }

  function toast(msg, type = 'info') {
    const el = document.getElementById('toast');
    const color = type === 'success' ? 'bg-emerald-900 border-emerald-600'
      : type === 'error' ? 'bg-rose-900 border-rose-600'
      : type === 'warn' ? 'bg-amber-900 border-amber-600'
      : 'bg-slate-900 border-slate-700';
    el.className = `fixed bottom-5 right-5 z-50 px-4 py-3 rounded-xl text-white text-xs font-medium shadow-xl border flex items-center gap-2.5 max-w-md ${color}`;
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(el._timer);
    el._timer = setTimeout(() => el.classList.add('hidden'), 3800);
  }

  function esc(s) {
    return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function getUniqueValues(arr, key) {
    return Array.from(new Set(arr.map(x => String(x[key] || '').trim()).filter(Boolean))).sort();
  }

  function getAllSOWs() {
    const seen = new Map();
    [...A.SOW_OPTIONS, ...state.tracker.map(r => String(r.sow || '').trim())].forEach(s => {
      if (!s) return;
      const k = s.toLowerCase();
      if (!seen.has(k)) seen.set(k, s);
    });
    return Array.from(seen.values());
  }

  function getAllTLs() {
    return Array.from(new Set([
      ...Object.keys(A.TL_DEFAULTS),
      ...(state.tlDirectory || []).map(t => t.name),
      ...state.tracker.map(r => r.tl)
    ].filter(Boolean))).sort();
  }

  function populateDatalists() {
    const tls = getAllTLs();
    const sows = getAllSOWs();
    document.getElementById('tlDatalist').innerHTML = tls.map(t => `<option value="${esc(t)}"></option>`).join('');
    document.getElementById('sowDatalist').innerHTML = sows.map(s => `<option value="${esc(s)}"></option>`).join('');
    const placesEl = document.getElementById('placesDatalist');
    if (placesEl && window.PortalRegional && Array.isArray(window.PortalRegional.PLACES)) {
      placesEl.innerHTML = window.PortalRegional.PLACES.map(p => `<option value="${esc(p.name)}"></option>`).join('');
    }

    const fillSel = (id, opts) => {
      document.getElementById(id).innerHTML = opts.map(o => `<option value="${esc(o)}">${esc(o)}</option>`).join('');
    };
    fillSel('edTL', tls);
    fillSel('edSOW', sows);
    fillSel('edAtt', A.ATTENDANCE_OPTIONS);
    fillSel('edWork', A.WORK_STATUS_OPTIONS);
    fillSel('edAct', A.ACTIVITY_STATUS_OPTIONS);
    fillSel('edPOSt', A.PO_STATUS_OPTIONS);
    fillSel('edGRSt', A.GR_STATUS_OPTIONS);
    fillSel('edDelay', A.DELAY_REASONS);
    fillSel('edBlocker', A.BLOCKER_OWNERS);
    fillSel('edInvoice', A.INVOICE_STATUSES);
    fillSel('rmStatus', A.RESOURCE_STATUSES);
    fillSel('arTL', tls);
    fillSel('arDelay', A.DELAY_REASONS);
  }

  function updateBadges() {
    const enriched = A.enrichTracker(state.tracker);
    const unique = A.buildUniqueCompletedByTL(enriched, 'ALL');
    const missing = A.buildMissingTLMatrix(enriched, state.tlDirectory, alertMonth, state.regionalResources);

    document.getElementById('navTrackerCount').textContent = state.tracker.length;
    document.getElementById('navPendingCount').textContent = unique.grand.poPending;
    const missTLs = missing.matrix.filter(m => m.missingCount > 0).length;
    document.getElementById('navAlertBadge').textContent = missTLs;
    const leaveBadge = document.getElementById('navLeaveBadge');
    if (leaveBadge) {
      const nonActive = (state.regionalResources || []).filter(r => String(r.status || '').toLowerCase() !== 'active').length;
      leaveBadge.textContent = nonActive;
    }
    const healthBadge = document.getElementById('navHealthBadge');
    if (healthBadge) {
      healthBadge.textContent = A.buildTrackerHealth(enriched).flaggedCount;
    }
  }

  function destroyCharts() {
    Object.values(charts).forEach(ch => { try { ch.destroy(); } catch (e) {} });
    charts = {};
  }

  // --------------------------------------------------------------------------
  // NAVIGATION
  // --------------------------------------------------------------------------
  const TAB_META = {
    dashboard: ['Executive Dashboard', 'Real-time KPIs, PO Revenue, GR Triggers & TL Performance'],
    tracker: ['Live Activity Tracker', 'Search, multi-filter (Ctrl+Shift+B), edit & sync Joint Activities'],
    entry: ['Entry Hub & Joint Sync', 'Log daily site activities, bulk paste from Excel/WhatsApp & sync Joint TLs'],
    tlpo: ['TL PO Performance & Payment Orders', 'Deduplicated unique completed activities per TL — mirrors standalone TL Excel'],
    tlmonthly: ['Single TL Monthly Report', 'SOW Billable vs ATP summary, Chronological Dated Log & Outlook Head Email HTML'],
    sites: ['Site Tracker, Open Sites & Completed Register', 'One deduplicated row per Link_ID — Aging Days Open, Status & Latest Remarks'],
    regional: ['Regional Factor, GPS Distance & BOQ Applicability', 'Enter Place Name or Lat/Lon to calculate Distances (KM), Zone (A–I), Multiplier (1.0x–1.3x) & Final E2E PO'],
    pivot: ['Pivot, SOW Matrix & Performance Analytics', 'TL x SOW Matrix, Work-Day Efficiency, Delay Reasons, Weekly Trend & Project/Region'],
    popending: ['PO Pending & GR Milestone Queue', 'Action queue for Approval Pending / Not Received POs and GR 60%/90%/100% triggers'],
    health: ['Tracker Health Data Quality Audit', 'Flags missing Delay Reasons, PO Status, 0-Amount Ordered POs & Duplicates with 1-click fix'],
    alerts: ['Attendance, Leave & Missing Days Matrix', 'Track Present, Absent, Idle, Leave, Monthly Off & Missing Activity Days — click any cell or log a date range'],
    resources: ['Resources, Leave, Replacement & Teams', '9-Team Composition, Leave tracking, Relievers / Temp Cover, Notice & Lifecycle Management'],
    roster: ['ASP Master Roster', 'Authoritative Ericsson ASP resource directory & Eritop verification'],
    contacts: ['Upper Hierarchy & Ericsson Contacts', 'Netkom Executive Management (25) & Ericsson Delivery / Sourcing Contacts (32)'],
    export: ['Excel Import / Export & Backup', 'Generate Ericsson Operations Executive Portal Activities.xlsx & TL PO Workbooks'],
    security: ['Security, AES-256 Vault & Cloud Auth', 'Protect company PII, encrypt offline vaults (.epvault) & enable Firebase Auth + Firestore live sync'],
    settings: ['Lists, Executive Head Emails & Portal Guide', 'Generate Outlook-ready Head Emails, manage Active TLs & view workflow guide']
  };

  function switchTab(tab) {
    activeTab = tab;
    document.querySelectorAll('.sidebar-item').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.tab === tab);
    });
    const meta = TAB_META[tab] || ['Portal', ''];
    document.getElementById('pageTitle').textContent = meta[0];
    document.getElementById('pageSub').textContent = meta[1];
    render();
  }

  function render() {
    destroyCharts();
    const main = document.getElementById('mainContent');
    const viewCtx = { state, saveState, toast, switchTab, openEditModal, getAllTLs, populateDatalists };
    if (activeTab === 'dashboard') renderDashboard(main);
    else if (activeTab === 'tracker') renderTracker(main);
    else if (activeTab === 'entry') renderEntryHub(main);
    else if (activeTab === 'tlpo') renderTLPO(main);
    else if (activeTab === 'tlmonthly') window.PortalExtraViews.renderTLMonthlyReport(main, viewCtx);
    else if (activeTab === 'sites') window.PortalExtraViews.renderSiteTrackerView(main, viewCtx);
    else if (activeTab === 'regional') window.PortalExtraViews.renderRegionalFactorView(main, viewCtx);
    else if (activeTab === 'pivot') window.PortalExtraViews.renderPivotView(main, viewCtx);
    else if (activeTab === 'popending') renderPOPending(main);
    else if (activeTab === 'health') window.PortalExtraViews.renderTrackerHealthView(main, viewCtx);
    else if (activeTab === 'alerts') renderAlerts(main);
    else if (activeTab === 'resources') renderResources(main);
    else if (activeTab === 'roster') renderRoster(main);
    else if (activeTab === 'contacts') renderContacts(main);
    else if (activeTab === 'export') renderExportCenter(main);
    else if (activeTab === 'security') renderSecurityCenter(main);
    else if (activeTab === 'settings') window.PortalExtraViews.renderSettingsGuideView(main, viewCtx);
    if (window.lucide) lucide.createIcons();
  }

  // --------------------------------------------------------------------------
  // 1. EXECUTIVE DASHBOARD
  // --------------------------------------------------------------------------
  function renderDashboard(el) {
    const enriched = A.enrichTracker(state.tracker);
    const unique = A.buildUniqueCompletedByTL(enriched, 'ALL');
    const missing = A.buildMissingTLMatrix(enriched, state.tlDirectory, '', state.regionalResources);
    const openSites = new Set(enriched.filter(r => r.siteStatus === 'Open' && A.isValidLinkId(r.linkId)).map(r => r.siteKey)).size;
    const missTLs = missing.matrix.filter(m => m.missingCount > 0);

    // SOW breakdown of unique completed
    const sowCounts = {};
    unique.tlNames.forEach(tl => {
      unique.byTL[tl].forEach(item => {
        sowCounts[item.sow] = (sowCounts[item.sow] || 0) + 1;
      });
    });

    el.innerHTML = `
      ${missTLs.length > 0 ? `
        <div class="rounded-xl bg-rose-50 border border-rose-200 px-4 py-3 flex flex-wrap items-center justify-between gap-3">
          <div class="flex items-center gap-2.5 text-xs text-rose-900">
            <span class="px-2 py-0.5 rounded-full bg-rose-600 text-white font-bold">ALERT</span>
            <span><strong>${missTLs.length} Active TL(s)</strong> have missing daily entries in ${esc(missing.yearMonth)}: ${missTLs.map(m => `${esc(m.tl)} (${m.missingCount}d)`).join(', ')}</span>
          </div>
          <button id="dashOpenAlerts" class="px-3 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold">Inspect Matrix</button>
        </div>
      ` : ''}

      <!-- KPI Cards -->
      <div class="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-6 gap-4">
        ${kpiCard('Unique Completed', unique.grand.uniqueSites, `${enriched.length} total logs`, 'check-circle-2', 'text-emerald-600', 'bg-emerald-50')}
        ${kpiCard('PO Ordered / Pending', `${unique.grand.poOrdered} / ${unique.grand.poPending}`, 'Completed unique sites', 'file-check', 'text-[#004b8d]', 'bg-sky-50')}
        ${kpiCard('Total PO Value', 'PKR ' + A.formatPKR(unique.grand.totalPoAmount), 'Unique completed POs', 'banknote', 'text-indigo-600', 'bg-indigo-50')}
        ${kpiCard('Generatable Now', 'PKR ' + A.formatPKR(unique.grand.generatableNow), `Trigger rate: ${A.formatPct(unique.grand.triggerPct)}`, 'trending-up', 'text-emerald-700', 'bg-emerald-50')}
        ${kpiCard('Balance Pending', 'PKR ' + A.formatPKR(unique.grand.balancePending), 'Remaining GR revenue', 'hourglass', 'text-amber-600', 'bg-amber-50')}
        ${kpiCard('Open / Active Sites', openSites, `${state.aspRoster.length} ASP resources`, 'radio', 'text-rose-600', 'bg-rose-50')}
      </div>

      <!-- Charts Row -->
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-5">
        <div class="lg:col-span-8 bg-white rounded-2xl border border-slate-200 p-5 shadow-xs">
          <div class="flex items-center justify-between mb-3">
            <div>
              <h2 class="font-bold text-sm text-slate-900">Team Lead PO Value vs Generatable Now (PKR)</h2>
              <p class="text-xs text-slate-500">Click any TL below to inspect their unique completed sites</p>
            </div>
            <button id="dashExportTL" class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold flex items-center gap-1.5">
              <i data-lucide="download" class="w-3.5 h-3.5"></i> Export TL PO Excel
            </button>
          </div>
          <div class="h-64"><canvas id="tlRevChart"></canvas></div>
        </div>
        <div class="lg:col-span-4 bg-white rounded-2xl border border-slate-200 p-5 shadow-xs">
          <h2 class="font-bold text-sm text-slate-900 mb-1">Unique Completed by SOW</h2>
          <p class="text-xs text-slate-500 mb-3">Distribution across scope types</p>
          <div class="h-64"><canvas id="sowChart"></canvas></div>
        </div>
      </div>

      <!-- Executive TL Summary Table -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-[#0f172a] text-white">
          <div class="font-bold text-sm">Executive TL Summary (Unique Completed Sites & Payment Orders)</div>
          <span class="text-xs text-sky-300">Click any TL row to drill down</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2.5 text-center">#</th>
                <th class="px-3 py-2.5">Team Lead</th>
                <th class="px-3 py-2.5 text-center">Unique Sites</th>
                <th class="px-3 py-2.5 text-center">PO Ordered</th>
                <th class="px-3 py-2.5 text-center">PO Pending</th>
                <th class="px-3 py-2.5 text-right">Total PO Amount (PKR)</th>
                <th class="px-3 py-2.5 text-right">Generatable Now (PKR)</th>
                <th class="px-3 py-2.5 text-right">Balance Pending (PKR)</th>
                <th class="px-3 py-2.5 text-right">Trigger %</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${unique.summary.map(s => `
                <tr data-tl-jump="${esc(s.tl)}" class="hover:bg-sky-50 cursor-pointer transition">
                  <td class="px-3 py-2 text-center text-slate-500">${s.sno}</td>
                  <td class="px-3 py-2 font-bold text-[#004b8d] underline">${esc(s.tl)}</td>
                  <td class="px-3 py-2 text-center font-semibold">${s.uniqueSites}</td>
                  <td class="px-3 py-2 text-center"><span class="px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 font-semibold">${s.poOrdered}</span></td>
                  <td class="px-3 py-2 text-center"><span class="px-2 py-0.5 rounded bg-amber-100 text-amber-800 font-semibold">${s.poPending}</span></td>
                  <td class="px-3 py-2 text-right font-mono">${A.formatPKR(s.totalPoAmount)}</td>
                  <td class="px-3 py-2 text-right font-mono text-emerald-700 font-semibold">${A.formatPKR(s.generatableNow)}</td>
                  <td class="px-3 py-2 text-right font-mono text-slate-700">${A.formatPKR(s.balancePending)}</td>
                  <td class="px-3 py-2 text-right font-mono font-semibold">${A.formatPct(s.triggerPct)}</td>
                </tr>
              `).join('')}
            </tbody>
            <tfoot class="bg-slate-100 font-bold border-t-2 border-slate-300">
              <tr>
                <td class="px-3 py-2.5"></td>
                <td class="px-3 py-2.5">GRAND TOTAL (ALL TLs)</td>
                <td class="px-3 py-2.5 text-center">${unique.grand.uniqueSites}</td>
                <td class="px-3 py-2.5 text-center">${unique.grand.poOrdered}</td>
                <td class="px-3 py-2.5 text-center">${unique.grand.poPending}</td>
                <td class="px-3 py-2.5 text-right font-mono">${A.formatPKR(unique.grand.totalPoAmount)}</td>
                <td class="px-3 py-2.5 text-right font-mono text-emerald-700">${A.formatPKR(unique.grand.generatableNow)}</td>
                <td class="px-3 py-2.5 text-right font-mono">${A.formatPKR(unique.grand.balancePending)}</td>
                <td class="px-3 py-2.5 text-right font-mono">${A.formatPct(unique.grand.triggerPct)}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    `;

    const dashAlertsBtn = document.getElementById('dashOpenAlerts');
    if (dashAlertsBtn) dashAlertsBtn.onclick = () => switchTab('alerts');
    document.getElementById('dashExportTL').onclick = () => runExportTLPO();
    el.querySelectorAll('[data-tl-jump]').forEach(tr => {
      tr.onclick = () => { selectedTLDetail = tr.dataset.tlJump; switchTab('tlpo'); };
    });

    // Render Chart.js charts
    if (window.Chart) {
      charts.rev = new Chart(document.getElementById('tlRevChart'), {
        type: 'bar',
        data: {
          labels: unique.summary.map(s => s.tl.split(' ')[0]),
          datasets: [
            { label: 'Total PO (PKR)', data: unique.summary.map(s => s.totalPoAmount), backgroundColor: '#004b8d', borderRadius: 5 },
            { label: 'Generatable Now (PKR)', data: unique.summary.map(s => s.generatableNow), backgroundColor: '#10b981', borderRadius: 5 }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'top', labels: { font: { size: 11 } } } },
          scales: { y: { ticks: { callback: v => (v / 1000) + 'k' } } }
        }
      });

      const sowKeys = Object.keys(sowCounts).sort((a, b) => sowCounts[b] - sowCounts[a]);
      charts.sow = new Chart(document.getElementById('sowChart'), {
        type: 'doughnut',
        data: {
          labels: sowKeys,
          datasets: [{
            data: sowKeys.map(k => sowCounts[k]),
            backgroundColor: ['#004b8d', '#0284c7', '#10b981', '#f59e0b', '#6366f1', '#ec4899', '#14b8a6', '#f97316', '#64748b']
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 11 } } } }
        }
      });
    }
  }

  function kpiCard(title, value, sub, icon, colorClass, bgClass) {
    return `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-col justify-between">
        <div class="flex items-center justify-between mb-2">
          <span class="text-[11px] font-semibold uppercase tracking-wide text-slate-500">${esc(title)}</span>
          <div class="w-7 h-7 rounded-lg ${bgClass} flex items-center justify-center ${colorClass}">
            <i data-lucide="${icon}" class="w-4 h-4"></i>
          </div>
        </div>
        <div class="text-lg font-extrabold text-slate-900 font-mono truncate">${esc(value)}</div>
        <div class="text-[11px] text-slate-500 mt-1">${esc(sub)}</div>
      </div>
    `;
  }

  // --------------------------------------------------------------------------
  // 2. LIVE TRACKER (WITH MULTI-FILTER & GUIDED PO ORDERED POPUP)
  // --------------------------------------------------------------------------
  function getFilteredTracker(enriched) {
    return enriched.filter((r) => {
      if (filters.tl !== 'ALL' && r.tl !== filters.tl) return false;
      if (filters.project !== 'ALL' && r.project !== filters.project) return false;
      if (filters.region !== 'ALL' && r.region !== filters.region) return false;
      if (filters.sow !== 'ALL' && r.sow !== filters.sow) return false;
      if (filters.activityStatus !== 'ALL' && r.activityStatus !== filters.activityStatus) return false;
      if (filters.poStatus !== 'ALL' && r.poStatus !== filters.poStatus) return false;
      if (filters.attendance !== 'ALL') {
        const code = A.classifyDayRecord(r);
        if (filters.attendance === 'Present' && code !== 'P') return false;
        if (filters.attendance === 'Idle' && code !== 'I') return false;
        if (filters.attendance === 'Leave' && code !== 'L') return false;
        if (filters.attendance === 'Monthly Off' && code !== 'MO') return false;
        if (filters.attendance === 'Weekly/Sun Off' && code !== 'WO') return false;
        if (filters.attendance === 'Absent' && code !== 'A') return false;
      }
      if (filters.month !== 'ALL' && r.month !== filters.month) return false;
      if (filters.health === 'FIX' && r.rowHealth === 'OK') return false;
      if (filters.health === 'OK' && r.rowHealth !== 'OK') return false;

      if (filters.search) {
        const q = A.normKey(filters.search);
        const hay = [r.tl, r.linkId, r.neid, r.pidA, r.poNo, r.uid, r.sow, r.remarks, r.delayReason, r.grNumber, r.region, r.project].join(' ');
        if (!hay.toLowerCase().includes(filters.search.toLowerCase()) && !A.normKey(hay).includes(q)) return false;
      }

      if (filters.multiTerms.length > 0) {
        const col = filters.multiCol;
        const targetVal = col === 'ALL'
          ? [r.tl, r.linkId, r.neid, r.pidA, r.poNo, r.uid, r.sow, r.region, r.project, r.poStatus, r.grStatus, r.remarks].join(' ')
          : String(r[col] || '');
        const normTarget = A.normKey(targetVal);
        const matched = filters.multiTerms.some(term => {
          if (term.startsWith('=')) {
            const ex = term.slice(1).trim().toLowerCase();
            return targetVal.trim().toLowerCase() === ex;
          }
          const nt = A.normKey(term);
          return targetVal.toLowerCase().includes(term.toLowerCase()) || (nt && normTarget.includes(nt));
        });
        if (!matched) return false;
      }
      return true;
    }).sort((a, b) => (b.date || '').localeCompare(a.date || '') || b.id - a.id);
  }

  function renderTracker(el) {
    const enriched = A.enrichTracker(state.tracker);
    const filtered = getFilteredTracker(enriched);

    const tls = getUniqueValues(enriched, 'tl');
    const projects = getUniqueValues(enriched, 'project');
    const regions = getUniqueValues(enriched, 'region');
    const sows = getUniqueValues(enriched, 'sow');
    const actSts = getUniqueValues(enriched, 'activityStatus');
    const poSts = getUniqueValues(enriched, 'poStatus');
    const months = getUniqueValues(enriched, 'month');

    const totalPO = filtered.reduce((s, r) => s + (r.poAmount || 0), 0);
    const totalGen = filtered.reduce((s, r) => s + (r.grTriggeredPkr || 0), 0);
    const attCounts = { P: 0, I: 0, L: 0, MO: 0, WO: 0, A: 0 };
    filtered.forEach(r => { const c = A.classifyDayRecord(r); attCounts[c] = (attCounts[c] || 0) + 1; });
    const missSnap = A.buildMissingTLMatrix(state.tracker, state.tlDirectory, alertMonth, state.regionalResources);

    el.innerHTML = `
      <!-- Filter Bar -->
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs space-y-3">
        <div class="flex flex-wrap items-center gap-2">
          <div class="relative flex-1 min-w-[220px]">
            <input id="trSearch" type="text" value="${esc(filters.search)}" placeholder="Instant search Link_ID, NEID, PO, PID, TL, Remarks..." class="w-full pl-9 pr-3 py-2 rounded-lg border border-slate-300 text-xs focus:ring-2 focus:ring-sky-500 outline-none" />
            <i data-lucide="search" class="w-4 h-4 text-slate-400 absolute left-3 top-2.5"></i>
          </div>
          <button id="trOpenAttRange" class="px-3 py-2 rounded-lg bg-violet-700 hover:bg-violet-800 text-white text-xs font-semibold flex items-center gap-1.5 shadow-sm">
            <i data-lucide="calendar-range" class="w-3.5 h-3.5"></i>
            <span>+ Leave / Attendance Range</span>
          </button>
          <button id="trOpenMulti" class="px-3 py-2 rounded-lg bg-[#004b8d] hover:bg-sky-800 text-white text-xs font-semibold flex items-center gap-1.5">
            <i data-lucide="filter" class="w-3.5 h-3.5"></i>
            <span>Multi-ID Filter ${filters.multiTerms.length ? `(${filters.multiTerms.length})` : ''}</span>
          </button>
          <button id="trResetFilters" class="px-3 py-2 rounded-lg border border-slate-300 hover:bg-slate-100 text-slate-700 text-xs font-semibold">Reset All</button>
        </div>

        <div class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-9 gap-2 text-xs">
          ${filterSelect('fTL', 'All TLs', tls, filters.tl)}
          ${filterSelect('fProj', 'All Projects', projects, filters.project)}
          ${filterSelect('fReg', 'All Regions', regions, filters.region)}
          ${filterSelect('fSOW', 'All SOWs', sows, filters.sow)}
          ${filterSelect('fAct', 'All Act Status', actSts, filters.activityStatus)}
          ${filterSelect('fPO', 'All PO Status', poSts, filters.poStatus)}
          <select id="fAtt" class="rounded-lg border border-violet-300 bg-violet-50/40 px-2 py-1.5 font-semibold text-violet-900">
            <option value="ALL" ${filters.attendance === 'ALL' ? 'selected' : ''}>All Attendance</option>
            ${['Present', 'Absent', 'Idle', 'Leave', 'Monthly Off', 'Weekly/Sun Off'].map(v => `<option value="${v}" ${filters.attendance === v ? 'selected' : ''}>${v}</option>`).join('')}
          </select>
          ${filterSelect('fMonth', 'All Months', months, filters.month)}
          <select id="fHealth" class="rounded-lg border border-slate-300 px-2 py-1.5 bg-white">
            <option value="ALL" ${filters.health === 'ALL' ? 'selected' : ''}>All Health</option>
            <option value="OK" ${filters.health === 'OK' ? 'selected' : ''}>OK Only</option>
            <option value="FIX" ${filters.health === 'FIX' ? 'selected' : ''}>Needs Fix</option>
          </select>
        </div>

        <!-- Live Attendance & Missing Days Pill Strip -->
        <div class="flex flex-wrap items-center gap-1.5 text-[11px] pt-1">
          <span class="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-bold">Present: ${attCounts.P}</span>
          <span class="px-2 py-0.5 rounded-full bg-sky-100 text-sky-800 font-bold">Idle: ${attCounts.I}</span>
          <span class="px-2 py-0.5 rounded-full bg-amber-100 text-amber-900 font-bold">Leave: ${attCounts.L}</span>
          <span class="px-2 py-0.5 rounded-full bg-violet-100 text-violet-900 font-bold">Monthly Off: ${attCounts.MO}</span>
          <span class="px-2 py-0.5 rounded-full bg-slate-200 text-slate-700 font-bold">Wk/Sun Off: ${attCounts.WO}</span>
          <span class="px-2 py-0.5 rounded-full bg-orange-100 text-orange-800 font-bold">Absent: ${attCounts.A}</span>
          <button id="trJumpMissing" class="px-2 py-0.5 rounded-full bg-rose-100 hover:bg-rose-200 text-rose-800 font-bold cursor-pointer">Missing Days (${esc(missSnap.yearMonth)}): ${missSnap.totals.missing} &rarr;</button>
        </div>

        ${filters.multiTerms.length ? `
          <div class="flex flex-wrap items-center justify-between gap-2 px-3 py-2 rounded-lg bg-sky-50 border border-sky-200 text-xs text-sky-900">
            <span><strong>Active Multi-Filter [${esc(filters.multiCol)}]:</strong> ${filters.multiTerms.slice(0, 8).map(t => `<span class="inline-block px-1.5 py-0.5 rounded bg-white border border-sky-300 font-mono mr-1">${esc(t)}</span>`).join('')}${filters.multiTerms.length > 8 ? ` +${filters.multiTerms.length - 8} more` : ''}</span>
            <button id="clearMultiBanner" class="text-sky-700 font-bold underline">Clear</button>
          </div>
        ` : ''}

        <div class="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600 pt-1 border-t border-slate-100">
          <div>Showing <strong class="text-slate-900">${filtered.length}</strong> of ${enriched.length} records</div>
          <div class="flex gap-4 font-mono">
            <span>Filtered PO: <strong class="text-slate-900">PKR ${A.formatPKR(totalPO)}</strong></span>
            <span>Generatable: <strong class="text-emerald-700">PKR ${A.formatPKR(totalGen)}</strong></span>
          </div>
        </div>
      </div>

      <!-- Data Table -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="overflow-x-auto max-h-[62vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-2.5 py-2.5">Date</th>
                <th class="px-2.5 py-2.5">Team Lead</th>
                <th class="px-2.5 py-2.5">Proj / Reg</th>
                <th class="px-2.5 py-2.5">SOW</th>
                <th class="px-2.5 py-2.5">Link_ID</th>
                <th class="px-2.5 py-2.5">PID-A</th>
                <th class="px-2.5 py-2.5">PO No.</th>
                <th class="px-2.5 py-2.5">Act Status</th>
                <th class="px-2.5 py-2.5">PO Status</th>
                <th class="px-2.5 py-2.5 text-right">PO Amt</th>
                <th class="px-2.5 py-2.5">GR Status</th>
                <th class="px-2.5 py-2.5 text-right">Gen Now</th>
                <th class="px-2.5 py-2.5">Remarks / Reminder</th>
                <th class="px-2.5 py-2.5 text-center">Actions</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${filtered.length === 0 ? `
                <tr><td colspan="14" class="px-4 py-10 text-center text-slate-500">No matching tracker records found.</td></tr>
              ` : filtered.map((r, idx) => `
                <tr class="${idx % 2 === 1 ? 'bg-slate-50/70' : 'bg-white'} hover:bg-sky-50/70">
                  <td class="px-2.5 py-2 whitespace-nowrap font-mono">${A.formatDisplayDate(r.date)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap font-semibold text-slate-900">
                    ${esc(r.tl)}
                    ${r.jointTL ? `<div class="text-[10px] text-indigo-600 font-normal">Joint: ${esc(r.jointTL)}</div>` : ''}
                  </td>
                  <td class="px-2.5 py-2 whitespace-nowrap text-slate-600">${esc(r.project)} / ${esc(r.region)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">${esc(r.sow)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap font-mono font-semibold text-[#004b8d]">${esc(r.linkId)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap font-mono text-slate-600">${esc(r.pidA || '-')}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap font-mono">${esc(r.poNo || '-')}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">${statusBadge(r.activityStatus)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">
                    <select data-quick-po="${r.id}" class="rounded border px-1.5 py-0.5 text-[11px] font-semibold cursor-pointer ${poSelectClass(r.poStatus)}">
                      ${A.PO_STATUS_OPTIONS.map(opt => `<option value="${esc(opt)}" ${opt.toLowerCase() === String(r.poStatus || '').toLowerCase() ? 'selected' : ''}>${esc(opt)}</option>`).join('')}
                    </select>
                  </td>
                  <td class="px-2.5 py-2 whitespace-nowrap text-right font-mono">${r.poAmount ? A.formatPKR(r.poAmount) : '-'}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap text-slate-700">${esc(r.grStatus || 'Not Triggered')}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap text-right font-mono font-semibold text-emerald-700">${r.grTriggeredPkr ? A.formatPKR(r.grTriggeredPkr) : '-'}</td>
                  <td class="px-2.5 py-2 max-w-[240px]">
                    <div class="truncate text-slate-700" title="${esc(r.remarks)}">${esc(r.remarks || '-')}</div>
                    ${r.rowHealth !== 'OK' ? `<div class="text-[10px] text-rose-600 font-semibold">Fix: ${esc(r.rowHealth)}</div>` : ''}
                  </td>
                  <td class="px-2.5 py-2 whitespace-nowrap text-center">
                    <div class="inline-flex items-center gap-1">
                      <button data-edit-id="${r.id}" title="Edit Row" class="p-1 rounded hover:bg-sky-100 text-[#004b8d]"><i data-lucide="pencil" class="w-3.5 h-3.5"></i></button>
                      <button data-del-id="${r.id}" title="Delete Row" class="p-1 rounded hover:bg-rose-100 text-rose-600"><i data-lucide="trash-2" class="w-3.5 h-3.5"></i></button>
                    </div>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    // Bind filter events
    const searchEl = document.getElementById('trSearch');
    searchEl.oninput = (e) => {
      filters.search = e.target.value;
      renderTracker(el);
      const ns = document.getElementById('trSearch');
      ns.focus();
      ns.setSelectionRange(ns.value.length, ns.value.length);
    };
    document.getElementById('trOpenAttRange').onclick = () => openAttRangeModal(filters.tl !== 'ALL' ? filters.tl : '', '', 'Leave');
    document.getElementById('trJumpMissing').onclick = () => switchTab('alerts');
    document.getElementById('trOpenMulti').onclick = openMultiFilter;
    document.getElementById('trResetFilters').onclick = () => {
      filters = { search: '', tl: 'ALL', project: 'ALL', region: 'ALL', sow: 'ALL', activityStatus: 'ALL', poStatus: 'ALL', attendance: 'ALL', month: 'ALL', health: 'ALL', multiCol: 'linkId', multiTerms: [] };
      renderTracker(el);
    };
    const clearBanner = document.getElementById('clearMultiBanner');
    if (clearBanner) clearBanner.onclick = () => { filters.multiTerms = []; renderTracker(el); };

    const bindSel = (id, key) => {
      document.getElementById(id).onchange = (e) => { filters[key] = e.target.value; renderTracker(el); };
    };
    bindSel('fTL', 'tl');
    bindSel('fProj', 'project');
    bindSel('fReg', 'region');
    bindSel('fSOW', 'sow');
    bindSel('fAct', 'activityStatus');
    bindSel('fPO', 'poStatus');
    bindSel('fAtt', 'attendance');
    bindSel('fMonth', 'month');
    bindSel('fHealth', 'health');

    // Quick PO Status dropdown -> triggers Guided PO Ordered Modal!
    el.querySelectorAll('[data-quick-po]').forEach(sel => {
      sel.onchange = (e) => {
        const id = Number(sel.dataset.quickPo);
        const newVal = e.target.value;
        const row = state.tracker.find(x => x.id === id);
        if (!row) return;
        row.poStatus = newVal;
        saveState();
        if (newVal.toLowerCase() === 'ordered') {
          openPoOrderedModal(row);
        } else {
          toast(`PO Status updated to ${newVal}`, 'success');
          renderTracker(el);
        }
      };
    });

    el.querySelectorAll('[data-edit-id]').forEach(btn => {
      btn.onclick = () => openEditModal(Number(btn.dataset.editId));
    });
    el.querySelectorAll('[data-del-id]').forEach(btn => {
      btn.onclick = () => {
        const id = Number(btn.dataset.delId);
        if (!confirm('Delete this tracker row?')) return;
        state.tracker = state.tracker.filter(x => x.id !== id);
        saveState();
        toast('Record deleted', 'warn');
        renderTracker(el);
      };
    });
    if (window.lucide) lucide.createIcons();
  }

  function filterSelect(id, label, items, current) {
    return `
      <select id="${id}" class="rounded-lg border border-slate-300 px-2 py-1.5 bg-white">
        <option value="ALL">${esc(label)}</option>
        ${items.map(v => `<option value="${esc(v)}" ${v === current ? 'selected' : ''}>${esc(v)}</option>`).join('')}
      </select>
    `;
  }

  function statusBadge(st) {
    const low = String(st || '').toLowerCase();
    if (low === 'completed') return `<span class="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-semibold">${esc(st)}</span>`;
    if (low === 'incomplete') return `<span class="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 font-semibold">${esc(st)}</span>`;
    if (low === 'joint activity') return `<span class="px-2 py-0.5 rounded-full bg-indigo-100 text-indigo-800 font-semibold">${esc(st)}</span>`;
    return `<span class="px-2 py-0.5 rounded-full bg-slate-100 text-slate-600">${esc(st || '-')}</span>`;
  }

  function poSelectClass(st) {
    const low = String(st || '').toLowerCase();
    if (low === 'ordered') return 'bg-emerald-100 text-emerald-800 border-emerald-300';
    if (low === 'approval pending' || low === 'not received') return 'bg-amber-100 text-amber-800 border-amber-300';
    return 'bg-slate-50 text-slate-600 border-slate-300';
  }

  // --------------------------------------------------------------------------
  // 3. ENTRY HUB — ALL 3 EXCEL MODES (FORM, TRACKER PASTE, MAIL AUTO-MAPPER)
  // --------------------------------------------------------------------------
  function renderEntryHub(el) {
    const today = new Date().toISOString().slice(0, 10);
    const allTLs = getAllTLs();
    const allSOWs = getAllSOWs();
    const enriched = A.enrichTracker(state.tracker);
    const openCount = new Set(enriched.filter(r => r.siteStatus === 'Open' && A.isValidLinkId(r.linkId)).map(r => r.siteKey)).size;
    const compCount = A.buildUniqueCompletedByTL(enriched, 'ALL').grand.uniqueSites;
    const lastDate = enriched.map(r => r.date).filter(Boolean).sort().slice(-1)[0] || today;

    el.innerHTML = `
      <!-- Entry Hub KPI Strip (Mirrors Excel Entry_Hub Row 4-5) -->
      <div class="grid grid-cols-2 sm:grid-cols-5 gap-3 text-xs">
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500 font-semibold">ENTRIES IN TRACKER</div><div class="text-lg font-extrabold font-mono text-slate-900">${state.tracker.length}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500 font-semibold">LAST ENTRY DATE</div><div class="text-lg font-extrabold font-mono text-[#004b8d]">${A.formatDisplayDate(lastDate)}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500 font-semibold">NEXT TRACKER ROW</div><div class="text-lg font-extrabold font-mono text-slate-900">#${state.tracker.length + 3}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500 font-semibold">OPEN SITES</div><div class="text-lg font-extrabold font-mono text-amber-600">${openCount}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500 font-semibold">UNIQUE COMPLETED</div><div class="text-lg font-extrabold font-mono text-emerald-700">${compCount}</div></div>
      </div>

      <!-- Mode Switcher (Option 1, Option 2, Option 3) -->
      <div class="flex flex-wrap gap-2 bg-white p-2 rounded-2xl border border-slate-200 shadow-xs text-xs">
        <button data-entry-tab="form" class="px-4 py-2 rounded-xl font-bold transition ${entrySubTab === 'form' ? 'bg-[#0f172a] text-white shadow' : 'text-slate-700 hover:bg-slate-100'}">
          Option 1 — Guided Form & Joint Sync
        </button>
        <button data-entry-tab="mail" class="px-4 py-2 rounded-xl font-bold transition ${entrySubTab === 'mail' ? 'bg-[#004b8d] text-white shadow' : 'text-slate-700 hover:bg-slate-100'}">
          Option 2 — Mail Table Auto-Mapper (Jazz Centre / CMPak South / Jazz South)
        </button>
        <button data-entry-tab="bulk" class="px-4 py-2 rounded-xl font-bold transition ${entrySubTab === 'bulk' ? 'bg-emerald-700 text-white shadow' : 'text-slate-700 hover:bg-slate-100'}">
          Option 3 — Paste Tracker Format (Rows A:T)
        </button>
      </div>

      ${entrySubTab === 'form' ? `
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-5 py-3.5 flex flex-wrap items-center justify-between gap-2">
            <div>
              <div class="font-bold text-sm">OPTION 1 — FULL FORM ENTRY (All Excel Tracker Fields + Auto-Filled Green Preview)</div>
              <div class="text-[11px] text-sky-300">Supports Leave / Monthly Off / Weekly Off / Sunday Off, Delay Reasons, Blocker Owners, Planned/Target Dates & Joint TL Sync</div>
            </div>
            <div id="enAutoPreview" class="text-[11px] px-3 py-1.5 rounded-lg bg-emerald-900/70 border border-emerald-500/40 text-emerald-200 font-mono">
              Auto: Select TL to preview Project / Region / NEID / Day
            </div>
          </div>
          <form id="entryForm" class="p-5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Team Lead (TL) *</label>
              <select id="enTL" required class="w-full rounded-lg border border-amber-300 bg-amber-50/40 px-3 py-2">
                <option value="">-- Select Team Lead --</option>
                ${allTLs.map(t => `<option value="${esc(t)}">${esc(t)}</option>`).join('')}
              </select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Date *</label>
              <input id="enDate" type="date" value="${today}" required class="w-full rounded-lg border border-amber-300 bg-amber-50/40 px-3 py-2" />
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">SOW *</label>
              <select id="enSOW" required class="w-full rounded-lg border border-amber-300 bg-amber-50/40 px-3 py-2">
                ${allSOWs.map(s => `<option value="${esc(s)}" ${s === 'New Link' ? 'selected' : ''}>${esc(s)}</option>`).join('')}
                <option value="__CUSTOM__">+ Add Custom SOW...</option>
              </select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Link_ID / Site *</label>
              <input id="enLink" required placeholder="e.g. KHI9035-KHI0075 or Leave / Monthly Off" class="w-full rounded-lg border border-amber-300 bg-amber-50/40 px-3 py-2 font-mono" />
            </div>

            <div>
              <label class="block font-semibold text-emerald-700 mb-1">Project (Auto)</label>
              <input id="enProj" placeholder="Auto (Jazz / CMPak)" class="w-full rounded-lg border border-emerald-300 bg-emerald-50/50 px-3 py-2" />
            </div>
            <div>
              <label class="block font-semibold text-emerald-700 mb-1">Region (Auto)</label>
              <input id="enReg" placeholder="Auto (South / Center)" class="w-full rounded-lg border border-emerald-300 bg-emerald-50/50 px-3 py-2" />
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">UID (Activity Code)</label>
              <input id="enUID" placeholder="South-37012 / C3-20439 / N/A" class="w-full rounded-lg border border-slate-300 px-3 py-2 font-mono" />
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">PID-A</label>
              <input id="enPID" placeholder="P-205273" class="w-full rounded-lg border border-slate-300 px-3 py-2 font-mono" />
            </div>

            <div>
              <label class="block font-semibold text-slate-600 mb-1">Attendance</label>
              <select id="enAtt" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.ATTENDANCE_OPTIONS.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Work Status</label>
              <select id="enWork" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.WORK_STATUS_OPTIONS.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Activity Status</label>
              <select id="enAct" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.ACTIVITY_STATUS_OPTIONS.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Delay Reason</label>
              <select id="enDelay" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.DELAY_REASONS.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>

            <div>
              <label class="block font-semibold text-slate-600 mb-1">PO No.</label>
              <input id="enPONo" placeholder="8300018453 or PO Pending" class="w-full rounded-lg border border-slate-300 px-3 py-2 font-mono" />
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">PO Status</label>
              <select id="enPOSt" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.PO_STATUS_OPTIONS.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">PO Amount (PKR)</label>
              <input id="enPOAmt" type="number" min="0" value="0" class="w-full rounded-lg border border-slate-300 px-3 py-2 font-mono" />
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">GR Number</label>
              <input id="enGRNo" placeholder="-" class="w-full rounded-lg border border-slate-300 px-3 py-2 font-mono" />
            </div>

            <div>
              <label class="block font-semibold text-slate-600 mb-1">GR Status / Trigger %</label>
              <select id="enGRSt" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.GR_STATUS_OPTIONS.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Blocker Owner</label>
              <select id="enBlocker" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.BLOCKER_OWNERS.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Invoice Status</label>
              <select id="enInvoice" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">${A.INVOICE_STATUSES.map(o => `<option>${esc(o)}</option>`).join('')}</select>
            </div>
            <div>
              <label class="block font-semibold text-indigo-700 mb-1">Joint / Support TL</label>
              <select id="enJointTL" class="w-full rounded-lg border border-indigo-300 bg-indigo-50/40 px-3 py-2">
                <option value="">-- None --</option>
                ${allTLs.map(t => `<option value="${esc(t)}">${esc(t)}</option>`).join('')}
              </select>
            </div>

            <div>
              <label class="block font-semibold text-slate-600 mb-1">Planned Date</label>
              <input id="enPlanned" type="date" class="w-full rounded-lg border border-slate-300 px-3 py-2" />
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Target Date</label>
              <input id="enTarget" type="date" class="w-full rounded-lg border border-slate-300 px-3 py-2" />
            </div>
            <div class="sm:col-span-2">
              <label class="block font-semibold text-slate-600 mb-1">Remarks</label>
              <input id="enRem" placeholder="Link done, QA data collected, EHS/Access remarks..." class="w-full rounded-lg border border-slate-300 px-3 py-2" />
            </div>

            <div class="sm:col-span-2 lg:col-span-4 flex flex-wrap items-center justify-between gap-3 pt-3 border-t border-slate-200">
              <div class="flex flex-wrap items-center gap-4">
                <label class="flex items-center gap-2 text-indigo-800 font-medium cursor-pointer">
                  <input id="enSyncJoint" type="checkbox" checked class="rounded accent-indigo-600" />
                  <span>Auto-sync paired <strong>Joint Activity</strong> row for Support TL</span>
                </label>
                <button type="button" id="enPresetLeave" class="px-2.5 py-1 rounded-lg bg-amber-100 hover:bg-amber-200 text-amber-900 font-semibold">Quick Fill: Leave / Off</button>
                <button type="button" id="enPresetIdle" class="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold">Quick Fill: Idle</button>
              </div>
              <button type="submit" class="px-5 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold shadow flex items-center gap-2">
                <i data-lucide="check" class="w-4 h-4"></i> Add to Tracker
              </button>
            </div>
          </form>
        </div>
      ` : entrySubTab === 'mail' ? `
        <!-- OPTION 2: MAIL TABLE AUTO-MAPPER (EXACT EXCEL ENTRY_HUB ROW 46-67 REPLICA) -->
        <div class="space-y-4">
          <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
            <div class="bg-[#004b8d] text-white px-5 py-3.5">
              <div class="font-bold text-sm">MAIL TABLE &rarr; AUTO-MAPPED TRACKER ROWS (Jazz Centre / CMPak South / Jazz South)</div>
              <div class="text-[11px] text-sky-200">Paste email plan rows directly from Outlook/Excel — auto-detects format, expands short TL names (e.g. "M Nazim" &rarr; "Muhammad Nazim"), checks duplicates & maps to Tracker</div>
            </div>
            <div class="p-5 space-y-4 text-xs">
              <div class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
                <div>
                  <label class="block font-semibold text-slate-600 mb-1">Working Date</label>
                  <input id="mmDate" type="date" value="${esc(mailDefaults.workingDate)}" class="w-full rounded-lg border border-slate-300 px-2.5 py-1.5" />
                </div>
                <div>
                  <label class="block font-semibold text-slate-600 mb-1">Attendance</label>
                  <select id="mmAtt" class="w-full rounded-lg border border-slate-300 px-2.5 py-1.5 bg-white">${A.ATTENDANCE_OPTIONS.map(o => `<option ${o === mailDefaults.attendance ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
                </div>
                <div>
                  <label class="block font-semibold text-slate-600 mb-1">Work Status</label>
                  <select id="mmWork" class="w-full rounded-lg border border-slate-300 px-2.5 py-1.5 bg-white">${A.WORK_STATUS_OPTIONS.map(o => `<option ${o === mailDefaults.workStatus ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
                </div>
                <div>
                  <label class="block font-semibold text-slate-600 mb-1">Activity Status</label>
                  <select id="mmAct" class="w-full rounded-lg border border-slate-300 px-2.5 py-1.5 bg-white">${A.ACTIVITY_STATUS_OPTIONS.map(o => `<option ${o === mailDefaults.activityStatus ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
                </div>
                <div>
                  <label class="block font-semibold text-slate-600 mb-1">Default PO Status</label>
                  <select id="mmPOSt" class="w-full rounded-lg border border-slate-300 px-2.5 py-1.5 bg-white">${A.PO_STATUS_OPTIONS.map(o => `<option ${o === mailDefaults.defaultPoStatus ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
                </div>
                <div>
                  <label class="block font-semibold text-[#004b8d] mb-1">Mail Format</label>
                  <select id="mmFormat" class="w-full rounded-lg border border-sky-400 bg-sky-50 px-2.5 py-1.5 font-semibold">
                    ${['Auto', 'Jazz Centre', 'CMPak South', 'Jazz South'].map(f => `<option ${f === mailDefaults.mailFormat ? 'selected' : ''}>${esc(f)}</option>`).join('')}
                  </select>
                </div>
              </div>

              <div class="text-[11px] text-slate-500 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 font-mono">
                Format Maps: <strong>Jazz Centre</strong> (TL=C11, SOW=C8, Link=C3, PID=C6, PO=C5, UID=C1) •
                <strong>CMPak South</strong> (TL=C13, SOW=C10, Date=C1, Link=C7, PID=C9, PO=C8) •
                <strong>Jazz South</strong> (TL=C10, SOW=C7, Date=C13, Link=C4, PID=C6, PO=C5, UID=C1)
              </div>

              <textarea id="mmPasteBox" rows="6" placeholder="Paste email table rows directly from Outlook or Excel (Tab-separated)..." class="w-full rounded-lg border border-slate-300 p-3 font-mono text-[11px] focus:ring-2 focus:ring-sky-500 outline-none">${esc(mailDefaults.rawText)}</textarea>

              <div class="flex flex-wrap items-center justify-between gap-2">
                <button id="mmClearBtn" class="px-3 py-2 rounded-lg border border-slate-300 hover:bg-slate-100 font-semibold text-slate-700">Clear Paste Zone</button>
                <button id="mmParseBtn" class="px-5 py-2 rounded-xl bg-[#004b8d] hover:bg-sky-800 text-white font-bold shadow">Auto-Map & Preview Rows</button>
              </div>
            </div>
          </div>

          ${mailPreview && mailPreview.rows.length ? `
            <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
              <div class="bg-emerald-900 text-white px-5 py-3 flex flex-wrap items-center justify-between gap-2 text-xs">
                <div>
                  <span class="font-bold">AUTO-MAPPED OUTPUT PREVIEW (${mailPreview.rows.length} rows)</span>
                  <span class="ml-2 px-2 py-0.5 rounded bg-emerald-700 font-mono">Detected: ${esc(mailPreview.detectedFormat)} | Using: ${esc(mailPreview.usedFormat)}</span>
                </div>
                <button id="mmCommitBtn" class="px-4 py-1.5 rounded-lg bg-white text-emerald-900 hover:bg-emerald-50 font-bold shadow">
                  Commit ${mailPreview.rows.filter(r => r.statusCheck === 'OK').length} OK Row(s) to Tracker
                </button>
              </div>
              <div class="overflow-x-auto">
                <table class="w-full text-xs text-left">
                  <thead class="bg-[#004b8d] text-white">
                    <tr>
                      <th class="px-2 py-2">#</th>
                      <th class="px-2 py-2">Status</th>
                      <th class="px-2 py-2">TL (Auto-Resolved)</th>
                      <th class="px-2 py-2">Proj / Reg</th>
                      <th class="px-2 py-2">Date</th>
                      <th class="px-2 py-2">SOW</th>
                      <th class="px-2 py-2">Link_ID</th>
                      <th class="px-2 py-2">PID-A</th>
                      <th class="px-2 py-2">PO No.</th>
                      <th class="px-2 py-2">UID</th>
                      <th class="px-2 py-2">Delay Reason</th>
                      <th class="px-2 py-2">Remarks (Editable)</th>
                    </tr>
                  </thead>
                  <tbody class="divide-y divide-slate-200">
                    ${mailPreview.rows.map((mr, idx) => `
                      <tr class="${mr.statusCheck === 'OK' ? 'bg-white' : 'bg-amber-50'}">
                        <td class="px-2 py-1.5">${mr.rowNum}</td>
                        <td class="px-2 py-1.5 whitespace-nowrap">
                          <span class="px-2 py-0.5 rounded font-bold ${mr.statusCheck === 'OK' ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-700'}">${esc(mr.statusCheck)}</span>
                        </td>
                        <td class="px-2 py-1.5 font-semibold">${esc(mr.tl)}${mr.rawTL && mr.rawTL !== mr.tl ? ` <span class="text-[10px] text-slate-400">(${esc(mr.rawTL)})</span>` : ''}</td>
                        <td class="px-2 py-1.5">${esc(mr.project)} / ${esc(mr.region)}</td>
                        <td class="px-2 py-1.5 font-mono">${A.formatDisplayDate(mr.date)}</td>
                        <td class="px-2 py-1.5">${esc(mr.sow)}</td>
                        <td class="px-2 py-1.5 font-mono font-semibold text-[#004b8d]">${esc(mr.linkId)}</td>
                        <td class="px-2 py-1.5 font-mono">${esc(mr.pidA || '-')}</td>
                        <td class="px-2 py-1.5 font-mono">${esc(mr.poNo)}</td>
                        <td class="px-2 py-1.5 font-mono">${esc(mr.uid)}</td>
                        <td class="px-2 py-1.5">
                          <select data-mm-delay="${idx}" class="rounded border border-amber-300 bg-amber-50 px-1.5 py-1 text-[11px]">
                            ${A.DELAY_REASONS.map(d => `<option ${d === mr.delayReason ? 'selected' : ''}>${esc(d)}</option>`).join('')}
                          </select>
                        </td>
                        <td class="px-2 py-1.5">
                          <input data-mm-rem="${idx}" value="${esc(mr.remarks)}" placeholder="Add remark..." class="w-40 rounded border border-amber-300 bg-amber-50 px-2 py-1 text-[11px]" />
                        </td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>
              </div>
            </div>
          ` : ''}
        </div>
      ` : `
        <!-- OPTION 3: PASTE TRACKER FORMAT (ROWS A:T) -->
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-emerald-800 text-white px-5 py-3.5">
            <div class="font-bold text-sm">OPTION 3 — BULK PASTE IN TRACKER FORMAT (Tab-Separated Columns A to T)</div>
            <div class="text-[11px] text-emerald-200">Supports full Tracker format (A:T) OR compact 10-column paste (TL | SOW | Date | Link_ID | PID | PO No | Act Status | PO Status | PO Amt | Remarks). Automatically expands short TL names.</div>
          </div>
          <div class="p-5 space-y-3 text-xs">
            <textarea id="bulkPasteBox" rows="10" placeholder="Paste rows copied directly from Excel Tracker or Mapped Output..." class="w-full rounded-lg border border-slate-300 p-3 font-mono text-[11px] focus:ring-2 focus:ring-emerald-500 outline-none"></textarea>
            <div class="flex items-center justify-between">
              <span class="text-slate-500">Auto-resolves TL names, Project, Region & NEID per row</span>
              <button id="bulkCommitBtn" class="px-5 py-2.5 rounded-xl bg-emerald-700 hover:bg-emerald-800 text-white font-bold shadow">
                Commit Bulk Rows to Tracker
              </button>
            </div>
          </div>
        </div>
      `}
    `;

    // Bind mode tabs
    el.querySelectorAll('[data-entry-tab]').forEach(b => {
      b.onclick = () => { entrySubTab = b.dataset.entryTab; renderEntryHub(el); };
    });

    if (entrySubTab === 'form') {
      const updateAutoPreview = () => {
        const tl = document.getElementById('enTL').value.trim();
        const def = A.TL_DEFAULTS[tl];
        if (def) {
          document.getElementById('enProj').value = def.project;
          document.getElementById('enReg').value = def.region;
        }
        const dt = document.getElementById('enDate').value;
        const lk = document.getElementById('enLink').value.trim();
        const proj = document.getElementById('enProj').value || (def ? def.project : '-');
        const reg = document.getElementById('enReg').value || (def ? def.region : '-');
        const neid = A.deriveNEID(lk) || '-';
        const dm = A.getDayMonth(dt) || '-';
        document.getElementById('enAutoPreview').textContent = `Auto: ${proj} | ${reg} | NEID: ${neid} | ${dm}`;
      };

      document.getElementById('enTL').onchange = updateAutoPreview;
      document.getElementById('enDate').onchange = updateAutoPreview;
      document.getElementById('enLink').oninput = updateAutoPreview;

      document.getElementById('enSOW').onchange = (e) => {
        if (e.target.value === '__CUSTOM__') {
          const custom = prompt('Enter new SOW name:');
          if (custom && custom.trim()) {
            const val = custom.trim();
            const opt = document.createElement('option');
            opt.value = val;
            opt.textContent = val;
            e.target.insertBefore(opt, e.target.lastElementChild);
            e.target.value = val;
          } else {
            e.target.value = 'New Link';
          }
        }
      };

      document.getElementById('enPresetLeave').onclick = () => {
        document.getElementById('enSOW').value = 'Nil';
        document.getElementById('enLink').value = 'Leave';
        document.getElementById('enAtt').value = 'Leave';
        document.getElementById('enWork').value = 'Nil';
        document.getElementById('enAct').value = 'Nil';
        document.getElementById('enPOSt').value = 'N/A';
        document.getElementById('enRem').value = 'On Approved Leave';
        updateAutoPreview();
      };
      document.getElementById('enPresetIdle').onclick = () => {
        document.getElementById('enSOW').value = 'Nil';
        document.getElementById('enLink').value = 'Idle';
        document.getElementById('enAtt').value = 'Present';
        document.getElementById('enWork').value = 'Idle';
        document.getElementById('enAct').value = 'Nil';
        document.getElementById('enPOSt').value = 'N/A';
        document.getElementById('enRem').value = 'Team Idle';
        updateAutoPreview();
      };

      document.getElementById('entryForm').onsubmit = (e) => {
        e.preventDefault();
        const tl = document.getElementById('enTL').value.trim();
        const def = A.TL_DEFAULTS[tl] || { project: 'Jazz', region: 'South' };
        const nextId = state.tracker.reduce((m, r) => Math.max(m, r.id || 0), 0) + 1;
        const linkId = document.getElementById('enLink').value.trim();
        const jointTL = document.getElementById('enJointTL').value.trim();
        const poStatus = document.getElementById('enPOSt').value;

        const newRow = {
          id: nextId,
          tl,
          project: document.getElementById('enProj').value.trim() || def.project,
          region: document.getElementById('enReg').value.trim() || def.region,
          sow: document.getElementById('enSOW').value.trim(),
          date: document.getElementById('enDate').value,
          linkId,
          neid: A.deriveNEID(linkId),
          pidA: document.getElementById('enPID').value.trim(),
          poNo: document.getElementById('enPONo').value.trim() || (A.isValidLinkId(linkId) ? 'PO Pending' : 'Nil'),
          uid: document.getElementById('enUID').value.trim() || 'N/A',
          attendance: document.getElementById('enAtt').value,
          workStatus: document.getElementById('enWork').value,
          activityStatus: document.getElementById('enAct').value,
          remarks: document.getElementById('enRem').value.trim(),
          delayReason: document.getElementById('enDelay').value,
          poStatus,
          grNumber: document.getElementById('enGRNo').value.trim() || '-',
          grStatus: document.getElementById('enGRSt').value,
          poAmount: Number(document.getElementById('enPOAmt').value) || 0,
          blockerOwner: document.getElementById('enBlocker').value,
          plannedDate: document.getElementById('enPlanned').value,
          targetDate: document.getElementById('enTarget').value,
          jointTL,
          invoiceStatus: document.getElementById('enInvoice').value,
          poCreationDate: poStatus === 'Ordered' ? new Date().toISOString().slice(0, 10) : ''
        };

        state.tracker.push(newRow);
        if (jointTL && jointTL.toLowerCase() !== tl.toLowerCase() && document.getElementById('enSyncJoint').checked) {
          const jDef = A.TL_DEFAULTS[jointTL] || { project: newRow.project, region: newRow.region };
          state.tracker.push({
            ...newRow,
            id: nextId + 1,
            tl: jointTL,
            project: jDef.project,
            region: jDef.region,
            activityStatus: 'Joint Activity',
            jointTL: tl,
            poAmount: 0,
            remarks: `[Joint Sync with ${tl}] ${newRow.remarks}`.trim()
          });
        }

        saveState();
        populateDatalists();
        toast(`Added ${linkId} for ${tl}${jointTL ? ` + synced Joint TL ${jointTL}` : ''}!`, 'success');
        document.getElementById('enLink').value = '';
        document.getElementById('enPID').value = '';
        document.getElementById('enPONo').value = '';
        document.getElementById('enUID').value = '';
        document.getElementById('enRem').value = '';
        document.getElementById('enJointTL').value = '';
        if (poStatus === 'Ordered' && newRow.poAmount === 0) openPoOrderedModal(newRow);
        else renderEntryHub(el);
      };
    } else if (entrySubTab === 'mail') {
      document.getElementById('mmParseBtn').onclick = () => {
        mailDefaults = {
          workingDate: document.getElementById('mmDate').value,
          attendance: document.getElementById('mmAtt').value,
          workStatus: document.getElementById('mmWork').value,
          activityStatus: document.getElementById('mmAct').value,
          defaultPoStatus: document.getElementById('mmPOSt').value,
          mailFormat: document.getElementById('mmFormat').value,
          rawText: document.getElementById('mmPasteBox').value
        };
        if (!mailDefaults.rawText.trim()) return toast('Paste mail table rows first.', 'warn');
        mailPreview = A.parseMailTable(mailDefaults.rawText, mailDefaults.mailFormat, mailDefaults, state.tracker);
        toast(`Auto-mapped ${mailPreview.rows.length} row(s) using ${mailPreview.usedFormat} format!`, 'success');
        renderEntryHub(el);
      };
      document.getElementById('mmClearBtn').onclick = () => {
        mailDefaults.rawText = '';
        mailPreview = null;
        renderEntryHub(el);
      };
      el.querySelectorAll('[data-mm-delay]').forEach(s => {
        s.onchange = () => { if (mailPreview) mailPreview.rows[Number(s.dataset.mmDelay)].delayReason = s.value; };
      });
      el.querySelectorAll('[data-mm-rem]').forEach(inp => {
        inp.oninput = () => { if (mailPreview) mailPreview.rows[Number(inp.dataset.mmRem)].remarks = inp.value; };
      });
      const commitBtn = document.getElementById('mmCommitBtn');
      if (commitBtn) {
        commitBtn.onclick = () => {
          const okRows = mailPreview.rows.filter(r => r.statusCheck === 'OK');
          if (!okRows.length) return toast('No OK rows to commit (check duplicates or TL names).', 'warn');
          let nextId = state.tracker.reduce((m, r) => Math.max(m, r.id || 0), 0) + 1;
          okRows.forEach(mr => {
            state.tracker.push({
              id: nextId++, tl: mr.tl, project: mr.project, region: mr.region, sow: mr.sow,
              date: mr.date, linkId: mr.linkId, neid: mr.neid, pidA: mr.pidA, poNo: mr.poNo,
              uid: mr.uid, attendance: mr.attendance, workStatus: mr.workStatus,
              activityStatus: mr.activityStatus, remarks: mr.remarks, delayReason: mr.delayReason,
              poStatus: mr.poStatus, grNumber: mr.grNumber, grStatus: mr.grStatus, poAmount: mr.poAmount,
              blockerOwner: 'N/A', plannedDate: '', targetDate: '', jointTL: '', invoiceStatus: 'Not Invoiced', poCreationDate: ''
            });
          });
          saveState();
          populateDatalists();
          mailPreview = null;
          mailDefaults.rawText = '';
          toast(`Committed ${okRows.length} auto-mapped row(s) to Tracker!`, 'success');
          switchTab('tracker');
        };
      }
    } else if (entrySubTab === 'bulk') {
      document.getElementById('bulkCommitBtn').onclick = () => {
        const txt = document.getElementById('bulkPasteBox').value.trim();
        if (!txt) return toast('Paste tab-separated rows first.', 'warn');
        const lines = txt.split(/\r?\n/).filter(l => l.trim());
        let nextId = state.tracker.reduce((m, r) => Math.max(m, r.id || 0), 0) + 1;
        let added = 0;

        lines.forEach(line => {
          const cols = line.split('\t').map(s => s.trim());
          if (cols.length < 4 || !cols[0]) return;
          const isFullAT = cols.length >= 16;
          const resolved = A.resolveTLName(cols[0]);
          const tl = resolved.name;
          const def = A.TL_DEFAULTS[tl] || { project: 'Jazz', region: 'South' };

          if (isFullAT) {
            state.tracker.push({
              id: nextId++, tl, project: cols[1] || def.project, region: cols[2] || def.region,
              sow: cols[3] || 'New Link', date: cols[4] || today, linkId: cols[6] || '',
              neid: cols[7] || A.deriveNEID(cols[6] || ''), pidA: cols[8] || '', poNo: cols[9] || 'PO Pending',
              uid: cols[10] || 'N/A', attendance: cols[11] || 'Present', workStatus: cols[12] || 'WD',
              activityStatus: cols[13] || 'Completed', remarks: cols[14] || '', delayReason: cols[15] || 'N/A',
              poStatus: cols[16] || 'Not Received', grNumber: cols[17] || '-', grStatus: cols[18] || 'Not Triggered',
              poAmount: Number(String(cols[19] || '0').replace(/,/g, '')) || 0,
              blockerOwner: 'N/A', plannedDate: '', targetDate: '', jointTL: '', invoiceStatus: 'Not Invoiced', poCreationDate: ''
            });
          } else {
            state.tracker.push({
              id: nextId++, tl, project: def.project, region: def.region,
              sow: cols[1] || 'New Link', date: cols[2] || today, linkId: cols[3] || '',
              neid: A.deriveNEID(cols[3] || ''), pidA: cols[4] || '', poNo: cols[5] || 'PO Pending',
              uid: 'N/A', attendance: 'Present', workStatus: 'WD',
              activityStatus: cols[6] || 'Completed', poStatus: cols[7] || 'Not Received',
              poAmount: Number(String(cols[8] || '0').replace(/,/g, '')) || 0, remarks: cols[9] || '',
              delayReason: 'N/A', grNumber: '-', grStatus: 'Not Triggered',
              blockerOwner: 'N/A', plannedDate: '', targetDate: '', jointTL: '', invoiceStatus: 'Not Invoiced', poCreationDate: ''
            });
          }
          added++;
        });

        if (added > 0) {
          saveState();
          populateDatalists();
          document.getElementById('bulkPasteBox').value = '';
          toast(`Committed ${added} bulk row(s) to Tracker!`, 'success');
          switchTab('tracker');
        } else {
          toast('Could not parse rows. Make sure columns are Tab-separated.', 'error');
        }
      };
    }
    if (window.lucide) lucide.createIcons();
  }

  // --------------------------------------------------------------------------
  // 4. TL PO PERFORMANCE & PAYMENT ORDERS (MIRRORS STANDALONE TL WORKBOOK)
  // --------------------------------------------------------------------------
  function renderTLPO(el) {
    const enriched = A.enrichTracker(state.tracker);
    const months = getUniqueValues(enriched, 'month');
    const data = A.buildUniqueCompletedByTL(enriched, tlpoMonth);

    if (selectedTLDetail && !data.byTL[selectedTLDetail]) selectedTLDetail = null;

    el.innerHTML = `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3">
        <div class="flex flex-wrap items-center gap-2">
          <span class="text-xs font-semibold text-slate-600">Month Filter:</span>
          <select id="tlpoMonthSel" class="rounded-lg border border-slate-300 px-3 py-1.5 text-xs bg-white">
            <option value="ALL" ${tlpoMonth === 'ALL' ? 'selected' : ''}>All Completed</option>
            ${months.map(m => `<option value="${esc(m)}" ${m === tlpoMonth ? 'selected' : ''}>${esc(m)}</option>`).join('')}
          </select>
          <div class="flex flex-wrap gap-1 ml-2">
            <button data-tl-tab="__SUMMARY__" class="px-2.5 py-1 rounded-lg text-xs font-semibold ${!selectedTLDetail ? 'bg-[#0f172a] text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'}">Summary</button>
            ${data.tlNames.map(tl => `
              <button data-tl-tab="${esc(tl)}" class="px-2.5 py-1 rounded-lg text-xs font-semibold ${selectedTLDetail === tl ? 'bg-[#004b8d] text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'}">${esc(tl)}</button>
            `).join('')}
          </div>
        </div>
        <button id="tlpoExportBtn" class="px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold flex items-center gap-1.5 shadow">
          <i data-lucide="file-spreadsheet" class="w-4 h-4"></i>
          <span>Export Payment Orders (.xlsx)</span>
        </button>
      </div>

      ${!selectedTLDetail ? `
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-5 py-3.5 font-bold text-sm">
            PAYMENT ORDERS OF ALL UNIQUE COMPLETED SITES — EXECUTIVE SUMMARY
          </div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-[#004b8d] text-white">
                <tr>
                  <th class="px-3 py-2.5 text-center">#</th>
                  <th class="px-3 py-2.5">Team Lead (Click to Open)</th>
                  <th class="px-3 py-2.5 text-center">Unique Sites</th>
                  <th class="px-3 py-2.5 text-center">PO Ordered</th>
                  <th class="px-3 py-2.5 text-center">PO Pending</th>
                  <th class="px-3 py-2.5 text-right">Total PO Amount (PKR)</th>
                  <th class="px-3 py-2.5 text-right">Generatable Now (PKR)</th>
                  <th class="px-3 py-2.5 text-right">Balance Pending (PKR)</th>
                  <th class="px-3 py-2.5 text-right">Trigger %</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-200">
                ${data.summary.map(s => `
                  <tr data-tl-tab="${esc(s.tl)}" class="hover:bg-sky-50 cursor-pointer">
                    <td class="px-3 py-2 text-center">${s.sno}</td>
                    <td class="px-3 py-2 font-bold text-[#004b8d] underline">${esc(s.tl)}</td>
                    <td class="px-3 py-2 text-center font-semibold">${s.uniqueSites}</td>
                    <td class="px-3 py-2 text-center bg-emerald-50 font-semibold text-emerald-800">${s.poOrdered}</td>
                    <td class="px-3 py-2 text-center bg-amber-50 font-semibold text-amber-800">${s.poPending}</td>
                    <td class="px-3 py-2 text-right font-mono">${A.formatPKR(s.totalPoAmount)}</td>
                    <td class="px-3 py-2 text-right font-mono text-emerald-700 font-semibold">${A.formatPKR(s.generatableNow)}</td>
                    <td class="px-3 py-2 text-right font-mono">${A.formatPKR(s.balancePending)}</td>
                    <td class="px-3 py-2 text-right font-mono font-semibold">${A.formatPct(s.triggerPct)}</td>
                  </tr>
                `).join('')}
              </tbody>
              <tfoot class="bg-slate-100 font-bold border-t-2 border-slate-300">
                <tr>
                  <td class="px-3 py-2.5"></td>
                  <td class="px-3 py-2.5">GRAND TOTAL (ALL TLs)</td>
                  <td class="px-3 py-2.5 text-center">${data.grand.uniqueSites}</td>
                  <td class="px-3 py-2.5 text-center">${data.grand.poOrdered}</td>
                  <td class="px-3 py-2.5 text-center">${data.grand.poPending}</td>
                  <td class="px-3 py-2.5 text-right font-mono">${A.formatPKR(data.grand.totalPoAmount)}</td>
                  <td class="px-3 py-2.5 text-right font-mono text-emerald-700">${A.formatPKR(data.grand.generatableNow)}</td>
                  <td class="px-3 py-2.5 text-right font-mono">${A.formatPKR(data.grand.balancePending)}</td>
                  <td class="px-3 py-2.5 text-right font-mono">${A.formatPct(data.grand.triggerPct)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      ` : renderSingleTLTable(selectedTLDetail, data.byTL[selectedTLDetail])}
    `;

    document.getElementById('tlpoMonthSel').onchange = (e) => { tlpoMonth = e.target.value; renderTLPO(el); };
    document.getElementById('tlpoExportBtn').onclick = () => runExportTLPO(tlpoMonth);
    el.querySelectorAll('[data-tl-tab]').forEach(node => {
      node.onclick = () => {
        selectedTLDetail = node.dataset.tlTab === '__SUMMARY__' ? null : node.dataset.tlTab;
        renderTLPO(el);
      };
    });
  }

  function renderSingleTLTable(tl, items) {
    const sumPO = items.reduce((s, x) => s + x.poAmount, 0);
    const sumGen = items.reduce((s, x) => s + x.generatableNow, 0);
    const sumBal = items.reduce((s, x) => s + x.balancePending, 0);
    return `
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3.5 flex items-center justify-between">
          <div class="font-bold text-sm">PAYMENT ORDERS — ${esc(tl.toUpperCase())} (${items.length} UNIQUE COMPLETED ACTIVITIES)</div>
          <button data-tl-tab="__SUMMARY__" class="text-xs text-sky-300 hover:text-white underline">&larr; Back to Summary</button>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-2.5 py-2.5 text-center">#</th>
                <th class="px-2.5 py-2.5">Site / Link ID</th>
                <th class="px-2.5 py-2.5">SOW</th>
                <th class="px-2.5 py-2.5">Proj / Reg</th>
                <th class="px-2.5 py-2.5 text-center">Completed Date</th>
                <th class="px-2.5 py-2.5">PID</th>
                <th class="px-2.5 py-2.5">PO No.</th>
                <th class="px-2.5 py-2.5 text-center">PO Status</th>
                <th class="px-2.5 py-2.5 text-right">PO Amount</th>
                <th class="px-2.5 py-2.5">GR Number</th>
                <th class="px-2.5 py-2.5">GR Status</th>
                <th class="px-2.5 py-2.5 text-right">GR %</th>
                <th class="px-2.5 py-2.5 text-right">Generatable Now</th>
                <th class="px-2.5 py-2.5 text-right">Balance Pending</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${items.map((it, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-2.5 py-2 text-center">${it.sno}</td>
                  <td class="px-2.5 py-2 font-mono font-semibold text-[#004b8d]">${esc(it.linkId)}</td>
                  <td class="px-2.5 py-2">${esc(it.sow)}</td>
                  <td class="px-2.5 py-2">${esc(it.project)} / ${esc(it.region)}</td>
                  <td class="px-2.5 py-2 text-center font-mono">${A.formatDisplayDate(it.completedDate)}</td>
                  <td class="px-2.5 py-2 font-mono">${esc(it.pid)}</td>
                  <td class="px-2.5 py-2 font-mono">${esc(it.poNo)}</td>
                  <td class="px-2.5 py-2 text-center">
                    <span class="px-2 py-0.5 rounded font-semibold ${it.poStatus.toLowerCase() === 'ordered' ? 'bg-emerald-100 text-emerald-800' : ['approval pending','not received'].includes(it.poStatus.toLowerCase()) ? 'bg-amber-100 text-amber-800' : 'bg-slate-100 text-slate-600'}">${esc(it.poStatus)}</span>
                  </td>
                  <td class="px-2.5 py-2 text-right font-mono">${A.formatPKR(it.poAmount)}</td>
                  <td class="px-2.5 py-2 font-mono">${esc(it.grNumber)}</td>
                  <td class="px-2.5 py-2">${esc(it.grStatus)}</td>
                  <td class="px-2.5 py-2 text-right font-mono">${A.formatPct(it.grPct)}</td>
                  <td class="px-2.5 py-2 text-right font-mono text-emerald-700 font-semibold">${A.formatPKR(it.generatableNow)}</td>
                  <td class="px-2.5 py-2 text-right font-mono">${A.formatPKR(it.balancePending)}</td>
                </tr>
              `).join('')}
            </tbody>
            <tfoot class="bg-slate-100 font-bold border-t-2 border-slate-300">
              <tr>
                <td class="px-2.5 py-2.5"></td>
                <td colspan="7" class="px-2.5 py-2.5">TOTAL (${items.length} UNIQUE SITES)</td>
                <td class="px-2.5 py-2.5 text-right font-mono">${A.formatPKR(sumPO)}</td>
                <td colspan="3"></td>
                <td class="px-2.5 py-2.5 text-right font-mono text-emerald-700">${A.formatPKR(sumGen)}</td>
                <td class="px-2.5 py-2.5 text-right font-mono">${A.formatPKR(sumBal)}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    `;
  }

  // --------------------------------------------------------------------------
  // 5. PO PENDING & GR QUEUE
  // --------------------------------------------------------------------------
  function renderPOPending(el) {
    const enriched = A.enrichTracker(state.tracker);
    const pendingRows = enriched
      .filter(r => A.isValidLinkId(r.linkId) && (r.activityStatus.toLowerCase() === 'completed') &&
                   (['not received', 'approval pending', 'n/a', ''].includes(String(r.poStatus || '').toLowerCase()) || r.poAmount === 0))
      .sort((a, b) => (b.date || '').localeCompare(a.date || ''));

    el.innerHTML = `
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-amber-900 text-white px-5 py-3.5 flex flex-wrap items-center justify-between gap-2">
          <div>
            <div class="font-bold text-sm">PO Pending & Missing Amount Action Queue (${pendingRows.length} Completed Entries)</div>
            <div class="text-[11px] text-amber-200">Click "Mark Ordered" on any site to open the 5-step Guided PO & GR Modal</div>
          </div>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2.5">Date</th>
                <th class="px-3 py-2.5">Team Lead</th>
                <th class="px-3 py-2.5">Site / Link ID</th>
                <th class="px-3 py-2.5">SOW</th>
                <th class="px-3 py-2.5">PID-A</th>
                <th class="px-3 py-2.5">PO Status</th>
                <th class="px-3 py-2.5">Milestone Reminder</th>
                <th class="px-3 py-2.5 text-center">Action</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${pendingRows.map(r => `
                <tr class="hover:bg-amber-50/60">
                  <td class="px-3 py-2 font-mono">${A.formatDisplayDate(r.date)}</td>
                  <td class="px-3 py-2 font-semibold">${esc(r.tl)}</td>
                  <td class="px-3 py-2 font-mono font-semibold text-[#004b8d]">${esc(r.linkId)}</td>
                  <td class="px-3 py-2">${esc(r.sow)}</td>
                  <td class="px-3 py-2 font-mono">${esc(r.pidA || '-')}</td>
                  <td class="px-3 py-2"><span class="px-2 py-0.5 rounded bg-amber-100 text-amber-900 font-semibold">${esc(r.poStatus || 'Missing')}</span></td>
                  <td class="px-3 py-2 text-slate-600">${esc(r.reminder)}</td>
                  <td class="px-3 py-2 text-center">
                    <button data-mark-ordered="${r.id}" class="px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-semibold">
                      Mark Ordered
                    </button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    el.querySelectorAll('[data-mark-ordered]').forEach(btn => {
      btn.onclick = () => {
        const row = state.tracker.find(x => x.id === Number(btn.dataset.markOrdered));
        if (row) openPoOrderedModal(row);
      };
    });
  }

  // --------------------------------------------------------------------------
  // 6. ATTENDANCE, LEAVE, IDLE, MONTHLY OFF & MISSING DAYS MATRIX
  // --------------------------------------------------------------------------
  function renderAlerts(el) {
    const todayYm = new Date().toISOString().slice(0, 7);
    const monthsSet = new Set(state.tracker.map(r => (r.date || '').slice(0, 7)).filter(Boolean));
    monthsSet.add(todayYm);
    const months = Array.from(monthsSet).sort().reverse();
    if (!alertMonth && months.length) alertMonth = months[0];
    const data = A.buildMissingTLMatrix(state.tracker, state.tlDirectory, alertMonth, state.regionalResources);

    const cellStyle = (d) => {
      if (d === 'P') return 'bg-emerald-100 text-emerald-800 font-bold';
      if (d === 'I') return 'bg-sky-100 text-sky-800 font-bold';
      if (d === 'L') return 'bg-amber-100 text-amber-900 font-bold';
      if (d === 'MO') return 'bg-violet-100 text-violet-900 font-bold';
      if (d === 'WO') return 'bg-slate-200 text-slate-700 font-semibold';
      if (d === 'A') return 'bg-orange-100 text-orange-800 font-bold';
      if (d === 'LEFT') return 'bg-slate-100 text-slate-500 font-semibold';
      if (d === 'MISS') return 'bg-rose-100 text-rose-700 font-bold';
      return 'text-slate-300';
    };

    el.innerHTML = `
      <!-- Monthly Attendance Summary KPIs -->
      <div class="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-3 text-xs">
        <div class="bg-white rounded-xl border border-emerald-200 p-3"><div class="text-emerald-700 font-semibold">PRESENT (WD)</div><div class="text-xl font-extrabold font-mono text-emerald-700">${data.totals.present}</div></div>
        <div class="bg-white rounded-xl border border-sky-200 p-3"><div class="text-sky-700 font-semibold">IDLE</div><div class="text-xl font-extrabold font-mono text-sky-700">${data.totals.idle}</div></div>
        <div class="bg-white rounded-xl border border-amber-200 p-3"><div class="text-amber-700 font-semibold">LEAVES</div><div class="text-xl font-extrabold font-mono text-amber-700">${data.totals.leave}</div></div>
        <div class="bg-white rounded-xl border border-violet-200 p-3"><div class="text-violet-700 font-semibold">MONTHLY OFF</div><div class="text-xl font-extrabold font-mono text-violet-700">${data.totals.monthlyOff}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-600 font-semibold">WK / SUN OFF</div><div class="text-xl font-extrabold font-mono text-slate-700">${data.totals.weeklyOff}</div></div>
        <div class="bg-white rounded-xl border border-orange-200 p-3"><div class="text-orange-700 font-semibold">ABSENT</div><div class="text-xl font-extrabold font-mono text-orange-700">${data.totals.absent}</div></div>
        <div class="bg-white rounded-xl border border-rose-200 p-3"><div class="text-rose-700 font-semibold">MISSING DAYS</div><div class="text-xl font-extrabold font-mono text-rose-700">${data.totals.missing}</div></div>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3">
        <div class="flex flex-wrap items-center gap-2 text-xs">
          <span class="font-semibold text-slate-600">Select Month:</span>
          <select id="alertMonthSel" class="rounded-lg border border-slate-300 px-3 py-1.5 bg-white font-mono">
            ${months.map(m => `<option value="${esc(m)}" ${m === data.yearMonth ? 'selected' : ''}>${esc(m)}</option>`).join('')}
          </select>
          <span class="text-slate-500 ml-1">Checked through Day <strong>${data.maxDay}</strong> • <em>Click any day cell to log/update</em></span>
        </div>
        <div class="flex flex-wrap gap-2">
          <button id="alertOpenRangeBtn" class="px-3.5 py-2 rounded-lg bg-violet-700 hover:bg-violet-800 text-white text-xs font-bold flex items-center gap-1.5 shadow">
            <i data-lucide="calendar-range" class="w-3.5 h-3.5"></i> + Log Leave / Attendance Range
          </button>
          <button id="copyAlertReminder" class="px-3.5 py-2 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold flex items-center gap-1.5 shadow">
            <i data-lucide="copy" class="w-3.5 h-3.5"></i> Copy Attendance &amp; Missing Report
          </button>
        </div>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="px-4 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap gap-2 text-[11px]">
          <span class="font-semibold text-slate-600">Legend:</span>
          <span class="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold">P = Present</span>
          <span class="px-1.5 py-0.5 rounded bg-sky-100 text-sky-800 font-bold">I = Idle</span>
          <span class="px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 font-bold">L = Leave</span>
          <span class="px-1.5 py-0.5 rounded bg-violet-100 text-violet-900 font-bold">MO = Monthly Off</span>
          <span class="px-1.5 py-0.5 rounded bg-slate-200 text-slate-700 font-bold">WO = Weekly/Sun Off</span>
          <span class="px-1.5 py-0.5 rounded bg-orange-100 text-orange-800 font-bold">A = Absent</span>
          <span class="px-1.5 py-0.5 rounded bg-rose-100 text-rose-700 font-bold">MISS = Missing Activity</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-[11px] text-center border-collapse">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2 text-left sticky left-0 bg-[#004b8d] z-10">Team Lead</th>
                <th class="px-2 py-2">P</th>
                <th class="px-2 py-2">I</th>
                <th class="px-2 py-2">L</th>
                <th class="px-2 py-2">MO</th>
                <th class="px-2 py-2">A</th>
                <th class="px-2 py-2 bg-rose-900">Miss</th>
                ${Array.from({ length: 31 }, (_, i) => `<th class="px-1.5 py-2 font-mono">${i + 1}</th>`).join('')}
                <th class="px-3 py-2">Compliance</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${data.matrix.map(m => `
                <tr class="hover:bg-slate-50">
                  <td class="px-3 py-2 text-left font-bold text-slate-900 sticky left-0 bg-white border-r border-slate-200 whitespace-nowrap">${esc(m.tl)}</td>
                  <td class="px-1.5 py-2 font-mono font-bold text-emerald-700">${m.presentDays}</td>
                  <td class="px-1.5 py-2 font-mono font-semibold text-sky-700">${m.idleDays}</td>
                  <td class="px-1.5 py-2 font-mono font-semibold text-amber-800">${m.leaveDays}</td>
                  <td class="px-1.5 py-2 font-mono font-semibold text-violet-800">${m.monthlyOffDays + m.weeklyOffDays}</td>
                  <td class="px-1.5 py-2 font-mono font-semibold text-orange-700">${m.absentDays}</td>
                  <td class="px-1.5 py-2 font-mono font-extrabold ${m.missingCount > 0 ? 'text-rose-600 bg-rose-50' : 'text-slate-400'}">${m.missingCount}</td>
                  ${m.days.map((d, idx) => {
                    const dayIso = `${data.yearMonth}-${String(idx + 1).padStart(2, '0')}`;
                    const clickable = idx + 1 <= data.daysInMonth;
                    return `<td ${clickable ? `data-cell-tl="${esc(m.tl)}" data-cell-date="${dayIso}" title="Click to log Leave/Attendance for ${esc(m.tl)} on ${dayIso}"` : ''} class="px-1 py-1.5 border border-slate-100 ${clickable ? 'cursor-pointer hover:ring-2 hover:ring-[#004b8d]' : ''} ${cellStyle(d)}">${d}</td>`;
                  }).join('')}
                  <td class="px-3 py-2 whitespace-nowrap font-bold ${m.missingCount > 0 ? 'bg-rose-50 text-rose-700' : 'bg-emerald-50 text-emerald-700'}">${esc(m.compliance)}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    document.getElementById('alertMonthSel').onchange = (e) => { alertMonth = e.target.value; renderAlerts(el); };
    document.getElementById('alertOpenRangeBtn').onclick = () => openAttRangeModal('', `${data.yearMonth}-01`, 'Leave');
    el.querySelectorAll('[data-cell-tl]').forEach(td => {
      td.onclick = () => openAttRangeModal(td.dataset.cellTl, td.dataset.cellDate, 'Leave');
    });
    document.getElementById('copyAlertReminder').onclick = () => {
      const header = `ATTENDANCE, LEAVE & MISSING DAYS REPORT (${data.yearMonth}, up to Day ${data.maxDay}):\n`;
      const lines = data.matrix.map(m =>
        `• ${m.tl}: Present=${m.presentDays}, Idle=${m.idleDays}, Leave=${m.leaveDays}, M.Off=${m.monthlyOffDays + m.weeklyOffDays}, Absent=${m.absentDays}, Missing=${m.missingCount}` +
        (m.missingDays.length ? ` (Missing Days: ${m.missingDays.join(', ')})` : '')
      ).join('\n');
      navigator.clipboard?.writeText(header + lines).then(() => toast('Attendance & Missing Days report copied to Clipboard!', 'success'));
    };
  }

  // --------------------------------------------------------------------------
  // 6B. RESOURCE REPLACEMENT, LEAVE & TEAM WISE COMPOSITIONS
  // --------------------------------------------------------------------------
  function renderResources(el) {
    const list = state.regionalResources || [];
    const teams = A.buildTeamSummary(list);
    const activeCnt = list.filter(r => String(r.status || '').toLowerCase() === 'active').length;
    const leaveCnt = list.filter(r => String(r.status || '').toLowerCase().includes('leave')).length;
    const relCnt = list.filter(r => String(r.status || '').toLowerCase().includes('reliever')).length;
    const noticeLeftCnt = list.filter(r => ['on notice', 'left company'].includes(String(r.status || '').toLowerCase())).length;
    const pendCnt = list.filter(r => String(r.status || '').toLowerCase().includes('pending')).length;

    const filtered = list.filter(r => {
      if (resFilterStatus !== 'ALL' && String(r.status || '').toLowerCase() !== resFilterStatus.toLowerCase()) return false;
      if (resFilterTeam !== 'ALL' && r.team !== resFilterTeam) return false;
      if (resSearch) {
        const hay = [r.name, r.team, r.designation, r.resourceId, r.iSignum, r.phone, r.im, r.status, r.replacementFor, r.lifecycleRemarks].join(' ').toLowerCase();
        if (!hay.includes(resSearch.toLowerCase())) return false;
      }
      return true;
    });

    el.innerHTML = `
      <!-- KPI Cards -->
      <div class="grid grid-cols-2 sm:grid-cols-5 gap-3 text-xs">
        <div class="bg-white rounded-xl border border-slate-200 p-3.5"><div class="text-slate-500 font-semibold">ACTIVE RESOURCES</div><div class="text-xl font-extrabold font-mono text-emerald-700">${activeCnt}</div><div class="text-[11px] text-slate-400">${teams.length} Teams</div></div>
        <div class="bg-white rounded-xl border border-amber-200 p-3.5"><div class="text-amber-700 font-semibold">ON LEAVE (REPLACED)</div><div class="text-xl font-extrabold font-mono text-amber-700">${leaveCnt}</div></div>
        <div class="bg-white rounded-xl border border-violet-200 p-3.5"><div class="text-violet-700 font-semibold">RELIEVER / TEMP COVER</div><div class="text-xl font-extrabold font-mono text-violet-700">${relCnt}</div></div>
        <div class="bg-white rounded-xl border border-rose-200 p-3.5"><div class="text-rose-700 font-semibold">ON NOTICE / LEFT</div><div class="text-xl font-extrabold font-mono text-rose-700">${noticeLeftCnt}</div></div>
        <div class="bg-white rounded-xl border border-sky-200 p-3.5"><div class="text-sky-700 font-semibold">PENDING ERITOP ID</div><div class="text-xl font-extrabold font-mono text-[#004b8d]">${pendCnt}</div></div>
      </div>

      <!-- Team Wise Composition Grid -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3 flex flex-wrap items-center justify-between gap-2">
          <div class="font-bold text-sm">Team Wise Composition (${teams.length} Teams)</div>
          <div class="flex flex-wrap gap-2">
            <button id="openLeaveReplaceBtn" class="px-3 py-1.5 rounded-lg bg-violet-600 hover:bg-violet-500 text-white text-xs font-bold flex items-center gap-1.5 shadow">
              <i data-lucide="user-x" class="w-3.5 h-3.5"></i> Record Leave / Replacement
            </button>
            <button id="addResourceBtn" class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold flex items-center gap-1.5 shadow">
              <i data-lucide="user-plus" class="w-3.5 h-3.5"></i> Add Resource
            </button>
            <button id="copyLeaveMailBtn" class="px-3 py-1.5 rounded-lg bg-slate-700 hover:bg-slate-600 text-white text-xs font-semibold flex items-center gap-1.5">
              <i data-lucide="mail" class="w-3.5 h-3.5"></i> Copy Movement / Leave Update
            </button>
          </div>
        </div>
        <div class="p-4 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-5 gap-3 text-xs">
          ${teams.map(tm => `
            <div data-pick-team="${esc(tm.team)}" class="rounded-xl border ${resFilterTeam === tm.team ? 'border-[#004b8d] ring-2 ring-sky-200 bg-sky-50/40' : 'border-slate-200 bg-slate-50/60 hover:bg-slate-100/70'} p-3 cursor-pointer transition">
              <div class="flex items-center justify-between">
                <span class="font-extrabold text-[#004b8d]">${esc(tm.team)}</span>
                <span class="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-bold text-[10px]">${tm.active} Active</span>
              </div>
              <div class="font-bold text-slate-900 mt-1 truncate">${esc(tm.tl)}</div>
              <div class="text-[11px] text-slate-500">${esc(tm.project)} • ${esc(tm.region)} • IM: ${esc(tm.im)}</div>
              ${(tm.onLeave || tm.relievers || tm.pending) ? `
                <div class="flex flex-wrap gap-1 mt-1.5 text-[10px]">
                  ${tm.onLeave ? `<span class="px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 font-semibold">${tm.onLeave} Leave</span>` : ''}
                  ${tm.relievers ? `<span class="px-1.5 py-0.5 rounded bg-violet-100 text-violet-800 font-semibold">${tm.relievers} Reliever</span>` : ''}
                  ${tm.pending ? `<span class="px-1.5 py-0.5 rounded bg-sky-100 text-sky-800 font-semibold">${tm.pending} Pending ID</span>` : ''}
                </div>
              ` : ''}
            </div>
          `).join('')}
        </div>
      </div>

      <!-- Filter Bar + Regional Resources Directory -->
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-wrap items-center gap-2 text-xs">
        <input id="resSearchInp" value="${esc(resSearch)}" placeholder="Search Name, Team, Reliever, Resource ID, Phone, Remarks..." class="flex-1 min-w-[220px] rounded-lg border border-slate-300 px-3 py-2" />
        <select id="resTeamSel" class="rounded-lg border border-slate-300 px-3 py-2 bg-white">
          <option value="ALL">All Teams</option>
          ${teams.map(t => `<option value="${esc(t.team)}" ${resFilterTeam === t.team ? 'selected' : ''}>${esc(t.team)}</option>`).join('')}
        </select>
        <select id="resStatusSel" class="rounded-lg border border-slate-300 px-3 py-2 bg-white">
          <option value="ALL">All Lifecycle Statuses</option>
          ${A.RESOURCE_STATUSES.map(st => `<option value="${esc(st)}" ${resFilterStatus === st ? 'selected' : ''}>${esc(st)}</option>`).join('')}
        </select>
        <button id="resResetBtn" class="px-3 py-2 rounded-lg border border-slate-300 hover:bg-slate-100 font-semibold">Reset</button>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="overflow-x-auto max-h-[60vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-2.5 py-2.5">Team</th>
                <th class="px-2.5 py-2.5">Name</th>
                <th class="px-2.5 py-2.5">Designation</th>
                <th class="px-2.5 py-2.5">Proj / Reg</th>
                <th class="px-2.5 py-2.5">Res ID / iSignum</th>
                <th class="px-2.5 py-2.5">Phone</th>
                <th class="px-2.5 py-2.5">Status</th>
                <th class="px-2.5 py-2.5">Replacement / Covering For</th>
                <th class="px-2.5 py-2.5">Leave / Return</th>
                <th class="px-2.5 py-2.5">Lifecycle Remarks</th>
                <th class="px-2.5 py-2.5 text-center">Actions</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${filtered.map((r, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50/70' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-2.5 py-2 font-bold text-[#004b8d] whitespace-nowrap">${esc(r.team || '-')}</td>
                  <td class="px-2.5 py-2 font-bold text-slate-900 whitespace-nowrap">${esc(r.name)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">${esc(r.designation || '-')}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap text-slate-600">${esc(r.project)} / ${esc(r.region)}</td>
                  <td class="px-2.5 py-2 font-mono whitespace-nowrap">${esc(r.resourceId || '-')} <span class="text-slate-400">/ ${esc(r.iSignum || '-')}</span></td>
                  <td class="px-2.5 py-2 font-mono whitespace-nowrap">${esc(S.maskPhone(r.phone))}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">${resStatusBadge(r.status)}</td>
                  <td class="px-2.5 py-2 font-semibold text-violet-800 whitespace-nowrap">${esc(r.replacementFor || '-')}</td>
                  <td class="px-2.5 py-2 font-mono whitespace-nowrap text-[11px]">${r.leaveStart ? `${A.formatDisplayDate(r.leaveStart)} &rarr; ${A.formatDisplayDate(r.expectedReturn)}` : '-'}</td>
                  <td class="px-2.5 py-2 max-w-[220px] truncate" title="${esc(r.lifecycleRemarks)}">${esc(r.lifecycleRemarks || '-')}</td>
                  <td class="px-2.5 py-2 text-center whitespace-nowrap">
                    <button data-edit-res="${r.id}" class="px-2 py-1 rounded bg-sky-100 hover:bg-sky-200 text-[#004b8d] font-semibold">Edit</button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    el.querySelectorAll('[data-pick-team]').forEach(card => {
      card.onclick = () => {
        resFilterTeam = resFilterTeam === card.dataset.pickTeam ? 'ALL' : card.dataset.pickTeam;
        renderResources(el);
      };
    });
    document.getElementById('resSearchInp').oninput = (e) => {
      resSearch = e.target.value;
      renderResources(el);
      const ns = document.getElementById('resSearchInp');
      ns.focus();
      ns.setSelectionRange(ns.value.length, ns.value.length);
    };
    document.getElementById('resTeamSel').onchange = (e) => { resFilterTeam = e.target.value; renderResources(el); };
    document.getElementById('resStatusSel').onchange = (e) => { resFilterStatus = e.target.value; renderResources(el); };
    document.getElementById('resResetBtn').onclick = () => { resFilterStatus = 'ALL'; resFilterTeam = 'ALL'; resSearch = ''; renderResources(el); };
    document.getElementById('addResourceBtn').onclick = () => openResourceModal(null);
    document.getElementById('openLeaveReplaceBtn').onclick = openLeaveReplaceModal;
    document.getElementById('copyLeaveMailBtn').onclick = () => {
      const moved = list.filter(r => String(r.status || '').toLowerCase() !== 'active');
      const txt = moved.length === 0
        ? 'All Regional Resources are currently Active (0 on leave / replaced / pending).'
        : 'RESOURCE LEAVE & REPLACEMENT UPDATE:\n' + moved.map(r =>
            `• ${r.name} (${r.team}, ${r.designation}) — Status: ${r.status}` +
            (r.replacementFor ? ` | Replacement/Covering: ${r.replacementFor}` : '') +
            (r.leaveStart ? ` | Leave: ${r.leaveStart} to ${r.expectedReturn || 'TBD'}` : '') +
            (r.lifecycleRemarks ? ` | Note: ${r.lifecycleRemarks}` : '')
          ).join('\n');
      navigator.clipboard?.writeText(txt).then(() => toast('Resource Leave / Replacement summary copied!', 'success'));
    };
    el.querySelectorAll('[data-edit-res]').forEach(b => {
      b.onclick = () => {
        const res = list.find(x => x.id === Number(b.dataset.editRes));
        if (res) openResourceModal(res);
      };
    });
  }

  function resStatusBadge(st) {
    const low = String(st || '').toLowerCase();
    if (low === 'active') return `<span class="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-bold">${esc(st)}</span>`;
    if (low.includes('leave')) return `<span class="px-2 py-0.5 rounded-full bg-amber-100 text-amber-900 font-bold">${esc(st)}</span>`;
    if (low.includes('reliever')) return `<span class="px-2 py-0.5 rounded-full bg-violet-100 text-violet-900 font-bold">${esc(st)}</span>`;
    if (low.includes('notice') || low.includes('left')) return `<span class="px-2 py-0.5 rounded-full bg-rose-100 text-rose-800 font-bold">${esc(st)}</span>`;
    return `<span class="px-2 py-0.5 rounded-full bg-sky-100 text-sky-900 font-bold">${esc(st || '-')}</span>`;
  }

  // --------------------------------------------------------------------------
  // 7B. UPPER HIERARCHY & ERICSSON CONTACTS DIRECTORY
  // --------------------------------------------------------------------------
  function renderContacts(el) {
    const isUpper = contactSubTab === 'upper';
    const src = isUpper ? (state.upperHierarchy || []) : (state.ericssonContacts || []);
    const filtered = src.filter(p => {
      if (!contactSearch) return true;
      const hay = [p.name, p.designation, p.department, p.category, p.phone, p.email].join(' ').toLowerCase();
      return hay.includes(contactSearch.toLowerCase());
    });

    el.innerHTML = `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3 text-xs">
        <div class="flex items-center gap-2">
          <button data-con-tab="upper" class="px-4 py-2 rounded-xl font-bold ${isUpper ? 'bg-[#0f172a] text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'}">Netkom Upper Hierarchy (${(state.upperHierarchy || []).length})</button>
          <button data-con-tab="ericsson" class="px-4 py-2 rounded-xl font-bold ${!isUpper ? 'bg-[#004b8d] text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'}">Ericsson Contacts (${(state.ericssonContacts || []).length})</button>
        </div>
        <input id="conSearch" value="${esc(contactSearch)}" placeholder="Search Name, Designation, Department, Email, Phone..." class="flex-1 min-w-[220px] max-w-md rounded-lg border border-slate-300 px-3 py-2" />
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="overflow-x-auto max-h-[65vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2.5">#</th>
                <th class="px-3 py-2.5">Name</th>
                <th class="px-3 py-2.5">Designation</th>
                <th class="px-3 py-2.5">Department</th>
                <th class="px-3 py-2.5">Phone</th>
                <th class="px-3 py-2.5">Email</th>
                <th class="px-3 py-2.5 text-center">Status</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${filtered.map((p, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-3 py-2 text-slate-400">${i + 1}</td>
                  <td class="px-3 py-2 font-bold text-slate-900">${esc(p.name)}</td>
                  <td class="px-3 py-2">${esc(p.designation || '-')}</td>
                  <td class="px-3 py-2 text-slate-600">${esc(p.department || '-')}</td>
                  <td class="px-3 py-2 font-mono whitespace-pre-line">${esc(S.maskPhone(p.phone))}</td>
                  <td class="px-3 py-2 font-mono text-[#004b8d]">${p.email ? `<a href="mailto:${esc(p.email)}" class="underline">${esc(S.maskEmail(p.email))}</a>` : '-'}</td>
                  <td class="px-3 py-2 text-center"><span class="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-semibold">${esc(p.status || 'Active')}</span></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    el.querySelectorAll('[data-con-tab]').forEach(b => {
      b.onclick = () => { contactSubTab = b.dataset.conTab; renderContacts(el); };
    });
    document.getElementById('conSearch').oninput = (e) => {
      contactSearch = e.target.value;
      renderContacts(el);
      const ns = document.getElementById('conSearch');
      ns.focus();
      ns.setSelectionRange(ns.value.length, ns.value.length);
    };
  }

  // --------------------------------------------------------------------------
  // 7. ASP MASTER ROSTER
  // --------------------------------------------------------------------------
  function renderRoster(el) {
    const teams = getUniqueValues(state.aspRoster, 'team');
    const filtered = state.aspRoster.filter(p => {
      if (rosterTeam !== 'ALL' && p.team !== rosterTeam) return false;
      if (rosterSearch) {
        const hay = [p.employeeName, p.resourceId, p.iSignum, p.mobile, p.team, p.im, p.role, p.region, p.project].join(' ').toLowerCase();
        if (!hay.includes(rosterSearch.toLowerCase())) return false;
      }
      return true;
    });

    el.innerHTML = `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3">
        <div class="flex flex-wrap items-center gap-2 flex-1">
          <input id="rosSearch" value="${esc(rosterSearch)}" placeholder="Search Name, Resource ID, iSignum, Mobile, IM..." class="flex-1 min-w-[220px] rounded-lg border border-slate-300 px-3 py-2 text-xs" />
          <select id="rosTeam" class="rounded-lg border border-slate-300 px-3 py-2 text-xs bg-white">
            <option value="ALL">All Teams (${state.aspRoster.length})</option>
            ${teams.map(t => `<option value="${esc(t)}" ${t === rosterTeam ? 'selected' : ''}>${esc(t)}</option>`).join('')}
          </select>
        </div>
        <div class="text-xs text-slate-600">Showing <strong>${filtered.length}</strong> ASP resources</div>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="overflow-x-auto max-h-[65vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2.5">Team</th>
                <th class="px-3 py-2.5">Proj / Reg</th>
                <th class="px-3 py-2.5">IM</th>
                <th class="px-3 py-2.5">Role</th>
                <th class="px-3 py-2.5">Resource ID</th>
                <th class="px-3 py-2.5">Employee Name</th>
                <th class="px-3 py-2.5">iSignum</th>
                <th class="px-3 py-2.5">Mobile</th>
                <th class="px-3 py-2.5">National ID</th>
                <th class="px-3 py-2.5 text-center">TL?</th>
                <th class="px-3 py-2.5 text-center">Status</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${filtered.map((p, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-3 py-2 font-semibold">${esc(p.team || '-')}</td>
                  <td class="px-3 py-2">${esc(p.project)} / ${esc(p.region)}</td>
                  <td class="px-3 py-2">${esc(p.im || '-')}</td>
                  <td class="px-3 py-2">${esc(p.role || p.jobRoles)}</td>
                  <td class="px-3 py-2 font-mono">${esc(p.resourceId)}</td>
                  <td class="px-3 py-2 font-bold text-slate-900">${esc(p.employeeName)}</td>
                  <td class="px-3 py-2 font-mono text-[#004b8d]">${esc(p.iSignum)}</td>
                  <td class="px-3 py-2 font-mono">${esc(S.maskPhone(p.mobile))}</td>
                  <td class="px-3 py-2 font-mono">${esc(S.maskNationalId(p.nationalId))}</td>
                  <td class="px-3 py-2 text-center">${p.isTL ? '<span class="px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold">TL</span>' : '-'}</td>
                  <td class="px-3 py-2 text-center"><span class="px-2 py-0.5 rounded bg-sky-100 text-sky-800">${esc(p.status)}</span></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    document.getElementById('rosSearch').oninput = (e) => {
      rosterSearch = e.target.value;
      renderRoster(el);
      const ns = document.getElementById('rosSearch');
      ns.focus();
      ns.setSelectionRange(ns.value.length, ns.value.length);
    };
    document.getElementById('rosTeam').onchange = (e) => { rosterTeam = e.target.value; renderRoster(el); };
  }

  // --------------------------------------------------------------------------
  // 8. EXCEL IMPORT / EXPORT & CLOUD SYNC CENTER
  // --------------------------------------------------------------------------
  function renderExportCenter(el) {
    el.innerHTML = `
      <div class="grid grid-cols-1 md:grid-cols-2 gap-5">
        <!-- Export #1 -->
        <div class="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-4">
          <div class="flex items-start gap-3">
            <div class="w-11 h-11 rounded-xl bg-sky-100 text-[#004b8d] flex items-center justify-center shrink-0">
              <i data-lucide="file-spreadsheet" class="w-6 h-6"></i>
            </div>
            <div>
              <h3 class="font-bold text-slate-900">Export Full Portal Activities Excel</h3>
              <p class="text-xs text-slate-500 mt-1">Generates <strong class="font-mono text-slate-800">Ericsson Operations Executive Portal Activities.xlsx</strong> with styled Dashboard, full Tracker (with live GR formulas), PO_Pending, Missing_TL_Alerts matrix & ASP Roster.</p>
            </div>
          </div>
          <button id="expCenterActivities" class="w-full py-2.5 rounded-xl bg-[#004b8d] hover:bg-sky-800 text-white text-sm font-bold shadow flex items-center justify-center gap-2">
            <i data-lucide="download" class="w-4 h-4"></i>
            <span>Download Ericsson Operations Executive Portal Activities.xlsx</span>
          </button>
        </div>

        <!-- Export #2 -->
        <div class="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-4">
          <div class="flex items-start gap-3">
            <div class="w-11 h-11 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0">
              <i data-lucide="layers" class="w-6 h-6"></i>
            </div>
            <div>
              <h3 class="font-bold text-slate-900">Export Standalone TL Payment Orders Excel</h3>
              <p class="text-xs text-slate-500 mt-1">Generates <strong class="font-mono text-slate-800">Payment Orders of All Unique Sites.xlsx</strong> with Executive Summary hyperlinks + 1 formatted tab per Team Lead and live formulas.</p>
            </div>
          </div>
          <button id="expCenterTLPO" class="w-full py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-bold shadow flex items-center justify-center gap-2">
            <i data-lucide="download" class="w-4 h-4"></i>
            <span>Download Payment Orders of All Unique Sites.xlsx</span>
          </button>
        </div>

        <!-- Import Existing Excel -->
        <div class="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-4">
          <h3 class="font-bold text-slate-900 flex items-center gap-2">
            <i data-lucide="upload" class="w-4 h-4 text-[#004b8d]"></i>
            <span>Import Updated Excel Workbook (.xlsx / .xlsm)</span>
          </h3>
          <p class="text-xs text-slate-500">Upload any updated version of <code>Ericsson Operations Executive Portal Joint Sync.xlsm</code> to sync its Tracker sheet straight into this Web Portal.</p>
          <input id="excelImportInput" type="file" accept=".xlsx,.xlsm,.xls" class="block w-full text-xs text-slate-600 file:mr-3 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-xs file:font-semibold file:bg-sky-50 file:text-[#004b8d] hover:file:bg-sky-100" />
        </div>

        <!-- Backup & Reset -->
        <div class="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs space-y-4">
          <h3 class="font-bold text-slate-900 flex items-center gap-2">
            <i data-lucide="database" class="w-4 h-4 text-slate-700"></i>
            <span>Local Backup & Data Controls</span>
          </h3>
          <p class="text-xs text-slate-500">Current data: <strong>${state.tracker.length}</strong> Tracker rows • Last updated: <span class="font-mono">${esc(state.lastUpdated)}</span></p>
          <div class="flex flex-wrap gap-2">
            <button id="backupJsonBtn" class="px-3.5 py-2 rounded-lg border border-slate-300 hover:bg-slate-100 text-xs font-semibold">Download JSON Backup</button>
            <button id="resetSeedBtn" class="px-3.5 py-2 rounded-lg border border-rose-300 text-rose-700 hover:bg-rose-50 text-xs font-semibold">Reload Original Joint Sync Seed</button>
          </div>
        </div>
      </div>
    `;

    document.getElementById('expCenterActivities').onclick = runExportActivities;
    document.getElementById('expCenterTLPO').onclick = () => runExportTLPO('ALL');
    document.getElementById('excelImportInput').onchange = async (e) => {
      const f = e.target.files[0];
      if (!f) return;
      try {
        toast('Importing workbook...', 'info');
        const res = await X.importPortalWorkbook(f);
        if (res.tracker.length === 0) throw new Error('No rows found in Tracker sheet.');
        state.tracker = res.tracker;
        state.sourceWorkbook = f.name;
        saveState();
        populateDatalists();
        toast(`Imported ${res.tracker.length} rows from "${res.sheetName}"!`, 'success');
        switchTab('tracker');
      } catch (err) {
        toast('Import failed: ' + err.message, 'error');
      }
    };
    document.getElementById('backupJsonBtn').onclick = () => {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `Ericsson_Portal_Backup_${new Date().toISOString().slice(0, 10)}.json`;
      a.click();
    };
    document.getElementById('resetSeedBtn').onclick = () => {
      if (!confirm('Reset browser data back to the original extracted Joint Sync workbook?')) return;
      localStorage.removeItem(STORAGE_KEY);
      state = loadState();
      saveState();
      populateDatalists();
      toast('Restored original Joint Sync data!', 'success');
      switchTab('dashboard');
    };
  }

  // --------------------------------------------------------------------------
  // 8B. SECURITY, AES-256 VAULT & FIREBASE CLOUD AUTH CENTER
  // --------------------------------------------------------------------------
  function renderSecurityCenter(el) {
    const auth = S.getAuthStatus();
    const savedCfg = S.getSavedFirebaseConfig();
    const hasLiveSeed = (window.PORTAL_SEED_DATA && window.PORTAL_SEED_DATA.tracker && window.PORTAL_SEED_DATA.tracker.length > 0);

    el.innerHTML = `
      <!-- GitHub / Public Deployment Privacy Alert -->
      <div class="rounded-2xl border ${hasLiveSeed ? 'bg-amber-50 border-amber-300 text-amber-950' : 'bg-emerald-50 border-emerald-300 text-emerald-950'} p-4 text-xs flex flex-wrap items-start justify-between gap-3">
        <div class="space-y-1 max-w-3xl">
          <div class="font-bold text-sm flex items-center gap-2">
            <i data-lucide="${hasLiveSeed ? 'shield-alert' : 'shield-check'}" class="w-4 h-4"></i>
            <span>${hasLiveSeed ? 'Local Private Seed Detected — Do NOT Upload seed-data.js to GitHub!' : 'Public-Safe Mode Active — Zero Company Data Hardcoded in Static Files'}</span>
          </div>
          <p>${hasLiveSeed
            ? 'Your local <code>seed-data.js</code> contains real POs, National IDs & phones. When uploading to GitHub Pages, <strong>skip seed-data.js</strong> (blocked by <code>.gitignore</code>) and unlock your data via AES-256 Vault or Firebase Auth below.'
            : 'Safe for GitHub Pages / Netlify / Cloudflare. Unlock your data privately using an AES-256 Encrypted Vault (.epvault) or Firebase Cloud Sign-In below.'}</p>
        </div>
        <button id="secWipeBrowserBtn" class="px-3 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white font-bold shadow shrink-0">
          Wipe Browser Storage
        </button>
      </div>

      <div class="grid grid-cols-1 lg:grid-cols-2 gap-5 text-xs">
        <!-- Card 1: AES-256-GCM Encrypted Vault (.epvault) -->
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-xs space-y-4">
          <div class="flex items-start gap-3">
            <div class="w-10 h-10 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0">
              <i data-lucide="lock" class="w-5 h-5"></i>
            </div>
            <div>
              <h3 class="font-bold text-sm text-slate-900">AES-256-GCM Encrypted Vault (.epvault)</h3>
              <p class="text-slate-500 mt-0.5">Encrypts your entire portal (Tracker, POs, Resources, Roster, Contacts) using PBKDF2-SHA256 (210,000 iterations) + AES-256-GCM. Unreadable without your passphrase.</p>
            </div>
          </div>

          <div class="p-3.5 rounded-xl bg-slate-50 border border-slate-200 space-y-2.5">
            <div class="font-bold text-slate-800">1. Save Encrypted Vault Backup</div>
            <input id="vaultEncPass" type="password" placeholder="Enter strong passphrase (min 8 chars)" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white" />
            <button id="vaultSaveBtn" class="w-full py-2 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-bold shadow">
              Encrypt & Download .epvault File
            </button>
          </div>

          <div class="p-3.5 rounded-xl bg-slate-50 border border-slate-200 space-y-2.5">
            <div class="font-bold text-slate-800">2. Unlock & Load Encrypted Vault</div>
            <input id="vaultFileInp" type="file" accept=".epvault,.json" class="block w-full text-xs text-slate-600 file:mr-3 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:bg-sky-50 file:text-[#004b8d] file:font-semibold" />
            <input id="vaultDecPass" type="password" placeholder="Enter vault passphrase to unlock" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white" />
            <button id="vaultLoadBtn" class="w-full py-2 rounded-lg bg-[#004b8d] hover:bg-sky-800 text-white font-bold shadow">
              Decrypt & Load Into Portal
            </button>
          </div>
        </div>

        <!-- Card 2: Firebase Auth + Cloud Firestore Live Sync -->
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-xs space-y-4">
          <div class="flex items-start justify-between gap-2">
            <div class="flex items-start gap-3">
              <div class="w-10 h-10 rounded-xl bg-sky-100 text-[#004b8d] flex items-center justify-center shrink-0">
                <i data-lucide="cloud-cog" class="w-5 h-5"></i>
              </div>
              <div>
                <h3 class="font-bold text-sm text-slate-900">Firebase Auth + Firestore Live Cloud Sync (Free Tier)</h3>
                <p class="text-slate-500 mt-0.5">Server-enforced security via <code>firestore.rules</code>. Only allowlisted accounts in <code>authorized_users/{uid}</code> can read/write data.</p>
              </div>
            </div>
            <span class="px-2 py-0.5 rounded-full font-bold text-[10px] ${auth.signedIn ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-600'}">${auth.signedIn ? 'CONNECTED' : 'OFFLINE'}</span>
          </div>

          ${!auth.signedIn ? `
            <div class="space-y-2.5">
              <label class="block font-semibold text-slate-700">Step A — Paste Firebase Web Config JSON (saved locally in this browser)</label>
              <textarea id="fbCfgJson" rows="4" placeholder='{"apiKey":"...","authDomain":"...","projectId":"..."}' class="w-full rounded-lg border border-slate-300 p-2.5 font-mono text-[11px]">${savedCfg ? esc(JSON.stringify(savedCfg, null, 2)) : ''}</textarea>
              <button id="fbSaveCfgBtn" class="px-3 py-1.5 rounded-lg border border-slate-300 hover:bg-slate-100 font-semibold text-slate-700">Save Firebase Config</button>
            </div>

            <form id="fbLoginForm" class="p-3.5 rounded-xl bg-sky-50/60 border border-sky-200 space-y-2.5">
              <div class="font-bold text-slate-800">Step B — Sign In with Authorized Email & Password</div>
              <input id="fbEmail" type="email" required placeholder="admin@netkom.com.pk" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white" />
              <input id="fbPass" type="password" required placeholder="Password" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white" />
              <button type="submit" class="w-full py-2 rounded-lg bg-[#004b8d] hover:bg-sky-800 text-white font-bold shadow">
                Sign In to Secure Cloud
              </button>
            </form>
          ` : `
            <div class="p-4 rounded-xl bg-emerald-50 border border-emerald-200 space-y-2">
              <div class="font-bold text-emerald-900">Signed in as ${esc(auth.email)}</div>
              <div class="text-[11px] font-mono text-emerald-800">Role: ${esc(auth.profile ? auth.profile.role : 'unknown')} • UID: ${esc(auth.uid)}</div>
              <div class="flex flex-wrap gap-2 pt-2">
                <button id="fbPullBtn" class="px-3.5 py-2 rounded-lg bg-[#004b8d] hover:bg-sky-800 text-white font-bold shadow">Pull Latest from Cloud</button>
                <button id="fbPushBtn" class="px-3.5 py-2 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-bold shadow">Push Local Data to Cloud</button>
                <button id="fbLogoutBtn" class="px-3.5 py-2 rounded-lg border border-rose-300 text-rose-700 hover:bg-rose-50 font-semibold">Sign Out</button>
              </div>
            </div>
          `}
        </div>
      </div>

      <!-- Hardening Checklist -->
      <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-xs text-xs space-y-2">
        <h3 class="font-bold text-sm text-slate-900">Active Security Protections Built Into This Portal</h3>
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 pt-1">
          <div class="p-3 rounded-xl bg-slate-50 border border-slate-200"><div class="font-bold text-emerald-700">XSS & Injection Defense</div><p class="text-slate-600 mt-1">All user inputs & Excel cells are HTML-escaped + strict Content-Security-Policy (CSP) enabled.</p></div>
          <div class="p-3 rounded-xl bg-slate-50 border border-slate-200"><div class="font-bold text-emerald-700">Clickjacking & Sniff Block</div><p class="text-slate-600 mt-1"><code>X-Frame-Options: DENY</code>, <code>nosniff</code>, <code>no-referrer</code> & HSTS headers included.</p></div>
          <div class="p-3 rounded-xl bg-slate-50 border border-slate-200"><div class="font-bold text-emerald-700">PII Screen-Share Shield</div><p class="text-slate-600 mt-1">Click <strong>PII Shield</strong> in the top bar anytime to mask National IDs, Phones & Emails live.</p></div>
          <div class="p-3 rounded-xl bg-slate-50 border border-slate-200"><div class="font-bold text-emerald-700">GitHub Leak Prevention</div><p class="text-slate-600 mt-1"><code>.gitignore</code> blocks <code>seed-data.js</code>, Excel files & vaults from ever reaching GitHub.</p></div>
        </div>
      </div>
    `;

    document.getElementById('secWipeBrowserBtn').onclick = () => {
      if (!confirm('Clear ALL portal data saved in this browser localStorage? (Make sure you exported an Excel or .epvault backup first!)')) return;
      localStorage.removeItem(STORAGE_KEY);
      state = {
        sourceWorkbook: 'Cleared Browser Session',
        lastUpdated: new Date().toISOString().slice(0, 16).replace('T', ' '),
        tracker: [], tlDirectory: [], aspRoster: [], regionalResources: [], upperHierarchy: [], ericssonContacts: []
      };
      updateBadges();
      toast('Browser storage wiped cleanly!', 'warn');
      renderSecurityCenter(el);
    };

    document.getElementById('vaultSaveBtn').onclick = async () => {
      const pass = document.getElementById('vaultEncPass').value;
      try {
        const encText = await S.encryptVault(state, pass);
        const blob = new Blob([encText], { type: 'application/json' });
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = `Ericsson_Portal_Encrypted_${new Date().toISOString().slice(0, 10)}.epvault`;
        a.click();
        document.getElementById('vaultEncPass').value = '';
        toast('AES-256 Encrypted Vault (.epvault) downloaded!', 'success');
      } catch (err) {
        toast(err.message, 'error');
      }
    };

    document.getElementById('vaultLoadBtn').onclick = async () => {
      const f = document.getElementById('vaultFileInp').files[0];
      const pass = document.getElementById('vaultDecPass').value;
      if (!f) return toast('Select a .epvault file first.', 'warn');
      try {
        const text = await f.text();
        const decrypted = await S.decryptVault(text, pass);
        if (!decrypted || !Array.isArray(decrypted.tracker)) throw new Error('Vault does not contain valid tracker data.');
        state = decrypted;
        saveState();
        populateDatalists();
        document.getElementById('vaultDecPass').value = '';
        toast(`Unlocked encrypted vault (${state.tracker.length} tracker rows)!`, 'success');
        switchTab('dashboard');
      } catch (err) {
        toast(err.message, 'error');
      }
    };

    const saveCfgBtn = document.getElementById('fbSaveCfgBtn');
    if (saveCfgBtn) {
      saveCfgBtn.onclick = () => {
        try {
          const parsed = JSON.parse(document.getElementById('fbCfgJson').value);
          S.saveFirebaseConfig(parsed);
          toast('Firebase config saved locally!', 'success');
        } catch (err) {
          toast('Invalid Firebase JSON: ' + err.message, 'error');
        }
      };
    }

    const loginForm = document.getElementById('fbLoginForm');
    if (loginForm) {
      loginForm.onsubmit = async (e) => {
        e.preventDefault();
        try {
          const rawCfg = document.getElementById('fbCfgJson').value.trim();
          if (rawCfg) S.saveFirebaseConfig(JSON.parse(rawCfg));
          toast('Signing in to Firebase...', 'info');
          const res = await S.signInCloud(document.getElementById('fbEmail').value, document.getElementById('fbPass').value);
          toast(`Welcome ${res.user.email} (${res.profile.role})!`, 'success');
          renderSecurityCenter(el);
        } catch (err) {
          toast(err.message, 'error');
        }
      };
    }

    const pullBtn = document.getElementById('fbPullBtn');
    if (pullBtn) {
      pullBtn.onclick = async () => {
        try {
          toast('Pulling encrypted cloud data...', 'info');
          const cloud = await S.pullCloudState();
          if (cloud.tracker && cloud.tracker.length) state.tracker = cloud.tracker;
          ['tlDirectory', 'regionalResources', 'aspRoster', 'upperHierarchy', 'ericssonContacts', 'regionalSites'].forEach(k => {
            if (cloud[k]) state[k] = cloud[k];
          });
          saveState();
          populateDatalists();
          toast(`Synced ${state.tracker.length} rows from Firebase Cloud!`, 'success');
          switchTab('dashboard');
        } catch (err) {
          toast('Cloud pull failed: ' + err.message, 'error');
        }
      };
    }

    const pushBtn = document.getElementById('fbPushBtn');
    if (pushBtn) {
      pushBtn.onclick = async () => {
        if (!confirm(`Push all ${state.tracker.length} tracker rows & rosters to Firebase Cloud?`)) return;
        try {
          toast('Pushing to Firebase Cloud...', 'info');
          await S.pushCloudState(state);
          toast('Cloud sync push completed & audit logged!', 'success');
        } catch (err) {
          toast('Cloud push failed: ' + err.message, 'error');
        }
      };
    }

    const logoutBtn = document.getElementById('fbLogoutBtn');
    if (logoutBtn) {
      logoutBtn.onclick = async () => {
        await S.signOutCloud();
        toast('Signed out of Firebase Cloud.', 'info');
        renderSecurityCenter(el);
      };
    }
  }

  // --------------------------------------------------------------------------
  // EXPORT ACTIONS
  // --------------------------------------------------------------------------
  async function runExportActivities() {
    try {
      toast('Building Ericsson Operations Executive Portal Activities.xlsx...', 'info');
      await X.exportPortalActivitiesExcel(
        state.tracker,
        state.tlDirectory,
        state.aspRoster,
        state.regionalResources,
        state.upperHierarchy,
        state.ericssonContacts,
        state.regionalSites
      );
      toast('Downloaded: Ericsson Operations Executive Portal Activities.xlsx', 'success');
    } catch (e) {
      toast('Export failed: ' + e.message, 'error');
    }
  }

  async function runExportTLPO(monthFilter) {
    try {
      toast('Building Payment Orders of All Unique Sites.xlsx...', 'info');
      await X.exportTLPaymentOrdersExcel(state.tracker, monthFilter || 'ALL');
      toast('Downloaded: Payment Orders of All Unique Sites.xlsx', 'success');
    } catch (e) {
      toast('Export failed: ' + e.message, 'error');
    }
  }

  // --------------------------------------------------------------------------
  // MODALS: MULTI-FILTER (Ctrl+Shift+B), PO ORDERED, EDIT ROW
  // --------------------------------------------------------------------------
  function openMultiFilter() {
    document.getElementById('mfColumn').value = filters.multiCol || 'linkId';
    document.getElementById('mfInput').value = filters.multiTerms.join('\n');
    document.getElementById('multiFilterModal').classList.remove('hidden');
    setTimeout(() => document.getElementById('mfInput').focus(), 50);
  }

  function closeMultiFilter() {
    document.getElementById('multiFilterModal').classList.add('hidden');
  }

  function applyMultiFilter() {
    const col = document.getElementById('mfColumn').value;
    const raw = document.getElementById('mfInput').value.trim();
    filters.multiCol = col;
    if (!raw) {
      filters.multiTerms = [];
    } else {
      let cleaned = raw.replace(/\r\n/g, '\n').replace(/\r/g, '\n').replace(/\t/g, '\n').replace(/[;|,]/g, '\n');
      if (!cleaned.includes('\n') && cleaned.includes(' ') && col === 'linkId') {
        cleaned = cleaned.replace(/\s+/g, '\n');
      }
      filters.multiTerms = cleaned.split('\n').map(s => s.trim()).filter(Boolean);
    }
    closeMultiFilter();
    if (activeTab !== 'tracker') switchTab('tracker');
    else render();
    toast(filters.multiTerms.length ? `Filtered by ${filters.multiTerms.length} item(s)` : 'Multi-filter cleared', 'success');
  }

  function openPoOrderedModal(row) {
    document.getElementById('poRowId').value = row.id;
    document.getElementById('poModalSub').textContent = `${row.linkId} • ${row.sow} • ${row.tl}`;
    document.getElementById('poModNo').value = (row.poNo && !['PO Pending', 'N/A', '-'].includes(row.poNo)) ? row.poNo : '';
    document.getElementById('poModAmt').value = row.poAmount || '';
    document.getElementById('poModDate').value = row.poCreationDate || new Date().toISOString().slice(0, 10);
    document.getElementById('poModGRNo').value = row.grNumber && row.grNumber !== '-' ? row.grNumber : '';
    document.getElementById('poModGRSt').value = A.GR_STATUS_OPTIONS.includes(row.grStatus) ? row.grStatus : 'Not Triggered';
    updatePoPreview();
    document.getElementById('poOrderedModal').classList.remove('hidden');
  }

  function updatePoPreview() {
    const amt = Number(document.getElementById('poModAmt').value) || 0;
    const pct = A.parseGRPct(document.getElementById('poModGRSt').value);
    document.getElementById('poModGenVal').textContent = `PKR ${A.formatPKR(Math.round(amt * pct))} (${Math.round(pct * 100)}%)`;
  }

  function openEditModal(id) {
    const r = state.tracker.find(x => x.id === id);
    if (!r) return;
    document.getElementById('edId').value = r.id;
    document.getElementById('editModalTitle').textContent = `Edit Activity — ${r.linkId || r.tl}`;
    const edTLSel = document.getElementById('edTL');
    if (r.tl && !Array.from(edTLSel.options).some(o => o.value === r.tl)) {
      edTLSel.add(new Option(r.tl, r.tl));
    }
    edTLSel.value = r.tl || '';
    document.getElementById('edProject').value = r.project || '';
    document.getElementById('edRegion').value = r.region || '';
    document.getElementById('edDate').value = r.date || '';
    const edSOWSel = document.getElementById('edSOW');
    const matchedSOW = Array.from(edSOWSel.options).find(o => o.value.toLowerCase() === String(r.sow || '').toLowerCase());
    if (matchedSOW) {
      edSOWSel.value = matchedSOW.value;
    } else if (r.sow) {
      edSOWSel.add(new Option(r.sow, r.sow));
      edSOWSel.value = r.sow;
    }
    document.getElementById('edLinkId').value = r.linkId || '';
    document.getElementById('edPID').value = r.pidA || '';
    document.getElementById('edPONo').value = r.poNo || '';
    document.getElementById('edUID').value = r.uid || '';
    document.getElementById('edAtt').value = A.ATTENDANCE_OPTIONS.includes(r.attendance) ? r.attendance : 'Present';
    document.getElementById('edWork').value = A.WORK_STATUS_OPTIONS.includes(r.workStatus) ? r.workStatus : 'WD';
    document.getElementById('edAct').value = A.ACTIVITY_STATUS_OPTIONS.includes(r.activityStatus) ? r.activityStatus : 'Completed';
    document.getElementById('edPOSt').value = A.PO_STATUS_OPTIONS.includes(r.poStatus) ? r.poStatus : 'N/A';
    document.getElementById('edPOAmt').value = r.poAmount || 0;
    document.getElementById('edPOCreate').value = r.poCreationDate || '';
    document.getElementById('edGRNo').value = r.grNumber || '';
    document.getElementById('edGRSt').value = A.GR_STATUS_OPTIONS.includes(r.grStatus) ? r.grStatus : 'Not Triggered';
    document.getElementById('edJointTL').value = r.jointTL || '';
    const edDelaySel = document.getElementById('edDelay');
    if (r.delayReason && !Array.from(edDelaySel.options).some(o => o.value === r.delayReason)) {
      edDelaySel.add(new Option(r.delayReason, r.delayReason));
    }
    edDelaySel.value = r.delayReason || 'N/A';
    document.getElementById('edBlocker').value = A.BLOCKER_OWNERS.includes(r.blockerOwner) ? r.blockerOwner : 'N/A';
    document.getElementById('edInvoice').value = A.INVOICE_STATUSES.includes(r.invoiceStatus) ? r.invoiceStatus : 'Not Invoiced';
    document.getElementById('edPlanned').value = r.plannedDate || '';
    document.getElementById('edTarget').value = r.targetDate || '';
    document.getElementById('edRemarks').value = r.remarks || '';
    document.getElementById('editModal').classList.remove('hidden');
  }

  function openResourceModal(res) {
    document.getElementById('resModalTitle').textContent = res ? `Edit Resource — ${res.name}` : 'Add New Regional Resource';
    document.getElementById('rmId').value = res ? res.id : '';
    document.getElementById('rmName').value = res ? (res.name || '') : '';
    document.getElementById('rmTeam').value = res ? (res.team || '') : '';
    document.getElementById('rmDesig').value = res ? (res.designation || '') : '';
    document.getElementById('rmProj').value = res && res.project === 'CMPak' ? 'CMPak' : 'Jazz';
    document.getElementById('rmReg').value = res && res.region ? res.region : 'South';
    document.getElementById('rmIM').value = res ? (res.im || '') : '';
    document.getElementById('rmResId').value = res ? (res.resourceId || '') : '';
    document.getElementById('rmSignum').value = res ? (res.iSignum || '') : '';
    document.getElementById('rmPhone').value = res ? (res.phone || '') : '';
    document.getElementById('rmEmail').value = res ? (res.email || '') : '';
    const stSel = document.getElementById('rmStatus');
    if (res && res.status && !Array.from(stSel.options).some(o => o.value === res.status)) {
      stSel.add(new Option(res.status, res.status));
    }
    stSel.value = res && res.status ? res.status : 'Active';
    document.getElementById('rmReplaceFor').value = res ? (res.replacementFor || '') : '';
    document.getElementById('rmLeaveStart').value = res ? (res.leaveStart || '') : '';
    document.getElementById('rmReturnDate').value = res ? (res.expectedReturn || '') : '';
    document.getElementById('rmJoinDate').value = res ? (res.joiningDate || '') : '';
    document.getElementById('rmLeftDate').value = res ? (res.leftDate || '') : '';
    document.getElementById('rmNID').value = res ? (res.nationalId || '') : '';
    document.getElementById('rmRemarks').value = res ? (res.lifecycleRemarks || '') : '';
    document.getElementById('resourceModal').classList.remove('hidden');
  }

  function openAttRangeModal(prefillTL, prefillDate, prefillType) {
    const today = prefillDate || new Date().toISOString().slice(0, 10);
    const tlSel = document.getElementById('arTL');
    if (prefillTL && Array.from(tlSel.options).some(o => o.value === prefillTL)) {
      tlSel.value = prefillTL;
    }
    document.getElementById('arType').value = prefillType || 'Leave';
    document.getElementById('arFrom').value = today;
    document.getElementById('arTo').value = today;
    document.getElementById('arDelay').value = 'N/A';
    document.getElementById('arRemarks').value = '';
    document.getElementById('arLinkId').value = '';
    updateAttRangeBanner();
    document.getElementById('attendanceRangeModal').classList.remove('hidden');
  }

  function updateAttRangeBanner() {
    const f = document.getElementById('arFrom').value;
    const t = document.getElementById('arTo').value || f;
    const typ = document.getElementById('arType').value;
    const dates = A.expandDateRange(f, t);
    const banner = document.getElementById('arDayCountBanner');
    const isJoin = typ === 'Join Back';
    const isPerm = typ === 'Permanent Replacement';

    document.getElementById('arToWrap').classList.toggle('hidden', isJoin || isPerm);
    document.getElementById('arTo').required = !(isJoin || isPerm);
    document.getElementById('arReplaceExtras').classList.toggle('hidden', !isPerm);
    document.getElementById('arPermRepName').required = isPerm;
    document.getElementById('arPresentExtras').classList.toggle('hidden', typ !== 'Present');
    document.getElementById('arSyncResWrap').classList.toggle('hidden', typ !== 'Leave');

    if (isJoin) {
      document.getElementById('arFromLabel').textContent = 'Join Back / Active From Date *';
      banner.textContent = `Marks employee Active from ${A.formatDisplayDate(f)} — days before ${A.formatDisplayDate(f)} will NOT count as Missing.`;
    } else if (isPerm) {
      document.getElementById('arFromLabel').textContent = 'Last Working / Left Date *';
      if (!document.getElementById('arPermRepStart').value && f) {
        const nextD = new Date(f + 'T00:00:00');
        nextD.setDate(nextD.getDate() + 1);
        document.getElementById('arPermRepStart').value = nextD.toISOString().slice(0, 10);
      }
      banner.textContent = `Marks outgoing as Left Company (${A.formatDisplayDate(f)}) & activates Permanent Replacement on the same team.`;
    } else {
      document.getElementById('arFromLabel').textContent = 'From Date (Start — Included) *';
      if (dates.length > 0) {
        banner.textContent = `${dates.length} day(s) selected: ${A.formatDisplayDate(dates[0])} -> ${A.formatDisplayDate(dates[dates.length - 1])} (both ends included)`;
      } else {
        banner.textContent = 'Select valid From & To dates';
      }
    }
  }

  function openLeaveReplaceModal() {
    const list = state.regionalResources || [];
    const sel = document.getElementById('lrOutgoing');
    sel.innerHTML = list.map(r => `<option value="${r.id}">${esc(r.name)} (${esc(r.team || '-')} • ${esc(r.designation || '-')})</option>`).join('');
    document.getElementById('lrStart').value = new Date().toISOString().slice(0, 10);
    document.getElementById('lrReturn').value = '';
    document.getElementById('lrReliever').value = '';
    document.getElementById('lrRelId').value = '';
    document.getElementById('lrRelPhone').value = '';
    document.getElementById('lrNotes').value = '';
    document.getElementById('leaveReplaceModal').classList.remove('hidden');
  }

  // --------------------------------------------------------------------------
  // GLOBAL EVENT BINDINGS & INIT
  // --------------------------------------------------------------------------
  document.querySelectorAll('.sidebar-item').forEach(btn => {
    btn.onclick = () => {
      switchTab(btn.dataset.tab);
      if (window.innerWidth < 1024) document.getElementById('sidebarNav').classList.add('hidden');
    };
  });

  document.getElementById('mobileMenuBtn').onclick = () => {
    document.getElementById('sidebarNav').classList.toggle('hidden');
  };
  document.getElementById('openMultiFilterBtn').onclick = openMultiFilter;
  document.getElementById('closeMultiFilter').onclick = closeMultiFilter;
  document.getElementById('mfCancelBtn').onclick = closeMultiFilter;
  document.getElementById('mfApplyBtn').onclick = applyMultiFilter;
  document.getElementById('mfClearBtn').onclick = () => {
    document.getElementById('mfInput').value = '';
    applyMultiFilter();
  };

  document.getElementById('topExportActivities').onclick = runExportActivities;
  document.getElementById('sideExportActivities').onclick = runExportActivities;
  document.getElementById('sideExportTLPO').onclick = () => runExportTLPO('ALL');
  document.getElementById('topQuickAdd').onclick = () => switchTab('entry');

  document.getElementById('poModAmt').oninput = updatePoPreview;
  document.getElementById('poModGRSt').onchange = updatePoPreview;
  document.getElementById('closePoModal').onclick = () => document.getElementById('poOrderedModal').classList.add('hidden');
  document.getElementById('cancelPoModal').onclick = () => document.getElementById('poOrderedModal').classList.add('hidden');
  document.getElementById('poOrderedForm').onsubmit = (e) => {
    e.preventDefault();
    const id = Number(document.getElementById('poRowId').value);
    const row = state.tracker.find(x => x.id === id);
    if (!row) return;
    row.poStatus = 'Ordered';
    row.poNo = document.getElementById('poModNo').value.trim();
    row.poAmount = Number(document.getElementById('poModAmt').value) || 0;
    row.poCreationDate = document.getElementById('poModDate').value;
    row.grNumber = document.getElementById('poModGRNo').value.trim() || '-';
    row.grStatus = document.getElementById('poModGRSt').value;
    saveState();
    document.getElementById('poOrderedModal').classList.add('hidden');
    toast(`Saved & Synced PO ${row.poNo} for ${row.linkId}!`, 'success');
    render();
  };

  document.getElementById('closeEditModal').onclick = () => document.getElementById('editModal').classList.add('hidden');
  document.getElementById('cancelEditModal').onclick = () => document.getElementById('editModal').classList.add('hidden');
  document.getElementById('editForm').onsubmit = (e) => {
    e.preventDefault();
    const id = Number(document.getElementById('edId').value);
    const r = state.tracker.find(x => x.id === id);
    if (!r) return;
    r.tl = document.getElementById('edTL').value.trim();
    r.project = document.getElementById('edProject').value.trim();
    r.region = document.getElementById('edRegion').value.trim();
    r.date = document.getElementById('edDate').value;
    r.sow = document.getElementById('edSOW').value.trim();
    r.linkId = document.getElementById('edLinkId').value.trim();
    r.neid = A.deriveNEID(r.linkId);
    r.pidA = document.getElementById('edPID').value.trim();
    r.poNo = document.getElementById('edPONo').value.trim();
    r.uid = document.getElementById('edUID').value.trim();
    r.attendance = document.getElementById('edAtt').value;
    r.workStatus = document.getElementById('edWork').value;
    r.activityStatus = document.getElementById('edAct').value;
    r.poStatus = document.getElementById('edPOSt').value;
    r.poAmount = Number(document.getElementById('edPOAmt').value) || 0;
    r.poCreationDate = document.getElementById('edPOCreate').value;
    r.grNumber = document.getElementById('edGRNo').value.trim();
    r.grStatus = document.getElementById('edGRSt').value;
    r.jointTL = document.getElementById('edJointTL').value.trim();
    r.delayReason = document.getElementById('edDelay').value;
    r.blockerOwner = document.getElementById('edBlocker').value;
    r.invoiceStatus = document.getElementById('edInvoice').value;
    r.plannedDate = document.getElementById('edPlanned').value;
    r.targetDate = document.getElementById('edTarget').value;
    r.remarks = document.getElementById('edRemarks').value.trim();
    saveState();
    populateDatalists();
    document.getElementById('editModal').classList.add('hidden');
    toast(`Updated ${r.linkId || r.tl}`, 'success');
    render();
  };

  // Resource Lifecycle Modal
  document.getElementById('closeResModal').onclick = () => document.getElementById('resourceModal').classList.add('hidden');
  document.getElementById('cancelResModal').onclick = () => document.getElementById('resourceModal').classList.add('hidden');
  document.getElementById('resourceForm').onsubmit = (e) => {
    e.preventDefault();
    const idVal = document.getElementById('rmId').value;
    const payload = {
      name: document.getElementById('rmName').value.trim(),
      team: document.getElementById('rmTeam').value.trim(),
      designation: document.getElementById('rmDesig').value.trim(),
      project: document.getElementById('rmProj').value,
      region: document.getElementById('rmReg').value,
      im: document.getElementById('rmIM').value.trim(),
      resourceId: document.getElementById('rmResId').value.trim(),
      iSignum: document.getElementById('rmSignum').value.trim(),
      phone: document.getElementById('rmPhone').value.trim(),
      email: document.getElementById('rmEmail').value.trim(),
      status: document.getElementById('rmStatus').value,
      effectiveStatus: document.getElementById('rmStatus').value,
      replacementFor: document.getElementById('rmReplaceFor').value.trim(),
      leaveStart: document.getElementById('rmLeaveStart').value,
      expectedReturn: document.getElementById('rmReturnDate').value,
      joiningDate: document.getElementById('rmJoinDate').value,
      leftDate: document.getElementById('rmLeftDate').value,
      nationalId: document.getElementById('rmNID').value.trim(),
      lifecycleRemarks: document.getElementById('rmRemarks').value.trim()
    };
    if (idVal) {
      const target = state.regionalResources.find(x => x.id === Number(idVal));
      if (target) Object.assign(target, payload);
      toast(`Updated resource ${payload.name}`, 'success');
    } else {
      const nextId = state.regionalResources.reduce((m, x) => Math.max(m, x.id || 0), 0) + 1;
      state.regionalResources.push({ id: nextId, ...payload });
      toast(`Added resource ${payload.name}`, 'success');
    }
    saveState();
    document.getElementById('resourceModal').classList.add('hidden');
    render();
  };

  // Leave & Replacement Workflow Modal
  document.getElementById('closeLeaveModal').onclick = () => document.getElementById('leaveReplaceModal').classList.add('hidden');
  document.getElementById('cancelLeaveModal').onclick = () => document.getElementById('leaveReplaceModal').classList.add('hidden');
  document.getElementById('leaveReplaceForm').onsubmit = (e) => {
    e.preventDefault();
    const outId = Number(document.getElementById('lrOutgoing').value);
    const outRes = state.regionalResources.find(x => x.id === outId);
    if (!outRes) return;
    const rawStatus = document.getElementById('lrStatus').value;
    const isPermReplace = rawStatus === 'Left & Permanently Replaced';
    const newStatus = isPermReplace ? 'Left Company' : rawStatus;
    const relName = document.getElementById('lrReliever').value.trim();
    const start = document.getElementById('lrStart').value;
    const ret = document.getElementById('lrReturn').value;
    const notes = document.getElementById('lrNotes').value.trim();

    outRes.status = newStatus;
    outRes.effectiveStatus = newStatus;
    if (newStatus === 'Left Company') {
      outRes.leftDate = start;
      outRes.leaveStart = '';
      outRes.expectedReturn = '';
    } else {
      outRes.leaveStart = start;
      outRes.expectedReturn = ret;
    }
    if (relName) outRes.replacementFor = isPermReplace ? `Permanently Replaced by ${relName}` : `Replaced by ${relName}`;
    if (notes) outRes.lifecycleRemarks = notes;

    if (relName) {
      const repStatus = isPermReplace ? 'Active' : 'Reliever / Temp Cover';
      const repJoin = isPermReplace ? (ret || start) : start;
      const existingRel = state.regionalResources.find(x => x.name.toLowerCase() === relName.toLowerCase());
      if (existingRel) {
        existingRel.status = repStatus;
        existingRel.effectiveStatus = repStatus;
        existingRel.replacementFor = isPermReplace ? `Permanent Replacement for ${outRes.name}` : `Covering for ${outRes.name}`;
        existingRel.team = outRes.team;
        if (isPermReplace) { existingRel.joiningDate = repJoin; existingRel.leftDate = ''; }
        else { existingRel.leaveStart = start; existingRel.expectedReturn = ret; }
      } else {
        const nextId = state.regionalResources.reduce((m, x) => Math.max(m, x.id || 0), 0) + 1;
        state.regionalResources.push({
          id: nextId,
          name: relName,
          region: outRes.region,
          project: outRes.project,
          team: outRes.team,
          designation: outRes.designation,
          resourceId: document.getElementById('lrRelId').value.trim() || (isPermReplace ? '' : 'Reliever'),
          phone: document.getElementById('lrRelPhone').value.trim(),
          email: '',
          im: outRes.im,
          iSignum: '',
          nationalId: '',
          status: repStatus,
          effectiveStatus: repStatus,
          replacementFor: isPermReplace ? `Permanent Replacement for ${outRes.name}` : `Covering for ${outRes.name}`,
          leaveStart: isPermReplace ? '' : start,
          expectedReturn: isPermReplace ? '' : ret,
          joiningDate: repJoin,
          leftDate: '',
          lifecycleRemarks: notes || (isPermReplace ? `Permanent replacement for ${outRes.name}` : `Temp cover for ${outRes.name}`)
        });
      }
    }

    saveState();
    document.getElementById('leaveReplaceModal').classList.add('hidden');
    toast(`Recorded ${newStatus} for ${outRes.name}${relName ? ` (Reliever: ${relName})` : ''}!`, 'success');
    render();
  };

  // Date-Range Attendance / Leave Modal handlers
  document.getElementById('arFrom').onchange = updateAttRangeBanner;
  document.getElementById('arTo').onchange = updateAttRangeBanner;
  document.getElementById('arType').onchange = updateAttRangeBanner;
  document.getElementById('closeAttRangeModal').onclick = () => document.getElementById('attendanceRangeModal').classList.add('hidden');
  document.getElementById('cancelAttRangeModal').onclick = () => document.getElementById('attendanceRangeModal').classList.add('hidden');
  document.getElementById('attendanceRangeForm').onsubmit = (e) => {
    e.preventDefault();
    const tl = document.getElementById('arTL').value.trim();
    const typ = document.getElementById('arType').value;
    const fromIso = document.getElementById('arFrom').value;
    const toIso = document.getElementById('arTo').value || fromIso;
    const remarks = document.getElementById('arRemarks').value.trim();

    // Option 8: Join Back / Active From Date
    if (typ === 'Join Back') {
      if (!tl || !fromIso) return toast('Select TL and Active From Date.', 'warn');
      let dirEntry = (state.tlDirectory || []).find(t => t.name.toLowerCase() === tl.toLowerCase());
      if (!dirEntry) {
        dirEntry = { name: tl, status: 'Active' };
        state.tlDirectory.push(dirEntry);
      }
      dirEntry.status = 'Active';
      dirEntry.activeFrom = fromIso;
      dirEntry.leftDate = '';

      const res = (state.regionalResources || []).find(r => r.name && r.name.toLowerCase() === tl.toLowerCase());
      if (res) {
        res.status = 'Active';
        res.effectiveStatus = 'Active';
        res.joiningDate = fromIso;
        res.leftDate = '';
        res.leaveStart = '';
        res.expectedReturn = '';
        res.lifecycleRemarks = remarks || `Joined / Became Active on ${A.formatDisplayDate(fromIso)}`;
      }
      saveState();
      populateDatalists();
      document.getElementById('attendanceRangeModal').classList.add('hidden');
      toast(`${tl} marked Active from ${A.formatDisplayDate(fromIso)} (prior days excluded from Missing)!`, 'success');
      render();
      return;
    }

    // Option 9: Left & Permanently Replaced
    if (typ === 'Permanent Replacement') {
      const repName = document.getElementById('arPermRepName').value.trim();
      const repStart = document.getElementById('arPermRepStart').value || fromIso;
      if (!tl || !fromIso || !repName) return toast('Enter Outgoing TL, Left Date, and Permanent Replacement Name.', 'warn');

      // Mark outgoing as Left Company
      let outDir = (state.tlDirectory || []).find(t => t.name.toLowerCase() === tl.toLowerCase());
      if (!outDir) {
        outDir = { name: tl, status: 'Left Company' };
        state.tlDirectory.push(outDir);
      }
      outDir.status = 'Left Company';
      outDir.leftDate = fromIso;
      outDir.replacedBy = repName;

      let newDir = (state.tlDirectory || []).find(t => t.name.toLowerCase() === repName.toLowerCase());
      if (!newDir) {
        newDir = { name: repName, status: 'Active' };
        state.tlDirectory.push(newDir);
      }
      newDir.status = 'Active';
      newDir.activeFrom = repStart;
      newDir.leftDate = '';

      // Update Regional Resources
      const outRes = (state.regionalResources || []).find(r => r.name && r.name.toLowerCase() === tl.toLowerCase());
      if (outRes) {
        outRes.status = 'Left Company';
        outRes.effectiveStatus = 'Left Company';
        outRes.leftDate = fromIso;
        outRes.replacementFor = `Permanently Replaced by ${repName}`;
        outRes.lifecycleRemarks = remarks || `Left on ${A.formatDisplayDate(fromIso)} — Permanently replaced by ${repName}`;
      }
      const exRep = (state.regionalResources || []).find(r => r.name && r.name.toLowerCase() === repName.toLowerCase());
      if (exRep) {
        exRep.status = 'Active';
        exRep.effectiveStatus = 'Active';
        exRep.joiningDate = repStart;
        exRep.leftDate = '';
        if (outRes) { exRep.team = outRes.team; exRep.project = outRes.project; exRep.region = outRes.region; exRep.im = outRes.im; }
        exRep.replacementFor = `Permanent Replacement for ${tl}`;
        exRep.lifecycleRemarks = remarks || `Permanently replaced ${tl} effective ${A.formatDisplayDate(repStart)}`;
      } else {
        const nextResId = (state.regionalResources || []).reduce((m, x) => Math.max(m, x.id || 0), 0) + 1;
        const def = A.TL_DEFAULTS[tl] || { project: 'Jazz', region: 'South' };
        state.regionalResources.push({
          id: nextResId, name: repName,
          region: outRes ? outRes.region : def.region,
          project: outRes ? outRes.project : def.project,
          team: outRes ? outRes.team : 'Team',
          designation: outRes ? outRes.designation : 'TL',
          resourceId: '', phone: '', email: '', im: outRes ? outRes.im : '', iSignum: '', nationalId: '',
          status: 'Active', effectiveStatus: 'Active',
          joiningDate: repStart, leftDate: '', leaveStart: '', expectedReturn: '',
          replacementFor: `Permanent Replacement for ${tl}`,
          lifecycleRemarks: remarks || `Permanently replaced ${tl} effective ${A.formatDisplayDate(repStart)}`
        });
      }

      saveState();
      populateDatalists();
      document.getElementById('attendanceRangeModal').classList.add('hidden');
      toast(`${tl} marked Left (${A.formatDisplayDate(fromIso)}) & permanently replaced by ${repName} from ${A.formatDisplayDate(repStart)}!`, 'success');
      render();
      return;
    }

    const dates = A.expandDateRange(fromIso, toIso);
    if (!tl || !dates.length) return toast('Select TL and valid date range.', 'warn');

    const skipExisting = document.getElementById('arSkipExisting').checked;
    const delayReason = document.getElementById('arDelay').value || 'N/A';
    const def = A.TL_DEFAULTS[tl] || { project: 'Jazz', region: 'South' };

    const existingDates = new Set(
      state.tracker.filter(r => r.tl && r.tl.toLowerCase() === tl.toLowerCase()).map(r => r.date)
    );

    let nextId = state.tracker.reduce((m, r) => Math.max(m, r.id || 0), 0) + 1;
    let added = 0, skipped = 0;

    dates.forEach(dt => {
      if (skipExisting && existingDates.has(dt)) {
        skipped++;
        return;
      }
      let att = 'Present', ws = 'WD', act = 'Nil', link = typ, sow = 'Nil';
      if (typ === 'Leave') { att = 'Leave'; ws = 'Nil'; act = 'Nil'; link = 'Leave'; }
      else if (typ === 'Monthly Off') { att = 'Monthly Off'; ws = 'Nil'; act = 'Nil'; link = 'Monthly Off'; }
      else if (typ === 'Weekly Off') { att = 'Weekly Off'; ws = 'Nil'; act = 'Nil'; link = 'Weekly Off'; }
      else if (typ === 'Sunday Off') { att = 'Sunday Off'; ws = 'Nil'; act = 'Nil'; link = 'Sunday Off'; }
      else if (typ === 'Absent') { att = 'Absent'; ws = 'WND'; act = 'Nil'; link = 'Absent'; }
      else if (typ === 'Idle') { att = 'Present'; ws = 'Idle'; act = 'Nil'; link = 'Idle'; }
      else if (typ === 'Present') {
        att = 'Present'; ws = 'WD'; act = 'Completed';
        link = document.getElementById('arLinkId').value.trim() || 'Present (WD)';
        sow = document.getElementById('arSOW').value.trim() || 'New Link';
      }

      state.tracker.push({
        id: nextId++,
        tl,
        project: def.project,
        region: def.region,
        sow,
        date: dt,
        linkId: link,
        neid: A.deriveNEID(link),
        pidA: 'N/A',
        poNo: 'Nil',
        uid: 'N/A',
        attendance: att,
        workStatus: ws,
        activityStatus: act,
        remarks: remarks || `${typ} (${A.formatDisplayDate(dates[0])} to ${A.formatDisplayDate(dates[dates.length - 1])})`,
        delayReason,
        poStatus: 'N/A',
        grNumber: '-',
        grStatus: 'Not Triggered',
        poAmount: 0,
        blockerOwner: 'N/A',
        plannedDate: '',
        targetDate: '',
        jointTL: '',
        invoiceStatus: 'N/A',
        poCreationDate: ''
      });
      added++;
    });

    // Optional sync to Regional Resources Leave tracker
    if (typ === 'Leave' && document.getElementById('arSyncResource').checked) {
      const res = (state.regionalResources || []).find(r => r.name && r.name.toLowerCase() === tl.toLowerCase());
      if (res) {
        res.status = 'On Leave (Replaced)';
        res.effectiveStatus = 'On Leave (Replaced)';
        res.leaveStart = dates[0];
        res.expectedReturn = dates[dates.length - 1];
        if (remarks) res.lifecycleRemarks = remarks;
      }
    }

    saveState();
    document.getElementById('attendanceRangeModal').classList.add('hidden');
    toast(`Logged ${added} ${typ} day(s) for ${tl}${skipped ? ` (${skipped} already logged, skipped)` : ''}!`, 'success');
    render();
  };

  // Global Keyboard Shortcut: Ctrl + Shift + B -> Multi-Filter!
  document.addEventListener('keydown', (e) => {
    if (e.ctrlKey && e.shiftKey && e.key.toLowerCase() === 'b') {
      e.preventDefault();
      openMultiFilter();
    }
    if (e.key === 'Escape') {
      closeMultiFilter();
      document.getElementById('poOrderedModal').classList.add('hidden');
      document.getElementById('editModal').classList.add('hidden');
      document.getElementById('resourceModal').classList.add('hidden');
      document.getElementById('leaveReplaceModal').classList.add('hidden');
      document.getElementById('attendanceRangeModal').classList.add('hidden');
    }
  });

  function updatePiiBtn() {
    const on = S.isPIIMasked();
    const btn = document.getElementById('togglePiiBtn');
    const lbl = document.getElementById('piiBtnLabel');
    if (!btn || !lbl) return;
    lbl.textContent = on ? 'PII Shield: ON' : 'PII Shield: OFF';
    btn.className = on
      ? 'px-3 py-1.5 rounded-lg border border-emerald-500 bg-emerald-50 text-emerald-800 text-xs font-bold flex items-center gap-1.5 transition'
      : 'px-3 py-1.5 rounded-lg border border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-700 text-xs font-semibold flex items-center gap-1.5 transition';
  }

  document.getElementById('togglePiiBtn').onclick = () => {
    const on = S.togglePIIMask();
    updatePiiBtn();
    render();
    toast(on ? 'PII Shield ON — National IDs, Phones & Emails masked.' : 'PII Shield OFF — Full details visible.', 'info');
  };

  // Boot
  updatePiiBtn();
  populateDatalists();
  updateBadges();
  render();
})();
