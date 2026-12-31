// ============================================================================
// ERICSSON OPERATIONS EXECUTIVE PORTAL — FULL EXCEL PARITY VIEWS
// Implements:
//   - TL Monthly Report (Single TL SOW Billable vs ATP + Dated Log + Head Email HTML)
//   - Site Tracker, Sites Status, Incomplete Sites & Monthly Completed Register
//   - Pivot & Analytics (SOW x TL Matrix, Delay Reasons, Weekly Trend, Attendance)
//   - Tracker Health Audit (Data Quality Engine + 1-Click Fix)
//   - Lists, Executive Head Email Generator & Portal Guide
// ============================================================================

window.PortalExtraViews = (function () {
  const A = window.PortalAnalytics;

  function esc(s) {
    return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function downloadHtml(filename, html) {
    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(a.href); }, 500);
  }

  // --------------------------------------------------------------------------
  // VIEW A: TL MONTHLY REPORT (Exact Replica of TL_Monthly_Report)
  // --------------------------------------------------------------------------
  let tlRepName = '';
  let tlRepMonth = 'ALL';

  function renderTLMonthlyReport(el, ctx) {
    const enriched = A.enrichTracker(ctx.state.tracker);
    const tls = ctx.getAllTLs();
    const months = Array.from(new Set(enriched.map(r => r.month).filter(Boolean))).sort();
    if (!tlRepName || !tls.includes(tlRepName)) tlRepName = tls[0] || '';

    const rep = A.buildTLMonthlyReport(enriched, tlRepName, tlRepMonth);

    el.innerHTML = `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3 text-xs">
        <div class="flex flex-wrap items-center gap-3">
          <div class="flex items-center gap-1.5">
            <span class="font-bold text-slate-600">Team Lead:</span>
            <select id="tmrTL" class="rounded-lg border border-sky-400 bg-sky-50 px-3 py-1.5 font-bold text-[#004b8d]">
              ${tls.map(t => `<option value="${esc(t)}" ${t === tlRepName ? 'selected' : ''}>${esc(t)}</option>`).join('')}
            </select>
          </div>
          <div class="flex items-center gap-1.5">
            <span class="font-bold text-slate-600">Month:</span>
            <select id="tmrMonth" class="rounded-lg border border-slate-300 px-3 py-1.5 bg-white">
              <option value="ALL" ${tlRepMonth === 'ALL' ? 'selected' : ''}>All Months</option>
              ${months.map(m => `<option value="${esc(m)}" ${m === tlRepMonth ? 'selected' : ''}>${esc(m)}</option>`).join('')}
            </select>
          </div>
          <span class="px-2.5 py-1 rounded-lg bg-slate-100 text-slate-700 font-semibold">${esc(rep.project)} / ${esc(rep.region)}</span>
        </div>
        <div class="flex flex-wrap gap-2">
          <button id="tmrEmailHtml" class="px-3.5 py-2 rounded-lg bg-[#004b8d] hover:bg-sky-800 text-white font-semibold flex items-center gap-1.5 shadow">
            <i data-lucide="mail" class="w-3.5 h-3.5"></i> Download Single TL Head Email (.html)
          </button>
          <button id="tmrPrintBtn" class="px-3 py-2 rounded-lg border border-slate-300 hover:bg-slate-100 font-semibold text-slate-700 flex items-center gap-1.5">
            <i data-lucide="printer" class="w-3.5 h-3.5"></i> Print / PDF
          </button>
        </div>
      </div>

      <!-- KPI Strip -->
      <div class="grid grid-cols-2 sm:grid-cols-4 xl:grid-cols-7 gap-3 text-xs">
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500">Logged & Active %</div><div class="text-base font-extrabold font-mono">${rep.totalLogs} (${Math.round(rep.activePct * 100)}%)</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500">Done / Incomplete</div><div class="text-base font-extrabold font-mono text-emerald-700">${rep.doneCount} / ${rep.incCount}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500">Completion %</div><div class="text-base font-extrabold font-mono text-[#004b8d]">${A.formatPct(rep.compPct)}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500">Unique Billable (Excl. ATP)</div><div class="text-base font-extrabold font-mono">${rep.totalUniqueBill}</div></div>
        <div class="bg-white rounded-xl border border-slate-200 p-3"><div class="text-slate-500">Total PO (Excl. ATP)</div><div class="text-base font-extrabold font-mono">PKR ${A.formatPKR(rep.totalPO)}</div></div>
        <div class="bg-white rounded-xl border border-emerald-200 p-3"><div class="text-emerald-700">Generated Now</div><div class="text-base font-extrabold font-mono text-emerald-700">PKR ${A.formatPKR(rep.totalGen)}</div></div>
        <div class="bg-white rounded-xl border border-amber-200 p-3"><div class="text-amber-700">Balance Pending</div><div class="text-base font-extrabold font-mono text-amber-700">PKR ${A.formatPKR(rep.totalPend)}</div></div>
      </div>

      <!-- Table 1: SOW Summary (ATP Non-Billable) -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3 font-bold text-xs">
          1. MONTHLY ACTIVITY & PO REVENUE SUMMARY BY SOW — ${esc(rep.tlName.toUpperCase())} (ATP NON-BILLABLE)
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2 text-center">#</th>
                <th class="px-3 py-2">SOW</th>
                <th class="px-3 py-2 text-center">Total</th>
                <th class="px-3 py-2 text-center">Completed</th>
                <th class="px-3 py-2 text-center">Incomplete</th>
                <th class="px-3 py-2 text-center">Unique Billable</th>
                <th class="px-3 py-2 text-right">Total PO (PKR)</th>
                <th class="px-3 py-2 text-right">Generated Now</th>
                <th class="px-3 py-2 text-right">Balance Pending</th>
                <th class="px-3 py-2 text-right">% Triggered</th>
                <th class="px-3 py-2 text-center">Billable?</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${rep.sowRows.map(s => `
                <tr class="${s.sow === 'ATP' ? 'bg-slate-50 text-slate-500' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-3 py-2 text-center">${s.sno}</td>
                  <td class="px-3 py-2 font-bold">${esc(s.sow)}</td>
                  <td class="px-3 py-2 text-center">${s.total}</td>
                  <td class="px-3 py-2 text-center text-emerald-700 font-semibold">${s.completed}</td>
                  <td class="px-3 py-2 text-center text-amber-700">${s.incomplete}</td>
                  <td class="px-3 py-2 text-center font-semibold">${s.uniqueBillable}</td>
                  <td class="px-3 py-2 text-right font-mono">${A.formatPKR(s.poValue)}</td>
                  <td class="px-3 py-2 text-right font-mono text-emerald-700 font-semibold">${A.formatPKR(s.generatedNow)}</td>
                  <td class="px-3 py-2 text-right font-mono">${A.formatPKR(s.balancePending)}</td>
                  <td class="px-3 py-2 text-right font-mono">${A.formatPct(s.trigPct)}</td>
                  <td class="px-3 py-2 text-center"><span class="px-2 py-0.5 rounded text-[11px] font-semibold ${s.sow === 'ATP' ? 'bg-slate-200 text-slate-700' : 'bg-emerald-100 text-emerald-800'}">${esc(s.billableLabel)}</span></td>
                </tr>
              `).join('')}
            </tbody>
            <tfoot class="bg-slate-100 font-bold border-t-2 border-slate-300">
              <tr>
                <td></td><td class="px-3 py-2.5">TOTAL (EXCL. ATP)</td>
                <td class="px-3 py-2.5 text-center">${rep.totalLogs}</td>
                <td class="px-3 py-2.5 text-center">${rep.doneCount}</td>
                <td class="px-3 py-2.5 text-center">${rep.incCount}</td>
                <td class="px-3 py-2.5 text-center">${rep.totalUniqueBill}</td>
                <td class="px-3 py-2.5 text-right font-mono">${A.formatPKR(rep.totalPO)}</td>
                <td class="px-3 py-2.5 text-right font-mono text-emerald-700">${A.formatPKR(rep.totalGen)}</td>
                <td class="px-3 py-2.5 text-right font-mono">${A.formatPKR(rep.totalPend)}</td>
                <td class="px-3 py-2.5 text-right font-mono">${A.formatPct(rep.trigPct)}</td>
                <td class="px-3 py-2.5 text-center">Excl. ATP</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>

      <!-- Table 2: Complete Dated Activity Log -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3 font-bold text-xs">
          2. COMPLETE DATED ACTIVITY LOG — ${esc(rep.tlName.toUpperCase())} (${rep.logs.length} ENTRIES, CHRONOLOGICAL)
        </div>
        <div class="overflow-x-auto max-h-[50vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-2.5 py-2">#</th>
                <th class="px-2.5 py-2">Date</th>
                <th class="px-2.5 py-2">Site (Link ID)</th>
                <th class="px-2.5 py-2">SOW</th>
                <th class="px-2.5 py-2">Att / Work</th>
                <th class="px-2.5 py-2">Act Status</th>
                <th class="px-2.5 py-2">Delay Reason</th>
                <th class="px-2.5 py-2">Remarks</th>
                <th class="px-2.5 py-2">PO Status</th>
                <th class="px-2.5 py-2">GR Milestone</th>
                <th class="px-2.5 py-2 text-right">PO Amt</th>
                <th class="px-2.5 py-2 text-right">Generated</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${rep.logs.map((r, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-2.5 py-1.5 text-slate-400">${i + 1}</td>
                  <td class="px-2.5 py-1.5 font-mono whitespace-nowrap">${A.formatDisplayDate(r.date)}</td>
                  <td class="px-2.5 py-1.5 font-mono font-semibold text-[#004b8d] whitespace-nowrap">${esc(r.linkId)}</td>
                  <td class="px-2.5 py-1.5 whitespace-nowrap">${esc(r.sow)}</td>
                  <td class="px-2.5 py-1.5 whitespace-nowrap">${esc(r.attendance)} / ${esc(r.workStatus)}</td>
                  <td class="px-2.5 py-1.5 whitespace-nowrap font-semibold">${esc(r.activityStatus)}</td>
                  <td class="px-2.5 py-1.5 whitespace-nowrap">${esc(r.delayReason || '-')}</td>
                  <td class="px-2.5 py-1.5 max-w-[220px] truncate" title="${esc(r.remarks)}">${esc(r.remarks || '-')}</td>
                  <td class="px-2.5 py-1.5 whitespace-nowrap">${esc(r.poStatus || '-')}</td>
                  <td class="px-2.5 py-1.5 whitespace-nowrap">${esc(r.grStatus || 'Not Triggered')}</td>
                  <td class="px-2.5 py-1.5 text-right font-mono">${A.formatPKR(r.poAmount)}</td>
                  <td class="px-2.5 py-1.5 text-right font-mono text-emerald-700 font-semibold">${A.formatPKR(r.grTriggeredPkr)}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    document.getElementById('tmrTL').onchange = (e) => { tlRepName = e.target.value; renderTLMonthlyReport(el, ctx); };
    document.getElementById('tmrMonth').onchange = (e) => { tlRepMonth = e.target.value; renderTLMonthlyReport(el, ctx); };
    document.getElementById('tmrPrintBtn').onclick = () => window.print();
    document.getElementById('tmrEmailHtml').onclick = () => {
      const html = generateSingleTLHeadEmailHtml(rep);
      downloadHtml(`Head_Mail_${rep.tlName.replace(/\s+/g, '_')}_${new Date().toISOString().slice(0, 10)}.html`, html);
      ctx.toast(`Downloaded Single TL Head Email HTML for ${rep.tlName}! Open in browser -> Ctrl+A -> Ctrl+C -> Paste in Outlook.`, 'success');
    };
  }

  // --------------------------------------------------------------------------
  // VIEW B: SITE TRACKER, INCOMPLETE SITES & MONTHLY COMPLETED REGISTER
  // --------------------------------------------------------------------------
  let siteSubTab = 'all';
  let siteSearch = '';
  let siteRegion = 'ALL';

  function renderSiteTrackerView(el, ctx) {
    const enriched = A.enrichTracker(ctx.state.tracker);
    const allSites = A.buildSiteTracker(enriched);
    const openSites = allSites.filter(s => s.status === 'Incomplete').sort((a, b) => b.daysOpen - a.daysOpen);
    const compSites = allSites.filter(s => s.status === 'Completed');

    const baseList = siteSubTab === 'open' ? openSites : siteSubTab === 'completed' ? compSites : allSites;
    const regions = Array.from(new Set(allSites.map(s => s.region).filter(Boolean))).sort();
    const filtered = baseList.filter(s => {
      if (siteRegion !== 'ALL' && s.region !== siteRegion) return false;
      if (siteSearch) {
        const hay = [s.linkId, s.latestTL, s.sow, s.project, s.region, s.poNo, s.poStatus, s.latestDelay, s.latestRemarks].join(' ');
        if (!hay.toLowerCase().includes(siteSearch.toLowerCase()) && !A.normKey(hay).includes(A.normKey(siteSearch))) return false;
      }
      return true;
    });

    el.innerHTML = `
      <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3 text-xs">
        <div class="flex flex-wrap gap-2">
          <button data-site-tab="all" class="px-3.5 py-2 rounded-xl font-bold ${siteSubTab === 'all' ? 'bg-[#0f172a] text-white' : 'bg-slate-100 text-slate-700'}">All Unique Sites (${allSites.length})</button>
          <button data-site-tab="open" class="px-3.5 py-2 rounded-xl font-bold ${siteSubTab === 'open' ? 'bg-amber-600 text-white' : 'bg-amber-50 text-amber-800'}">Open / Incomplete Sites (${openSites.length})</button>
          <button data-site-tab="completed" class="px-3.5 py-2 rounded-xl font-bold ${siteSubTab === 'completed' ? 'bg-emerald-700 text-white' : 'bg-emerald-50 text-emerald-800'}">Completed Register (${compSites.length})</button>
        </div>
        <div class="flex flex-wrap items-center gap-2">
          <input id="stSearch" value="${esc(siteSearch)}" placeholder="Search Link ID, TL, PO, Delay..." class="rounded-lg border border-slate-300 px-3 py-1.5 min-w-[200px]" />
          <select id="stReg" class="rounded-lg border border-slate-300 px-3 py-1.5 bg-white">
            <option value="ALL">All Regions</option>
            ${regions.map(r => `<option value="${esc(r)}" ${r === siteRegion ? 'selected' : ''}>${esc(r)}</option>`).join('')}
          </select>
        </div>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="overflow-x-auto max-h-[64vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-2.5 py-2.5 text-center">#</th>
                <th class="px-2.5 py-2.5">Site (Link ID)</th>
                <th class="px-2.5 py-2.5">Proj / Reg</th>
                <th class="px-2.5 py-2.5">SOW</th>
                <th class="px-2.5 py-2.5">Latest TL</th>
                <th class="px-2.5 py-2.5">First &rarr; Last Date</th>
                <th class="px-2.5 py-2.5 text-center">Entries</th>
                <th class="px-2.5 py-2.5 text-center">Status</th>
                <th class="px-2.5 py-2.5 text-center">Days Open</th>
                <th class="px-2.5 py-2.5">PO Status / No.</th>
                <th class="px-2.5 py-2.5 text-right">PO Amt</th>
                <th class="px-2.5 py-2.5">Latest Delay & Remarks</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${filtered.map((s, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50/70' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-2.5 py-2 text-center text-slate-400">${i + 1}</td>
                  <td class="px-2.5 py-2 font-mono font-bold text-[#004b8d] whitespace-nowrap">${esc(s.linkId)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">${esc(s.project)} / ${esc(s.region)}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">${esc(s.sow)}</td>
                  <td class="px-2.5 py-2 font-semibold whitespace-nowrap">${esc(s.latestTL)}</td>
                  <td class="px-2.5 py-2 font-mono whitespace-nowrap">${A.formatDisplayDate(s.firstDate)} &rarr; ${A.formatDisplayDate(s.lastDate)}</td>
                  <td class="px-2.5 py-2 text-center font-mono">${s.entries}</td>
                  <td class="px-2.5 py-2 text-center">
                    <span class="px-2 py-0.5 rounded-full font-bold ${s.status === 'Completed' ? 'bg-emerald-100 text-emerald-800' : s.status === 'Cancelled' ? 'bg-slate-200 text-slate-700' : 'bg-amber-100 text-amber-800'}">${esc(s.status)}</span>
                  </td>
                  <td class="px-2.5 py-2 text-center font-mono font-bold ${s.status === 'Incomplete' && s.daysOpen >= 7 ? 'text-rose-600' : 'text-slate-700'}">${s.daysOpen}d</td>
                  <td class="px-2.5 py-2 whitespace-nowrap"><span class="font-semibold">${esc(s.poStatus)}</span> <span class="text-slate-400 font-mono">${esc(s.poNo)}</span></td>
                  <td class="px-2.5 py-2 text-right font-mono">${s.poAmount ? A.formatPKR(s.poAmount) : '-'}</td>
                  <td class="px-2.5 py-2 max-w-[240px] truncate" title="${esc(s.latestRemarks)}"><strong>${esc(s.latestDelay)}</strong> — ${esc(s.latestRemarks)}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    el.querySelectorAll('[data-site-tab]').forEach(b => {
      b.onclick = () => { siteSubTab = b.dataset.siteTab; renderSiteTrackerView(el, ctx); };
    });
    document.getElementById('stSearch').oninput = (e) => {
      siteSearch = e.target.value;
      renderSiteTrackerView(el, ctx);
      const ns = document.getElementById('stSearch');
      ns.focus(); ns.setSelectionRange(ns.value.length, ns.value.length);
    };
    document.getElementById('stReg').onchange = (e) => { siteRegion = e.target.value; renderSiteTrackerView(el, ctx); };
  }

  // --------------------------------------------------------------------------
  // VIEW C: PIVOT & ANALYTICS (SOW x TL Matrix, Delays, Weekly, Attendance)
  // --------------------------------------------------------------------------
  function renderPivotView(el, ctx) {
    const enriched = A.enrichTracker(ctx.state.tracker);
    const piv = A.buildPivotAnalytics(enriched);

    el.innerHTML = `
      <!-- 1. SOW x TL Unique Completed Matrix -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3 font-bold text-xs">
          1. TL &times; SOW UNIQUE COMPLETED ACTIVITIES MATRIX (EXACT REPLICA OF TRACKER AX:BL & PIVOT)
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs text-center">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2 text-left">Team Lead</th>
                ${piv.SOW_COLS.map(c => `<th class="px-2 py-2">${esc(c)}</th>`).join('')}
                <th class="px-3 py-2 bg-[#0f172a]">Total Unique</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${piv.sowMatrix.map((row, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-3 py-2 text-left font-bold text-slate-900 whitespace-nowrap">${esc(row.tl)}</td>
                  ${piv.SOW_COLS.map(c => `<td class="px-2 py-2 font-mono ${row.counts[c] > 0 ? 'font-bold text-[#004b8d]' : 'text-slate-300'}">${row.counts[c]}</td>`).join('')}
                  <td class="px-3 py-2 font-mono font-extrabold bg-sky-50 text-[#004b8d]">${row.total}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>

      <div class="grid grid-cols-1 lg:grid-cols-2 gap-5">
        <!-- 2. TL Work-Day Attendance Efficiency -->
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-5 py-3 font-bold text-xs">2. TEAM LEAD WORK-DAY EFFICIENCY & ATTENDANCE</div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-center">
              <thead class="bg-[#004b8d] text-white">
                <tr>
                  <th class="px-3 py-2 text-left">Team Lead</th>
                  <th class="px-2 py-2">Total</th>
                  <th class="px-2 py-2">Active (WD)</th>
                  <th class="px-2 py-2">WND</th>
                  <th class="px-2 py-2">Idle</th>
                  <th class="px-2 py-2">Leave/Off</th>
                  <th class="px-2 py-2">Absent</th>
                  <th class="px-2 py-2">Active %</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-200">
                ${piv.attendance.map(a => `
                  <tr class="hover:bg-sky-50">
                    <td class="px-3 py-2 text-left font-bold">${esc(a.tl)}</td>
                    <td class="px-2 py-2 font-mono">${a.total}</td>
                    <td class="px-2 py-2 font-mono text-emerald-700 font-semibold">${a.active}</td>
                    <td class="px-2 py-2 font-mono text-amber-700">${a.wnd}</td>
                    <td class="px-2 py-2 font-mono">${a.idle}</td>
                    <td class="px-2 py-2 font-mono">${a.leaveOff}</td>
                    <td class="px-2 py-2 font-mono text-rose-600">${a.absent}</td>
                    <td class="px-2 py-2 font-mono font-bold">${A.formatPct(a.activePct)}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>

        <!-- 3. Delay Reasons Breakdown -->
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-5 py-3 font-bold text-xs">3. DELAY REASONS BREAKDOWN (${piv.totalDelays} LOGGED DELAYS)</div>
          <div class="overflow-x-auto max-h-80">
            <table class="w-full text-xs text-left">
              <thead class="bg-[#004b8d] text-white">
                <tr>
                  <th class="px-3 py-2">Delay Reason</th>
                  <th class="px-3 py-2 text-center">Count</th>
                  <th class="px-3 py-2 text-right">% Share</th>
                  <th class="px-3 py-2">Impact Bar</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-200">
                ${piv.delays.map(d => `
                  <tr>
                    <td class="px-3 py-2 font-semibold">${esc(d.reason)}</td>
                    <td class="px-3 py-2 text-center font-mono font-bold">${d.count}</td>
                    <td class="px-3 py-2 text-right font-mono">${A.formatPct(d.pct)}</td>
                    <td class="px-3 py-2 w-36">
                      <div class="h-2 rounded-full bg-slate-100 overflow-hidden"><div class="h-full bg-amber-500" style="width:${Math.round(d.pct * 100)}%"></div></div>
                    </td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>

        <!-- 4. Weekly Activity Trend -->
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-5 py-3 font-bold text-xs">4. WEEKLY ACTIVITY TREND</div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-center">
              <thead class="bg-[#004b8d] text-white">
                <tr><th class="px-3 py-2 text-left">Week Starting</th><th class="px-2 py-2">Total</th><th class="px-2 py-2">Completed</th><th class="px-2 py-2">Incomplete</th><th class="px-2 py-2">Completion %</th></tr>
              </thead>
              <tbody class="divide-y divide-slate-200">
                ${piv.weekly.map(w => `
                  <tr>
                    <td class="px-3 py-2 text-left font-bold">${esc(w.week)}</td>
                    <td class="px-2 py-2 font-mono">${w.total}</td>
                    <td class="px-2 py-2 font-mono text-emerald-700 font-semibold">${w.completed}</td>
                    <td class="px-2 py-2 font-mono text-amber-700">${w.incomplete}</td>
                    <td class="px-2 py-2 font-mono font-bold">${A.formatPct(w.compPct)}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>

        <!-- 5. Project x Region Summary -->
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-5 py-3 font-bold text-xs">5. PROJECT &times; REGION UNIQUE SITES PERFORMANCE</div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-center">
              <thead class="bg-[#004b8d] text-white">
                <tr><th class="px-3 py-2 text-left">Project</th><th class="px-3 py-2 text-left">Region</th><th class="px-2 py-2">Total</th><th class="px-2 py-2">Completed</th><th class="px-2 py-2">Open</th><th class="px-2 py-2">Comp %</th><th class="px-3 py-2 text-right">PO Value</th></tr>
              </thead>
              <tbody class="divide-y divide-slate-200">
                ${piv.projectRegion.map(p => `
                  <tr>
                    <td class="px-3 py-2 text-left font-bold">${esc(p.project)}</td>
                    <td class="px-3 py-2 text-left">${esc(p.region)}</td>
                    <td class="px-2 py-2 font-mono">${p.total}</td>
                    <td class="px-2 py-2 font-mono text-emerald-700 font-semibold">${p.completed}</td>
                    <td class="px-2 py-2 font-mono text-amber-700">${p.open}</td>
                    <td class="px-2 py-2 font-mono font-bold">${A.formatPct(p.compPct)}</td>
                    <td class="px-3 py-2 text-right font-mono">${A.formatPKR(p.poValue)}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    `;
  }

  // --------------------------------------------------------------------------
  // VIEW D: TRACKER HEALTH AUDIT (Exact Replica of Tracker_Health)
  // --------------------------------------------------------------------------
  function renderTrackerHealthView(el, ctx) {
    const enriched = A.enrichTracker(ctx.state.tracker);
    const h = A.buildTrackerHealth(enriched);

    el.innerHTML = `
      <div class="grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
        <div class="bg-white rounded-xl border border-slate-200 p-4"><div class="text-slate-500 font-semibold">DATA CLEANLINESS SCORE</div><div class="text-2xl font-extrabold font-mono ${h.cleanPct >= 0.8 ? 'text-emerald-700' : 'text-amber-600'}">${A.formatPct(h.cleanPct)}</div><div class="text-[11px] text-slate-400">${h.cleanRows} clean of ${h.validTotal} site logs</div></div>
        <div class="bg-white rounded-xl border border-rose-200 p-4"><div class="text-rose-700 font-semibold">ROWS NEEDING FIX</div><div class="text-2xl font-extrabold font-mono text-rose-700">${h.flaggedCount}</div></div>
        <div class="bg-white rounded-xl border border-amber-200 p-4"><div class="text-amber-700 font-semibold">MISSING DELAY / PO STATUS</div><div class="text-2xl font-extrabold font-mono text-amber-700">${h.issueCounts['Missing Delay Reason']} / ${h.issueCounts['Missing PO Status']}</div></div>
        <div class="bg-white rounded-xl border border-sky-200 p-4"><div class="text-[#004b8d] font-semibold">0-AMT ORDERED / DUPLICATES</div><div class="text-2xl font-extrabold font-mono text-[#004b8d]">${h.issueCounts['PO Ordered with 0 Amount']} / ${h.issueCounts['Duplicate Entry']}</div></div>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3 flex items-center justify-between text-xs">
          <span class="font-bold">TRACKER HEALTH ACTION QUEUE (${h.flaggedCount} FLAGGED ROWS) — Click "Fix Row" to resolve immediately</span>
        </div>
        <div class="overflow-x-auto max-h-[60vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-3 py-2">Date</th>
                <th class="px-3 py-2">Team Lead</th>
                <th class="px-3 py-2">Link_ID</th>
                <th class="px-3 py-2">SOW</th>
                <th class="px-3 py-2">Act Status</th>
                <th class="px-3 py-2">PO Status</th>
                <th class="px-3 py-2">Issues Detected</th>
                <th class="px-3 py-2 text-center">Fix</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${h.flagged.length === 0 ? `
                <tr><td colspan="8" class="px-4 py-10 text-center text-emerald-700 font-bold">100% Clean! No Tracker Health issues found.</td></tr>
              ` : h.flagged.map(r => `
                <tr class="hover:bg-rose-50/50">
                  <td class="px-3 py-2 font-mono">${A.formatDisplayDate(r.date)}</td>
                  <td class="px-3 py-2 font-semibold">${esc(r.tl)}</td>
                  <td class="px-3 py-2 font-mono font-bold text-[#004b8d]">${esc(r.linkId)}</td>
                  <td class="px-3 py-2">${esc(r.sow)}</td>
                  <td class="px-3 py-2">${esc(r.activityStatus)}</td>
                  <td class="px-3 py-2">${esc(r.poStatus || '-')}</td>
                  <td class="px-3 py-2">
                    ${r.auditIssues.map(iss => `<span class="inline-block px-2 py-0.5 mr-1 mb-0.5 rounded bg-rose-100 text-rose-800 font-semibold text-[11px]">${esc(iss)}</span>`).join('')}
                  </td>
                  <td class="px-3 py-2 text-center">
                    <button data-health-fix="${r.id}" class="px-2.5 py-1 rounded-lg bg-[#004b8d] hover:bg-sky-800 text-white font-semibold">Fix Row</button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    el.querySelectorAll('[data-health-fix]').forEach(btn => {
      btn.onclick = () => ctx.openEditModal(Number(btn.dataset.healthFix));
    });
  }

  // --------------------------------------------------------------------------
  // VIEW E: EXECUTIVE EMAIL GENERATOR, LISTS MANAGER & PORTAL GUIDE
  // --------------------------------------------------------------------------
  function renderSettingsGuideView(el, ctx) {
    const tls = ctx.state.tlDirectory || [];
    el.innerHTML = `
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-5">
        <!-- Executive Email Generators (Replica of Portal_PM_Tools.bas) -->
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-xs space-y-3 text-xs">
          <h3 class="font-bold text-sm text-slate-900 flex items-center gap-2">
            <i data-lucide="mail" class="w-4 h-4 text-[#004b8d]"></i>
            <span>Executive Head Email Generators (Outlook-Ready HTML)</span>
          </h3>
          <p class="text-slate-500">Replicates <code>Portal_PM_Tools.bas</code>: generates clean HTML executive reports ready to open in browser, press <strong>Ctrl+A &rarr; Ctrl+C</strong>, and paste directly into Outlook.</p>
          <div class="flex flex-wrap gap-2 pt-1">
            <button id="genAllHeadMail" class="px-4 py-2.5 rounded-xl bg-[#004b8d] hover:bg-sky-800 text-white font-bold shadow">
              Generate All-TLs Head Email (.html)
            </button>
            <button id="genSingleMailJump" class="px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold shadow">
              Open Single-TL Report & Email
            </button>
          </div>
        </div>

        <!-- Active TL Directory Toggle (Drives Missing TL Alerts) -->
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-xs space-y-3 text-xs">
          <div class="flex items-center justify-between">
            <h3 class="font-bold text-sm text-slate-900">Active Team Leads List (Drives Missing TL Alerts)</h3>
            <button id="addTLDirBtn" class="px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-semibold">+ Add TL</button>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2 max-h-56 overflow-y-auto pr-1">
            ${tls.map((t, i) => `
              <div class="flex items-center justify-between px-3 py-1.5 rounded-lg border border-slate-200 bg-slate-50">
                <span class="font-semibold text-slate-800">${esc(t.name)}</span>
                <button data-toggle-tl="${i}" class="px-2 py-0.5 rounded font-bold text-[11px] ${String(t.status).toLowerCase() === 'active' ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-200 text-slate-600'}">${esc(t.status)}</button>
              </div>
            `).join('')}
          </div>
        </div>

        <!-- Portal Guide & Shortcuts (Replica of Guide & Macro_Help) -->
        <div class="lg:col-span-2 bg-white rounded-2xl border border-slate-200 p-5 shadow-xs space-y-3 text-xs">
          <h3 class="font-bold text-sm text-slate-900">Portal Guide, Daily Workflow & Keyboard Shortcuts</h3>
          <div class="grid grid-cols-1 sm:grid-cols-4 gap-3">
            <div class="p-3 rounded-xl bg-amber-50 border border-amber-200"><div class="font-bold text-amber-900">1. COLLECT & ENTER</div><p class="text-amber-800 mt-1">Use <strong>Entry Hub</strong> (Form, Mail Table Auto-Mapper for Jazz Centre/CMPak South/Jazz South, or Tracker Bulk Paste).</p></div>
            <div class="p-3 rounded-xl bg-sky-50 border border-sky-200"><div class="font-bold text-sky-900">2. FILTER & AUDIT</div><p class="text-sky-800 mt-1">Press <strong>Ctrl + Shift + B</strong> anywhere to filter 1–1,000+ Link IDs at once. Audit missing fields in <strong>Tracker Health</strong>.</p></div>
            <div class="p-3 rounded-xl bg-violet-50 border border-violet-200"><div class="font-bold text-violet-900">3. TRACK RESOURCES</div><p class="text-violet-800 mt-1">Record Leave, Relievers / Temp Cover, Notice, and Team Compositions in <strong>Resources, Leave & Teams</strong>.</p></div>
            <div class="p-3 rounded-xl bg-emerald-50 border border-emerald-200"><div class="font-bold text-emerald-900">4. EXPORT & SHARE</div><p class="text-emerald-800 mt-1">Export <strong>Ericsson Operations Executive Portal Activities.xlsx</strong> or standalone <strong>Payment Orders of All Unique Sites.xlsx</strong> in 1 click.</p></div>
          </div>
        </div>
      </div>
    `;

    document.getElementById('genSingleMailJump').onclick = () => ctx.switchTab('tlmonthly');
    document.getElementById('genAllHeadMail').onclick = () => {
      const enriched = A.enrichTracker(ctx.state.tracker);
      const unique = A.buildUniqueCompletedByTL(enriched, 'ALL');
      const html = generateAllTLsHeadEmailHtml(unique);
      downloadHtml(`Head_Mail_All_TLs_${new Date().toISOString().slice(0, 10)}.html`, html);
      ctx.toast('Downloaded All-TLs Executive Head Email (.html)!', 'success');
    };
    document.getElementById('addTLDirBtn').onclick = () => {
      const name = prompt('Enter new Team Lead full name:');
      if (!name || !name.trim()) return;
      ctx.state.tlDirectory.push({ name: name.trim(), status: 'Active' });
      ctx.saveState();
      ctx.populateDatalists();
      renderSettingsGuideView(el, ctx);
    };
    el.querySelectorAll('[data-toggle-tl]').forEach(b => {
      b.onclick = () => {
        const idx = Number(b.dataset.toggleTl);
        const cur = ctx.state.tlDirectory[idx];
        cur.status = String(cur.status).toLowerCase() === 'active' ? 'Inactive' : 'Active';
        ctx.saveState();
        renderSettingsGuideView(el, ctx);
      };
    });
  }

  function generateSingleTLHeadEmailHtml(rep) {
    return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>TL Report - ${esc(rep.tlName)}</title></head>
<body style="font-family:Calibri,Arial,sans-serif;color:#0f172a;max-width:960px;margin:20px auto;">
  <div style="background:#0f172a;color:#fff;padding:16px 20px;border-radius:8px 8px 0 0;">
    <h2 style="margin:0;font-size:18px;">Monthly Performance & PO Revenue Update — ${esc(rep.tlName)}</h2>
    <div style="font-size:12px;color:#93c5fd;margin-top:4px;">${esc(rep.project)} / ${esc(rep.region)} | Scope: ${esc(rep.monthFilter)} | Generated ${new Date().toLocaleDateString()}</div>
  </div>
  <div style="border:1px solid #cbd5e1;padding:16px;">
    <p>Dear Sir,</p>
    <p>Please find below the monthly activity and PO revenue summary (excluding non-billable ATP) for <strong>${esc(rep.tlName)}</strong>:</p>
    <table style="width:100%;border-collapse:collapse;font-size:12px;margin:12px 0;">
      <tr style="background:#004b8d;color:#fff;">
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">SOW</th>
        <th style="padding:8px;border:1px solid #cbd5e1;">Total</th>
        <th style="padding:8px;border:1px solid #cbd5e1;">Done</th>
        <th style="padding:8px;border:1px solid #cbd5e1;">Unique Billable</th>
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:right;">PO Value (PKR)</th>
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:right;">Generated Now</th>
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:right;">Balance Pending</th>
      </tr>
      ${rep.sowRows.map(s => `<tr>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:bold;">${esc(s.sow)}</td>
        <td style="padding:6px;border:1px solid #cbd5e1;text-align:center;">${s.total}</td>
        <td style="padding:6px;border:1px solid #cbd5e1;text-align:center;">${s.completed}</td>
        <td style="padding:6px;border:1px solid #cbd5e1;text-align:center;">${s.uniqueBillable}</td>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(s.poValue)}</td>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;text-align:right;color:#065f46;font-weight:bold;">${A.formatPKR(s.generatedNow)}</td>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(s.balancePending)}</td>
      </tr>`).join('')}
      <tr style="background:#f1f5f9;font-weight:bold;">
        <td style="padding:8px;border:1px solid #cbd5e1;">TOTAL (Excl. ATP)</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:center;">${rep.totalLogs}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:center;">${rep.doneCount}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:center;">${rep.totalUniqueBill}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(rep.totalPO)}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:right;color:#065f46;">${A.formatPKR(rep.totalGen)}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(rep.totalPend)}</td>
      </tr>
    </table>
    <p style="font-size:12px;color:#475569;">Regards,<br>Ericsson Operations Executive Portal</p>
  </div>
</body></html>`;
  }

  function generateAllTLsHeadEmailHtml(unique) {
    return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Executive Summary - All TLs</title></head>
<body style="font-family:Calibri,Arial,sans-serif;color:#0f172a;max-width:960px;margin:20px auto;">
  <div style="background:#0f172a;color:#fff;padding:16px 20px;border-radius:8px 8px 0 0;">
    <h2 style="margin:0;font-size:18px;">Ericsson Operations Executive Summary — All Team Leads</h2>
    <div style="font-size:12px;color:#93c5fd;margin-top:4px;">Generated ${new Date().toLocaleDateString()} | Unique Completed Sites & PO Revenue</div>
  </div>
  <div style="border:1px solid #cbd5e1;padding:16px;">
    <p>Dear Sir,</p>
    <p>Please find below the consolidated Team Lead performance and Payment Order summary across all unique completed activities:</p>
    <table style="width:100%;border-collapse:collapse;font-size:12px;margin:12px 0;">
      <tr style="background:#004b8d;color:#fff;">
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Team Lead</th>
        <th style="padding:8px;border:1px solid #cbd5e1;">Unique Sites</th>
        <th style="padding:8px;border:1px solid #cbd5e1;">PO Ordered</th>
        <th style="padding:8px;border:1px solid #cbd5e1;">PO Pending</th>
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:right;">Total PO (PKR)</th>
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:right;">Generatable Now</th>
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:right;">Balance Pending</th>
        <th style="padding:8px;border:1px solid #cbd5e1;text-align:right;">Trigger %</th>
      </tr>
      ${unique.summary.map(s => `<tr>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:bold;">${esc(s.tl)}</td>
        <td style="padding:6px;border:1px solid #cbd5e1;text-align:center;">${s.uniqueSites}</td>
        <td style="padding:6px;border:1px solid #cbd5e1;text-align:center;background:#d1fae5;">${s.poOrdered}</td>
        <td style="padding:6px;border:1px solid #cbd5e1;text-align:center;background:#fef3c7;">${s.poPending}</td>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(s.totalPoAmount)}</td>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;text-align:right;color:#065f46;font-weight:bold;">${A.formatPKR(s.generatableNow)}</td>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(s.balancePending)}</td>
        <td style="padding:6px 8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPct(s.triggerPct)}</td>
      </tr>`).join('')}
      <tr style="background:#f1f5f9;font-weight:bold;">
        <td style="padding:8px;border:1px solid #cbd5e1;">GRAND TOTAL</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:center;">${unique.grand.uniqueSites}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:center;">${unique.grand.poOrdered}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:center;">${unique.grand.poPending}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(unique.grand.totalPoAmount)}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:right;color:#065f46;">${A.formatPKR(unique.grand.generatableNow)}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPKR(unique.grand.balancePending)}</td>
        <td style="padding:8px;border:1px solid #cbd5e1;text-align:right;">${A.formatPct(unique.grand.triggerPct)}</td>
      </tr>
    </table>
    <p style="font-size:12px;color:#475569;">Regards,<br>Ericsson Operations Executive Portal</p>
  </div>
</body></html>`;
  }

  return {
    renderTLMonthlyReport,
    renderSiteTrackerView,
    renderPivotView,
    renderTrackerHealthView,
    renderSettingsGuideView
  };
})();
