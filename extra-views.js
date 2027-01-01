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

  // --------------------------------------------------------------------------
  // VIEW F: ONE-SHEET REGIONAL FACTOR, GPS DISTANCE & E2E BOQ CALCULATOR
  // --------------------------------------------------------------------------
  let rfDraft = {
    siteId: '',
    place: '',
    lat: '',
    lon: '',
    mode: 'Auto',
    boqItem: '',
    qty: 1,
    roadMetrics: null,
    detectedAddress: ''
  };
  let rfBulkText = '';
  let rfAutoTimer = null;

  function renderRegionalFactorView(el, ctx) {
    const R = window.PortalRegional;
    if (!R) {
      el.innerHTML = `<div class="p-6 bg-rose-50 border border-rose-200 rounded-2xl text-rose-800 text-xs">Regional Factor engine (regional-factor.js) not loaded.</div>`;
      return;
    }
    if (!rfDraft.boqItem && R.BOQ_ITEMS.length) rfDraft.boqItem = R.BOQ_ITEMS[0].item;
    if (!Array.isArray(ctx.state.regionalSites)) ctx.state.regionalSites = [];

    const sites = ctx.state.regionalSites;
    const calcRows = sites.map((s, idx) => ({ idx, ...s, ...R.calculateSiteApplicability(s) }));
    const grandBase = calcRows.reduce((a, r) => a + r.baseTotal, 0);
    const grandUplift = calcRows.reduce((a, r) => a + r.upliftAmount, 0);
    const grandFinal = calcRows.reduce((a, r) => a + r.finalAmount, 0);
    const applicableCount = calcRows.filter(r => r.factor > 1).length;

    const preview = R.calculateSiteApplicability(rfDraft);

    el.innerHTML = `
      <!-- Top KPI Summary Strip -->
      <div class="grid grid-cols-2 sm:grid-cols-5 gap-3 text-xs">
        <div class="bg-white rounded-xl border border-slate-200 p-3">
          <div class="text-slate-500 font-semibold">SITES ON SHEET</div>
          <div class="text-lg font-extrabold font-mono text-slate-900">${calcRows.length}</div>
        </div>
        <div class="bg-white rounded-xl border border-amber-200 p-3">
          <div class="text-amber-700 font-semibold">REGIONAL APPLICABLE</div>
          <div class="text-lg font-extrabold font-mono text-amber-700">${applicableCount} / ${calcRows.length}</div>
        </div>
        <div class="bg-white rounded-xl border border-slate-200 p-3">
          <div class="text-slate-500 font-semibold">BASE BOQ TOTAL</div>
          <div class="text-lg font-extrabold font-mono text-slate-900">PKR ${A.formatPKR(grandBase)}</div>
        </div>
        <div class="bg-white rounded-xl border border-sky-200 p-3">
          <div class="text-[#004b8d] font-semibold">REGIONAL UPLIFT</div>
          <div class="text-lg font-extrabold font-mono text-[#004b8d]">+PKR ${A.formatPKR(grandUplift)}</div>
        </div>
        <div class="bg-white rounded-xl border border-emerald-200 p-3">
          <div class="text-emerald-700 font-semibold">FINAL ADJUSTED PO</div>
          <div class="text-lg font-extrabold font-mono text-emerald-700">PKR ${A.formatPKR(grandFinal)}</div>
        </div>
      </div>

      <!-- 1. LIVE ONE-SHEET PLACE / COORDINATES & BY-ROAD CALCULATOR -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3.5 flex flex-wrap items-center justify-between gap-2">
          <div>
            <div class="font-bold text-sm">1. Live GPS Place Detection, By-Road Distance, Travel Time &amp; Regional Factor (A–I)</div>
            <div class="text-[11px] text-sky-300">Enter GPS Coordinates (Lat, Lon) to auto-detect Place Name + real By-Road Distance &amp; Drive Time from Hyderabad, Sukkur, Karachi &amp; DG Khan</div>
          </div>
          <div class="flex flex-wrap gap-2">
            <button id="rfExportExcelBtn" class="px-3.5 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold flex items-center gap-1.5 shadow">
              <i data-lucide="file-spreadsheet" class="w-3.5 h-3.5"></i> Export Regional Factor Sheet (.xlsx)
            </button>
          </div>
        </div>

        <div class="p-5 space-y-4 text-xs">
          <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Site / Link ID (Optional)</label>
              <input id="rfSiteId" value="${esc(rfDraft.siteId)}" placeholder="e.g. THL9150-THL5824" class="w-full rounded-lg border border-slate-300 px-3 py-2 font-mono" />
            </div>
            <div class="lg:col-span-2">
              <label class="block font-semibold text-amber-800 mb-1">Place Name OR Paste Lat, Lon *</label>
              <div class="flex gap-1.5">
                <input id="rfPlace" list="placesDatalist" value="${esc(rfDraft.place)}" placeholder="Paste 26.2442, 68.4100 OR type Nawabshah, Larkana, Fort Munroe..." class="flex-1 rounded-lg border border-amber-400 bg-amber-50/40 px-3 py-2 font-semibold" />
                <button type="button" id="rfOnlineGpsBtn" title="Auto-detect Place Name & real By-Road Distance + Travel Time" class="px-3 py-2 rounded-lg bg-[#004b8d] hover:bg-sky-800 text-white font-bold whitespace-nowrap flex items-center gap-1.5 shadow-sm">
                  <i data-lucide="navigation" class="w-3.5 h-3.5"></i> Detect Place &amp; Road
                </button>
              </div>
              <div id="rfDetectedSub" class="text-[11px] text-slate-500 mt-1 truncate">${rfDraft.detectedAddress ? `Detected: ${esc(rfDraft.detectedAddress)}` : 'Tip: Enter Lat & Lon below (or paste both here) to auto-detect place name, road KM & travel time.'}</div>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Area / Zone Mode</label>
              <select id="rfMode" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white font-semibold">
                ${R.ZONE_MODES.map(m => `<option value="${esc(m)}" ${m === rfDraft.mode ? 'selected' : ''}>${esc(m)}</option>`).join('')}
              </select>
            </div>

            <div>
              <label class="block font-semibold text-sky-800 mb-1">Latitude (e.g. 26.2442)</label>
              <input id="rfLat" type="number" step="any" value="${esc(rfDraft.lat)}" placeholder="26.2442" class="w-full rounded-lg border border-sky-300 bg-sky-50/30 px-3 py-2 font-mono font-semibold" />
            </div>
            <div>
              <label class="block font-semibold text-sky-800 mb-1">Longitude (e.g. 68.4100)</label>
              <input id="rfLon" type="number" step="any" value="${esc(rfDraft.lon)}" placeholder="68.4100" class="w-full rounded-lg border border-sky-300 bg-sky-50/30 px-3 py-2 font-mono font-semibold" />
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">E2E BOQ Item (19-Item Rate Card)</label>
              <select id="rfBoq" class="w-full rounded-lg border border-slate-300 px-3 py-2 bg-white">
                ${R.BOQ_ITEMS.map(b => `<option value="${esc(b.item)}" ${b.item === rfDraft.boqItem ? 'selected' : ''}>${esc(b.item)} — PKR ${A.formatPKR(b.rate)}</option>`).join('')}
              </select>
            </div>
            <div>
              <label class="block font-semibold text-slate-600 mb-1">Qty</label>
              <div class="flex gap-2">
                <input id="rfQty" type="number" min="1" value="${esc(rfDraft.qty)}" class="w-20 rounded-lg border border-slate-300 px-3 py-2 font-mono font-bold text-center" />
                <button type="button" id="rfAddBtn" class="flex-1 px-3 py-2 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-bold shadow flex items-center justify-center gap-1.5">
                  <i data-lucide="plus" class="w-3.5 h-3.5"></i> Add to Sheet
                </button>
              </div>
            </div>
          </div>

          <!-- Live Calculation Result Banner (Road Distances + Travel Time + Zone + PO) -->
          <div id="rfLivePreview" class="rounded-xl border ${preview.factor > 1 ? 'bg-amber-50/70 border-amber-300' : 'bg-emerald-50/70 border-emerald-300'} p-4 space-y-3">
            ${renderRfPreviewInner(preview)}
          </div>

          <!-- Bulk Paste Collapsible -->
          <details class="rounded-xl border border-slate-200 bg-slate-50/80">
            <summary class="px-4 py-2.5 cursor-pointer font-bold text-slate-700 hover:text-[#004b8d] flex items-center justify-between">
              <span>Bulk Paste Multiple Places or GPS Coordinates (1-Click Multi-Site Calculator)</span>
              <span class="text-[11px] font-normal text-slate-500">Click to expand</span>
            </summary>
            <div class="p-4 pt-2 border-t border-slate-200 space-y-2">
              <p class="text-[11px] text-slate-600">Paste one site per line (Tab or Pipe separated): <code>Site ID | Place Name or Lat,Lon | Mode (optional) | Qty (optional)</code> — uses the currently selected BOQ Item above.</p>
              <textarea id="rfBulkInput" rows="4" placeholder="KHI9035-KHI0075&#9;24.8607, 67.0011&#10;THL9150-THL5824&#9;26.2442, 68.4100&#10;SUK9258-SUK5998&#9;27.5590, 68.2120&#10;DGK4401-FTM1022&#9;29.9278, 69.9850" class="w-full rounded-lg border border-slate-300 p-2.5 font-mono text-xs bg-white">${esc(rfBulkText)}</textarea>
              <div class="flex justify-end gap-2">
                <button type="button" id="rfBulkRunBtn" class="px-4 py-2 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-bold shadow">Calculate &amp; Add All Pasted Sites</button>
              </div>
            </div>
          </details>
        </div>
      </div>

      <!-- 2. SAVED ONE-SHEET REGIONAL FACTOR REGISTER TABLE -->
      <div class="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div class="bg-[#0f172a] text-white px-5 py-3 flex flex-wrap items-center justify-between gap-2 text-xs">
          <div class="font-bold">2. One-Sheet Regional Factor, By-Road Distance &amp; Travel Time Register (${calcRows.length} Sites)</div>
          <div class="flex flex-wrap gap-2">
            ${calcRows.length ? `<button id="rfFetchAllRoadsBtn" class="px-3 py-1 rounded-lg bg-sky-600 hover:bg-sky-500 text-white font-bold flex items-center gap-1"><i data-lucide="route" class="w-3.5 h-3.5"></i> Detect Place &amp; Road Time (All Rows)</button>` : ''}
            <button id="rfLoadDemoBtn" class="px-2.5 py-1 rounded-lg bg-slate-700 hover:bg-slate-600 text-sky-200 font-semibold">Load 4 Demo Sites</button>
            ${calcRows.length ? `<button id="rfClearAllBtn" class="px-2.5 py-1 rounded-lg bg-rose-700 hover:bg-rose-600 text-white font-semibold">Clear Sheet</button>` : ''}
          </div>
        </div>
        <div class="overflow-x-auto max-h-[52vh]">
          <table class="w-full text-xs text-left table-sticky">
            <thead class="bg-[#004b8d] text-white">
              <tr>
                <th class="px-2 py-2.5 text-center">#</th>
                <th class="px-2.5 py-2.5">Site / Link ID</th>
                <th class="px-2.5 py-2.5">Detected Place / GPS</th>
                <th class="px-2 py-2.5 text-center">Hyderabad<br><span class="text-[10px] font-normal text-sky-200">KM / Time</span></th>
                <th class="px-2 py-2.5 text-center">Sukkur<br><span class="text-[10px] font-normal text-sky-200">KM / Time</span></th>
                <th class="px-2 py-2.5 text-center">Karachi<br><span class="text-[10px] font-normal text-sky-200">KM / Time</span></th>
                <th class="px-2 py-2.5 text-center">DG Khan<br><span class="text-[10px] font-normal text-sky-200">KM / Time</span></th>
                <th class="px-2 py-2.5 text-center">Zone</th>
                <th class="px-2.5 py-2.5 text-center">Applicability</th>
                <th class="px-2 py-2.5 text-center">Factor</th>
                <th class="px-2.5 py-2.5">E2E BOQ Item</th>
                <th class="px-2 py-2.5 text-center">Qty</th>
                <th class="px-2.5 py-2.5 text-right">Base (PKR)</th>
                <th class="px-2.5 py-2.5 text-right">Final PO (PKR)</th>
                <th class="px-2 py-2.5 text-center">Map/Del</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-200">
              ${calcRows.length === 0 ? `
                <tr><td colspan="15" class="px-4 py-8 text-center text-slate-500">No sites added yet. Paste Coordinates or enter a Place Name above and click <strong>Add to Sheet</strong>, or click <strong>Load 4 Demo Sites</strong>.</td></tr>
              ` : calcRows.map((r, i) => `
                <tr class="${i % 2 === 1 ? 'bg-slate-50/70' : 'bg-white'} hover:bg-sky-50">
                  <td class="px-2 py-2 text-center text-slate-400">${i + 1}</td>
                  <td class="px-2.5 py-2 font-mono font-bold text-[#004b8d] whitespace-nowrap">${esc(r.siteId || '-')}</td>
                  <td class="px-2.5 py-2 whitespace-nowrap">
                    <div class="font-semibold text-slate-900">${esc(r.place)}</div>
                    <div class="text-[10px] font-mono text-slate-500">${r.lat !== '' ? `${r.lat}, ${r.lon}` : 'No GPS'} • <span class="${r.roadSource === 'Road' ? 'text-emerald-700 font-bold' : ''}">${esc(r.roadSource || 'No GPS')}</span></div>
                  </td>
                  <td class="px-2 py-2 text-center font-mono whitespace-nowrap"><div class="font-bold">${r.dHyd !== null ? r.dHyd + ' km' : '-'}</div><div class="text-[10px] text-slate-500">${esc(r.hydTime)}</div></td>
                  <td class="px-2 py-2 text-center font-mono whitespace-nowrap"><div class="font-bold">${r.dSuk !== null ? r.dSuk + ' km' : '-'}</div><div class="text-[10px] text-slate-500">${esc(r.sukTime)}</div></td>
                  <td class="px-2 py-2 text-center font-mono whitespace-nowrap"><div class="font-bold">${r.dKhi !== null ? r.dKhi + ' km' : '-'}</div><div class="text-[10px] text-slate-500">${esc(r.khiTime)}</div></td>
                  <td class="px-2 py-2 text-center font-mono whitespace-nowrap"><div class="font-bold">${r.dDgk !== null ? r.dDgk + ' km' : '-'}</div><div class="text-[10px] text-slate-500">${esc(r.dgkTime)}</div></td>
                  <td class="px-2 py-2 text-center"><span class="px-2 py-0.5 rounded font-extrabold ${r.factor > 1 ? 'bg-amber-100 text-amber-900' : 'bg-emerald-100 text-emerald-800'}">${esc(r.zone)}</span></td>
                  <td class="px-2.5 py-2 text-center whitespace-nowrap">
                    <span class="px-2 py-0.5 rounded-full text-[11px] font-bold ${r.factor > 1 ? 'bg-amber-100 text-amber-900' : 'bg-slate-100 text-slate-700'}">${esc(r.applicable)}</span>
                  </td>
                  <td class="px-2 py-2 text-center font-mono font-bold">${r.factor.toFixed(1)}x</td>
                  <td class="px-2.5 py-2 max-w-[220px] truncate" title="${esc(r.boqItem)}">${esc(r.boqItem)}</td>
                  <td class="px-2 py-2 text-center font-mono">${r.qty}</td>
                  <td class="px-2.5 py-2 text-right font-mono">${A.formatPKR(r.baseTotal)}</td>
                  <td class="px-2.5 py-2 text-right font-mono font-extrabold text-emerald-700">${A.formatPKR(r.finalAmount)}</td>
                  <td class="px-2 py-2 text-center whitespace-nowrap">
                    <div class="inline-flex items-center gap-1">
                      ${r.mapsUrl ? `<a href="${esc(r.mapsUrl)}" target="_blank" rel="noopener noreferrer" class="p-1 rounded hover:bg-sky-100 text-[#004b8d]" title="Open Google Maps Driving Route from ${esc(r.nearestHub)}"><i data-lucide="map" class="w-3.5 h-3.5"></i></a>` : ''}
                      <button data-rf-del="${r.idx}" class="p-1 rounded hover:bg-rose-100 text-rose-600" title="Remove"><i data-lucide="trash-2" class="w-3.5 h-3.5"></i></button>
                    </div>
                  </td>
                </tr>
              `).join('')}
            </tbody>
            ${calcRows.length ? `
              <tfoot class="bg-slate-100 font-bold border-t-2 border-slate-300">
                <tr>
                  <td colspan="12" class="px-3 py-2.5 text-right">GRAND TOTAL (${calcRows.length} SITES) — Regional Uplift: +PKR ${A.formatPKR(grandUplift)}</td>
                  <td class="px-2.5 py-2.5 text-right font-mono">${A.formatPKR(grandBase)}</td>
                  <td class="px-2.5 py-2.5 text-right font-mono text-emerald-800">${A.formatPKR(grandFinal)}</td>
                  <td></td>
                </tr>
              </tfoot>
            ` : ''}
          </table>
        </div>
      </div>

      <!-- 3. REFERENCE CARDS ON SAME SHEET: REGIONAL FACTOR TABLE (A-I) + 19-ITEM E2E BOQ RATE CARD -->
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-5 text-xs">
        <div class="lg:col-span-5 bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-4 py-3 font-bold">Regional Factor Reference Table (Zones A – I)</div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-[#004b8d] text-white">
                <tr>
                  <th class="px-3 py-2 text-center">Zone</th>
                  <th class="px-3 py-2">Zone Definition</th>
                  <th class="px-3 py-2 text-center">Multiplier</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-200">
                ${R.ZONES.map((z, i) => `
                  <tr class="${i % 2 === 1 ? 'bg-slate-50' : 'bg-white'}">
                    <td class="px-3 py-2 text-center font-extrabold text-[#004b8d]">${esc(z.zone)}</td>
                    <td class="px-3 py-2 text-slate-700">${esc(z.def)}</td>
                    <td class="px-3 py-2 text-center font-mono font-bold ${z.factor > 1 ? 'text-amber-700' : 'text-emerald-700'}">${z.factor}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>

        <div class="lg:col-span-7 bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
          <div class="bg-[#0f172a] text-white px-4 py-3 flex items-center justify-between">
            <span class="font-bold">E2E BOQ Rate Card (19 Items — PKR)</span>
            <span class="text-[11px] text-sky-300">Click any row to load into calculator</span>
          </div>
          <div class="overflow-x-auto max-h-[380px]">
            <table class="w-full text-xs text-left table-sticky">
              <thead class="bg-[#004b8d] text-white">
                <tr>
                  <th class="px-2.5 py-2 text-center">#</th>
                  <th class="px-3 py-2">Items</th>
                  <th class="px-3 py-2 text-right">E2E Rate (PKR)</th>
                  <th class="px-2.5 py-2 text-right">1.1x (+10%)</th>
                  <th class="px-2.5 py-2 text-right">1.2x (+20%)</th>
                  <th class="px-2.5 py-2 text-right">1.3x (+30%)</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-200">
                ${R.BOQ_ITEMS.map((b, i) => `
                  <tr data-rf-pick-boq="${esc(b.item)}" class="${b.item === rfDraft.boqItem ? 'bg-sky-50 font-semibold' : (i % 2 === 1 ? 'bg-slate-50/70' : 'bg-white')} hover:bg-sky-100/70 cursor-pointer">
                    <td class="px-2.5 py-1.5 text-center text-slate-400">${b.id}</td>
                    <td class="px-3 py-1.5 text-slate-800">${esc(b.item)}</td>
                    <td class="px-3 py-1.5 text-right font-mono font-bold text-emerald-700">${A.formatPKR(b.rate)}</td>
                    <td class="px-2.5 py-1.5 text-right font-mono text-slate-600">${A.formatPKR(Math.round(b.rate * 1.1))}</td>
                    <td class="px-2.5 py-1.5 text-right font-mono text-slate-600">${A.formatPKR(Math.round(b.rate * 1.2))}</td>
                    <td class="px-2.5 py-1.5 text-right font-mono text-amber-800 font-semibold">${A.formatPKR(Math.round(b.rate * 1.3))}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    `;

    function refreshPreviewOnly() {
      const p = R.calculateSiteApplicability(rfDraft);
      const box = document.getElementById('rfLivePreview');
      if (!box) return;
      box.className = `rounded-xl border ${p.factor > 1 ? 'bg-amber-50/70 border-amber-300' : 'bg-emerald-50/70 border-emerald-300'} p-4 space-y-3`;
      box.innerHTML = renderRfPreviewInner(p);
      if (window.lucide) lucide.createIcons();
    }

    async function runDetectPlaceAndRoad(silent) {
      let lat = Number(rfDraft.lat);
      let lon = Number(rfDraft.lon);
      const pTxt = String(rfDraft.place || '').trim();
      const parsedFromPlace = R.parseCoordsText(pTxt);
      if (parsedFromPlace) {
        lat = parsedFromPlace.lat;
        lon = parsedFromPlace.lon;
        rfDraft.lat = lat;
        rfDraft.lon = lon;
        const latEl = document.getElementById('rfLat');
        const lonEl = document.getElementById('rfLon');
        if (latEl) latEl.value = lat;
        if (lonEl) lonEl.value = lon;
      }

      const subEl = document.getElementById('rfDetectedSub');

      // If no coordinates yet, geocode place name -> coordinates first!
      if (!isFinite(lat) || !isFinite(lon) || rfDraft.lat === '' || rfDraft.lon === '') {
        if (!pTxt) {
          if (!silent) ctx.toast('Enter Coordinates (Lat, Lon) or a Place Name first.', 'warn');
          return;
        }
        try {
          if (!silent) ctx.toast(`Finding GPS & Road routes for "${pTxt}"...`, 'info');
          const geo = await R.geocodePlaceOnline(pTxt);
          if (!geo) {
            if (!silent) ctx.toast(`Could not locate "${pTxt}" online. Try pasting Lat, Lon directly.`, 'warn');
            return;
          }
          lat = geo.lat;
          lon = geo.lon;
          rfDraft.lat = lat;
          rfDraft.lon = lon;
          rfDraft.detectedAddress = geo.displayName;
          const latEl = document.getElementById('rfLat');
          const lonEl = document.getElementById('rfLon');
          if (latEl) latEl.value = lat;
          if (lonEl) lonEl.value = lon;
        } catch (err) {
          if (!silent) ctx.toast('Online place search unavailable. Enter Lat & Lon manually.', 'warn');
          return;
        }
      }

      if (subEl) subEl.textContent = 'Detecting place name & calculating by-road distances + travel times...';
      try {
        const res = await R.detectPlaceAndRoute(lat, lon);
        rfDraft.roadMetrics = res.roadMetrics;
        rfDraft.detectedAddress = res.fullAddress || res.placeName;

        // Auto-fill Place Name if it was blank OR contained raw coordinates
        if (!pTxt || parsedFromPlace) {
          rfDraft.place = res.placeName;
          const plEl = document.getElementById('rfPlace');
          if (plEl) plEl.value = res.placeName;
        }
        if (subEl) {
          const srcLabel = res.roadMetrics.source === 'road' ? 'Live By-Road Route' : 'Estimated Road (Offline)';
          subEl.textContent = `Detected: ${res.fullAddress || res.placeName} (${srcLabel})`;
        }
        refreshPreviewOnly();
        if (!silent) {
          const pNow = R.calculateSiteApplicability(rfDraft);
          ctx.toast(`Detected "${rfDraft.place}" — Nearest: ${pNow.nearestHub} (${pNow.nearestKm} km, ${pNow.nearestTime}) • Zone ${pNow.zone}`, 'success');
        }
      } catch (err) {
        if (subEl) subEl.textContent = 'Using offline straight-line / estimated road calculation.';
        if (!silent) ctx.toast('Road lookup error: ' + err.message, 'warn');
      }
    }

    function scheduleAutoDetect() {
      clearTimeout(rfAutoTimer);
      const lat = Number(rfDraft.lat), lon = Number(rfDraft.lon);
      if (rfDraft.lat !== '' && rfDraft.lon !== '' && isFinite(lat) && isFinite(lon) && lat >= 23 && lat <= 37 && lon >= 60 && lon <= 78) {
        rfAutoTimer = setTimeout(() => runDetectPlaceAndRoad(true), 650);
      }
    }

    document.getElementById('rfSiteId').oninput = (e) => { rfDraft.siteId = e.target.value; };
    document.getElementById('rfPlace').oninput = (e) => {
      rfDraft.place = e.target.value;
      rfDraft.roadMetrics = null;
      const parsed = R.parseCoordsText(rfDraft.place);
      if (parsed) {
        rfDraft.lat = parsed.lat;
        rfDraft.lon = parsed.lon;
        document.getElementById('rfLat').value = parsed.lat;
        document.getElementById('rfLon').value = parsed.lon;
        refreshPreviewOnly();
        scheduleAutoDetect();
        return;
      }
      const hit = R.lookupPlace(rfDraft.place);
      if (hit) {
        rfDraft.lat = hit.lat;
        rfDraft.lon = hit.lon;
        document.getElementById('rfLat').value = hit.lat;
        document.getElementById('rfLon').value = hit.lon;
        refreshPreviewOnly();
        scheduleAutoDetect();
        return;
      }
      refreshPreviewOnly();
    };
    document.getElementById('rfLat').oninput = (e) => {
      rfDraft.lat = e.target.value;
      rfDraft.roadMetrics = null;
      refreshPreviewOnly();
      scheduleAutoDetect();
    };
    document.getElementById('rfLon').oninput = (e) => {
      rfDraft.lon = e.target.value;
      rfDraft.roadMetrics = null;
      refreshPreviewOnly();
      scheduleAutoDetect();
    };
    document.getElementById('rfMode').onchange = (e) => { rfDraft.mode = e.target.value; refreshPreviewOnly(); };
    document.getElementById('rfBoq').onchange = (e) => { rfDraft.boqItem = e.target.value; refreshPreviewOnly(); };
    document.getElementById('rfQty').oninput = (e) => { rfDraft.qty = Number(e.target.value) || 1; refreshPreviewOnly(); };

    document.getElementById('rfOnlineGpsBtn').onclick = () => runDetectPlaceAndRoad(false);

    document.getElementById('rfAddBtn').onclick = () => {
      if (!rfDraft.place.trim() && (rfDraft.lat === '' || rfDraft.lon === '')) {
        return ctx.toast('Enter Coordinates (Lat, Lon) or a Place Name first.', 'warn');
      }
      const p = R.calculateSiteApplicability(rfDraft);
      ctx.state.regionalSites.push({
        siteId: rfDraft.siteId.trim() || `SITE-${ctx.state.regionalSites.length + 1}`,
        place: rfDraft.place.trim() || p.place,
        lat: p.lat,
        lon: p.lon,
        mode: rfDraft.mode,
        boqItem: rfDraft.boqItem,
        qty: p.qty,
        roadMetrics: rfDraft.roadMetrics ? JSON.parse(JSON.stringify(rfDraft.roadMetrics)) : null
      });
      ctx.saveState();
      rfDraft.siteId = '';
      rfDraft.place = '';
      rfDraft.lat = '';
      rfDraft.lon = '';
      rfDraft.qty = 1;
      rfDraft.roadMetrics = null;
      rfDraft.detectedAddress = '';
      ctx.toast(`Added to sheet: Zone ${p.zone} (${p.factor.toFixed(1)}x) — PKR ${A.formatPKR(p.finalAmount)}`, 'success');
      renderRegionalFactorView(el, ctx);
    };

    document.getElementById('rfBulkRunBtn').onclick = () => {
      const txt = document.getElementById('rfBulkInput').value.trim();
      if (!txt) return ctx.toast('Paste at least one line first.', 'warn');
      rfBulkText = txt;
      const lines = txt.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
      let added = 0;
      lines.forEach(line => {
        const parts = line.includes('\t') ? line.split('\t') : line.includes('|') ? line.split('|') : [line];
        let siteId = '', place = '', mode = 'Auto', qty = 1;
        if (parts.length === 1) {
          place = parts[0].trim();
          siteId = `SITE-${ctx.state.regionalSites.length + 1}`;
        } else {
          siteId = parts[0].trim() || `SITE-${ctx.state.regionalSites.length + 1}`;
          place = (parts[1] || '').trim();
          if (parts[2] && R.ZONE_MODES.includes(parts[2].trim())) mode = parts[2].trim();
          if (parts[3] && Number(parts[3]) > 0) qty = Number(parts[3]);
          else if (parts[2] && Number(parts[2]) > 0) qty = Number(parts[2]);
        }
        if (!place) return;
        const p = R.calculateSiteApplicability({ siteId, place, lat: '', lon: '', mode, boqItem: rfDraft.boqItem, qty });
        ctx.state.regionalSites.push({ siteId, place, lat: p.lat, lon: p.lon, mode, boqItem: rfDraft.boqItem, qty, roadMetrics: null });
        added++;
      });
      ctx.saveState();
      rfBulkText = '';
      ctx.toast(`Added ${added} site(s)! Click "Detect Place & Road Time (All Rows)" to fetch exact driving KM & travel time.`, 'success');
      renderRegionalFactorView(el, ctx);
    };

    const fetchAllBtn = document.getElementById('rfFetchAllRoadsBtn');
    if (fetchAllBtn) {
      fetchAllBtn.onclick = async () => {
        const list = ctx.state.regionalSites || [];
        if (!list.length) return;
        fetchAllBtn.disabled = true;
        ctx.toast(`Detecting Place Name & By-Road Distances for ${list.length} site(s)...`, 'info');
        let updated = 0;
        for (let i = 0; i < list.length; i++) {
          const item = list[i];
          const p = R.calculateSiteApplicability(item);
          if (p.lat === '' || p.lon === '') continue;
          try {
            const res = await R.detectPlaceAndRoute(p.lat, p.lon);
            item.lat = res.lat;
            item.lon = res.lon;
            item.roadMetrics = res.roadMetrics;
            if (!item.place || R.parseCoordsText(item.place)) {
              item.place = res.placeName;
            }
            updated++;
          } catch (e) { /* continue */ }
        }
        ctx.saveState();
        ctx.toast(`Updated By-Road Distance, Travel Time & Place for ${updated} site(s)!`, 'success');
        renderRegionalFactorView(el, ctx);
      };
    }

    document.getElementById('rfLoadDemoBtn').onclick = () => {
      const demos = [
        { siteId: 'KHI9035-KHI0075', place: 'Karachi', lat: 24.8607, lon: 67.0011, mode: 'Auto', boqItem: R.BOQ_ITEMS[2].item, qty: 1, roadMetrics: null },
        { siteId: 'THL9150-THL5824', place: 'Nawabshah', lat: 26.2442, lon: 68.41, mode: 'Auto', boqItem: R.BOQ_ITEMS[0].item, qty: 1, roadMetrics: null },
        { siteId: 'SUK9258-SUK5998', place: 'Larkana', lat: 27.559, lon: 68.212, mode: 'Auto', boqItem: R.BOQ_ITEMS[2].item, qty: 1, roadMetrics: null },
        { siteId: 'DGK4401-FTM1022', place: 'Fort Munroe', lat: 29.9278, lon: 69.985, mode: 'Auto', boqItem: R.BOQ_ITEMS[1].item, qty: 1, roadMetrics: null }
      ];
      ctx.state.regionalSites.push(...demos);
      ctx.saveState();
      ctx.toast('Added 4 demonstration sites across Zones A, B, F & G!', 'success');
      renderRegionalFactorView(el, ctx);
    };

    const clearBtn = document.getElementById('rfClearAllBtn');
    if (clearBtn) {
      clearBtn.onclick = () => {
        if (!confirm('Clear all rows from the Regional Factor sheet?')) return;
        ctx.state.regionalSites = [];
        ctx.saveState();
        renderRegionalFactorView(el, ctx);
      };
    }

    document.getElementById('rfExportExcelBtn').onclick = async () => {
      try {
        ctx.toast('Building Regional_Factor_Distance_Calculator.xlsx...', 'info');
        await window.PortalExcel.exportRegionalFactorExcel(ctx.state.regionalSites);
        ctx.toast('Downloaded: Regional_Factor_Distance_Calculator.xlsx (with Road Distances, Travel Time & Live Formulas!)', 'success');
      } catch (err) {
        ctx.toast('Export failed: ' + err.message, 'error');
      }
    };

    el.querySelectorAll('[data-rf-del]').forEach(btn => {
      btn.onclick = () => {
        const idx = Number(btn.dataset.rfDel);
        ctx.state.regionalSites.splice(idx, 1);
        ctx.saveState();
        renderRegionalFactorView(el, ctx);
      };
    });

    el.querySelectorAll('[data-rf-pick-boq]').forEach(tr => {
      tr.onclick = () => {
        rfDraft.boqItem = tr.dataset.rfPickBoq;
        document.getElementById('rfBoq').value = rfDraft.boqItem;
        refreshPreviewOnly();
        ctx.toast(`Selected BOQ: ${rfDraft.boqItem}`, 'info');
      };
    });

    if (window.lucide) lucide.createIcons();
  }

  function renderRfPreviewInner(p) {
    const srcBadge = p.roadSource === 'Road'
      ? '<span class="px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold text-[10px]">BY ROAD (LIVE)</span>'
      : (p.roadSource === 'Est.' ? '<span class="px-2 py-0.5 rounded bg-slate-200 text-slate-700 font-semibold text-[10px]">AIR / EST. ROAD</span>' : '');

    return `
      <div class="flex flex-wrap items-center justify-between gap-3">
        <div class="flex flex-wrap items-center gap-2">
          <span class="px-2.5 py-1 rounded-lg font-extrabold text-sm ${p.factor > 1 ? 'bg-amber-600 text-white' : 'bg-emerald-700 text-white'}">ZONE ${esc(p.zone)}</span>
          <span class="px-2.5 py-1 rounded-lg font-bold ${p.factor > 1 ? 'bg-amber-100 text-amber-900' : 'bg-emerald-100 text-emerald-900'}">${esc(p.applicable)} • ${p.factor.toFixed(1)}x</span>
          ${srcBadge}
          <span class="text-slate-700 font-medium">${esc(p.reason)}</span>
        </div>
        <div class="flex flex-wrap items-center gap-4 font-mono">
          <span>Base: <strong>PKR ${A.formatPKR(p.baseTotal)}</strong></span>
          <span>Uplift: <strong class="text-amber-800">+PKR ${A.formatPKR(p.upliftAmount)}</strong></span>
          <span class="text-sm">Final PO: <strong class="text-emerald-800">PKR ${A.formatPKR(p.finalAmount)}</strong></span>
        </div>
      </div>
      <div class="grid grid-cols-2 sm:grid-cols-4 gap-2 pt-2 border-t border-slate-300/60 font-mono text-[11px]">
        <div class="px-3 py-2 rounded-lg bg-white/90 border ${p.nearestHub === 'Hyderabad' ? 'border-sky-500 ring-1 ring-sky-300' : 'border-slate-200'}">
          <div class="flex justify-between text-slate-500"><span>Hyderabad</span><span>${p.nearestHub === 'Hyderabad' ? '★ Nearest' : ''}</span></div>
          <div class="text-xs font-extrabold text-slate-900 mt-0.5">${p.dHyd !== null ? p.dHyd + ' KM' : '—'} <span class="font-normal text-[#004b8d]">(${esc(p.hydTime)})</span></div>
        </div>
        <div class="px-3 py-2 rounded-lg bg-white/90 border ${p.nearestHub === 'Sukkur' ? 'border-sky-500 ring-1 ring-sky-300' : 'border-slate-200'}">
          <div class="flex justify-between text-slate-500"><span>Sukkur</span><span>${p.nearestHub === 'Sukkur' ? '★ Nearest' : ''}</span></div>
          <div class="text-xs font-extrabold text-slate-900 mt-0.5">${p.dSuk !== null ? p.dSuk + ' KM' : '—'} <span class="font-normal text-[#004b8d]">(${esc(p.sukTime)})</span></div>
        </div>
        <div class="px-3 py-2 rounded-lg bg-white/90 border ${p.nearestHub === 'Karachi' ? 'border-sky-500 ring-1 ring-sky-300' : 'border-slate-200'}">
          <div class="flex justify-between text-slate-500"><span>Karachi</span><span>${p.nearestHub === 'Karachi' ? '★ Nearest' : ''}</span></div>
          <div class="text-xs font-extrabold text-slate-900 mt-0.5">${p.dKhi !== null ? p.dKhi + ' KM' : '—'} <span class="font-normal text-[#004b8d]">(${esc(p.khiTime)})</span></div>
        </div>
        <div class="px-3 py-2 rounded-lg bg-white/90 border ${p.nearestHub === 'DG Khan' ? 'border-sky-500 ring-1 ring-sky-300' : 'border-slate-200'}">
          <div class="flex justify-between text-slate-500"><span>DG Khan</span><span>${p.nearestHub === 'DG Khan' ? '★ Nearest' : ''}</span></div>
          <div class="text-xs font-extrabold text-slate-900 mt-0.5">${p.dDgk !== null ? p.dDgk + ' KM' : '—'} <span class="font-normal text-[#004b8d]">(${esc(p.dgkTime)})</span></div>
        </div>
      </div>
      ${p.mapsUrl ? `
        <div class="flex flex-wrap items-center justify-between gap-2 text-[11px] pt-1">
          <span class="text-slate-700">Nearest Designated City: <strong>${esc(p.nearestHub)}</strong> — <strong>${p.nearestKm} KM</strong> • Est. Travel Time: <strong>${esc(p.nearestTime)}</strong></span>
          <a href="${esc(p.mapsUrl)}" target="_blank" rel="noopener noreferrer" class="px-2.5 py-1 rounded-lg bg-white border border-sky-300 text-[#004b8d] hover:bg-sky-50 font-bold inline-flex items-center gap-1">
            <i data-lucide="external-link" class="w-3 h-3"></i> Open Driving Route in Google Maps
          </a>
        </div>
      ` : ''}
    `;
  }

  return {
    renderTLMonthlyReport,
    renderSiteTrackerView,
    renderPivotView,
    renderTrackerHealthView,
    renderSettingsGuideView,
    renderRegionalFactorView
  };
})();
