// ============================================================================
// ERICSSON OPERATIONS EXECUTIVE PORTAL — EXCEL IMPORT & DUAL EXPORT ENGINE
// Supports:
//   1. Importing any .xlsx / .xlsm Portal workbook (Tracker + Alerts + Roster)
//   2. Exporting "Ericsson Operations Executive Portal Activities.xlsx"
//      (Full styled multi-sheet Portal workbook with live Excel formulas)
//   3. Exporting "Payment Orders of All Unique Sites.xlsx"
//      (Executive Summary with hyperlinks + 1 formatted tab per TL)
// ============================================================================

window.PortalExcel = (function () {
  const NAVY = 'FF0F172A';
  const BLUE = 'FF004B8D';
  const ZEBRA = 'FFF1F5F9';
  const GREEN_BG = 'FFD1FAE5';
  const GREEN_FG = 'FF065F46';
  const AMBER_BG = 'FFFEF3C7';
  const AMBER_FG = 'FF92400E';
  const RED_BG = 'FFFEE2E2';
  const RED_FG = 'FF991B1B';
  const BORDER_CLR = 'FFCBD5E1';

  const thinBorder = {
    top: { style: 'thin', color: { argb: BORDER_CLR } },
    left: { style: 'thin', color: { argb: BORDER_CLR } },
    bottom: { style: 'thin', color: { argb: BORDER_CLR } },
    right: { style: 'thin', color: { argb: BORDER_CLR } }
  };

  function cleanSheetName(name) {
    return String(name || 'Sheet')
      .replace(/[\\/?*[\]:]/g, ' ')
      .trim()
      .slice(0, 31) || 'Sheet';
  }

  function downloadBuffer(buffer, filename) {
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 1000);
  }

  function styleBanner(ws, rangeRef, text) {
    ws.mergeCells(rangeRef);
    const cell = ws.getCell(rangeRef.split(':')[0]);
    cell.value = text;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    cell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    ws.getRow(1).height = 30;
  }

  function styleHeaderRow(ws, rowIdx, colCount) {
    const row = ws.getRow(rowIdx);
    row.height = 28;
    for (let c = 1; c <= colCount; c++) {
      const cell = row.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = thinBorder;
    }
  }

  function isoToExcelDate(iso) {
    if (!iso) return null;
    const parts = String(iso).split('-');
    if (parts.length !== 3) return iso;
    const d = new Date(Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2])));
    return isNaN(d.getTime()) ? iso : d;
  }

  // --------------------------------------------------------------------------
  // EXPORT #1: "Ericsson Operations Executive Portal Activities.xlsx"
  // Full multi-sheet Executive Portal Activities workbook
  // --------------------------------------------------------------------------
  async function exportPortalActivitiesExcel(rawRows, tlDirectory, aspRoster, regionalResources, upperHierarchy, ericssonContacts) {
    if (typeof ExcelJS === 'undefined') {
      throw new Error('ExcelJS library failed to load. Please check internet connection.');
    }

    const A = window.PortalAnalytics;
    const enriched = A.enrichTracker(rawRows);
    const uniqueData = A.buildUniqueCompletedByTL(enriched, 'ALL');
    const missingData = A.buildMissingTLMatrix(enriched, tlDirectory);

    const wb = new ExcelJS.Workbook();
    wb.creator = 'Ericsson Operations Executive Portal Web';
    wb.created = new Date();

    // ------------------------------------------------------------------------
    // SHEET 1: Dashboard (Executive Summary)
    // ------------------------------------------------------------------------
    const wsDash = wb.addWorksheet('Dashboard', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: NAVY } }
    });
    styleBanner(wsDash, 'A1:I1', 'ERICSSON OPERATIONS EXECUTIVE PORTAL ACTIVITIES — EXECUTIVE DASHBOARD');
    wsDash.getCell('A2').value = `Exported from Web Portal on ${new Date().toLocaleString()} — All metrics linked live to Tracker & TL sheets.`;
    wsDash.getCell('A2').font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } };
    wsDash.getRow(2).height = 20;

    // KPI Summary Table
    wsDash.getRow(4).values = ['#', 'Team Lead', 'Unique Completed Sites', 'PO Ordered', 'PO Pending', 'Total PO Amount (PKR)', 'Generatable Now (PKR)', 'Balance Pending (PKR)', 'Trigger %'];
    styleHeaderRow(wsDash, 4, 9);

    uniqueData.summary.forEach((s, i) => {
      const rIdx = 5 + i;
      const row = wsDash.getRow(rIdx);
      row.values = [s.sno, s.tl, s.uniqueSites, s.poOrdered, s.poPending, s.totalPoAmount, s.generatableNow, s.balancePending, s.triggerPct];
      row.height = 22;
      for (let c = 1; c <= 9; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10, bold: c === 2 };
        cell.border = thinBorder;
        if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
        if ([1, 3, 4, 5].includes(c)) cell.alignment = { horizontal: 'center', vertical: 'middle' };
        if ([6, 7, 8].includes(c)) cell.numFmt = '#,##0';
        if (c === 9) cell.numFmt = '0.00%';
      }
      row.getCell(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
      row.getCell(5).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
    });

    const dashLast = 4 + uniqueData.summary.length;
    const dashTot = dashLast + 1;
    const totRow = wsDash.getRow(dashTot);
    totRow.height = 24;
    totRow.getCell(2).value = 'GRAND TOTAL (ALL TLs)';
    if (uniqueData.summary.length > 0) {
      totRow.getCell(3).value = { formula: `SUM(C5:C${dashLast})` };
      totRow.getCell(4).value = { formula: `SUM(D5:D${dashLast})` };
      totRow.getCell(5).value = { formula: `SUM(E5:E${dashLast})` };
      totRow.getCell(6).value = { formula: `SUM(F5:F${dashLast})` };
      totRow.getCell(7).value = { formula: `SUM(G5:G${dashLast})` };
      totRow.getCell(8).value = { formula: `SUM(H5:H${dashLast})` };
      totRow.getCell(9).value = { formula: `IF(F${dashTot}=0,0,G${dashTot}/F${dashTot})` };
    }
    for (let c = 1; c <= 9; c++) {
      const cell = totRow.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      cell.font = { name: 'Calibri', size: 11, bold: true };
      cell.border = { top: { style: 'medium', color: { argb: NAVY } }, bottom: { style: 'double', color: { argb: NAVY } } };
      if ([3, 4, 5].includes(c)) cell.alignment = { horizontal: 'center', vertical: 'middle' };
      if ([3, 4, 5, 6, 7, 8].includes(c)) cell.numFmt = '#,##0';
      if (c === 9) cell.numFmt = '0.00%';
    }
    wsDash.columns = [
      { width: 6 }, { width: 24 }, { width: 20 }, { width: 14 },
      { width: 14 }, { width: 22 }, { width: 22 }, { width: 22 }, { width: 13 }
    ];

    // ------------------------------------------------------------------------
    // SHEET 2: Tracker (Exact Portal Columns + Live Excel Formulas)
    // ------------------------------------------------------------------------
    const wsTr = wb.addWorksheet('Tracker', {
      views: [{ state: 'frozen', ySplit: 2 }],
      properties: { tabColor: { argb: BLUE } }
    });
    styleBanner(wsTr, 'A1:AI1', 'ERICSSON OPERATIONS TRACKER — ALL ACTIVITIES & LIVE JOINT SYNC');

    const trHeaders = [
      'TL', 'Project', 'Region', 'SOW', 'Date', 'Day, Month', 'Link_ID', 'NEID',
      'PID-A', 'PO No.', 'UID', 'Attendance', 'Work Status', 'Activity Status',
      'Remarks', 'Delay Reason', 'PO Status', 'GR Number', 'GR Status', 'PO Amount',
      'Blocker Owner', 'Planned Date', 'Target Date', 'Joint / Support TL',
      'Invoice Status', 'PO Creation Date', 'Week', 'Month', 'Final Status',
      'Site Status', 'Row Health', 'GR Triggered %', 'GR Triggered (PKR)',
      'GR Pending (PKR)', 'Milestone Reminder'
    ];
    wsTr.getRow(2).values = trHeaders;
    styleHeaderRow(wsTr, 2, trHeaders.length);

    enriched.forEach((r, idx) => {
      const rIdx = 3 + idx;
      const row = wsTr.getRow(rIdx);
      row.values = [
        r.tl, r.project, r.region, r.sow, isoToExcelDate(r.date), r.dayMonth,
        r.linkId, r.neid, r.pidA, r.poNo, r.uid, r.attendance, r.workStatus,
        r.activityStatus, r.remarks, r.delayReason, r.poStatus, r.grNumber,
        r.grStatus, r.poAmount || 0, r.blockerOwner, isoToExcelDate(r.plannedDate),
        isoToExcelDate(r.targetDate), r.jointTL, r.invoiceStatus,
        isoToExcelDate(r.poCreationDate), r.week, r.month, r.finalStatus,
        r.siteStatus, r.rowHealth, r.grPct,
        { formula: `T${rIdx}*AF${rIdx}` },
        { formula: `T${rIdx}-AG${rIdx}` },
        r.reminder
      ];
      row.height = 20;
      for (let c = 1; c <= trHeaders.length; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
      if (r.date) row.getCell(5).numFmt = 'd-mmm-yy';
      if (r.plannedDate) row.getCell(22).numFmt = 'd-mmm-yy';
      if (r.targetDate) row.getCell(23).numFmt = 'd-mmm-yy';
      if (r.poCreationDate) row.getCell(26).numFmt = 'd-mmm-yy';
      row.getCell(20).numFmt = '#,##0';
      row.getCell(32).numFmt = '0%';
      row.getCell(33).numFmt = '#,##0';
      row.getCell(34).numFmt = '#,##0';

      // Status badges
      const actLow = String(r.activityStatus || '').toLowerCase();
      if (actLow === 'completed') {
        row.getCell(14).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
        row.getCell(14).font = { name: 'Calibri', size: 10, bold: true, color: { argb: GREEN_FG } };
      } else if (actLow === 'incomplete') {
        row.getCell(14).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
        row.getCell(14).font = { name: 'Calibri', size: 10, bold: true, color: { argb: AMBER_FG } };
      }
      const poLow = String(r.poStatus || '').toLowerCase();
      if (poLow === 'ordered') {
        row.getCell(17).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
        row.getCell(17).font = { name: 'Calibri', size: 10, bold: true, color: { argb: GREEN_FG } };
      } else if (poLow === 'approval pending' || poLow === 'not received') {
        row.getCell(17).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
        row.getCell(17).font = { name: 'Calibri', size: 10, bold: true, color: { argb: AMBER_FG } };
      }
    });

    wsTr.autoFilter = { from: 'A2', to: `AI${Math.max(2, 2 + enriched.length)}` };
    wsTr.columns = [
      { width: 18 }, { width: 10 }, { width: 10 }, { width: 14 }, { width: 12 }, { width: 11 },
      { width: 22 }, { width: 12 }, { width: 16 }, { width: 15 }, { width: 14 }, { width: 11 },
      { width: 12 }, { width: 15 }, { width: 32 }, { width: 18 }, { width: 16 }, { width: 14 },
      { width: 22 }, { width: 14 }, { width: 15 }, { width: 12 }, { width: 12 }, { width: 18 },
      { width: 14 }, { width: 14 }, { width: 12 }, { width: 10 }, { width: 14 }, { width: 12 },
      { width: 18 }, { width: 13 }, { width: 16 }, { width: 16 }, { width: 34 }
    ];

    // ------------------------------------------------------------------------
    // SHEET 3: PO_Pending
    // ------------------------------------------------------------------------
    const wsPO = wb.addWorksheet('PO_Pending', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FFD97706' } }
    });
    styleBanner(wsPO, 'A1:L1', 'PO PENDING & ACTION QUEUE — APPROVAL PENDING / NOT RECEIVED');
    const poRows = [];
    uniqueData.tlNames.forEach((tl) => {
      uniqueData.byTL[tl].forEach((item) => {
        if (['approval pending', 'not received', 'n/a'].includes(item.poStatus.toLowerCase()) || item.poAmount === 0) {
          poRows.push(item);
        }
      });
    });
    wsPO.getRow(4).values = ['#', 'Team Lead', 'Site / Link ID', 'SOW', 'Project', 'Region', 'Completed Date', 'PID', 'PO No.', 'PO Status', 'GR Status', 'PO Amount (PKR)'];
    styleHeaderRow(wsPO, 4, 12);
    poRows.forEach((p, idx) => {
      const rIdx = 5 + idx;
      const row = wsPO.getRow(rIdx);
      row.values = [idx + 1, p.tl, p.linkId, p.sow, p.project, p.region, isoToExcelDate(p.completedDate), p.pid, p.poNo, p.poStatus, p.grStatus, p.poAmount];
      row.height = 20;
      for (let c = 1; c <= 12; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
      if (p.completedDate) row.getCell(7).numFmt = 'd-mmm-yy';
      row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
      row.getCell(10).font = { name: 'Calibri', size: 10, bold: true, color: { argb: AMBER_FG } };
      row.getCell(12).numFmt = '#,##0';
    });
    wsPO.autoFilter = { from: 'A4', to: `L${Math.max(4, 4 + poRows.length)}` };
    wsPO.columns = [
      { width: 5 }, { width: 18 }, { width: 22 }, { width: 14 }, { width: 10 }, { width: 10 },
      { width: 14 }, { width: 16 }, { width: 15 }, { width: 16 }, { width: 22 }, { width: 16 }
    ];

    // ------------------------------------------------------------------------
    // SHEET 4: Missing_TL_Alerts
    // ------------------------------------------------------------------------
    const wsMiss = wb.addWorksheet('Missing_TL_Alerts', {
      views: [{ state: 'frozen', xSplit: 4, ySplit: 4 }],
      properties: { tabColor: { argb: 'FFDC2626' } }
    });
    styleBanner(wsMiss, 'A1:AJ1', `MISSING DAILY ACTIVITY ALERTS — ${missingData.yearMonth} (UP TO DAY ${missingData.maxDay})`);
    const missHeaders = ['Team Lead', 'Status', 'Logged', 'Missing'];
    for (let d = 1; d <= 31; d++) missHeaders.push(String(d));
    missHeaders.push('Compliance');
    wsMiss.getRow(4).values = missHeaders;
    styleHeaderRow(wsMiss, 4, missHeaders.length);

    missingData.matrix.forEach((m, idx) => {
      const rIdx = 5 + idx;
      const row = wsMiss.getRow(rIdx);
      row.values = [m.tl, m.status, m.loggedDays, m.missingCount, ...m.days, m.compliance];
      row.height = 20;
      for (let c = 1; c <= missHeaders.length; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 9, bold: c === 1 || c === missHeaders.length };
        cell.border = thinBorder;
        if (c > 1) cell.alignment = { horizontal: 'center', vertical: 'middle' };
        const val = cell.value;
        if (val === '✓') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
          cell.font = { name: 'Calibri', size: 9, bold: true, color: { argb: GREEN_FG } };
        } else if (val === 'MISS') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED_BG } };
          cell.font = { name: 'Calibri', size: 8, bold: true, color: { argb: RED_FG } };
        }
      }
      const compCell = row.getCell(missHeaders.length);
      if (m.missingCount > 0) {
        compCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED_BG } };
        compCell.font = { name: 'Calibri', size: 9, bold: true, color: { argb: RED_FG } };
      } else if (m.status.toLowerCase() === 'active') {
        compCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
        compCell.font = { name: 'Calibri', size: 9, bold: true, color: { argb: GREEN_FG } };
      }
    });
    wsMiss.columns = [
      { width: 20 }, { width: 10 }, { width: 9 }, { width: 9 },
      ...Array.from({ length: 31 }, () => ({ width: 5.5 })),
      { width: 20 }
    ];

    // ------------------------------------------------------------------------
    // SHEET 5: ASP_Master_Roster
    // ------------------------------------------------------------------------
    const wsAsp = wb.addWorksheet('ASP_Master_Roster', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FF0F766E' } }
    });
    styleBanner(wsAsp, 'A1:P1', 'ASP MASTER ROSTER — ERICSSON RESOURCE DIRECTORY');
    const aspHeaders = ['Region', 'Project', 'Team', 'IM', 'Role', 'ResourceID', 'EmployeeName', 'EmailAddress', 'MobileNumber', 'iSignum', 'NationalID', 'IsTeamLeader', 'ManagerEmail', 'Status', 'ValidResource', 'JobRoles'];
    wsAsp.getRow(4).values = aspHeaders;
    styleHeaderRow(wsAsp, 4, aspHeaders.length);
    (aspRoster || []).forEach((p, idx) => {
      const row = wsAsp.getRow(5 + idx);
      row.values = [p.region, p.project, p.team, p.im, p.role, p.resourceId, p.employeeName, p.email, p.mobile, p.iSignum, p.nationalId, p.isTL ? 'TRUE' : 'FALSE', p.managerEmail, p.status, p.validResource ? 'TRUE' : 'FALSE', p.jobRoles];
      row.height = 19;
      for (let c = 1; c <= aspHeaders.length; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
    });
    wsAsp.autoFilter = { from: 'A4', to: `P${Math.max(4, 4 + (aspRoster || []).length)}` };
    wsAsp.columns = [
      { width: 10 }, { width: 10 }, { width: 10 }, { width: 18 }, { width: 14 }, { width: 12 },
      { width: 24 }, { width: 28 }, { width: 16 }, { width: 12 }, { width: 18 }, { width: 12 },
      { width: 26 }, { width: 10 }, { width: 13 }, { width: 20 }
    ];

    // ------------------------------------------------------------------------
    // SHEET 6: Regional Resources (Leave, Replacement & Lifecycle)
    // ------------------------------------------------------------------------
    const wsReg = wb.addWorksheet('Regional Resources', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FF4F46E5' } }
    });
    styleBanner(wsReg, 'A1:Q1', 'REGIONAL RESOURCES — LEAVE, REPLACEMENT & LIFECYCLE TRACKER');
    const regHeaders = ['S.No', 'Name', 'Region', 'Project', 'Team', 'Designation', 'Resource ID', 'Phone', 'Email', 'Status', 'Replacement / Covering For', 'Leave Start', 'Expected Return', 'Joining Date', 'Left Date', 'Lifecycle Remarks', 'IM'];
    wsReg.getRow(4).values = regHeaders;
    styleHeaderRow(wsReg, 4, regHeaders.length);
    (regionalResources || []).forEach((p, idx) => {
      const row = wsReg.getRow(5 + idx);
      row.values = [
        idx + 1, p.name, p.region, p.project, p.team, p.designation, p.resourceId,
        p.phone, p.email, p.status, p.replacementFor || '-',
        isoToExcelDate(p.leaveStart), isoToExcelDate(p.expectedReturn),
        isoToExcelDate(p.joiningDate), isoToExcelDate(p.leftDate),
        p.lifecycleRemarks || '', p.im || ''
      ];
      row.height = 20;
      for (let c = 1; c <= regHeaders.length; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
      [12, 13, 14, 15].forEach(c => { if (row.getCell(c).value) row.getCell(c).numFmt = 'd-mmm-yy'; });
      const stLow = String(p.status || '').toLowerCase();
      if (stLow === 'active') {
        row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
        row.getCell(10).font = { name: 'Calibri', size: 10, bold: true, color: { argb: GREEN_FG } };
      } else if (stLow.includes('leave') || stLow.includes('reliever') || stLow.includes('pending')) {
        row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
        row.getCell(10).font = { name: 'Calibri', size: 10, bold: true, color: { argb: AMBER_FG } };
      } else if (stLow.includes('notice') || stLow.includes('left')) {
        row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED_BG } };
        row.getCell(10).font = { name: 'Calibri', size: 10, bold: true, color: { argb: RED_FG } };
      }
    });
    wsReg.autoFilter = { from: 'A4', to: `Q${Math.max(4, 4 + (regionalResources || []).length)}` };
    wsReg.columns = [
      { width: 6 }, { width: 22 }, { width: 10 }, { width: 10 }, { width: 10 }, { width: 14 },
      { width: 12 }, { width: 16 }, { width: 26 }, { width: 20 }, { width: 22 }, { width: 13 },
      { width: 15 }, { width: 13 }, { width: 13 }, { width: 32 }, { width: 18 }
    ];

    // ------------------------------------------------------------------------
    // SHEET 7: Upper Hierarchy & Ericsson Contacts
    // ------------------------------------------------------------------------
    const wsCon = wb.addWorksheet('Contacts_Hierarchy', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FF334155' } }
    });
    styleBanner(wsCon, 'A1:G1', 'UPPER HIERARCHY & ERICSSON CONTACTS DIRECTORY');
    wsCon.getRow(4).values = ['Directory', 'Name', 'Designation', 'Department', 'Phone', 'Email', 'Status'];
    styleHeaderRow(wsCon, 4, 7);
    const combinedContacts = [
      ...(upperHierarchy || []).map(x => ({ dir: 'Netkom Hierarchy', ...x })),
      ...(ericssonContacts || []).map(x => ({ dir: 'Ericsson', ...x }))
    ];
    combinedContacts.forEach((p, idx) => {
      const row = wsCon.getRow(5 + idx);
      row.values = [p.dir, p.name, p.designation, p.department, p.phone, p.email, p.status || 'Active'];
      row.height = 19;
      for (let c = 1; c <= 7; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
    });
    wsCon.autoFilter = { from: 'A4', to: `G${Math.max(4, 4 + combinedContacts.length)}` };
    wsCon.columns = [{ width: 18 }, { width: 24 }, { width: 28 }, { width: 32 }, { width: 18 }, { width: 30 }, { width: 12 }];

    // ------------------------------------------------------------------------
    // SHEET 8: Site_Tracker (1 Deduplicated Row per Unique Link_ID)
    // ------------------------------------------------------------------------
    const allSites = A.buildSiteTracker(enriched);
    const wsSites = wb.addWorksheet('Site_Tracker', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FF0284C7' } }
    });
    styleBanner(wsSites, 'A1:N1', 'SITE TRACKER — DEDUPLICATED UNIQUE SITES & AGING STATUS');
    wsSites.getRow(4).values = ['#', 'Site (Link ID)', 'Project', 'Region', 'SOW', 'Latest TL', 'First Date', 'Last Date', 'Entries', 'Status', 'Days Open', 'PO Status', 'PO No.', 'PO Amount (PKR)'];
    styleHeaderRow(wsSites, 4, 14);
    allSites.forEach((s, idx) => {
      const row = wsSites.getRow(5 + idx);
      row.values = [idx + 1, s.linkId, s.project, s.region, s.sow, s.latestTL, isoToExcelDate(s.firstDate), isoToExcelDate(s.lastDate), s.entries, s.status, s.daysOpen, s.poStatus, s.poNo, s.poAmount];
      row.height = 19;
      for (let c = 1; c <= 14; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
      if (s.firstDate) row.getCell(7).numFmt = 'd-mmm-yy';
      if (s.lastDate) row.getCell(8).numFmt = 'd-mmm-yy';
      row.getCell(14).numFmt = '#,##0';
      row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: s.status === 'Completed' ? GREEN_BG : AMBER_BG } };
      row.getCell(10).font = { name: 'Calibri', size: 10, bold: true, color: { argb: s.status === 'Completed' ? GREEN_FG : AMBER_FG } };
    });
    wsSites.autoFilter = { from: 'A4', to: `N${Math.max(4, 4 + allSites.length)}` };
    wsSites.columns = [{ width: 5 }, { width: 22 }, { width: 10 }, { width: 10 }, { width: 14 }, { width: 18 }, { width: 12 }, { width: 12 }, { width: 9 }, { width: 13 }, { width: 11 }, { width: 15 }, { width: 15 }, { width: 16 }];

    // ------------------------------------------------------------------------
    // SHEET 9: Incomplete_Sites (Open Sites to Chase)
    // ------------------------------------------------------------------------
    const openSites = allSites.filter(s => s.status === 'Incomplete').sort((a, b) => b.daysOpen - a.daysOpen);
    const wsOpen = wb.addWorksheet('Incomplete_Sites', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FFEA580C' } }
    });
    styleBanner(wsOpen, 'A1:K1', `INCOMPLETE / OPEN SITES TO CHASE (${openSites.length} SITES)`);
    wsOpen.getRow(4).values = ['#', 'Site (Link ID)', 'Project', 'Region', 'SOW', 'Latest TL', 'First Seen', 'Days Open', 'Entries', 'Delay Reason', 'Latest Remarks'];
    styleHeaderRow(wsOpen, 4, 11);
    openSites.forEach((s, idx) => {
      const row = wsOpen.getRow(5 + idx);
      row.values = [idx + 1, s.linkId, s.project, s.region, s.sow, s.latestTL, isoToExcelDate(s.firstDate), s.daysOpen, s.entries, s.latestDelay, s.latestRemarks];
      row.height = 19;
      for (let c = 1; c <= 11; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
      if (s.firstDate) row.getCell(7).numFmt = 'd-mmm-yy';
      if (s.daysOpen >= 7) {
        row.getCell(8).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED_BG } };
        row.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: RED_FG } };
      }
    });
    wsOpen.autoFilter = { from: 'A4', to: `K${Math.max(4, 4 + openSites.length)}` };
    wsOpen.columns = [{ width: 5 }, { width: 22 }, { width: 10 }, { width: 10 }, { width: 14 }, { width: 18 }, { width: 12 }, { width: 11 }, { width: 9 }, { width: 20 }, { width: 34 }];

    // ------------------------------------------------------------------------
    // SHEET 10: Pivot_SOW_Matrix (TL x SOW Unique Completed Matrix)
    // ------------------------------------------------------------------------
    const piv = A.buildPivotAnalytics(enriched);
    const wsPiv = wb.addWorksheet('Pivot_SOW_Matrix', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FF7C3AED' } }
    });
    const pivHeaders = ['Team Lead', ...piv.SOW_COLS, 'Total Unique'];
    styleBanner(wsPiv, 'A1:N1', 'TL x SOW UNIQUE COMPLETED ACTIVITIES MATRIX');
    wsPiv.getRow(4).values = pivHeaders;
    styleHeaderRow(wsPiv, 4, pivHeaders.length);
    piv.sowMatrix.forEach((m, idx) => {
      const row = wsPiv.getRow(5 + idx);
      row.values = [m.tl, ...piv.SOW_COLS.map(c => m.counts[c]), m.total];
      row.height = 20;
      for (let c = 1; c <= pivHeaders.length; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10, bold: c === 1 || c === pivHeaders.length };
        cell.border = thinBorder;
        if (c > 1) cell.alignment = { horizontal: 'center', vertical: 'middle' };
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
    });
    wsPiv.columns = [{ width: 22 }, ...piv.SOW_COLS.map(() => ({ width: 11 })), { width: 14 }];

    // ------------------------------------------------------------------------
    // SHEET 11: Tracker_Health (Data Quality Audit)
    // ------------------------------------------------------------------------
    const health = A.buildTrackerHealth(enriched);
    const wsHlth = wb.addWorksheet('Tracker_Health', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: 'FFB91C1C' } }
    });
    styleBanner(wsHlth, 'A1:H1', `TRACKER HEALTH AUDIT — CLEANLINESS: ${(health.cleanPct * 100).toFixed(1)}% (${health.flaggedCount} ROWS TO FIX)`);
    wsHlth.getRow(4).values = ['#', 'Date', 'Team Lead', 'Link_ID', 'SOW', 'Activity Status', 'PO Status', 'Issues Detected'];
    styleHeaderRow(wsHlth, 4, 8);
    health.flagged.forEach((r, idx) => {
      const row = wsHlth.getRow(5 + idx);
      row.values = [idx + 1, isoToExcelDate(r.date), r.tl, r.linkId, r.sow, r.activityStatus, r.poStatus || '-', r.auditIssues.join('; ')];
      row.height = 19;
      for (let c = 1; c <= 8; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
      }
      if (r.date) row.getCell(2).numFmt = 'd-mmm-yy';
      row.getCell(8).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED_BG } };
      row.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: RED_FG } };
    });
    wsHlth.autoFilter = { from: 'A4', to: `H${Math.max(4, 4 + health.flagged.length)}` };
    wsHlth.columns = [{ width: 5 }, { width: 12 }, { width: 18 }, { width: 22 }, { width: 14 }, { width: 15 }, { width: 15 }, { width: 38 }];

    const buf = await wb.xlsx.writeBuffer();
    downloadBuffer(buf, 'Ericsson Operations Executive Portal Activities.xlsx');
  }

  // --------------------------------------------------------------------------
  // EXPORT #2: "Payment Orders of All Unique Sites.xlsx"
  // Exact match to Payment Orders of All Unique Sites Clean.xlsx (Summary + 10 TL Tabs)
  // --------------------------------------------------------------------------
  async function exportTLPaymentOrdersExcel(rawRows, monthFilter) {
    if (typeof ExcelJS === 'undefined') {
      throw new Error('ExcelJS library failed to load. Please check internet connection.');
    }

    const A = window.PortalAnalytics;
    const enriched = A.enrichTracker(rawRows);
    const data = A.buildUniqueCompletedByTL(enriched, monthFilter || 'ALL');
    const periodLabel = (monthFilter && monthFilter !== 'ALL') ? monthFilter : 'All Completed';

    const wb = new ExcelJS.Workbook();
    wb.creator = 'Ericsson Operations Executive Portal Web';
    wb.created = new Date();

    const wsSum = wb.addWorksheet('Summary', {
      views: [{ state: 'frozen', ySplit: 4 }],
      properties: { tabColor: { argb: NAVY } }
    });
    styleBanner(wsSum, 'A1:I1', 'PAYMENT ORDERS OF ALL UNIQUE COMPLETED SITES — EXECUTIVE SUMMARY');
    wsSum.getCell('A2').value = `Standalone workbook generated from Ericsson Operations Portal (${periodLabel}) — Click any TL name to jump to their sheet.`;
    wsSum.getCell('A2').font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } };
    wsSum.getRow(2).height = 20;

    wsSum.getRow(4).values = ['#', 'Team Lead (Click to Open)', 'Unique Sites', 'PO Ordered', 'PO Pending', 'Total PO Amount (PKR)', 'Generatable Now (PKR)', 'Balance Pending (PKR)', 'Trigger %'];
    styleHeaderRow(wsSum, 4, 9);

    const tlHeaders = ['#', 'Site / Link ID', 'SOW', 'Project', 'Region', 'Completed Date', 'PID', 'PO No.', 'PO Status', 'PO Amount (PKR)', 'GR Number', 'GR Status', 'GR %', 'Generatable Now (PKR)', 'Balance Pending (PKR)'];

    data.tlNames.forEach((tlName, idx) => {
      const shName = cleanSheetName(tlName);
      const safeRef = `'${shName.replace(/'/g, "''")}'`;
      const items = data.byTL[tlName];

      const wsTL = wb.addWorksheet(shName, {
        views: [{ state: 'frozen', ySplit: 4 }],
        properties: { tabColor: { argb: BLUE } }
      });

      styleBanner(wsTL, 'A1:O1', `PAYMENT ORDERS — ${tlName.toUpperCase()}  (UNIQUE COMPLETED ACTIVITIES)`);
      wsTL.getCell('A2').value = { formula: `HYPERLINK("#Summary!A1","← Back to Summary")` };
      wsTL.getCell('A2').font = { name: 'Calibri', size: 10, bold: true, color: { argb: BLUE }, underline: true };
      wsTL.getCell('C2').value = `Unique Completed Sites: ${items.length}`;
      wsTL.getCell('C2').font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
      wsTL.getRow(2).height = 20;

      wsTL.getRow(4).values = tlHeaders;
      styleHeaderRow(wsTL, 4, 15);

      items.forEach((item, j) => {
        const rIdx = 5 + j;
        const row = wsTL.getRow(rIdx);
        row.values = [
          j + 1, item.linkId, item.sow, item.project, item.region,
          isoToExcelDate(item.completedDate), item.pid, item.poNo, item.poStatus,
          item.poAmount, item.grNumber, item.grStatus, item.grPct,
          { formula: `J${rIdx}*M${rIdx}` },
          { formula: `J${rIdx}-N${rIdx}` }
        ];
        row.height = 20;
        for (let c = 1; c <= 15; c++) {
          const cell = row.getCell(c);
          cell.font = { name: 'Calibri', size: 10 };
          cell.border = thinBorder;
          if (j % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
          if ([1, 6, 9].includes(c)) cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
        if (item.completedDate) row.getCell(6).numFmt = 'd-mmm-yy';
        row.getCell(10).numFmt = '#,##0';
        row.getCell(13).numFmt = '0.00%';
        row.getCell(14).numFmt = '#,##0';
        row.getCell(15).numFmt = '#,##0';

        const stLow = item.poStatus.toLowerCase();
        if (stLow === 'ordered') {
          row.getCell(9).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
          row.getCell(9).font = { name: 'Calibri', size: 10, bold: true, color: { argb: GREEN_FG } };
        } else if (stLow === 'approval pending' || stLow === 'not received') {
          row.getCell(9).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
          row.getCell(9).font = { name: 'Calibri', size: 10, bold: true, color: { argb: AMBER_FG } };
        }
      });

      const lastDataRow = 4 + items.length;
      const totRowIdx = lastDataRow + 1;
      const tRow = wsTL.getRow(totRowIdx);
      tRow.height = 23;
      tRow.getCell(2).value = `TOTAL (${items.length} UNIQUE SITES)`;
      tRow.getCell(10).value = { formula: `SUM(J5:J${lastDataRow})` };
      tRow.getCell(14).value = { formula: `SUM(N5:N${lastDataRow})` };
      tRow.getCell(15).value = { formula: `SUM(O5:O${lastDataRow})` };
      for (let c = 1; c <= 15; c++) {
        const cell = tRow.getCell(c);
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
        cell.font = { name: 'Calibri', size: 10, bold: true };
        cell.border = { top: { style: 'medium', color: { argb: NAVY } }, bottom: { style: 'double', color: { argb: NAVY } } };
        if ([10, 14, 15].includes(c)) cell.numFmt = '#,##0';
      }

      wsTL.autoFilter = { from: 'A4', to: `O${lastDataRow}` };
      wsTL.columns = [
        { width: 5 }, { width: 22 }, { width: 14 }, { width: 10 }, { width: 10 },
        { width: 14 }, { width: 16 }, { width: 15 }, { width: 16 }, { width: 16 },
        { width: 14 }, { width: 24 }, { width: 10 }, { width: 20 }, { width: 20 }
      ];

      // Summary Row with live cross-sheet formulas
      const sumRowIdx = 5 + idx;
      const sRow = wsSum.getRow(sumRowIdx);
      sRow.height = 22;
      sRow.getCell(1).value = idx + 1;
      sRow.getCell(2).value = { formula: `HYPERLINK("#${safeRef}!A1","${tlName.replace(/"/g, '""')}")` };
      sRow.getCell(3).value = { formula: `COUNTA(${safeRef}!B5:B${lastDataRow})` };
      sRow.getCell(4).value = { formula: `COUNTIF(${safeRef}!I5:I${lastDataRow},"Ordered")` };
      sRow.getCell(5).value = { formula: `COUNTIF(${safeRef}!I5:I${lastDataRow},"Approval Pending")+COUNTIF(${safeRef}!I5:I${lastDataRow},"Not Received")` };
      sRow.getCell(6).value = { formula: `SUM(${safeRef}!J5:J${lastDataRow})` };
      sRow.getCell(7).value = { formula: `SUM(${safeRef}!N5:N${lastDataRow})` };
      sRow.getCell(8).value = { formula: `SUM(${safeRef}!O5:O${lastDataRow})` };
      sRow.getCell(9).value = { formula: `IF(F${sumRowIdx}=0,0,G${sumRowIdx}/F${sumRowIdx})` };

      for (let c = 1; c <= 9; c++) {
        const cell = sRow.getCell(c);
        cell.font = { name: 'Calibri', size: 10 };
        cell.border = thinBorder;
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
        if ([1, 3, 4, 5].includes(c)) cell.alignment = { horizontal: 'center', vertical: 'middle' };
        if ([6, 7, 8].includes(c)) cell.numFmt = '#,##0';
        if (c === 9) cell.numFmt = '0.00%';
      }
      sRow.getCell(2).font = { name: 'Calibri', size: 10, bold: true, color: { argb: BLUE }, underline: true };
      sRow.getCell(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } };
      sRow.getCell(5).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
    });

    const sumLast = 4 + data.tlNames.length;
    const grandRowIdx = sumLast + 1;
    const gRow = wsSum.getRow(grandRowIdx);
    gRow.height = 25;
    gRow.getCell(2).value = 'GRAND TOTAL (ALL TLs)';
    if (data.tlNames.length > 0) {
      gRow.getCell(3).value = { formula: `SUM(C5:C${sumLast})` };
      gRow.getCell(4).value = { formula: `SUM(D5:D${sumLast})` };
      gRow.getCell(5).value = { formula: `SUM(E5:E${sumLast})` };
      gRow.getCell(6).value = { formula: `SUM(F5:F${sumLast})` };
      gRow.getCell(7).value = { formula: `SUM(G5:G${sumLast})` };
      gRow.getCell(8).value = { formula: `SUM(H5:H${sumLast})` };
      gRow.getCell(9).value = { formula: `IF(F${grandRowIdx}=0,0,G${grandRowIdx}/F${grandRowIdx})` };
    }
    for (let c = 1; c <= 9; c++) {
      const cell = gRow.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      cell.font = { name: 'Calibri', size: 11, bold: true };
      cell.border = { top: { style: 'medium', color: { argb: NAVY } }, bottom: { style: 'double', color: { argb: NAVY } } };
      if ([3, 4, 5].includes(c)) cell.alignment = { horizontal: 'center', vertical: 'middle' };
      if ([3, 4, 5, 6, 7, 8].includes(c)) cell.numFmt = '#,##0';
      if (c === 9) cell.numFmt = '0.00%';
    }
    wsSum.columns = [
      { width: 6 }, { width: 28 }, { width: 15 }, { width: 14 },
      { width: 14 }, { width: 22 }, { width: 22 }, { width: 22 }, { width: 13 }
    ];

    const buf = await wb.xlsx.writeBuffer();
    downloadBuffer(buf, 'Payment Orders of All Unique Sites.xlsx');
  }

  // --------------------------------------------------------------------------
  // IMPORT: Parse any Portal .xlsx / .xlsm workbook directly in browser
  // --------------------------------------------------------------------------
  async function importPortalWorkbook(file) {
    if (typeof XLSX === 'undefined') {
      throw new Error('SheetJS (XLSX) library failed to load.');
    }
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array', cellDates: false });

    const trackerName = wb.SheetNames.find(n => n.trim().toLowerCase() === 'tracker') || wb.SheetNames[0];
    const ws = wb.Sheets[trackerName];
    const rawMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

    // Locate header row containing TL & Link_ID
    let hdrIdx = 0;
    for (let r = 0; r < Math.min(10, rawMatrix.length); r++) {
      const joined = rawMatrix[r].map(x => String(x || '').toLowerCase().replace(/[\s_]/g, '')).join('|');
      if (joined.includes('linkid') || joined.includes('siteid')) {
        hdrIdx = r;
        break;
      }
    }

    const headers = rawMatrix[hdrIdx].map(h => String(h || '').toLowerCase().replace(/[\s_.-]/g, ''));
    const findIdx = (keys, fallback) => {
      for (const k of keys) {
        const idx = headers.indexOf(k);
        if (idx !== -1) return idx;
      }
      return fallback;
    };

    const iTL = findIdx(['tl', 'teamlead'], 0);
    const iProj = findIdx(['project'], 1);
    const iReg = findIdx(['region'], 2);
    const iSOW = findIdx(['sow'], 3);
    const iDate = findIdx(['date'], 4);
    const iLink = findIdx(['linkid', 'siteid'], 6);
    const iNEID = findIdx(['neid'], 7);
    const iPID = findIdx(['pida', 'pid'], 8);
    const iPONo = findIdx(['pono', 'ponumber'], 9);
    const iUID = findIdx(['uid'], 10);
    const iAtt = findIdx(['attendance'], 11);
    const iWork = findIdx(['workstatus'], 12);
    const iAct = findIdx(['activitystatus'], 13);
    const iRem = findIdx(['remarks'], 14);
    const iDel = findIdx(['delayreason'], 15);
    const iPOSt = findIdx(['postatus'], 16);
    const iGRNo = findIdx(['grnumber', 'grno'], 17);
    const iGRSt = findIdx(['grstatus'], 18);
    const iAmt = findIdx(['poamount'], 19);
    const iBlk = findIdx(['blockerowner'], 20);
    const iPlan = findIdx(['planneddate'], 21);
    const iTgt = findIdx(['targetdate'], 22);
    const iJTL = findIdx(['joint/supporttl', 'jointsupporttl', 'jointtl'], 23);
    const iInv = findIdx(['invoicestatus'], 24);
    const iPOCr = findIdx(['pocreationdate'], 25);

    const parseDate = (v) => {
      if (!v && v !== 0) return '';
      if (typeof v === 'number' && v > 20000 && v < 80000) {
        const utc = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
        return utc.toISOString().slice(0, 10);
      }
      const d = new Date(String(v));
      if (!isNaN(d.getTime())) return d.toISOString().slice(0, 10);
      return '';
    };

    const imported = [];
    let id = 1;
    for (let r = hdrIdx + 1; r < rawMatrix.length; r++) {
      const row = rawMatrix[r];
      const tl = String(row[iTL] || '').trim();
      if (!tl) continue;
      imported.push({
        id: id++,
        tl,
        project: String(row[iProj] || '').trim(),
        region: String(row[iReg] || '').trim(),
        sow: String(row[iSOW] || '').trim(),
        date: parseDate(row[iDate]),
        linkId: String(row[iLink] || '').trim(),
        neid: String(row[iNEID] || '').trim(),
        pidA: String(row[iPID] || '').trim(),
        poNo: String(row[iPONo] || '').trim(),
        uid: String(row[iUID] || '').trim(),
        attendance: String(row[iAtt] || '').trim(),
        workStatus: String(row[iWork] || '').trim(),
        activityStatus: String(row[iAct] || '').trim(),
        remarks: String(row[iRem] || '').trim(),
        delayReason: String(row[iDel] || '').trim(),
        poStatus: String(row[iPOSt] || '').trim(),
        grNumber: String(row[iGRNo] || '').trim(),
        grStatus: String(row[iGRSt] || '').trim(),
        poAmount: Number(String(row[iAmt] || '0').replace(/,/g, '')) || 0,
        blockerOwner: String(row[iBlk] || '').trim(),
        plannedDate: parseDate(row[iPlan]),
        targetDate: parseDate(row[iTgt]),
        jointTL: String(row[iJTL] || '').trim(),
        invoiceStatus: String(row[iInv] || '').trim(),
        poCreationDate: parseDate(row[iPOCr])
      });
    }

    return { tracker: imported, sheetName: trackerName };
  }

  return {
    exportPortalActivitiesExcel,
    exportTLPaymentOrdersExcel,
    importPortalWorkbook
  };
})();
