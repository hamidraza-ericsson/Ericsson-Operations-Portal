// ============================================================================
// ERICSSON OPERATIONS EXECUTIVE PORTAL — ANALYTICS, MAIL MAPPER & FORMULA ENGINE
// Replicates Tracker computed columns (A:AV), Entry_Hub 3-format Mail Auto-Mapper,
// Joint Sync deduplication, Unique Completed PO rollups, Resource Lifecycle,
// and Missing TL Alerts matrix.
// ============================================================================

window.PortalAnalytics = (function () {
  const TL_DEFAULTS = {
    'Abdul Qadeer':    { project: 'CMPak', region: 'South' },
    'Ahmed Nadeem':    { project: 'Jazz',  region: 'Center' },
    'Arshad Ali':      { project: 'CMPak', region: 'South' },
    'Bashir Ahmed':    { project: 'Jazz',  region: 'South' },
    'Eqaz Malik':      { project: 'CMPak', region: 'South' },
    'Imran Tabassum':  { project: 'Jazz',  region: 'Center' },
    'Muhammad Ahmed':  { project: 'CMPak', region: 'South' },
    'Muhammad Nazim':  { project: 'Jazz',  region: 'South' },
    'Nasir Mehmood':   { project: 'Jazz',  region: 'Center' },
    'Wajid Ali':       { project: 'Jazz',  region: 'South' }
  };

  const TL_ALIASES = {
    'qadeer': 'Abdul Qadeer', 'a qadeer': 'Abdul Qadeer', 'abdul qadeer': 'Abdul Qadeer',
    'ahmed': 'Ahmed Nadeem', 'nadeem': 'Ahmed Nadeem', 'ahmed nadeem': 'Ahmed Nadeem',
    'arshad': 'Arshad Ali', 'arshad ali': 'Arshad Ali',
    'bashir': 'Bashir Ahmed', 'bashir ahmad': 'Bashir Ahmed', 'bashir ahmed': 'Bashir Ahmed',
    'eqaz': 'Eqaz Malik', 'eqaz malik': 'Eqaz Malik', 'ejaz': 'Eqaz Malik',
    'imran': 'Imran Tabassum', 'm imran tabassum': 'Imran Tabassum', 'imran tabassum': 'Imran Tabassum',
    'm ahmed': 'Muhammad Ahmed', 'muhammad ahmed': 'Muhammad Ahmed', 'm ahmad': 'Muhammad Ahmed',
    'nazim': 'Muhammad Nazim', 'm nazim': 'Muhammad Nazim', 'm. nazim': 'Muhammad Nazim', 'muhammad nazim': 'Muhammad Nazim',
    'nasir': 'Nasir Mehmood', 'nasir mahmood': 'Nasir Mehmood', 'nasir mehmood': 'Nasir Mehmood',
    'wajid': 'Wajid Ali', 'm wajid': 'Wajid Ali', 'wajid ali': 'Wajid Ali', 'muhammad wajid ali': 'Wajid Ali'
  };

  const INVALID_LINKS = new Set([
    '', '-', 'nil', 'n/a', 'idle', 'leave', 'monthly off', 'weekly off', 'sunday off', 'off', 'absent', 'not applicable'
  ]);

  const SOW_OPTIONS = [
    'New Link', 'New Link_Mod', 'LOS', 'ATP', 'Pre-PAT', 'PAT', 'FAC',
    'Dismantling', 'Dismantle', 'SW UG', 'HWUG', 'LAG', 'AMM UG',
    'Rectification', 'Survey', 'Other', 'Nil', 'N/A'
  ];

  // Exact Entry_Hub Excel data validations
  const ATTENDANCE_OPTIONS = ['Present', 'Absent', 'Leave', 'Monthly Off', 'Weekly Off', 'Sunday Off'];
  const WORK_STATUS_OPTIONS = ['WD', 'WND', 'Idle', 'Nil'];
  const ACTIVITY_STATUS_OPTIONS = ['Completed', 'Incomplete', 'Joint Activity', 'Cancelled', 'Nil'];
  const PO_STATUS_OPTIONS = ['Ordered', 'Approval Pending', 'Not Received', 'N/A', 'Cancelled'];
  const GR_STATUS_OPTIONS = [
    'Not Triggered',
    'Pre-PAT (60%)',
    'Pre-PAT / QA Data (60%)',
    'PAT (30%)',
    'Pre-PAT + PAT (90%)',
    'PAT (90%)',
    'FAC (10%)',
    'FAC / Full (100%)',
    'FAC - Closed (100%)',
    'Triggered (100%)',
    'N/A'
  ];

  const DELAY_REASONS = [
    'N/A', 'Completed', 'Vehicle Approval', 'HW Provision', 'Tool Provision',
    'PTW / EHS Clearance', 'Customer Hold', 'Weather Condition', 'Bad Condition On-Site',
    'EHS-Pending', 'QA Data Pending/ Fine Tuning/ XPI', 'Health Issues', 'Access Issues',
    'One-Done- 2nd Pending', 'Travelling', 'Alignment Pending', 'RSL Not Achieved',
    'Weekly Off', 'Time Shortage', 'Others'
  ];

  const BLOCKER_OWNERS = ['Ericsson', 'Customer (Jazz/CMPak)', 'Netkom Internal', 'Subcon / Vendor', 'N/A'];
  const INVOICE_STATUSES = ['Not Invoiced', 'Invoiced', 'Payment Received', 'N/A'];

  // Exact Lists!AH4:AH10 Resource Lifecycle & Replacement Statuses
  const RESOURCE_STATUSES = [
    'Active',
    'On Leave (Replaced)',
    'Reliever / Temp Cover',
    'On Notice',
    'Left Company',
    'Inactive',
    'Pending Eritop ID'
  ];

  // Exact Entry_Hub Option 3 Format Map (1-based column indices matching Excel Z47:AG50)
  const MAIL_FORMAT_MAPS = {
    'Jazz Centre': { tl: 11, sow: 8,  date: 0,  linkId: 3, pidA: 6, poNo: 5, uid: 1, defaultProject: 'Jazz',  defaultRegion: 'Center' },
    'CMPak South': { tl: 13, sow: 10, date: 1,  linkId: 7, pidA: 9, poNo: 8, uid: 0, defaultProject: 'CMPak', defaultRegion: 'South' },
    'Jazz South':  { tl: 10, sow: 7,  date: 13, linkId: 4, pidA: 6, poNo: 5, uid: 1, defaultProject: 'Jazz',  defaultRegion: 'South' }
  };

  function resolveTLName(raw) {
    const clean = String(raw || '').trim();
    if (!clean) return { name: '', matched: false };
    const low = clean.toLowerCase().replace(/\s+/g, ' ');
    if (TL_ALIASES[low]) return { name: TL_ALIASES[low], matched: true };
    const exact = Object.keys(TL_DEFAULTS).find(k => k.toLowerCase() === low);
    if (exact) return { name: exact, matched: true };
    const partial = Object.keys(TL_DEFAULTS).find(k => k.toLowerCase().includes(low) || low.includes(k.toLowerCase()));
    if (partial) return { name: partial, matched: true };
    return { name: clean, matched: false };
  }

  function normKey(s) {
    return String(s || '')
      .trim()
      .toLowerCase()
      .replace(/_/g, '-')
      .replace(/\//g, '-')
      .replace(/\s+/g, '');
  }

  function isValidLinkId(s) {
    return !INVALID_LINKS.has(String(s || '').trim().toLowerCase());
  }

  function deriveNEID(linkId) {
    const raw = String(linkId || '').trim();
    if (!raw || !isValidLinkId(raw)) return raw || 'Not Applicable';
    const part = raw.split(/[-_/]/)[0];
    return part || raw;
  }

  function parseGRPct(grStatus) {
    const s = String(grStatus || '').toLowerCase();
    if (s.includes('100') || s.includes('fac - closed') || s.includes('fac / full') || s.includes('triggered (100')) return 1.0;
    if (s.includes('90') || (s.includes('pat') && !s.includes('pre-pat') && !s.includes('30'))) return 0.9;
    if (s.includes('60') || s.includes('pre-pat') || s.includes('qa')) return 0.6;
    if (s.includes('30')) return 0.3;
    if (s.includes('10')) return 0.1;
    return 0;
  }

  function parseFlexibleDate(v, fallbackIso) {
    const s = String(v || '').trim();
    if (!s) return fallbackIso || '';
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    const num = Number(s);
    if (!isNaN(num) && num > 30000 && num < 80000) {
      return new Date(Date.UTC(1899, 11, 30) + Math.floor(num) * 86400000).toISOString().slice(0, 10);
    }
    const d = new Date(s);
    if (!isNaN(d.getTime())) return d.toISOString().slice(0, 10);
    return fallbackIso || '';
  }

  function detectMailFormat(rows) {
    if (!rows.length) return 'Jazz South';
    const sample = rows[0];
    const c1 = String(sample[0] || '').trim();
    const c2 = String(sample[1] || '').trim().toLowerCase();
    if (/^south-/i.test(c1) || c2.includes('mobilink')) return 'Jazz South';
    if (/^c[1-4]-/i.test(c1) || sample.length <= 12) return 'Jazz Centre';
    if (/^\d{1,2}[-/][a-z]{3}/i.test(c1) || /^\d{4}-\d{2}-\d{2}/.test(c1) || /^\d{5}$/.test(c1)) return 'CMPak South';
    return 'Jazz South';
  }

  // Exact replica of Entry_Hub Option 3 (Mail Table -> Auto-Mapped Tracker Rows)
  function parseMailTable(rawText, formatMode, defaults, existingRows, customMap) {
    const lines = String(rawText || '')
      .split(/\r?\n/)
      .map(l => l.trimEnd())
      .filter(l => l.trim() !== '');

    const rawRows = lines.map(l => l.split('\t').map(c => c.trim()));
    if (!rawRows.length) return { detectedFormat: 'Jazz South', usedFormat: 'Jazz South', rows: [] };

    // Skip pasted header row if col 1 looks like header
    let startIdx = 0;
    const firstJoined = rawRows[0].join(' ').toLowerCase();
    if (firstJoined.includes('activity code') || firstJoined.includes('link name') || firstJoined.includes('near end') || firstJoined.includes('project id')) {
      startIdx = 1;
    }
    const dataRows = rawRows.slice(startIdx);
    const detected = detectMailFormat(dataRows);
    const used = (formatMode && formatMode !== 'Auto') ? formatMode : detected;
    const map = customMap || MAIL_FORMAT_MAPS[used] || MAIL_FORMAT_MAPS['Jazz South'];

    const existingDupKeys = new Set(
      (existingRows || []).map(r => `${String(r.tl || '').toLowerCase()}|${r.date}|${normKey(r.linkId)}|${String(r.sow || '').toLowerCase()}`)
    );

    const getCol = (arr, col1Based) => (col1Based > 0 && col1Based <= arr.length) ? arr[col1Based - 1] : '';

    const mapped = dataRows.map((cols, idx) => {
      const rawTL = getCol(cols, map.tl);
      const resolved = resolveTLName(rawTL);
      const tl = resolved.name;
      const tlDef = TL_DEFAULTS[tl] || { project: map.defaultProject || 'Jazz', region: map.defaultRegion || 'South' };

      const sow = getCol(cols, map.sow) || 'New Link';
      const rawDate = getCol(cols, map.date);
      const date = parseFlexibleDate(rawDate, defaults.workingDate);
      const linkId = getCol(cols, map.linkId);
      const pidA = getCol(cols, map.pidA).replace(/\s*\|\|\s*/g, '||');
      const poNo = getCol(cols, map.poNo) || 'PO Pending';
      const uid = getCol(cols, map.uid) || 'N/A';

      const poStatus = (poNo && !['po pending', 'n/a', '-', ''].includes(poNo.toLowerCase()))
        ? 'Ordered'
        : (defaults.defaultPoStatus || 'Not Received');

      const checks = [];
      if (!tl) checks.push('Missing TL');
      else if (!resolved.matched) checks.push(`Unknown TL (${rawTL})`);
      if (!date) checks.push('Missing Date');
      if (!linkId) checks.push('Missing Link_ID');
      const dk = `${tl.toLowerCase()}|${date}|${normKey(linkId)}|${sow.toLowerCase()}`;
      if (linkId && existingDupKeys.has(dk)) checks.push('Duplicate in Tracker');

      return {
        rowNum: idx + 1,
        rawTL,
        tl,
        project: tlDef.project,
        region: tlDef.region,
        sow,
        date,
        linkId,
        neid: deriveNEID(linkId),
        pidA,
        poNo,
        uid,
        attendance: defaults.attendance || 'Present',
        workStatus: defaults.workStatus || 'WD',
        activityStatus: defaults.activityStatus || 'Incomplete',
        remarks: '',
        delayReason: 'N/A',
        poStatus,
        grNumber: '-',
        grStatus: 'Not Triggered',
        poAmount: 0,
        statusCheck: checks.length === 0 ? 'OK' : 'CHECK: ' + checks.join(', ')
      };
    });

    return { detectedFormat: detected, usedFormat: used, map, rows: mapped };
  }

  function formatDisplayDate(iso) {
    if (!iso) return '-';
    const d = new Date(iso + 'T00:00:00');
    if (isNaN(d.getTime())) return iso;
    const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    const dd = String(d.getDate()).padStart(2, '0');
    const yy = String(d.getFullYear()).slice(-2);
    return `${dd}-${months[d.getMonth()]}-${yy}`;
  }

  function getMonthTag(iso) {
    if (!iso) return '';
    const d = new Date(iso + 'T00:00:00');
    if (isNaN(d.getTime())) return '';
    const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    return `${months[d.getMonth()]}-${String(d.getFullYear()).slice(-2)}`;
  }

  function getYearMonth(iso) {
    if (!iso || iso.length < 7) return '';
    return iso.slice(0, 7);
  }

  function getWeekday(iso) {
    if (!iso) return '';
    const d = new Date(iso + 'T00:00:00');
    if (isNaN(d.getTime())) return '';
    return ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][d.getDay()];
  }

  function getDayMonth(iso) {
    if (!iso) return '';
    const d = new Date(iso + 'T00:00:00');
    if (isNaN(d.getTime())) return '';
    const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    return `${getWeekday(iso)}, ${months[d.getMonth()]}`;
  }

  function getWeekLabel(iso) {
    if (!iso) return '';
    const d = new Date(iso + 'T00:00:00');
    if (isNaN(d.getTime())) return '';
    const day = d.getDay();
    const diff = d.getDate() - day + (day === 0 ? -6 : 1);
    const mon = new Date(d.getFullYear(), d.getMonth(), diff);
    const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    return `Wk ${String(mon.getDate()).padStart(2, '0')}-${months[mon.getMonth()]}`;
  }

  function enrichTracker(rows) {
    const siteStats = new Map();
    const ordered = [...rows];

    ordered.forEach((r) => {
      const sk = normKey(r.linkId);
      if (!isValidLinkId(r.linkId)) return;
      if (!siteStats.has(sk)) {
        siteStats.set(sk, { firstDate: r.date || '', lastDate: r.date || '', count: 0, completed: false, seen: 0 });
      }
      const st = siteStats.get(sk);
      st.count += 1;
      if (r.date && (!st.firstDate || r.date < st.firstDate)) st.firstDate = r.date;
      if (r.date && (!st.lastDate || r.date > st.lastDate)) st.lastDate = r.date;
      if (String(r.activityStatus || '').trim().toLowerCase() === 'completed') st.completed = true;
    });

    const dupSet = new Set();

    return ordered.map((r) => {
      const valid = isValidLinkId(r.linkId);
      const sk = valid ? normKey(r.linkId) : String(r.linkId || '').trim().toUpperCase();
      const st = valid ? siteStats.get(sk) : null;
      if (st) st.seen += 1;

      const act = String(r.activityStatus || '').trim();
      const actLow = act.toLowerCase();
      const poSt = String(r.poStatus || '').trim();
      const poLow = poSt.toLowerCase();
      const grPct = parseGRPct(r.grStatus);
      const poAmt = Number(r.poAmount) || 0;
      const grTrig = Math.round(poAmt * grPct);
      const grPend = Math.max(0, poAmt - grTrig);

      let finalStatus = act || 'Nil';
      if (actLow === 'incomplete' && st && st.completed) finalStatus = 'Closed Later';

      let siteAge = 0;
      if (st && st.firstDate && st.lastDate) {
        const d1 = new Date(st.firstDate + 'T00:00:00');
        const d2 = new Date(st.lastDate + 'T00:00:00');
        if (!isNaN(d1) && !isNaN(d2)) siteAge = Math.max(0, Math.round((d2 - d1) / 86400000));
      }

      const dupKey = `${String(r.tl || '').toLowerCase()}|${r.date}|${sk}|${String(r.sow || '').toLowerCase()}`;
      const isDup = valid && dupSet.has(dupKey);
      if (valid) dupSet.add(dupKey);

      const issues = [];
      if (valid) {
        if (actLow === 'incomplete' && !String(r.delayReason || '').trim()) issues.push('Delay reason');
        if (!poSt || poLow === '0') issues.push('PO status');
        if (poLow === 'ordered' && poAmt <= 0) issues.push('PO amount');
      }
      const rowHealth = issues.length === 0 ? 'OK' : issues.join('; ');

      let reminder = '-';
      if (valid && (actLow === 'completed' || (st && st.completed))) {
        if (poLow === 'not received') reminder = 'REMINDER: Chase PO (Not Received)';
        else if (poLow === 'approval pending') reminder = 'REMINDER: Follow Up PO Approval';
        else if (poLow === 'ordered' && poAmt <= 0) reminder = 'REMINDER: Enter PO Amount';
        else if (grPct === 0) reminder = 'REMINDER: Submit Pre-PAT / QA Data (60%)';
        else if (grPct < 0.9) reminder = 'REMINDER: Complete PAT (+30% -> 90%)';
        else if (grPct < 1.0) reminder = 'REMINDER: Close FAC (+10% -> 100%)';
        else reminder = 'Closed (100% Triggered)';
      } else if (valid && actLow === 'incomplete') {
        reminder = 'Action: Close Open Site';
      }

      let dayType = 'Active (WD)';
      const attLow = String(r.attendance || '').toLowerCase();
      const wsLow = String(r.workStatus || '').toLowerCase();
      if (attLow === 'absent') dayType = 'Absent';
      else if (attLow.includes('leave') || attLow.includes('off')) dayType = 'Leave / Off';
      else if (wsLow === 'idle') dayType = 'Idle';
      else if (wsLow === 'wnd') dayType = 'WND';

      return {
        ...r,
        neid: r.neid || deriveNEID(r.linkId),
        dayMonth: getDayMonth(r.date),
        week: getWeekLabel(r.date),
        month: getMonthTag(r.date),
        yearMonth: getYearMonth(r.date),
        weekday: getWeekday(r.date),
        siteKey: sk,
        finalStatus,
        entryNo: st ? st.seen : 1,
        siteFirstSeen: st ? st.firstDate : (r.date || ''),
        siteAge,
        siteStatus: st ? (st.completed ? 'Completed' : 'Open') : 'Nil',
        siteEntries: st ? st.count : 1,
        isDuplicate: isDup ? 'Duplicate' : 'Unique',
        tlDayType: dayType,
        rowHealth,
        grPct,
        grTriggeredPkr: grTrig,
        grPendingPkr: grPend,
        reminder
      };
    });
  }

  function buildUniqueCompletedByTL(enrichedRows, monthFilter) {
    const tlMap = new Map();

    enrichedRows.forEach((r) => {
      if (!r.tl || !isValidLinkId(r.linkId)) return;
      if (String(r.activityStatus || '').trim().toLowerCase() !== 'completed') return;
      if (monthFilter && monthFilter !== 'ALL' && r.month !== monthFilter && r.yearMonth !== monthFilter) return;

      const tl = r.tl.trim();
      if (!tlMap.has(tl)) tlMap.set(tl, new Map());
      const siteMap = tlMap.get(tl);

      const uKey = `${normKey(r.linkId)}|${String(r.sow || '').trim().toLowerCase()}`;
      const rec = {
        tl,
        linkId: r.linkId.trim(),
        sow: r.sow || '-',
        project: r.project || '-',
        region: r.region || '-',
        completedDate: r.date || '',
        pid: (!r.pidA || ['nil','n/a'].includes(r.pidA.toLowerCase())) ? '-' : r.pidA,
        poNo: (!r.poNo || ['nil','n/a'].includes(r.poNo.toLowerCase())) ? 'PO Pending' : r.poNo,
        poStatus: (!r.poStatus || r.poStatus.toLowerCase() === 'nil') ? 'N/A' : r.poStatus,
        poAmount: Number(r.poAmount) || 0,
        grNumber: (!r.grNumber || ['nil','n/a'].includes(r.grNumber.toLowerCase())) ? '-' : r.grNumber,
        grStatus: (!r.grStatus || ['nil','n/a','-'].includes(r.grStatus.toLowerCase())) ? 'Not Triggered' : r.grStatus,
        grPct: r.grPct
      };

      if (!siteMap.has(uKey)) {
        siteMap.set(uKey, rec);
      } else {
        const ex = siteMap.get(uKey);
        if (rec.completedDate > ex.completedDate) ex.completedDate = rec.completedDate;
        if (ex.pid === '-' && rec.pid !== '-') ex.pid = rec.pid;
        if ((ex.poNo.toLowerCase() === 'po pending' || ex.poNo === '-') &&
            rec.poNo.toLowerCase() !== 'po pending' && rec.poNo !== '-') {
          ex.poNo = rec.poNo;
        }
        if (rec.poStatus.toLowerCase() === 'ordered' || ex.poStatus === 'N/A') {
          if (rec.poStatus !== 'N/A') ex.poStatus = rec.poStatus;
        }
        if (rec.poAmount > ex.poAmount) ex.poAmount = rec.poAmount;
        if (ex.grNumber === '-' && rec.grNumber !== '-') ex.grNumber = rec.grNumber;
        if (rec.grPct > ex.grPct) {
          ex.grPct = rec.grPct;
          ex.grStatus = rec.grStatus;
        }
      }
    });

    const tlNames = Array.from(tlMap.keys()).sort((a, b) => a.localeCompare(b));
    const summary = [];
    const byTL = {};

    tlNames.forEach((tl, idx) => {
      const list = Array.from(tlMap.get(tl).values())
        .sort((a, b) => (b.completedDate || '').localeCompare(a.completedDate || ''))
        .map((item, i) => {
          const genNow = Math.round(item.poAmount * item.grPct);
          const balPend = Math.max(0, item.poAmount - genNow);
          return { ...item, sno: i + 1, generatableNow: genNow, balancePending: balPend };
        });

      byTL[tl] = list;
      const poOrdered = list.filter(x => x.poStatus.toLowerCase() === 'ordered').length;
      const poPending = list.filter(x => ['approval pending','not received'].includes(x.poStatus.toLowerCase())).length;
      const totalPoAmt = list.reduce((s, x) => s + x.poAmount, 0);
      const totalGen = list.reduce((s, x) => s + x.generatableNow, 0);
      const totalBal = list.reduce((s, x) => s + x.balancePending, 0);

      summary.push({
        sno: idx + 1,
        tl,
        uniqueSites: list.length,
        poOrdered,
        poPending,
        totalPoAmount: totalPoAmt,
        generatableNow: totalGen,
        balancePending: totalBal,
        triggerPct: totalPoAmt > 0 ? totalGen / totalPoAmt : 0
      });
    });

    const grand = {
      uniqueSites: summary.reduce((s, x) => s + x.uniqueSites, 0),
      poOrdered: summary.reduce((s, x) => s + x.poOrdered, 0),
      poPending: summary.reduce((s, x) => s + x.poPending, 0),
      totalPoAmount: summary.reduce((s, x) => s + x.totalPoAmount, 0),
      generatableNow: summary.reduce((s, x) => s + x.generatableNow, 0),
      balancePending: summary.reduce((s, x) => s + x.balancePending, 0)
    };
    grand.triggerPct = grand.totalPoAmount > 0 ? grand.generatableNow / grand.totalPoAmount : 0;

    return { tlNames, byTL, summary, grand };
  }

  function expandDateRange(fromIso, toIso) {
    if (!fromIso) return [];
    const endIso = toIso || fromIso;
    let d1 = new Date(fromIso + 'T00:00:00');
    let d2 = new Date(endIso + 'T00:00:00');
    if (isNaN(d1.getTime()) || isNaN(d2.getTime())) return [];
    if (d2 < d1) { const tmp = d1; d1 = d2; d2 = tmp; }
    const out = [];
    const cur = new Date(d1.getTime());
    let guard = 0;
    while (cur <= d2 && guard < 120) {
      const y = cur.getFullYear();
      const m = String(cur.getMonth() + 1).padStart(2, '0');
      const d = String(cur.getDate()).padStart(2, '0');
      out.push(`${y}-${m}-${d}`);
      cur.setDate(cur.getDate() + 1);
      guard++;
    }
    return out;
  }

  function classifyDayRecord(r) {
    const att = String(r.attendance || '').trim().toLowerCase();
    const ws = String(r.workStatus || '').trim().toLowerCase();
    const lk = String(r.linkId || '').trim().toLowerCase();
    if (att === 'monthly off' || lk === 'monthly off') return 'MO';
    if (att === 'weekly off' || att === 'sunday off' || att === 'off' || lk === 'weekly off' || lk === 'sunday off') return 'WO';
    if (att === 'leave' || lk === 'leave') return 'L';
    if (att === 'absent' || lk === 'absent') return 'A';
    if (ws === 'idle' || lk === 'idle') return 'I';
    if (ws === 'wnd') return 'P';
    return 'P';
  }

  function buildMissingTLMatrix(rows, tlDirectory, yearMonth, regionalResources) {
    let ym = yearMonth;
    if (!ym) {
      const dates = rows.map(r => r.date).filter(Boolean).sort();
      ym = dates.length ? dates[dates.length - 1].slice(0, 7) : new Date().toISOString().slice(0, 7);
    }
    const [yr, mo] = ym.split('-').map(Number);
    const daysInMonth = new Date(yr, mo, 0).getDate();
    const monthDates = rows.map(r => r.date).filter(d => d && d.startsWith(ym)).sort();
    const todayIso = new Date().toISOString().slice(0, 10);
    let maxDay = monthDates.length ? Number(monthDates[monthDates.length - 1].slice(8, 10)) : 0;
    if (todayIso.startsWith(ym)) {
      maxDay = Math.max(maxDay, Number(todayIso.slice(8, 10)));
    }
    if (maxDay === 0) maxDay = daysInMonth;

    // Build lookup: tl -> Map(dayNumber -> status code; priority P > I > L > MO > WO > A)
    const prio = { P: 6, I: 5, L: 4, MO: 3, WO: 2, A: 1 };
    const dayStatusMap = new Map();
    rows.forEach((r) => {
      if (!r.date || !r.date.startsWith(ym) || !r.tl) return;
      const key = r.tl.trim().toLowerCase();
      const dayNum = Number(r.date.slice(8, 10));
      const code = classifyDayRecord(r);
      if (!dayStatusMap.has(key)) dayStatusMap.set(key, new Map());
      const m = dayStatusMap.get(key);
      if (!m.has(dayNum) || prio[code] > prio[m.get(dayNum)]) {
        m.set(dayNum, code);
      }
    });

    // Collect Active From (joiningDate) and Left Date from regionalResources + tlDirectory
    const lifecycleMap = new Map();
    (regionalResources || []).forEach(r => {
      if (!r.name) return;
      const k = r.name.trim().toLowerCase();
      lifecycleMap.set(k, {
        activeFrom: r.joiningDate || '',
        leftDate: r.leftDate || '',
        replacedBy: r.replacementFor || ''
      });
    });

    const dirMap = new Map();
    (tlDirectory || []).forEach(t => {
      const k = t.name.trim().toLowerCase();
      const lc = lifecycleMap.get(k) || {};
      dirMap.set(k, {
        name: t.name.trim(),
        status: t.status || 'Active',
        activeFrom: t.activeFrom || lc.activeFrom || '',
        leftDate: t.leftDate || lc.leftDate || '',
        replacedBy: t.replacedBy || lc.replacedBy || ''
      });
    });
    rows.forEach(r => {
      if (r.tl) {
        const k = r.tl.trim().toLowerCase();
        if (!dirMap.has(k)) {
          const lc = lifecycleMap.get(k) || {};
          dirMap.set(k, {
            name: r.tl.trim(),
            status: lc.leftDate ? 'Left Company' : 'Active',
            activeFrom: lc.activeFrom || '',
            leftDate: lc.leftDate || '',
            replacedBy: lc.replacedBy || ''
          });
        }
      }
    });

    const totals = { present: 0, idle: 0, leave: 0, monthlyOff: 0, weeklyOff: 0, absent: 0, missing: 0 };

    const matrix = Array.from(dirMap.values()).map((tlObj) => {
      const dMap = dayStatusMap.get(tlObj.name.toLowerCase()) || new Map();
      const stLow = String(tlObj.status || '').toLowerCase();
      const isInactive = stLow === 'inactive';
      const activeFrom = tlObj.activeFrom || '';
      const leftDate = tlObj.leftDate || '';
      const days = [];
      let presentDays = 0, idleDays = 0, leaveDays = 0, monthlyOffDays = 0, weeklyOffDays = 0, absentDays = 0;
      let loggedCount = 0, missCount = 0;
      const missingDays = [];

      for (let d = 1; d <= 31; d++) {
        const dayIso = `${ym}-${String(d).padStart(2, '0')}`;
        if (d > daysInMonth) {
          days.push('—');
        } else if (dMap.has(d)) {
          const code = dMap.get(d);
          days.push(code);
          loggedCount++;
          if (code === 'P') presentDays++;
          else if (code === 'I') idleDays++;
          else if (code === 'L') leaveDays++;
          else if (code === 'MO') monthlyOffDays++;
          else if (code === 'WO') weeklyOffDays++;
          else if (code === 'A') absentDays++;
        } else if (leftDate && dayIso > leftDate) {
          days.push('LEFT');
        } else if (activeFrom && dayIso < activeFrom) {
          days.push('—');
        } else if (isInactive || d > maxDay) {
          days.push('—');
        } else {
          days.push('MISS');
          missCount++;
          missingDays.push(d);
        }
      }

      totals.present += presentDays;
      totals.idle += idleDays;
      totals.leave += leaveDays;
      totals.monthlyOff += monthlyOffDays;
      totals.weeklyOff += weeklyOffDays;
      totals.absent += absentDays;
      totals.missing += missCount;

      let compliance = 'Compliant';
      if (leftDate && `${ym}-${String(maxDay).padStart(2, '0')}` > leftDate) {
        compliance = `Left (${formatDisplayDate(leftDate)})`;
      } else if (isInactive) {
        compliance = 'Inactive';
      } else if (missCount > 0) {
        compliance = `MISSING ${missCount} DAY(S)`;
      } else if (activeFrom && activeFrom.startsWith(ym)) {
        compliance = `Active from ${formatDisplayDate(activeFrom)}`;
      }

      return {
        tl: tlObj.name,
        status: tlObj.status,
        activeFrom,
        leftDate,
        replacedBy: tlObj.replacedBy,
        presentDays,
        idleDays,
        leaveDays,
        monthlyOffDays,
        weeklyOffDays,
        absentDays,
        loggedDays: loggedCount,
        missingCount: missCount,
        missingDays,
        days,
        compliance
      };
    });

    return { yearMonth: ym, daysInMonth, maxDay, totals, matrix };
  }

  function buildTeamSummary(regionalResources) {
    const teamMap = new Map();
    (regionalResources || []).forEach(r => {
      const t = r.team || 'Unassigned';
      if (!teamMap.has(t)) {
        teamMap.set(t, { team: t, tl: '-', project: r.project || '-', region: r.region || '-', im: r.im || '-', active: 0, onLeave: 0, relievers: 0, pending: 0, members: [] });
      }
      const tm = teamMap.get(t);
      tm.members.push(r);
      const st = String(r.status || '').toLowerCase();
      if (String(r.designation || '').toLowerCase().includes('tl') && st === 'active') tm.tl = r.name;
      if (st === 'active') tm.active++;
      else if (st.includes('leave')) tm.onLeave++;
      else if (st.includes('reliever')) tm.relievers++;
      else if (st.includes('pending')) tm.pending++;
    });
    return Array.from(teamMap.values()).sort((a, b) => a.team.localeCompare(b.team, undefined, { numeric: true }));
  }

  // Exact replica of Site_Tracker / Sites_Status / Incomplete_Sites (1 row per unique Link_ID)
  function buildSiteTracker(enrichedRows) {
    const map = new Map();
    const todayMs = new Date().setHours(0, 0, 0, 0);

    enrichedRows.forEach((r) => {
      if (!isValidLinkId(r.linkId)) return;
      const key = normKey(r.linkId);
      const actLow = String(r.activityStatus || '').trim().toLowerCase();

      if (!map.has(key)) {
        map.set(key, {
          siteKey: key,
          linkId: r.linkId.trim(),
          project: r.project || '-',
          region: r.region || '-',
          sow: r.sow || '-',
          latestTL: r.tl || '-',
          firstDate: r.date || '',
          lastDate: r.date || '',
          entries: 0,
          completedEntries: 0,
          incompleteEntries: 0,
          cancelledEntries: 0,
          completedOn: '',
          poStatus: r.poStatus || 'N/A',
          poNo: r.poNo || 'PO Pending',
          poAmount: Number(r.poAmount) || 0,
          grStatus: r.grStatus || 'Not Triggered',
          grPct: r.grPct || 0,
          latestDelay: r.delayReason || '-',
          latestRemarks: r.remarks || '-'
        });
      }

      const st = map.get(key);
      st.entries += 1;
      if (actLow === 'completed') {
        st.completedEntries += 1;
        if (r.date && (!st.completedOn || r.date > st.completedOn)) st.completedOn = r.date;
      } else if (actLow === 'cancelled') {
        st.cancelledEntries += 1;
      } else if (actLow === 'incomplete') {
        st.incompleteEntries += 1;
      }

      if (r.date && (!st.firstDate || r.date < st.firstDate)) st.firstDate = r.date;
      if (r.date && (!st.lastDate || r.date >= st.lastDate)) {
        st.lastDate = r.date;
        if (r.tl) st.latestTL = r.tl;
        if (r.sow && r.sow !== 'Nil') st.sow = r.sow;
        if (r.delayReason && r.delayReason !== 'N/A') st.latestDelay = r.delayReason;
        if (r.remarks) st.latestRemarks = r.remarks;
      }
      if (r.poStatus && r.poStatus !== 'N/A') {
        if (r.poStatus.toLowerCase() === 'ordered' || st.poStatus === 'N/A') st.poStatus = r.poStatus;
      }
      if (r.poNo && !['po pending', 'n/a', '-', ''].includes(r.poNo.toLowerCase())) st.poNo = r.poNo;
      if ((Number(r.poAmount) || 0) > st.poAmount) st.poAmount = Number(r.poAmount);
      if ((r.grPct || 0) > st.grPct) {
        st.grPct = r.grPct;
        st.grStatus = r.grStatus;
      }
    });

    return Array.from(map.values()).map((st, idx) => {
      let status = 'Incomplete';
      if (st.completedEntries > 0) status = 'Completed';
      else if (st.cancelledEntries === st.entries) status = 'Cancelled';

      let daysOpen = 0;
      if (st.firstDate) {
        const d1 = new Date(st.firstDate + 'T00:00:00').getTime();
        const d2 = status === 'Completed' && st.completedOn
          ? new Date(st.completedOn + 'T00:00:00').getTime()
          : (st.lastDate ? Math.max(todayMs, new Date(st.lastDate + 'T00:00:00').getTime()) : todayMs);
        if (!isNaN(d1) && !isNaN(d2)) daysOpen = Math.max(0, Math.round((d2 - d1) / 86400000));
      }

      return { ...st, sno: idx + 1, status, daysOpen };
    }).sort((a, b) => (b.lastDate || '').localeCompare(a.lastDate || ''));
  }

  // Exact replica of TL_Monthly_Report (Single TL SOW Summary Excl. ATP + Dated Log)
  function buildTLMonthlyReport(enrichedRows, tlName, monthFilter) {
    const logs = enrichedRows
      .filter(r => r.tl && r.tl.toLowerCase() === String(tlName || '').toLowerCase())
      .filter(r => !monthFilter || monthFilter === 'ALL' || r.month === monthFilter)
      .sort((a, b) => (a.date || '').localeCompare(b.date || '') || a.id - b.id);

    const totalLogs = logs.length;
    const activeLogs = logs.filter(r => r.tlDayType === 'Active (WD)').length;
    const doneCount = logs.filter(r => String(r.activityStatus || '').toLowerCase() === 'completed').length;
    const incCount = logs.filter(r => String(r.activityStatus || '').toLowerCase() === 'incomplete').length;
    const compPct = (doneCount + incCount) > 0 ? doneCount / (doneCount + incCount) : 0;

    const SOW_BUCKETS = ['New Link', 'LOS', 'Dismantling', 'AMM UG', 'SW UG', 'LAG', 'ATP', 'Others'];
    const mapSOWBucket = (s) => {
      const low = String(s || '').toLowerCase();
      if (low.includes('new link')) return 'New Link';
      if (low === 'los') return 'LOS';
      if (low.includes('dismant')) return 'Dismantling';
      if (low.includes('amm')) return 'AMM UG';
      if (low.includes('sw ug') || low.includes('swug')) return 'SW UG';
      if (low === 'lag') return 'LAG';
      if (low === 'atp') return 'ATP';
      return 'Others';
    };

    const sowRows = SOW_BUCKETS.map((b, idx) => {
      const bLogs = logs.filter(r => mapSOWBucket(r.sow) === b);
      const bDone = bLogs.filter(r => String(r.activityStatus || '').toLowerCase() === 'completed');
      const bInc = bLogs.filter(r => String(r.activityStatus || '').toLowerCase() === 'incomplete');
      const isBillable = b !== 'ATP';

      // Unique billable sites in bucket (deduped by siteKey + sow)
      const uMap = new Map();
      if (isBillable) {
        bLogs.forEach(r => {
          if (!isValidLinkId(r.linkId)) return;
          if (String(r.activityStatus || '').toLowerCase() === 'joint activity') return;
          const k = `${normKey(r.linkId)}|${String(r.sow || '').toLowerCase()}`;
          if (!uMap.has(k)) uMap.set(k, { po: Number(r.poAmount) || 0, gen: r.grTriggeredPkr || 0 });
          else {
            const ex = uMap.get(k);
            if ((Number(r.poAmount) || 0) > ex.po) ex.po = Number(r.poAmount);
            if ((r.grTriggeredPkr || 0) > ex.gen) ex.gen = r.grTriggeredPkr;
          }
        });
      }
      const uniqueArr = Array.from(uMap.values());
      const poVal = uniqueArr.reduce((s, x) => s + x.po, 0);
      const genVal = uniqueArr.reduce((s, x) => s + x.gen, 0);
      const pendVal = Math.max(0, poVal - genVal);

      return {
        sno: idx + 1,
        sow: b,
        total: bLogs.length,
        completed: bDone.length,
        incomplete: bInc.length,
        uniqueBillable: isBillable ? uniqueArr.length : 0,
        poValue: poVal,
        generatedNow: genVal,
        balancePending: pendVal,
        trigPct: poVal > 0 ? genVal / poVal : 0,
        billableLabel: isBillable ? 'Billable' : 'Non-Billable (No PO)'
      };
    });

    const totalPO = sowRows.reduce((s, x) => s + x.poValue, 0);
    const totalGen = sowRows.reduce((s, x) => s + x.generatedNow, 0);
    const totalPend = sowRows.reduce((s, x) => s + x.balancePending, 0);
    const totalUniqueBill = sowRows.reduce((s, x) => s + x.uniqueBillable, 0);

    return {
      tlName,
      monthFilter: monthFilter || 'ALL',
      project: (logs[0] && logs[0].project) || (TL_DEFAULTS[tlName] && TL_DEFAULTS[tlName].project) || '-',
      region: (logs[0] && logs[0].region) || (TL_DEFAULTS[tlName] && TL_DEFAULTS[tlName].region) || '-',
      totalLogs,
      activeLogs,
      activePct: totalLogs > 0 ? activeLogs / totalLogs : 0,
      doneCount,
      incCount,
      compPct,
      totalUniqueBill,
      totalPO,
      totalGen,
      totalPend,
      trigPct: totalPO > 0 ? totalGen / totalPO : 0,
      sowRows,
      logs
    };
  }

  // Exact replica of Pivot, Details & Tracker AX:BL (SOW Matrix, Delays, Weekly, Attendance)
  function buildPivotAnalytics(enrichedRows) {
    const SOW_COLS = ['New Link', 'LOS', 'ATP', 'Pre-PAT', 'PAT', 'FAC', 'Dismantling', 'SW UG', 'HWUG', 'LAG', 'AMM UG', 'Other'];
    const normSowCol = (s) => {
      const low = String(s || '').toLowerCase();
      if (low.includes('new link')) return 'New Link';
      if (low === 'los') return 'LOS';
      if (low === 'atp') return 'ATP';
      if (low.includes('pre-pat')) return 'Pre-PAT';
      if (low === 'pat') return 'PAT';
      if (low === 'fac') return 'FAC';
      if (low.includes('dismant')) return 'Dismantling';
      if (low.includes('sw ug')) return 'SW UG';
      if (low.includes('hwug')) return 'HWUG';
      if (low === 'lag') return 'LAG';
      if (low.includes('amm')) return 'AMM UG';
      return 'Other';
    };

    // 1. SOW x TL Unique Completed Matrix
    const tlMatrixMap = new Map();
    enrichedRows.forEach(r => {
      if (!r.tl || !isValidLinkId(r.linkId)) return;
      if (String(r.activityStatus || '').toLowerCase() !== 'completed') return;
      if (!tlMatrixMap.has(r.tl)) {
        const sets = {};
        SOW_COLS.forEach(c => sets[c] = new Set());
        tlMatrixMap.set(r.tl, sets);
      }
      const col = normSowCol(r.sow);
      tlMatrixMap.get(r.tl)[col].add(normKey(r.linkId));
    });
    const sowMatrix = Array.from(tlMatrixMap.keys()).sort().map(tl => {
      const sets = tlMatrixMap.get(tl);
      const counts = {};
      let total = 0;
      SOW_COLS.forEach(c => { counts[c] = sets[c].size; total += sets[c].size; });
      return { tl, counts, total };
    });

    // 2. Delay Reasons Breakdown
    const delayMap = new Map();
    enrichedRows.forEach(r => {
      const dr = String(r.delayReason || '').trim();
      if (!dr || ['n/a', 'completed', '-'].includes(dr.toLowerCase())) return;
      delayMap.set(dr, (delayMap.get(dr) || 0) + 1);
    });
    const totalDelays = Array.from(delayMap.values()).reduce((s, n) => s + n, 0);
    const delays = Array.from(delayMap.entries())
      .map(([reason, count]) => ({ reason, count, pct: totalDelays > 0 ? count / totalDelays : 0 }))
      .sort((a, b) => b.count - a.count);

    // 3. Weekly Activity Trend
    const weekMap = new Map();
    enrichedRows.forEach(r => {
      if (!r.week) return;
      if (!weekMap.has(r.week)) weekMap.set(r.week, { week: r.week, minDate: r.date || '9999', total: 0, completed: 0, incomplete: 0 });
      const w = weekMap.get(r.week);
      if (r.date && r.date < w.minDate) w.minDate = r.date;
      w.total++;
      const low = String(r.activityStatus || '').toLowerCase();
      if (low === 'completed') w.completed++;
      else if (low === 'incomplete') w.incomplete++;
    });
    const weekly = Array.from(weekMap.values())
      .sort((a, b) => a.minDate.localeCompare(b.minDate))
      .map(w => ({ ...w, compPct: (w.completed + w.incomplete) > 0 ? w.completed / (w.completed + w.incomplete) : 0 }));

    // 4. Attendance / Work Day Efficiency per TL
    const attMap = new Map();
    enrichedRows.forEach(r => {
      if (!r.tl) return;
      if (!attMap.has(r.tl)) attMap.set(r.tl, { tl: r.tl, total: 0, active: 0, idle: 0, leaveOff: 0, absent: 0, wnd: 0 });
      const a = attMap.get(r.tl);
      a.total++;
      if (r.tlDayType === 'Active (WD)') a.active++;
      else if (r.tlDayType === 'Idle') a.idle++;
      else if (r.tlDayType === 'Leave / Off') a.leaveOff++;
      else if (r.tlDayType === 'Absent') a.absent++;
      else if (r.tlDayType === 'WND') a.wnd++;
    });
    const attendance = Array.from(attMap.values())
      .sort((a, b) => a.tl.localeCompare(b.tl))
      .map(a => ({ ...a, activePct: a.total > 0 ? a.active / a.total : 0 }));

    // 5. Project x Region Breakdown
    const prMap = new Map();
    const sites = buildSiteTracker(enrichedRows);
    sites.forEach(s => {
      const k = `${s.project}|${s.region}`;
      if (!prMap.has(k)) prMap.set(k, { project: s.project, region: s.region, total: 0, completed: 0, open: 0, poValue: 0 });
      const p = prMap.get(k);
      p.total++;
      if (s.status === 'Completed') p.completed++;
      else if (s.status === 'Incomplete') p.open++;
      p.poValue += s.poAmount || 0;
    });
    const projectRegion = Array.from(prMap.values()).map(p => ({ ...p, compPct: p.total > 0 ? p.completed / p.total : 0 }));

    return { SOW_COLS, sowMatrix, delays, totalDelays, weekly, attendance, projectRegion };
  }

  // Exact replica of Tracker_Health data quality audit
  function buildTrackerHealth(enrichedRows) {
    const flagged = [];
    const issueCounts = {
      'Missing Delay Reason': 0,
      'Missing PO Status': 0,
      'PO Ordered with 0 Amount': 0,
      'Duplicate Entry': 0,
      'Missing PID on Completed': 0
    };

    enrichedRows.forEach(r => {
      if (!isValidLinkId(r.linkId)) return;
      const issues = [];
      const actLow = String(r.activityStatus || '').toLowerCase();
      const poLow = String(r.poStatus || '').toLowerCase();

      if (actLow === 'incomplete' && (!r.delayReason || r.delayReason === 'N/A')) {
        issues.push('Missing Delay Reason');
        issueCounts['Missing Delay Reason']++;
      }
      if (!r.poStatus || poLow === '0') {
        issues.push('Missing PO Status');
        issueCounts['Missing PO Status']++;
      }
      if (poLow === 'ordered' && (Number(r.poAmount) || 0) <= 0) {
        issues.push('PO Ordered with 0 Amount');
        issueCounts['PO Ordered with 0 Amount']++;
      }
      if (r.isDuplicate === 'Duplicate') {
        issues.push('Duplicate Entry');
        issueCounts['Duplicate Entry']++;
      }
      if (actLow === 'completed' && (!r.pidA || r.pidA === '-' || r.pidA === 'N/A')) {
        issues.push('Missing PID on Completed');
        issueCounts['Missing PID on Completed']++;
      }

      if (issues.length > 0) flagged.push({ ...r, auditIssues: issues });
    });

    const validTotal = enrichedRows.filter(r => isValidLinkId(r.linkId)).length;
    const cleanRows = Math.max(0, validTotal - flagged.length);
    const cleanPct = validTotal > 0 ? cleanRows / validTotal : 1;

    return { validTotal, cleanRows, flaggedCount: flagged.length, cleanPct, issueCounts, flagged };
  }

  function formatPKR(n) {
    return (Number(n) || 0).toLocaleString('en-US', { maximumFractionDigits: 0 });
  }

  function formatPct(n) {
    return ((Number(n) || 0) * 100).toFixed(2) + '%';
  }

  return {
    TL_DEFAULTS,
    SOW_OPTIONS,
    ATTENDANCE_OPTIONS,
    WORK_STATUS_OPTIONS,
    ACTIVITY_STATUS_OPTIONS,
    PO_STATUS_OPTIONS,
    GR_STATUS_OPTIONS,
    DELAY_REASONS,
    BLOCKER_OWNERS,
    INVOICE_STATUSES,
    RESOURCE_STATUSES,
    MAIL_FORMAT_MAPS,
    resolveTLName,
    parseMailTable,
    normKey,
    isValidLinkId,
    deriveNEID,
    parseGRPct,
    formatDisplayDate,
    getMonthTag,
    getYearMonth,
    getDayMonth,
    enrichTracker,
    expandDateRange,
    classifyDayRecord,
    buildUniqueCompletedByTL,
    buildMissingTLMatrix,
    buildTeamSummary,
    buildSiteTracker,
    buildTLMonthlyReport,
    buildPivotAnalytics,
    buildTrackerHealth,
    formatPKR,
    formatPct
  };
})();
