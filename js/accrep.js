/* =====================================================================
   DISTRICT / DIVISION QUARTERLY ACCOMPLISHMENT REPORT (PIRPA/MEA)
   Rebuilds the district "Q4 Accomplishment" sheet (sections A–J, one row per
   school under each KRA) from the schools' encoded data. Needs ExcelJS.
   P.buildAccomplishment(districts, quarter) -> { blob, log }
     districts: [{ district, schools: [rosterRow], recs: [record], people }]
     One district -> one sheet. Several -> a Division Summary sheet + one sheet per district.
   ===================================================================== */
(function (g) {
  const P = g.PIRPA;
  const KRAS = [
    ['Instructional Leadership', /instruct|curricul|teaching and learning|learning outcome/i],
    ['Learning Environment', /learning\s*env|environment/i],
    ['Human Resource Management and Development', /human\s*res|\bhr\b|personnel|staff dev/i],
    ["Parents' Involvement and Community Partnership", /parent|community|stakeholder|partner/i],
    ['School Leadership, Management and Operations', /leader|management|operation|governance/i]
  ];
  const BLUE = 'FF9CC2E5', LIGHT = 'FFDEEAF6', PEACH = 'FFFBE4D5', YELLOW = 'FFFFFF00', GREY = 'FFF2F2F2';
  const FONT = 'Bookman Old Style';
  const num = v => { const x = String(v == null ? '' : v).replace(/[₱,\s]/g, ''); return x === '' || isNaN(+x) ? 0 : +x; };
  const isNum = v => { const x = String(v == null ? '' : v).replace(/[₱,\s]/g, ''); return x !== '' && !isNaN(+x); };
  const clean = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  const NONE = /^(none( this quarter)?|n\/?a|no (operational|policy) issue|nothing to report|-+)\.?$/i;
  const real = v => { const t = clean(v); return t && !NONE.test(t) ? t : ''; };
  const short = s => s.name || s.school || '';

  /* which of the 5 KRAs a summary/WFP row belongs to: -1 = skip (header/total), null = could not tell */
  function kraOf(label, pos) {
    const t = clean(label);
    if (!t) return null;
    if (/^(kra|total|sub-?total|grand total|program|physical|financial|#)/i.test(t)) return -1;
    if (/^\d$/.test(t)) return +t >= 1 && +t <= 5 ? +t - 1 : null; // some files number the KRAs 1..5
    if (/human\s*res/i.test(t)) return 2; // before "community partnership"
    if (/instruct/i.test(t)) return 0; // before "leadership"
    for (let i = 0; i < KRAS.length; i++) if (KRAS[i][1].test(t)) return i;
    return null;
  }

  /* per school: sums per KRA + unmapped rows */
  function schoolSummary(rec, log) {
    const by = KRAS.map(() => ({ outTarget: 0, outAcc: 0, actTarget: 0, actAcc: 0, finTarget: 0, finAcc: 0, n: 0 })), other = [];
    if (!rec) return { by, other };
    const F = ['outTarget', 'outAcc', 'actTarget', 'actAcc', 'finTarget', 'finAcc'];
    let shifted = false;
    (rec.sections.summary || []).forEach((row, i) => {
      if (!F.some(f => isNum(row[f]))) return; // header or text rows
      const k = kraOf(row.kra, i); if (k === -1) return;
      if (!isNum(row.finTarget) && !isNum(row.finAcc) && num(row.actTarget) >= 1000) shifted = true;
      const tgt = k === null ? (other.push(Object.assign({ label: clean(row.kra) || '(no KRA name)' }, ...F.map(f => ({ [f]: num(row[f]) })))), null) : by[k];
      if (tgt) { F.forEach(f => tgt[f] += num(row[f])); tgt.n++; }
    });
    if (shifted) log.push(`${short(rec)}: the Summary of Accomplishments looks shifted (activity counts look like peso amounts). Please check that school's figures.`);
    return { by, other };
  }

  const numbered = (arr) => { const a = arr.filter(Boolean); return a.length > 1 ? a.map((x, i) => `${i + 1}. ${x}`).join('\n') : (a[0] || ''); };
  const col = (rec, sid, f) => rec ? numbered((rec.sections[sid] || []).map(r => real(r[f]))) : '';
  const hasAny = (rec, sid, fields) => rec && (rec.sections[sid] || []).some(r => fields.some(f => real(r[f])));

  /* ---------------- sheet writer ---------------- */
  function sheetWriter(ws, widths) {
    ws.columns = widths.map(w => ({ width: w }));
    let r = 0;
    const W = widths.length;
    const box = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    const charsPer = c => Math.max(8, Math.floor(widths[c - 1] * 0.95));
    const lines = (text, width) => String(text == null ? '' : text).split('\n').reduce((a, l) => a + Math.max(1, Math.ceil(l.length / width)), 0);
    const W_ = {
      get row() { return r; },
      skip(n) { r += n || 1; },
      /* cells: [[col, value, {span, bold, fill, size, align, font, numFmt}]] */
      put(cells, o) {
        o = o || {}; r++;
        let h = 1;
        cells.forEach(([c, v, s]) => {
          s = Object.assign({}, o, s || {});
          const cell = ws.getCell(r, c);
          cell.value = v === '' ? null : v;
          cell.font = { name: s.font || FONT, size: s.size || 11, bold: !!s.bold, italic: !!s.italic };
          cell.alignment = { vertical: s.valign || 'top', horizontal: s.align || 'left', wrapText: s.wrap !== false };
          if (s.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: s.fill } };
          if (s.numFmt) cell.numFmt = s.numFmt;
          const span = s.span || 1;
          if (s.border !== false && o.border !== false) for (let k = 0; k < span; k++) ws.getCell(r, c + k).border = box;
          if (span > 1) ws.mergeCells(r, c, r, c + span - 1);
          if (typeof v === 'string' && s.wrap !== false) { let wch = 0; for (let k = 0; k < span; k++) wch += charsPer(c + k); h = Math.max(h, lines(v, wch)); }
        });
        const line = (o.size || 11) * 1.32;
        ws.getRow(r).height = Math.min(409, Math.max(o.minH || 16, Math.ceil(h * line + 4)));
        return r;
      },
      title(text, size) { r++; const c = ws.getCell(r, 1); c.value = text; c.font = { name: FONT, size: size || 12, bold: true }; c.alignment = { vertical: 'middle' }; ws.getRow(r).height = 20; return r; },
      banner(text, size) { r++; ws.mergeCells(r, 1, r, W); const c = ws.getCell(r, 1); c.value = text; c.font = { name: FONT, size: size || 14, bold: true }; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; ws.getRow(r).height = Math.max(20, (size || 14) * 1.6 * Math.ceil(text.length / (W * 11))); return r; }
    };
    return W_;
  }

  const HEAD = { bold: true, fill: BLUE, align: 'center', valign: 'middle' };
  const SUB = { bold: true, fill: LIGHT, align: 'center', valign: 'middle' };
  const L = n => String.fromCharCode(64 + n);
  const MONEY = '#,##0.00;-#,##0.00;"-"', INT = '#,##0;-#,##0;"-"';

  function districtSheet(wb, D, profile, log, sheetName) {
    const ws = wb.addWorksheet(sheetName, { pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } }, views: [{ showGridLines: false }] });
    const w = sheetWriter(ws, [28, 25, 25, 25, 25, 25, 25, 24, 22]);
    const schools = D.schools.slice().sort((a, b) => a.name.localeCompare(b.name));
    const recOf = s => D.recs.find(x => String(x.schoolId) === String(s.id)) || null;
    const sum = schools.map(s => ({ s, rec: recOf(s), ...schoolSummary(recOf(s), log) }));
    const pend = schools.filter(s => { const r = recOf(s); return !r || r.status === 'draft'; });
    const qLabel = `${profile.ordinal} QUARTER ${profile.year} ACCOMPLISHMENT`;

    w.banner('PROGRAM IMPLEMENTATION REVIEW AND PERFORMANCE ASSESSMENT / MONITORING, EVALUATION AND ADJUSTMENT (PIRPA/MEA)', 14);
    w.banner(qLabel, 18);
    w.skip();
    w.put([[1, 'District:', { align: 'right', size: 13 }], [2, D.district, { bold: true, size: 16, span: 5, align: 'center' }]], { border: false, valign: 'middle', minH: 26 });
    if (pend.length) w.put([[1, `Note: ${pend.length} school${pend.length > 1 ? 's' : ''} not yet submitted (included as encoded so far, blank if not started): ${pend.map(x => x.name).join(', ')}.`, { span: 7, italic: true, size: 10 }]], { border: false });
    w.skip();

    /* A */
    w.title('A. Quarterly Accomplishment');
    ['A. Status of Performance Indicators (to be determined per quarter)', '- Segmentation/Prioritization', '- Characterization using K-12 Curriculum Support System (Related to the KPIs)', '- Issues (Gaps), Hindering Factors, Actions to be taken/Interventions', '- Facilitating Factors/Best Practices/Innovations', '- Highlights/Achievements']
      .forEach((t, i) => w.put([[1, t, { span: 7, bold: i === 0, size: 11 }]], { border: false }));
    w.put([[1, '(See the District Consolidated Performance Indicators workbook for the KPI tables and characterizations.)', { span: 7, italic: true, size: 9 }]], { border: false });
    w.skip();

    /* B */
    w.title('B. Summary of Accomplishments');
    const h1 = w.put([[1, 'KRA/Program', HEAD], [2, 'Committed Outputs for the Quarter', Object.assign({ span: 2 }, HEAD)], [4, 'Number of Activities Conducted to Achieve the Committed Outputs', Object.assign({ span: 2 }, HEAD)], [6, 'Financial Accomplishments', Object.assign({ span: 2 }, HEAD)]], { minH: 34 });
    w.put([[1, '', SUB], [2, 'Physical Target', SUB], [3, 'Physical Accomplishment', SUB], [4, 'Physical Target', SUB], [5, 'Physical Accomplishment', SUB], [6, 'Target', SUB], [7, 'Accomplishment', SUB]], { minH: 32 });
    ws.mergeCells(h1, 1, h1 + 1, 1);
    const F = ['outTarget', 'outAcc', 'actTarget', 'actAcc', 'finTarget', 'finAcc'];
    const kraRows = [];
    const blocks = KRAS.map((k, i) => ({ name: k[0], rows: sum.map(x => ({ label: x.s.name, v: x.by[i] })) }));
    const others = sum.flatMap(x => x.other.map(o => ({ label: `${x.s.name} – ${o.label}`, v: o })));
    if (others.length) { blocks.push({ name: 'Other KRAs/Programs (as reported by schools)', rows: others }); log.push(`${others.length} summary row(s) had a KRA name that does not match the five KRAs; they are listed under "Other KRAs/Programs".`); }
    blocks.forEach(b => {
      const top = w.row + 1, first = top + 1, last = top + b.rows.length;
      const kr = w.put([[1, b.name, { bold: true, fill: PEACH }]].concat(F.map((f, j) => [2 + j, b.rows.length ? { formula: `SUM(${L(2 + j)}${first}:${L(2 + j)}${last})` } : 0, { bold: true, fill: YELLOW, align: 'center', numFmt: j >= 4 ? MONEY : INT }])), { size: 11, valign: 'middle' });
      kraRows.push(kr);
      b.rows.forEach(x => w.put([[1, x.label, { font: 'Arial Narrow', size: 11, valign: 'middle' }]].concat(F.map((f, j) => [2 + j, x.v && (x.v.n === undefined || x.v.n > 0) ? x.v[f] : null, { align: 'center', numFmt: j >= 4 ? MONEY : INT }]))));
    });
    const totRow = w.put([[1, 'Total', { bold: true, fill: YELLOW, align: 'center' }]].concat(F.map((f, j) => [2 + j, { formula: kraRows.map(k => `${L(2 + j)}${k}`).join('+') }, { bold: true, fill: YELLOW, align: 'center', numFmt: j >= 4 ? MONEY : INT }])), { valign: 'middle', minH: 22 });
    w.put([[1, '% Accomplishment', { bold: true, align: 'center' }], [2, '', {}], [3, { formula: `IF(B${totRow}=0,"",C${totRow}/B${totRow})` }, { bold: true, align: 'center', numFmt: '0.0%' }], [4, '', {}], [5, { formula: `IF(D${totRow}=0,"",E${totRow}/D${totRow})` }, { bold: true, align: 'center', numFmt: '0.0%' }], [6, '', {}], [7, { formula: `IF(F${totRow}=0,"",G${totRow}/F${totRow})` }, { bold: true, align: 'center', numFmt: '0.0%' }]]);
    w.skip();

    /* C */
    w.title('C. WFP and PPAs Implementation');
    const c1 = w.put([[1, 'KRA/Program', HEAD], [2, 'Quarterly Committed Output/ Performance Indicator', HEAD], [3, 'Activities Conducted to Achieve the Output', HEAD], [4, 'Target', Object.assign({ span: 2 }, HEAD)], [6, 'Accomplishment', Object.assign({ span: 2 }, HEAD)]], { minH: 34 });
    w.put([[1, '', SUB], [2, '', SUB], [3, '', SUB], [4, 'Physical', SUB], [5, 'Financial', SUB], [6, 'Physical', SUB], [7, 'Financial', SUB]]);
    [1, 2, 3].forEach(c => ws.mergeCells(c1, c, c1 + 1, c));
    const wfpRows = [];
    KRAS.forEach((k, i) => {
      const outs = [], acts = [];
      sum.forEach(x => (x.rec ? x.rec.sections.wfp || [] : []).forEach(row => { if (kraOf(row.kra) !== i) return; const o = real(row.output), a = real(row.activity); if (o && !outs.some(y => y.toLowerCase() === o.toLowerCase())) outs.push(o); if (a && !acts.some(y => y.toLowerCase() === a.toLowerCase())) acts.push(a); }));
      const cut = (arr) => { const a = arr.slice(0, 6).map(x => '• ' + (x.length > 160 ? x.slice(0, 157) + '…' : x)); if (arr.length > 6) a.push(`• … and ${arr.length - 6} more (see school reports)`); return a.join('\n'); };
      const kr = kraRows[i];
      wfpRows.push(w.put([[1, k[0], { bold: true }], [2, cut(outs), { size: 10 }], [3, cut(acts), { size: 10 }], [4, { formula: `B${kr}` }, { align: 'center', numFmt: INT }], [5, { formula: `F${kr}` }, { align: 'center', numFmt: MONEY }], [6, { formula: `C${kr}` }, { align: 'center', numFmt: INT }], [7, { formula: `G${kr}` }, { align: 'center', numFmt: MONEY }]], { size: 11 }));
    });
    w.put([[1, 'Total', { bold: true, fill: YELLOW, align: 'center' }], [2, '', { fill: YELLOW }], [3, '', { fill: YELLOW }]].concat([4, 5, 6, 7].map(c => [c, { formula: `SUM(${L(c)}${wfpRows[0]}:${L(c)}${wfpRows[wfpRows.length - 1]})` }, { bold: true, fill: YELLOW, align: 'center', numFmt: c % 2 ? MONEY : INT }])), { valign: 'middle' });
    w.put([[1, 'Physical = committed outputs; Financial = peso amounts, both summed from the schools\' Summary of Accomplishments. Outputs and activities listed are those the schools encoded.', { span: 7, italic: true, size: 9 }]], { border: false });
    w.skip();

    /* D */
    w.title('D. Top Three Highlights of Targets and Accomplishments');
    w.put([[1, 'School', HEAD], [2, 'Target/s', Object.assign({ span: 3 }, HEAD)], [5, 'Actual Accomplishment/s', Object.assign({ span: 3 }, HEAD)]]);
    sum.forEach(x => w.put([[1, x.s.name, { font: 'Arial Narrow', size: 12 }], [2, col(x.rec, 'top3', 'target'), { span: 3, size: 10 }], [5, col(x.rec, 'top3', 'actual'), { span: 3, size: 10 }]]));
    w.put([[1, '* Other Accomplishments', { italic: true }], [2, '', { span: 3 }], [5, '', { span: 3 }]]);
    w.skip();

    /* E */
    w.title('E. Good Practices and Innovations');
    w.put([[1, 'School', HEAD], [2, 'Good Practices/Innovations', Object.assign({ span: 2 }, HEAD)], [4, 'Results and Benefits', Object.assign({ span: 2 }, HEAD)], [6, 'Contribution to Objectives', Object.assign({ span: 2 }, HEAD)]]);
    sum.forEach(x => w.put([[1, x.s.name, { font: 'Arial Narrow', size: 12 }], [2, col(x.rec, 'good', 'practice'), { span: 2, size: 10 }], [4, col(x.rec, 'good', 'results'), { span: 2, size: 10 }], [6, col(x.rec, 'good', 'contribution'), { span: 2, size: 10 }]]));
    w.skip();

    /* F..I: only schools with something to report */
    const listSection = (title, sid, heads, map, fields, noneText) => {
      w.title(title);
      const hr = w.put(heads.top, { minH: 30 });
      if (heads.sub) { w.put(heads.sub); heads.merge.forEach(c => ws.mergeCells(hr, c, hr + 1, c)); }
      const rows = sum.filter(x => hasAny(x.rec, sid, fields));
      if (!rows.length) w.put([[1, noneText, { span: 7, italic: true, align: 'center' }]]);
      rows.forEach(x => w.put([[1, x.s.name, { font: 'Arial Narrow', size: 12 }]].concat(map.map(([c, f, span]) => [c, typeof f === 'function' ? f(x.rec) : col(x.rec, sid, f), { span: span || 1, size: 10 }]))));
      w.skip();
    };
    listSection('F. Issues and Concerns', 'issues', {
      top: [[1, 'School', HEAD], [2, 'Expected Output', HEAD], [3, 'Reasons for Delay', Object.assign({ span: 3 }, HEAD)], [6, 'Action Taken or to be Taken', Object.assign({ span: 2 }, HEAD)]],
      sub: [[1, '', SUB], [2, '', SUB], [3, 'Operational Issue', SUB], [4, 'Policy Issue', SUB], [5, 'Issues Needing Management Decisions and Recommendations', SUB], [6, '', Object.assign({ span: 2 }, SUB)]], merge: [1, 2]
    }, [[2, 'output'], [3, 'operational'], [4, 'policy'], [5, 'mgmt'], [6, 'action', 2]], ['output', 'operational', 'policy', 'mgmt', 'action'], 'No issues and concerns reported by the schools this quarter.');
    listSection('G. Reasons for Under-achievement/Over-achievement', 'underOver', {
      top: [[1, 'School', HEAD], [2, 'Reason for Under/Over Achievement (Physical)', Object.assign({ span: 2 }, HEAD)], [4, 'Reason for Low Financial Obligation', Object.assign({ span: 2 }, HEAD)], [6, 'Issues Needing Management Decisions and Recommendations', Object.assign({ span: 2 }, HEAD)]],
      sub: [[1, '', SUB], [2, '', Object.assign({ span: 2 }, SUB)], [4, 'Operational Issue', SUB], [5, 'Policy Issue', SUB], [6, '', Object.assign({ span: 2 }, SUB)]], merge: [1]
    }, [[2, 'physical', 2], [4, 'operational'], [5, 'policy'], [6, rec => numbered((rec.sections.underOver || []).map(r => [real(r.mgmt), real(r.reason)].filter(Boolean).join(' – '))), 2]], ['physical', 'operational', 'policy', 'mgmt', 'reason'], 'No under- or over-achievement reported by the schools this quarter.');
    listSection('H. Insights/Lessons Gained', 'insights', { top: [[1, 'School', HEAD], [2, 'Insights/Lessons Gained', Object.assign({ span: 6 }, HEAD)]] }, [[2, 'text', 6]], ['text'], 'No insights reported by the schools this quarter.');
    listSection('I. Catch-up Plan', 'catchup', { top: [[1, 'School', HEAD], [2, 'Output Indicators (with backlog)', HEAD], [3, 'Physical Target', HEAD], [4, 'Reason for Delay', HEAD], [5, 'Action Plan', Object.assign({ span: 2 }, HEAD)], [7, 'Office/Person in Charge', HEAD]] }, [[2, 'indicator'], [3, 'target'], [4, 'reason'], [5, 'action', 2], [7, 'incharge']], ['indicator', 'target', 'reason', 'action'], 'No backlog reported; no catch-up plan needed this quarter.');

    /* J */
    w.title('J. Report on the Status of the SIP Year 3 Performance Target (Every 2nd Quarter)');
    w.put([[1, 'School', HEAD], [2, 'Strategic Objectives', Object.assign({ span: 2 }, HEAD)], [4, 'Indicators', HEAD], [5, 'Target', HEAD], [6, 'Accomplishments', HEAD], [7, 'Status', HEAD], [8, 'Facilitating/ Hindering Factors', HEAD], [9, 'MOVs', HEAD]], { minH: 30 });
    sum.forEach(x => w.put([[1, x.s.name, { font: 'Arial Narrow', size: 12 }], [2, col(x.rec, 'sip', 'objective'), { span: 2, size: 10 }], [4, col(x.rec, 'sip', 'indicator'), { size: 10 }], [5, col(x.rec, 'sip', 'target'), { size: 10 }], [6, col(x.rec, 'sip', 'accomplishment'), { size: 10 }], [7, col(x.rec, 'sip', 'status'), { size: 10 }], [8, col(x.rec, 'sip', 'factors'), { size: 10 }], [9, col(x.rec, 'sip', 'movs'), { size: 10 }]]));
    if (profile.q !== 2) w.put([[1, `Reported every 2nd quarter; left blank for the ${profile.ordinal} quarter unless schools encoded it.`, { span: 7, italic: true, size: 9 }]], { border: false });
    w.skip(2);

    /* signatories */
    const p = D.people || {};
    const sign = (label, name, pos) => {
      w.put([[1, label, { bold: true }]], { border: false }); w.skip(2);
      w.put([[1, (name || '_______________________________').toUpperCase(), { bold: !!name, align: 'center', span: 2 }]], { border: false });
      w.put([[1, pos || '', { align: 'center', span: 2 }]], { border: false });
      w.put([[1, 'Date: _________________________', { align: 'center', span: 2 }]], { border: false }); w.skip();
    };
    sign('Prepared by:', p.accPrep, p.accPrepPos || 'District M&E Coordinator');
    sign('Noted:', p.accNoted, p.accNotedPos || 'Public Schools District Supervisor');
    ws.pageSetup.printArea = `A1:I${w.row}`;
    return ws;
  }

  function divisionSummary(wb, list, profile) {
    const ws = wb.addWorksheet('Division Summary', { pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 }, views: [{ showGridLines: false }] });
    const w = sheetWriter(ws, [34, 13, 13, 13, 13, 17, 17, 12, 12]);
    w.banner('PROGRAM IMPLEMENTATION REVIEW AND PERFORMANCE ASSESSMENT / MONITORING, EVALUATION AND ADJUSTMENT (PIRPA/MEA)', 14);
    w.banner(`SCHOOLS DIVISION OF AKLAN · ${profile.ordinal.toUpperCase()} QUARTER ${profile.year} ACCOMPLISHMENT · SUMMARY BY DISTRICT`, 14);
    w.skip();
    w.put([[1, 'District', HEAD], [2, 'Schools submitted', HEAD], [3, 'Outputs target', HEAD], [4, 'Outputs accomplished', HEAD], [5, 'Activities target', HEAD], [6, 'Financial target (₱)', HEAD], [7, 'Financial accomplished (₱)', HEAD], [8, '% physical', HEAD], [9, '% financial', HEAD]], { minH: 34 });
    const first = w.row + 1;
    list.forEach(D => {
      const s = D.schools.map(sc => schoolSummary(D.recs.find(r => String(r.schoolId) === String(sc.id)), [])).reduce((a, x) => { x.by.concat(x.other).forEach(v => ['outTarget', 'outAcc', 'actTarget', 'finTarget', 'finAcc'].forEach(f => a[f] += v[f] || 0)); return a; }, { outTarget: 0, outAcc: 0, actTarget: 0, finTarget: 0, finAcc: 0 });
      const sub = D.recs.filter(r => r.status && r.status !== 'draft').length;
      const r = w.row + 1;
      w.put([[1, D.district, { bold: true }], [2, `${sub}/${D.schools.length}`, { align: 'center' }], [3, s.outTarget, { align: 'center', numFmt: INT }], [4, s.outAcc, { align: 'center', numFmt: INT }], [5, s.actTarget, { align: 'center', numFmt: INT }], [6, s.finTarget, { align: 'right', numFmt: MONEY }], [7, s.finAcc, { align: 'right', numFmt: MONEY }], [8, { formula: `IF(C${r}=0,"",D${r}/C${r})` }, { align: 'center', numFmt: '0.0%' }], [9, { formula: `IF(F${r}=0,"",G${r}/F${r})` }, { align: 'center', numFmt: '0.0%' }]]);
    });
    const last = w.row, t = last + 1;
    w.put([[1, 'Division total', { bold: true, fill: YELLOW }], [2, '', { fill: YELLOW }]].concat([3, 4, 5, 6, 7].map(c => [c, { formula: `SUM(${L(c)}${first}:${L(c)}${last})` }, { bold: true, fill: YELLOW, align: c >= 6 ? 'right' : 'center', numFmt: c >= 6 ? MONEY : INT }])).concat([[8, { formula: `IF(C${t}=0,"",D${t}/C${t})` }, { bold: true, fill: YELLOW, align: 'center', numFmt: '0.0%' }], [9, { formula: `IF(F${t}=0,"",G${t}/F${t})` }, { bold: true, fill: YELLOW, align: 'center', numFmt: '0.0%' }]]));
    w.put([[1, 'Each district has its own sheet with sections A–J, one row per school.', { span: 9, italic: true, size: 9 }]], { border: false });
  }

  async function buildAccomplishment(list, quarter) {
    const profile = P.PROFILES[quarter]; const log = [];
    const wb = new g.ExcelJS.Workbook(); wb.creator = 'PIRPA One-Encode';
    if (list.length > 1) divisionSummary(wb, list, profile);
    list.forEach(D => {
      const name = (list.length > 1 ? D.district : `${profile.ordinal} Q Accomplishment`).replace(/[\\/?*[\]:]/g, ' ').slice(0, 31);
      const dlog = []; districtSheet(wb, D, profile, dlog, name);
      dlog.forEach(m => log.push(list.length > 1 ? `${D.district}: ${m}` : m));
    });
    wb.calcProperties = { fullCalcOnLoad: true };
    return { blob: new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), log };
  }

  g.PIRPA = Object.assign(g.PIRPA, { buildAccomplishment, _acc: { kraOf, schoolSummary, KRAS: KRAS.map(k => k[0]) } });
})(typeof window !== 'undefined' ? window : globalThis);
