/* =====================================================================
   PIRPA ONE-ENCODE SYSTEM — DATA MODEL & QUARTER PROFILES
   ---------------------------------------------------------------------
   Three layers, so the system survives template changes every quarter:
   1. CORE DATA (KPIS): the numbers a school reports. Stable across quarters.
      Stored once per school per quarter; earlier quarters stay for comparison.
   2. QUARTER PROFILE: what THIS quarter asks for — which KPIs are active,
      which assessment period (BOSY/MOSY/EOSY), which narrative sections,
      which official template file. Division edits this, not the code.
   3. TEMPLATE MAPPER (xl.js): reads/writes the official Excel by LABELS
      (sheet names, "School" headers, section titles), not fixed cells,
      so rows/sheets that move between quarters still work.
   ===================================================================== */
(function (g) {
  const GR_ALL = ['K', 'G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7', 'G8', 'G9', 'G10', 'G11', 'G12'];
  const GR_NAME = { K: 'Kindergarten', G1: 'Grade 1', G2: 'Grade 2', G3: 'Grade 3', G4: 'Grade 4', G5: 'Grade 5', G6: 'Grade 6', G7: 'Grade 7', G8: 'Grade 8', G9: 'Grade 9', G10: 'Grade 10', G11: 'Grade 11', G12: 'Grade 12' };

  /* ---------- Roster (Numancia from the official district template). Division adds districts in the Roster sheet of the backend. ---------- */
  const ROSTER = [
    { id: '114913', name: 'ALBASAN ES', full: 'Albasan Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114914', name: 'ALIPUTOS ES', full: 'Aliputos Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114915', name: 'BADIO ES', full: 'Badio Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114916', name: 'BUBOG ES', full: 'Bubog Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114917', name: 'BULWANG IS', full: 'Bulwang Integrated School', district: 'NUMANCIA', levels: 'IS' },
    { id: '114919', name: 'CAMANCI SUR ES', full: 'Camanci Sur Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114918', name: 'CAMANCI NORTE ES', full: 'Camanci Norte Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114920', name: 'DONGON ES', full: 'Dongon Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114921', name: 'NAVITAS ES', full: 'Navitas Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114922', name: 'PUSIW ES', full: 'Pusiw Elementary School', district: 'NUMANCIA', levels: 'ES' },
    { id: '114923', name: 'LAGUINBANUA IS', full: 'Laguinbanua Integrated School', district: 'NUMANCIA', levels: 'IS' },
    { id: '302000', name: 'NIS', full: 'Numancia Integrated School', district: 'NUMANCIA', levels: 'IS' },
    { id: '302001', name: 'NNSF', full: 'Numancia National School of Fisheries', district: 'NUMANCIA', levels: 'SEC' }
  ];
  // NOTE: School IDs other than 114919 are placeholders for the demo; the real list lives in the backend Roster sheet.

  function gradesFor(levels) {
    if (levels === 'ES') return GR_ALL.slice(0, 7);
    if (levels === 'SEC') return GR_ALL.slice(7);
    return GR_ALL.slice();
  }

  /* ---------- Name matching: the templates spell schools differently (CAMANCI/CAMANSI, ES/ELEMENTARY SCHOOL) ---------- */
  function norm(s) {
    return String(s || '').toUpperCase()
      .replace(/CENTRAL ELEMENTARY SCHOOL/g, 'CES').replace(/ELEM(ENTARY|\.)? SCHOOL/g, 'ES').replace(/INTEGRATED FARM SCHOOL/g, 'IFS').replace(/INTEGRATED SCHOOL/g, 'IS')
      .replace(/NATIONAL COMPREHENSIVE HIGH SCHOOL/g, 'NCHS').replace(/NATIONAL HIGH SCHOOL/g, 'NHS').replace(/NATIONAL SCHOOL/g, 'NS').replace(/PRIMARY SCHOOL/g, 'PS')
      .replace(/CENTRAL SCHOOL/g, 'CS').replace(/MEMORIAL SCHOOL/g, 'MS').replace(/VOCATIONAL SCHOOL/g, 'VS')
      .replace(/CAMANSI/g, 'CAMANCI').replace(/[^A-Z0-9]/g, '');
  }
  function sameSchool(a, b) { const x = norm(a), y = norm(b); return !!x && !!y && (x === y || (x.length > 4 && y.length > 4 && (x.startsWith(y) || y.startsWith(x)))); }

  /* ---------- KPI layouts. "keys" = data columns left→right from startCol. "_" = formula column (never written). ---------- */
  function mfT(prefixes) { const k = []; prefixes.forEach(p => k.push(p + '.m', p + '.f', '_')); return k; }
  const CRLA_LV = ['le', 'he', 'dev', 'tra', 'rgl'];
  const CRLA_LV_NAME = ['Low Emerging', 'High Emerging', 'Developing', 'Transitioning', 'Reading at Grade Level'];
  const CRLA_GRP = ['g1fil', 'g2fil', 'g3fil', 'g3eng'];
  const CRLA_GRP_NAME = { g1fil: 'Grade 1 Filipino', g2fil: 'Grade 2 Filipino', g3fil: 'Grade 3 Filipino', g3eng: 'Grade 3 English' };
  const RMA_LV = ['hp', 'p', 'np', 'lp', 'notp'];
  const RMA_LV_NAME = ['Highly Proficient', 'Proficient', 'Nearly Proficient', 'Low Proficient', 'Not Proficient'];
  const PHIL_GR = ['G4', 'G5', 'G6', 'G7', 'G8', 'G9', 'G10', 'G11'];
  const RMA_GR = ['G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7', 'G8', 'G9', 'G10', 'G11'];
  const AW_ROWS = ['students', 'teachers', 'sh', 'psds', 'nt'];
  const AW_ROW_NAME = { students: 'Learners', teachers: 'Teachers', sh: 'School Head', psds: 'PSDS/PID', nt: 'Non-teaching' };
  const AW_LV = ['district', 'division', 'regional', 'national', 'intl'];
  const AW_LV_NAME = ['District', 'Division', 'Regional', 'National', "Int'l"];

  const KPIS = {
    lrdo: {
      title: 'Learners at Risk of Dropping Out', pillar: 'ACCESS', sheet: [/^\s*LRDO/i, /risk of drop/i], startCol: 'C',
      keys: mfT(GR_ALL), form: 'gradesMF', mov: 'School Report on Learners at Risk of Dropping Out'
    },
    crla: {
      title: 'CRLA Reading Level', pillar: 'QUALITY', sheet: [/CRLA/i], startCol: 'C', periodKey: true,
      keys: CRLA_GRP.flatMap(gp => CRLA_LV.map(l => gp + '.' + l)), form: 'crla', mov: 'CRLA Results'
    },
    philEng: {
      title: 'Phil-IRI GST – English', pillar: 'QUALITY', sheet: [/PHIL.?IRI\s*ENG/i], startCol: 'D',
      keys: PHIL_GR.flatMap(gr => ['enrol_bosy', 'enrol_mosy', 'tested_bosy', 'tested_mosy', 'gst_bosy', 'gst_mosy'].map(c => gr + '.' + c)), form: 'phil', mov: 'Phil-IRI Results'
    },
    philFil: {
      title: 'Phil-IRI GST – Filipino', pillar: 'QUALITY', sheet: [/PHIL.?IRI\s*FIL/i], startCol: 'D',
      keys: PHIL_GR.flatMap(gr => ['enrol_bosy', 'enrol_mosy', 'tested_bosy', 'tested_mosy', 'gst_bosy', 'gst_mosy'].map(c => gr + '.' + c)), form: 'phil', mov: 'Phil-IRI Results'
    },
    rma: {
      title: 'RMA Numeracy Proficiency', pillar: 'QUALITY', sheet: [/LPN|RMA/i], startCol: 'C',
      keys: RMA_GR.flatMap(gr => ['p1', 'p2'].flatMap(p => RMA_LV.map(l => gr + '.' + p + '.' + l))), form: 'rma', mov: 'RMA Results'
    },
    instSup: {
      title: 'Instructional Supervision by School Head', pillar: 'QUALITY', sheet: [/Instructional Supervision/i], startCol: 'C',
      keys: ['target', 'actual'], form: 'simple', labels: { target: 'Target', actual: 'Actual conducted' }, mov: 'Instructional Supervision Report and others'
    },
    lac: {
      title: 'Teachers who attended LAC Sessions', pillar: 'QUALITY', sheet: [/LAC/i], startCol: 'C',
      keys: ['m', 'f', '_'], form: 'simple', labels: { m: 'Male', f: 'Female' }, mov: 'LAC Session Report and others'
    },
    otherTr: {
      title: 'Teachers who attended Other Training', pillar: 'QUALITY', sheet: [/Other Training/i], startCol: 'C',
      keys: ['m', 'f', '_'], form: 'simple', labels: { m: 'Male', f: 'Female' }, mov: 'List of Teachers Trained/Report and others'
    },
    trained: {
      title: 'Teachers & Staff Trained (counted once)', pillar: 'QUALITY', sheet: [/Trained Teachers/i], startCol: 'C',
      keys: mfT(['teachers', 'sh', 'psds', 'nt']), form: 'rowsMF', rows: ['teachers', 'sh', 'psds', 'nt'],
      rowNames: { teachers: 'Teachers', sh: 'School Head', psds: 'PSDS/PID', nt: 'Non-teaching staff' }, mov: 'List of Teachers/Staff Trained'
    },
    awards: {
      title: 'School Awards', pillar: 'QUALITY', sheet: [/Awards/i], startCol: 'C',
      keys: AW_ROWS.flatMap(r => AW_LV.map(l => r + '.' + l).concat('_')), form: 'awards', mov: 'School Awards Report, Certificates'
    },
    stake: {
      title: "Stakeholders' Participation and Donation", pillar: 'QUALITY', sheet: [/Stakeholder/i], startCol: 'C',
      keys: ['count', 'amount', 'remarks'], form: 'simple', labels: { count: 'No. of stakeholders', amount: 'Amount of donations (₱)', remarks: 'Remarks' }, mov: 'DPDS / Deed of Donation'
    },
    mooe: {
      title: 'MOOE Utilization', pillar: 'EQUITY', sheet: [/MOOE/i], startCol: 'C',
      keys: ['liquidated', 'remarks'], form: 'simple', labels: { liquidated: 'MOOE liquidated this quarter? (1 = yes, 0 = no)', remarks: 'Remarks (e.g. "100% liquidated as of ...")' }, mov: 'MOOE Utilization Report'
    },
    bully: {
      title: 'Bullying and Child Abuse Cases Acted Upon', pillar: 'RESILIENCY AND WELL-BEING', sheet: [/Bully|Child abuse/i], startCol: 'C',
      keys: mfT(GR_ALL), form: 'gradesMF', mov: 'Report on Bullying and Child Abuse Cases'
    }
  };
  const TEXT_KEYS = { remarks: 1 };

  /* Narrative fields asked under every KPI ("Characterization ... Highlights") */
  const KPI_NOTES = [
    ['charac', 'Characterization (K to 12 Curriculum Support System)'],
    ['issues', 'Issues (Gaps)'], ['hindering', 'Hindering factors'], ['actions', 'Actions to be taken'],
    ['facilitating', 'Facilitating factors / Best practices / Innovations'], ['highlights', 'Highlights / Achievements']
  ];

  /* ---------- Narrative sections: superset of all fields seen in Q3 and Q4 templates ---------- */
  const SECTIONS = {
    summary: { title: 'Summary of Accomplishments', cols: [['kra', 'KRA / Program', 't'], ['outTarget', 'Outputs – target', 'n'], ['outAcc', 'Outputs – accomplished', 'n'], ['actTarget', 'Activities – target', 'n'], ['actAcc', 'Activities – accomplished', 'n'], ['finTarget', 'Financial – target (₱)', 'n'], ['finAcc', 'Financial – accomplished (₱)', 'n']] },
    wfp: { title: 'WFP/AIP and PPAs Implementation', cols: [['kra', 'KRA / Program', 't'], ['output', 'Committed output / indicator', 't'], ['activity', 'Activity conducted', 't'], ['physTarget', 'Physical target', 't'], ['finTarget', 'Financial target', 't'], ['physAcc', 'Physical accomplishment', 't'], ['finAcc', 'Financial accomplishment', 't'], ['status', 'Status', 't'], ['factors', 'Facilitating/Hindering factors', 't'], ['movs', 'MOVs', 't']] },
    top3: { title: 'Top Three Highlights of Targets and Accomplishments', max: 3, cols: [['target', 'Target (based on AIP/WFP)', 't'], ['actual', 'Actual accomplishment', 't']] },
    good: { title: 'Good Practices and Innovations', cols: [['practice', 'Good practice / innovation', 't'], ['results', 'Results and benefits', 't'], ['contribution', 'Contribution to objectives', 't']] },
    issues: { title: 'Issues and Concerns', cols: [['output', 'Expected output', 't'], ['operational', 'Operational issue', 't'], ['policy', 'Policy issue', 't'], ['mgmt', 'Needs management decision', 't'], ['action', 'Action taken / to be taken', 't']] },
    gaps: { title: 'Gaps / Pressing Concerns for Top Management', cols: [['gap', 'Gap / pressing concern', 't'], ['recommendation', 'Suggestion / recommendation', 't'], ['targetDate', 'Target date', 't']] },
    underOver: { title: 'Reasons for Under/Over-achievement', cols: [['physical', 'Reason for under/over achievement (physical)', 't'], ['operational', 'Low financial obligation – operational', 't'], ['policy', 'Low financial obligation – policy', 't'], ['mgmt', 'Needs management decision', 't'], ['reason', 'Reason', 't']] },
    insights: { title: 'Insights / Lessons Gained', cols: [['text', 'Insight / lesson', 't']] },
    catchup: { title: 'Catch-up Plan', cols: [['indicator', 'Output indicator (with backlog)', 't'], ['target', 'Physical target', 't'], ['reason', 'Reason for delay', 't'], ['action', 'Action plan', 't'], ['incharge', 'Office / person in charge', 't']] },
    sip: { title: 'Status of SIP Performance Targets', cols: [['objective', 'Strategic objective', 't'], ['indicator', 'Indicator', 't'], ['target', 'Target', 't'], ['accomplishment', 'Accomplishment', 't'], ['status', 'Status', 't'], ['factors', 'Facilitating/Hindering factors', 't'], ['movs', 'MOVs', 't']] }
  };

  /* ---------- QUARTER PROFILES. A new quarter = copy the last one and edit. No code change needed. ----------
     kpis: which KPIs are reported, in the order shown.  period: CRLA period this quarter.
     rmaPeriods / philPeriods: which period columns are active.
     sections: [sectionId, label printed in template, { col mapping for Excel: field -> column letter }]
     template: official Excel file the Division released for the quarter.                                  */
  const PROFILES = {
    '2026-Q3': {
      label: '3rd Quarter CY 2026', ordinal: '3rd', year: 2026, q: 3, period: 'BOSY', template: null,
      kpis: ['lrdo', 'crla', 'philEng', 'philFil', 'rma', 'instSup', 'lac', 'otherTr', 'trained', 'awards', 'stake', 'mooe'],
      rmaPeriods: ['p1'], philPeriods: ['bosy'], compareWith: null,
      narrativeSheet: [/Tools.*Temp|Before PIRPA/i],
      sections: [
        ['summary', /Summary of Accomplishment/i, { kra: 'A', outTarget: 'B', outAcc: 'C', actTarget: 'E', actAcc: 'F' }],
        ['wfp', /Actual Accomplishment/i, { kra: 'A', output: 'B', activity: 'C', physTarget: 'E', finTarget: 'F', physAcc: 'G', finAcc: 'H', status: 'I', factors: 'J', movs: 'K' }],
        ['top3', /Top Three Highlights/i, { target: 'A', actual: 'D' }],
        ['gaps', /Gaps\/Pressing Concerns/i, { gap: 'A', recommendation: 'D', targetDate: 'G' }],
        ['insights', /^E\.\s*Insights|Insights\/Lessons Gained$/i, { text: 'A' }]
      ],
      deadline: '2026-09-30'
    },
    '2026-Q4': {
      label: '4th Quarter CY 2026', ordinal: '4th', year: 2026, q: 4, period: 'MOSY', template: 'templates/Q4-2026.xlsx', templateScript: 'templates/Q4-2026.js',
      kpis: ['lrdo', 'crla', 'philEng', 'philFil', 'rma', 'instSup', 'lac', 'otherTr', 'trained', 'awards', 'stake', 'mooe', 'bully'],
      rmaPeriods: ['p1', 'p2'], philPeriods: ['bosy', 'mosy'], compareWith: '2026-Q3', rmaNotKpi: true,
      narrativeSheet: [/Accomplishment Updated|Q\d Accomplishment/i],
      sections: [
        ['summary', /B\.\s*Summary of Accomplishments/i, { kra: 'A', outTarget: 'B', outAcc: 'C', actTarget: 'D', actAcc: 'E', finTarget: 'F', finAcc: 'G' }],
        ['wfp', /C\.\s*WFP and PPAs/i, { kra: 'A', output: 'B', activity: 'C', physTarget: 'D', finTarget: 'E', physAcc: 'F', finAcc: 'G', movs: 'H' }],
        ['top3', /D\.\s*Top Three Highlights/i, { target: 'A', actual: 'D' }],
        ['good', /E\.\s*Good Practices/i, { practice: 'A', results: 'B', contribution: 'C' }],
        ['issues', /F\.\s*Issues and Concerns/i, { output: 'A', operational: 'B', policy: 'C', mgmt: 'D', action: 'E' }],
        ['underOver', /G\.\s*Reasons for Under/i, { physical: 'A', operational: 'B', policy: 'C', mgmt: 'D', reason: 'E' }],
        ['insights', /H\.\s*Insights/i, { text: 'A' }],
        ['catchup', /I\.\s*Catch Up Plan/i, { indicator: 'A', target: 'B', reason: 'C', action: 'D', incharge: 'E' }]
      ],
      catchupSheet: [/Catch\s*Up Plan/i],
      deadline: '2026-12-07', districtDeadline: '2026-12-11'
    }
  };
  const CURRENT = '2026-Q4';

  /* ---------- Empty record ---------- */
  function blankRecord(school, profileId) {
    const p = PROFILES[profileId];
    return {
      schoolId: school.id, school: school.name, schoolFull: school.full, district: school.district, levels: school.levels,
      quarter: profileId, kpi: {}, notes: {}, sections: {},
      conduct: { date: '', venue: school.full, participants: '', mode: 'Face-to-face', minutes: false, wfpAdjusted: false, pmis: false },
      people: { head: '', headPos: 'School Head', psds: '', psdsPos: 'Public Schools District Supervisor', preparer: '', preparerPos: '' },
      post: { intro: '', scope: '', method: '', findings: '', summary: '', recommendations: '' },
      monitor: { observations: '', recommendations: '', by: '', date: '', validated: false },
      status: 'draft', updated: null, source: 'encoded'
    };
  }

  /* ---------- Totals used by dashboards, slides and district roll-ups ---------- */
  const n = v => (v === '' || v == null || isNaN(+v)) ? 0 : +v;
  function kv(rec, k) { return (rec.kpi && rec.kpi[k]) || {}; }
  function totals(rec, profileId) {
    const p = PROFILES[profileId || rec.quarter] || PROFILES[CURRENT];
    const t = {};
    const sumMF = (o, grades) => { let m = 0, f = 0; grades.forEach(gr => { m += n(o[gr + '.m']); f += n(o[gr + '.f']); }); return { m, f, t: m + f }; };
    for (const id of ['lrdo', 'bully']) {
      const o = kv(rec, id);
      t[id] = { es: sumMF(o, GR_ALL.slice(0, 7)), jhs: sumMF(o, GR_ALL.slice(7, 11)), shs: sumMF(o, GR_ALL.slice(11)) };
      t[id].all = { m: t[id].es.m + t[id].jhs.m + t[id].shs.m, f: t[id].es.f + t[id].jhs.f + t[id].shs.f };
      t[id].all.t = t[id].all.m + t[id].all.f;
    }
    const c = kv(rec, 'crla'); t.crla = {}; CRLA_LV.forEach(l => { t.crla[l] = CRLA_GRP.reduce((s, gp) => s + n(c[gp + '.' + l]), 0); });
    t.crla.total = CRLA_LV.reduce((s, l) => s + t.crla[l], 0);
    ['philEng', 'philFil'].forEach(id => { const o = kv(rec, id); t[id] = {}; ['bosy', 'mosy'].forEach(pp => { t[id][pp] = { enrol: 0, tested: 0, gst: 0 }; PHIL_GR.forEach(gr => { t[id][pp].enrol += n(o[gr + '.enrol_' + pp]); t[id][pp].tested += n(o[gr + '.tested_' + pp]); t[id][pp].gst += n(o[gr + '.gst_' + pp]); }); }); });
    const r = kv(rec, 'rma'); t.rma = {}; ['p1', 'p2'].forEach(pp => { t.rma[pp] = {}; RMA_LV.forEach(l => { t.rma[pp][l] = RMA_GR.reduce((s, gr) => s + n(r[gr + '.' + pp + '.' + l]), 0); }); t.rma[pp].total = RMA_LV.reduce((s, l) => s + t.rma[pp][l], 0); });
    const is = kv(rec, 'instSup'); t.instSup = { target: n(is.target), actual: n(is.actual) };
    ['lac', 'otherTr'].forEach(id => { const o = kv(rec, id); t[id] = { m: n(o.m), f: n(o.f), t: n(o.m) + n(o.f) }; });
    const tr = kv(rec, 'trained'); t.trained = {}; ['teachers', 'sh', 'psds', 'nt'].forEach(x => { t.trained[x] = { m: n(tr[x + '.m']), f: n(tr[x + '.f']) }; t.trained[x].t = t.trained[x].m + t.trained[x].f; });
    const aw = kv(rec, 'awards'); t.awards = { total: 0 }; AW_ROWS.forEach(x => { t.awards[x] = AW_LV.reduce((s, l) => s + n(aw[x + '.' + l]), 0); t.awards.total += t.awards[x]; });
    const st = kv(rec, 'stake'); t.stake = { count: n(st.count), amount: n(st.amount) };
    const mo = kv(rec, 'mooe'); t.mooe = { liquidated: n(mo.liquidated) ? 1 : 0, remarks: mo.remarks || '' };
    return t;
  }

  /* ---------- Completeness: drives the school checklist and the M&E tool's Evident / Not evident ---------- */
  // parts a school may leave blank on purpose (no issues, nothing under/over-achieved, no catch-up needed)
  const OPTIONAL_SECTIONS = ['issues', 'underOver', 'insights', 'catchup', 'good'];
  const NONE_TEXT = 'None this quarter';
  function completeness(rec) {
    const p = PROFILES[rec.quarter] || PROFILES[CURRENT];
    const items = [];
    const has = o => o && Object.keys(o).some(k => o[k] !== '' && o[k] != null);
    p.kpis.forEach(id => items.push({ key: 'kpi:' + id, label: KPIS[id].title, done: has(rec.kpi[id]) }));
    p.sections.forEach(([sid]) => items.push({ key: 'sec:' + sid, label: SECTIONS[sid].title, done: (rec.sections[sid] || []).some(r => has(r)), optional: OPTIONAL_SECTIONS.includes(sid) }));
    items.push({ key: 'conduct', label: 'School PIRPA conduct details (date, venue, participants)', done: !!(rec.conduct.date && rec.conduct.participants), optional: true });
    items.push({ key: 'people', label: 'Signatories (School Head, PSDS)', done: !!(rec.people.head && rec.people.psds) });
    // the meter counts only what the official template needs; optional parts are often blank on purpose
    const req = items.filter(i => !i.optional), done = req.filter(i => i.done).length;
    return { items, done, total: req.length, pct: Math.round(100 * done / req.length), ready: done === req.length, optionalLeft: items.filter(i => i.optional && !i.done) };
  }

  g.PIRPA = Object.assign(g.PIRPA || {}, {
    ROSTER, KPIS, KPI_NOTES, SECTIONS, PROFILES, CURRENT, TEXT_KEYS,
    GR_ALL, GR_NAME, CRLA_LV, CRLA_LV_NAME, CRLA_GRP, CRLA_GRP_NAME, RMA_LV, RMA_LV_NAME, PHIL_GR, RMA_GR, AW_ROWS, AW_ROW_NAME, AW_LV, AW_LV_NAME,
    gradesFor, norm, sameSchool, blankRecord, totals, completeness, OPTIONAL_SECTIONS, NONE_TEXT, num: n
  });
})(typeof window !== 'undefined' ? window : globalThis);
