/* eFleet (redesign) · Apps Script server
   Google Sheet database, office sign-in by e-mail code, a Central Office trial sign-in for demos,
   monthly ESPMUR/EDAUR figures per unit, the DO 134 approval trail.
   Setup: run setup() once, allow the permissions, then Deploy → Web app (Execute as Me, Anyone). */

const APP = {
  name: 'eFleet',
  dbHint: '1l92VRzHTrIM0_3zJ7ay2Nu0JkJoOR7pPoOVLbzRD6nI',   // the "eFleet Demo Database" sheet; setup() uses it if it can open it, else makes a new one
  dbName: 'eFleet Demo Database',
  sessionDays: 7,
  codeMinutes: 10
};

const TABS = {
  Settings:  ['Key', 'Value'],
  Offices:   ['OfficeId', 'Office', 'Region', 'Category', 'Email', 'FocalPerson', 'Registered'],
  Users:     ['Email', 'Name', 'Position', 'OfficeId', 'Roles'],
  Equipment: ['DPCN', 'OfficeId', 'Type', 'Make', 'Model', 'Year', 'PlateNo', 'Status', 'DownSince'],
  Reports:   ['ReportId', 'OfficeId', 'Period', 'Status', 'Prepared', 'PreparedBy', 'Reviewed', 'ReviewedBy', 'Approved', 'ApprovedBy', 'Validated', 'ValidatedBy', 'Received', 'ReceivedBy', 'Units', 'DaysA', 'DaysB', 'DaysC', 'DaysD', 'Hours', 'Fuel', 'Note'],
  UnitMonth: ['ReportId', 'DPCN', 'Period', 'DaysA', 'DaysB', 'DaysC', 'DaysD', 'Hours', 'Reading', 'Fuel', 'Repairs', 'Remarks'],
  Codes:     ['Email', 'OfficeId', 'Code', 'Expires', 'Used'],
  Sessions:  ['Token', 'Email', 'OfficeId', 'Created', 'Expires', 'Trial'],
  AuditLog:  ['When', 'Who', 'Action', 'Detail']
};

/* ---------------- database ---------------- */
/* Speed: the spreadsheet, its sheets and each tab's cells are remembered for the length of one request (MEM),
   and each tab's cells also sit in the script cache for CACHE_SECS, so most requests never wait on the Sheets API.
   Every write clears the tab it touched. Edits made by hand in the sheet show up within CACHE_SECS. */
const MEM = { ss: null, sh: {}, rows: {} };
const CACHE_SECS = 120;
function db_() {
  if (MEM.ss) return MEM.ss;
  const P = PropertiesService.getScriptProperties();
  let id = P.getProperty('DB_ID');
  if (id) { try { return MEM.ss = SpreadsheetApp.openById(id); } catch (e) {} }
  try { const s = SpreadsheetApp.openById(APP.dbHint); P.setProperty('DB_ID', s.getId()); return MEM.ss = s; } catch (e) {}
  const s = SpreadsheetApp.create(APP.dbName); P.setProperty('DB_ID', s.getId()); return MEM.ss = s;
}
function sheet_(name) {
  if (MEM.sh[name]) return MEM.sh[name];
  const ss = db_(); let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(TABS[name]); sh.setFrozenRows(1); const pc = TABS[name].indexOf('Period'); if (pc >= 0) sh.getRange(1, pc + 1, sh.getMaxRows(), 1).setNumberFormat('@'); }
  return MEM.sh[name] = sh;
}
function values_(name) {   // a tab's cells, header row included; dates survive the cache round trip
  if (MEM.rows[name]) return MEM.rows[name];
  const ck = 'tab:' + name; let v = null, cache = null;
  try { cache = CacheService.getScriptCache(); const hit = cache.get(ck); if (hit) { const j = JSON.parse(hit); v = j.v; j.d.forEach(rc => { v[rc[0]][rc[1]] = new Date(v[rc[0]][rc[1]]); }); } } catch (e) { v = null; }
  if (!v) {
    v = sheet_(name).getDataRange().getValues();
    const d = []; v.forEach((row, r) => row.forEach((cell, c) => { if (cell instanceof Date) d.push([r, c]); }));
    try { const s = JSON.stringify({ v, d }); if (cache && s.length < 90000) cache.put(ck, s, CACHE_SECS); } catch (e) {}
  }
  return MEM.rows[name] = v;
}
function dirty_(name) { delete MEM.rows[name]; try { CacheService.getScriptCache().remove('tab:' + name); } catch (e) {} }
function rows_(name) {   // every data row as an object keyed by header
  const v = values_(name); if (v.length < 2) return [];
  const H = v[0]; return v.slice(1).filter(r => r.some(c => c !== '')).map((r, i) => { const o = { _row: i + 2 }; H.forEach((h, k) => o[h] = h === 'Period' && r[k] instanceof Date ? ym_(r[k]) : r[k]); return o; });
}
function append_(name, obj) { const sh = sheet_(name); sh.appendRow(TABS[name].map(h => obj[h] == null ? '' : obj[h])); dirty_(name); }
function update_(name, obj) {   // write one object back to its row
  const sh = sheet_(name); sh.getRange(obj._row, 1, 1, TABS[name].length).setValues([TABS[name].map(h => obj[h] == null ? '' : obj[h])]); dirty_(name);
}
function replaceWhere_(name, test, objs) {   // delete the rows that match, append the new ones
  const sh = sheet_(name), v = sh.getDataRange().getValues(), H = v[0];
  const keep = v.slice(1).filter(r => { const o = {}; H.forEach((h, k) => o[h] = r[k]); return !test(o); });
  const out = keep.concat(objs.map(o => TABS[name].map(h => o[h] == null ? '' : o[h])));
  sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), TABS[name].length).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, TABS[name].length).setValues(out);
  dirty_(name);
}
function setting_(key, dflt) { const r = rows_('Settings').find(x => String(x.Key) === key); return r ? r.Value : dflt; }
function log_(who, action, detail) { append_('AuditLog', { When: new Date(), Who: who, Action: action, Detail: detail || '' }); }

/* ---------------- setup: tabs, headers and demo data ---------------- */
function setup() {
  const ss = db_();
  Object.keys(TABS).forEach(sheet_);
  const first = ss.getSheets()[0]; if (first.getName() === 'Sheet1' && ss.getSheets().length > 1) ss.deleteSheet(first);
  if (rows_('Offices').length === 0) seed_();
  return 'eFleet database ready: ' + ss.getUrl();
}

function seed_() {
  const put = (name, rows) => sheet_(name).getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  put('Settings', [
    ['App Name', 'eFleet'], ['Trial Enabled', 'TRUE'], ['Trial Office', 'CO-MP'], ['Trial Email', 'trial.admin@dpwh.gov.ph'],
    ['Admin Emails', ''], ['Holidays', '2026-11-01,2026-11-30,2026-12-08,2026-12-25,2026-12-30,2027-01-01'], ['Down Days Threshold', '30']
  ]);
  put('Offices', [
    ['CO-MP', 'Central Office Motor Pool', 'CO', 'Central Office', 'boe.motorpool@dpwh.gov.ph', 'Engr. Paolo R. Mendoza', 'TRUE'],
    ['CO-UPMO', 'UPMO Motor Pool', 'CO', 'Central Office', 'upmo.motorpool@dpwh.gov.ph', 'Engr. Dennis L. Cruz', 'TRUE'],
    ['NCR-RO', 'NCR Regional Office', 'NCR', 'Regional Office', 'ncr.ro@dpwh.gov.ph', 'Engr. Ana M. Lim', 'TRUE'],
    ['NCR-QC1', 'Quezon City 1st District Engineering Office', 'NCR', 'District Engineering Office', 'ncr.qc1@dpwh.gov.ph', 'Engr. Maria Lourdes R. Santos', 'TRUE'],
    ['NCR-QC2', 'Quezon City 2nd District Engineering Office', 'NCR', 'District Engineering Office', 'ncr.qc2@dpwh.gov.ph', 'Engr. Benjie O. Tan', 'TRUE'],
    ['NCR-MLA1', 'Manila 1st District Engineering Office', 'NCR', 'District Engineering Office', 'ncr.mla1@dpwh.gov.ph', '', 'FALSE'],
    ['NCR-LPM', 'Las Piñas-Muntinlupa District Engineering Office', 'NCR', 'District Engineering Office', 'ncr.lpm@dpwh.gov.ph', '', 'FALSE'],
    ['CAR-BEN1', 'Benguet 1st District Engineering Office', 'CAR', 'District Engineering Office', 'car.ben1@dpwh.gov.ph', 'Engr. Rowena P. Dulnuan', 'TRUE'],
    ['CAR-ABR', 'Abra District Engineering Office', 'CAR', 'District Engineering Office', 'car.abra@dpwh.gov.ph', '', 'FALSE'],
    ['III-PAM1', 'Pampanga 1st District Engineering Office', 'III', 'District Engineering Office', 'r3.pam1@dpwh.gov.ph', 'Engr. Noel G. Pineda', 'TRUE'],
    ['IV-A-CAV1', 'Cavite 1st District Engineering Office', 'IV-A', 'District Engineering Office', 'r4a.cav1@dpwh.gov.ph', '', 'FALSE'],
    ['VII-CEB1', 'Cebu 1st District Engineering Office', 'VII', 'District Engineering Office', 'r7.ceb1@dpwh.gov.ph', 'Engr. Jun B. Abellana', 'TRUE'],
    ['XI-DAV1', 'Davao City 1st District Engineering Office', 'XI', 'District Engineering Office', 'r11.dav1@dpwh.gov.ph', '', 'FALSE']
  ]);
  put('Users', [
    ['trial.admin@dpwh.gov.ph', 'Trial Administrator', 'Demo account · Bureau of Equipment', 'CO-MP', 'Admin,BOE,Preparer,Reviewer,Approver,Validator,Receiver'],
    ['co.mp.prep@dpwh.gov.ph', 'Engr. Paolo R. Mendoza', 'Engineer II', 'CO-MP', 'Preparer'],
    ['co.mp.rev@dpwh.gov.ph', 'Engr. Liza T. Bautista', 'Chief, Equipment Operations Section', 'CO-MP', 'Reviewer'],
    ['co.mp.appr@dpwh.gov.ph', 'Engr. Arturo S. Reyes', 'Director, Bureau of Equipment', 'CO-MP', 'Approver'],
    ['boe.emd@dpwh.gov.ph', 'Engr. Carmela D. Ong', 'Chief, Equipment Management Division', 'CO-MP', 'Validator,Receiver,BOE'],
    ['upmo.prep@dpwh.gov.ph', 'Engr. Dennis L. Cruz', 'Engineer II', 'CO-UPMO', 'Preparer'],
    ['upmo.rev@dpwh.gov.ph', 'Engr. Grace V. Salonga', 'Project Manager', 'CO-UPMO', 'Reviewer,Approver'],
    ['ncr.qc1.prep@dpwh.gov.ph', 'Engr. Maria Lourdes R. Santos', 'Engineer II', 'NCR-QC1', 'Preparer'],
    ['ncr.qc1.dme@dpwh.gov.ph', 'Engr. Jose P. Dizon', 'District Maintenance Engineer', 'NCR-QC1', 'Reviewer'],
    ['ncr.qc1.de@dpwh.gov.ph', 'Engr. Ramon C. Villanueva', 'District Engineer', 'NCR-QC1', 'Approver'],
    ['ncr.qc2.prep@dpwh.gov.ph', 'Engr. Benjie O. Tan', 'Engineer II', 'NCR-QC2', 'Preparer'],
    ['ncr.ro.rd@dpwh.gov.ph', 'Engr. Ana M. Lim', 'Regional Director', 'NCR-RO', 'Approver,Reviewer']
  ]);
  const E = [
    ['CO-DT-2101', 'CO-MP', 'Dump Truck', 'Isuzu', 'FVZ', 2021, 'SKB-1021', 'Serviceable', ''],
    ['CO-DT-2102', 'CO-MP', 'Dump Truck', 'Isuzu', 'FVZ', 2021, 'SKB-1022', 'Serviceable', ''],
    ['CO-DT-2103', 'CO-MP', 'Dump Truck', 'Isuzu', 'FVZ', 2021, 'SKB-1023', 'Serviceable', ''],
    ['CO-DT-1804', 'CO-MP', 'Dump Truck', 'Hino', 'FM', 2018, 'SJA-7718', 'Under repair', '2026-09-03'],
    ['CO-DT-1805', 'CO-MP', 'Dump Truck', 'Hino', 'FM', 2018, 'SJA-7719', 'Serviceable', ''],
    ['CO-DT-1606', 'CO-MP', 'Dump Truck', 'Isuzu', 'CYZ', 2016, 'SHD-4406', 'Serviceable', ''],
    ['CO-BH-2001', 'CO-MP', 'Backhoe', 'Komatsu', 'PC200-8', 2020, '', 'Serviceable', ''],
    ['CO-BH-2002', 'CO-MP', 'Backhoe', 'Komatsu', 'PC200-8', 2020, '', 'Serviceable', ''],
    ['CO-BH-1503', 'CO-MP', 'Backhoe', 'Caterpillar', '320D', 2015, '', 'Under repair', '2026-11-10'],
    ['CO-WL-1901', 'CO-MP', 'Wheel Loader', 'Komatsu', 'WA320', 2019, '', 'Serviceable', ''],
    ['CO-WL-1402', 'CO-MP', 'Wheel Loader', 'Caterpillar', '938H', 2014, '', 'Serviceable', ''],
    ['CO-MG-1701', 'CO-MP', 'Motor Grader', 'Komatsu', 'GD655', 2017, '', 'Serviceable', ''],
    ['CO-MG-1202', 'CO-MP', 'Motor Grader', 'Caterpillar', '140K', 2012, '', 'Under repair', '2026-08-21'],
    ['CO-VR-2201', 'CO-MP', 'Vibratory Roller', 'Sakai', 'SV512', 2022, '', 'Serviceable', ''],
    ['CO-VR-2202', 'CO-MP', 'Vibratory Roller', 'Sakai', 'SV512', 2022, '', 'Serviceable', ''],
    ['CO-VR-1303', 'CO-MP', 'Vibratory Roller', 'Dynapac', 'CA250', 2013, '', 'Serviceable', ''],
    ['CO-BD-1601', 'CO-MP', 'Bulldozer', 'Komatsu', 'D65PX', 2016, '', 'Serviceable', ''],
    ['CO-BD-1102', 'CO-MP', 'Bulldozer', 'Caterpillar', 'D6R', 2011, '', 'Unserviceable', '2026-02-14'],
    ['CO-WT-1901', 'CO-MP', 'Water Truck', 'Isuzu', 'FTR', 2019, 'SJB-3301', 'Serviceable', ''],
    ['CO-CR-1501', 'CO-MP', 'Crawler Crane', 'Kobelco', '7055', 2015, '', 'Serviceable', ''],
    ['CO-LB-2301', 'CO-MP', 'Lowbed Trailer', 'Fuso', 'FV', 2023, 'SLC-0012', 'Serviceable', ''],
    ['CO-AC-1801', 'CO-MP', 'Asphalt Cutter', 'Dynapac', 'BS60', 2018, '', 'Serviceable', ''],
    ['CO-GS-2001', 'CO-MP', 'Generator Set', 'Denyo', 'DCA-60', 2020, '', 'Serviceable', ''],
    ['CO-SV-2101', 'CO-MP', 'Service Truck', 'Mitsubishi', 'Canter', 2021, 'SKA-5550', 'Serviceable', ''],
    ['UP-DT-2001', 'CO-UPMO', 'Dump Truck', 'Isuzu', 'FVZ', 2020, 'SJD-2001', 'Serviceable', ''],
    ['UP-DT-2002', 'CO-UPMO', 'Dump Truck', 'Isuzu', 'FVZ', 2020, 'SJD-2002', 'Serviceable', ''],
    ['UP-DT-2003', 'CO-UPMO', 'Dump Truck', 'Isuzu', 'FVZ', 2020, 'SJD-2003', 'Serviceable', ''],
    ['UP-BH-1901', 'CO-UPMO', 'Backhoe', 'Komatsu', 'PC200-8', 2019, '', 'Serviceable', ''],
    ['UP-BH-1902', 'CO-UPMO', 'Backhoe', 'Komatsu', 'PC200-8', 2019, '', 'Serviceable', ''],
    ['UP-WL-1801', 'CO-UPMO', 'Wheel Loader', 'Caterpillar', '950GC', 2018, '', 'Serviceable', ''],
    ['UP-VR-2101', 'CO-UPMO', 'Vibratory Roller', 'Sakai', 'SV512', 2021, '', 'Serviceable', ''],
    ['UP-MG-1601', 'CO-UPMO', 'Motor Grader', 'Komatsu', 'GD511', 2016, '', 'Under repair', '2026-10-02'],
    ['NCR-DT-1901', 'NCR-QC1', 'Dump Truck', 'Isuzu', 'FVR', 2019, 'SJC-1901', 'Serviceable', ''],
    ['NCR-DT-1902', 'NCR-QC1', 'Dump Truck', 'Isuzu', 'FVR', 2019, 'SJC-1902', 'Serviceable', ''],
    ['NCR-DT-1903', 'NCR-QC1', 'Dump Truck', 'Isuzu', 'FVR', 2019, 'SJC-1903', 'Serviceable', ''],
    ['NCR-DT-1904', 'NCR-QC1', 'Dump Truck', 'Isuzu', 'FVR', 2019, 'SJC-1904', 'Under repair', '2026-09-13'],
    ['NCR-BH-1801', 'NCR-QC1', 'Backhoe', 'Komatsu', 'PC130', 2018, '', 'Serviceable', ''],
    ['NCR-BH-1802', 'NCR-QC1', 'Backhoe', 'Komatsu', 'PC130', 2018, '', 'Serviceable', ''],
    ['NCR-WL-1701', 'NCR-QC1', 'Wheel Loader', 'Komatsu', 'WA200', 2017, '', 'Serviceable', ''],
    ['NCR-MG-1501', 'NCR-QC1', 'Motor Grader', 'Komatsu', 'GD511', 2015, '', 'Serviceable', ''],
    ['NCR-VR-2001', 'NCR-QC1', 'Vibratory Roller', 'Sakai', 'SV512', 2020, '', 'Serviceable', ''],
    ['NCR-WT-1601', 'NCR-QC1', 'Water Truck', 'Isuzu', 'FTR', 2016, 'SHF-0611', 'Serviceable', '']
  ];
  put('Equipment', E);
  /* per-unit figures for the Central Office Motor Pool: October 2026 (22 working days) and November 2026 (20) */
  const OCT = [[5,16,1,0],[6,15,1,0],[8,13,1,0],[0,0,0,22],[7,14,1,0],[22,0,0,0],[4,17,1,0],[5,16,1,0],[6,12,4,0],[6,15,1,0],[10,10,2,0],[8,13,1,0],[0,0,0,22],[9,12,1,0],[10,11,1,0],[22,0,0,0],[7,14,1,0],[0,0,0,22],[6,15,1,0],[12,9,1,0],[10,11,1,0],[22,0,0,0],[14,7,1,0],[4,17,1,0]];
  const NOV = [[4,15,1,0],[5,14,1,0],[6,13,1,0],[0,0,0,20],[6,13,1,0],[20,0,0,0],[3,16,1,0],[4,15,1,0],[2,5,0,13],[5,14,1,0],[9,9,2,0],[7,12,1,0],[0,0,0,20],[8,11,1,0],[9,10,1,0],[13,6,1,0],[6,13,1,0],[0,0,0,20],[5,14,1,0],[11,8,1,0],[9,10,1,0],[20,0,0,0],[13,6,1,0],[3,16,1,0]];
  const LPH = { 'Dump Truck': 5, 'Backhoe': 6, 'Wheel Loader': 5.5, 'Motor Grader': 6, 'Vibratory Roller': 4, 'Bulldozer': 7, 'Water Truck': 4.5, 'Crawler Crane': 6, 'Lowbed Trailer': 6, 'Asphalt Cutter': 2, 'Generator Set': 3, 'Service Truck': 3 };
  const um = [], co = E.filter(r => r[1] === 'CO-MP');
  const unitRows = (rid, period, D, bump) => co.forEach((u, i) => { const d = D[i], h = d[1] * 8, lph = LPH[u[2]] || 4;
    um.push([rid, u[0], period, d[0], d[1], d[2], d[3], h, 15000 + i * 900 + (period === '2026-11' ? 420 : 0), Math.round(h * lph * (bump && i >= 6 && i <= 7 ? 1.18 : 1)), d[3] ? 'Awaiting parts' : (d[2] > 2 ? 'Scheduled maintenance' : ''), d[0] >= 20 ? 'No deployment this month' : '']); });
  unitRows('R-CO-MP-2026-10', '2026-10', OCT, false);
  unitRows('R-CO-MP-2026-11', '2026-11', NOV, true);
  put('UnitMonth', um);
  const R = (id, off, p, st, pr, prb, rv, rvb, ap, apb, va, vab, rc, rcb, u, a, b, c, d, hrs, fuel, note) => [id, off, p, st, pr, prb, rv, rvb, ap, apb, va, vab, rc, rcb, u, a, b, c, d, hrs, fuel, note || ''];
  put('Reports', [
    R('R-CO-MP-2026-05', 'CO-MP', '2026-05', 'Received', '2026-06-03', 'Engr. Paolo R. Mendoza', '2026-06-04', 'Engr. Liza T. Bautista', '2026-06-05', 'Engr. Arturo S. Reyes', '', '', '2026-06-09', 'Engr. Carmela D. Ong', 24, 210, 220, 24, 50, 1760, 8900),
    R('R-CO-MP-2026-06', 'CO-MP', '2026-06', 'Received', '2026-07-02', 'Engr. Paolo R. Mendoza', '2026-07-03', 'Engr. Liza T. Bautista', '2026-07-06', 'Engr. Arturo S. Reyes', '', '', '2026-07-08', 'Engr. Carmela D. Ong', 24, 215, 232, 21, 60, 1856, 9400),
    R('R-CO-MP-2026-07', 'CO-MP', '2026-07', 'Received', '2026-08-04', 'Engr. Paolo R. Mendoza', '2026-08-05', 'Engr. Liza T. Bautista', '2026-08-06', 'Engr. Arturo S. Reyes', '', '', '2026-08-11', 'Engr. Carmela D. Ong', 24, 230, 236, 20, 66, 1888, 9550),
    R('R-CO-MP-2026-08', 'CO-MP', '2026-08', 'Received', '2026-09-02', 'Engr. Paolo R. Mendoza', '2026-09-03', 'Engr. Liza T. Bautista', '2026-09-04', 'Engr. Arturo S. Reyes', '', '', '2026-09-09', 'Engr. Carmela D. Ong', 24, 198, 222, 18, 66, 1776, 8980),
    R('R-CO-MP-2026-09', 'CO-MP', '2026-09', 'Received', '2026-10-05', 'Engr. Paolo R. Mendoza', '2026-10-06', 'Engr. Liza T. Bautista', '2026-10-07', 'Engr. Arturo S. Reyes', '', '', '2026-10-12', 'Engr. Carmela D. Ong', 24, 205, 232, 25, 66, 1856, 9380),
    R('R-CO-MP-2026-10', 'CO-MP', '2026-10', 'Received', '2026-11-04', 'Engr. Paolo R. Mendoza', '2026-11-05', 'Engr. Liza T. Bautista', '2026-11-06', 'Engr. Arturo S. Reyes', '', '', '2026-11-11', 'Engr. Carmela D. Ong', 24, 203, 237, 22, 66, 1896, 9610),
    R('R-CO-MP-2026-11', 'CO-MP', '2026-11', 'Reviewed', '2026-12-04', 'Engr. Paolo R. Mendoza', '2026-12-09', 'Engr. Liza T. Bautista', '', '', '', '', '', '', 24, 168, 220, 19, 73, 1760, 9120),
    R('R-CO-UPMO-2026-10', 'CO-UPMO', '2026-10', 'Received', '2026-11-05', 'Engr. Dennis L. Cruz', '2026-11-06', 'Engr. Grace V. Salonga', '2026-11-06', 'Engr. Grace V. Salonga', '', '', '2026-11-12', 'Engr. Carmela D. Ong', 8, 66, 83, 5, 22, 664, 3300),
    R('R-CO-UPMO-2026-11', 'CO-UPMO', '2026-11', 'Prepared', '2026-12-07', 'Engr. Dennis L. Cruz', '', '', '', '', '', '', '', '', 8, 60, 75, 5, 20, 600, 3010),
    R('R-NCR-QC1-2026-10', 'NCR-QC1', '2026-10', 'Received', '2026-11-04', 'Engr. Maria Lourdes R. Santos', '2026-11-05', 'Engr. Jose P. Dizon', '2026-11-06', 'Engr. Ramon C. Villanueva', '2026-11-10', 'Engr. Carmela D. Ong', '2026-11-12', 'Engr. Carmela D. Ong', 10, 60, 118, 18, 24, 944, 4720),
    R('R-NCR-QC1-2026-11', 'NCR-QC1', '2026-11', 'Reviewed', '2026-12-04', 'Engr. Maria Lourdes R. Santos', '2026-12-09', 'Engr. Jose P. Dizon', '', '', '', '', '', '', 10, 54, 108, 16, 22, 864, 4330),
    R('R-NCR-QC2-2026-11', 'NCR-QC2', '2026-11', 'Received', '2026-12-03', 'Engr. Benjie O. Tan', '2026-12-04', 'Engr. Benjie O. Tan', '2026-12-07', 'Engr. Ana M. Lim', '2026-12-09', 'Engr. Carmela D. Ong', '2026-12-10', 'Engr. Carmela D. Ong', 9, 50, 102, 10, 18, 816, 4100),
    R('R-CAR-BEN1-2026-11', 'CAR-BEN1', '2026-11', 'Approved', '2026-12-05', 'Engr. Rowena P. Dulnuan', '2026-12-08', 'Engr. Rowena P. Dulnuan', '2026-12-10', 'Engr. Rowena P. Dulnuan', '', '', '', '', 12, 70, 130, 14, 26, 1040, 5300)
  ]);
  Object.keys(TABS).forEach(dirty_);
}

/* ---------------- web app ---------------- */
function doGet() {
  const t = HtmlService.createTemplateFromFile('App');
  t.boot = JSON.stringify(boot_());
  return t.evaluate().setTitle('eFleet · DPWH Bureau of Equipment').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function boot_() {
  const off = rows_('Offices').map(o => ({ id: o.OfficeId, name: o.Office, region: String(o.Region), cat: o.Category, registered: String(o.Registered).toUpperCase() === 'TRUE' }));
  const regions = ['NCR', 'CAR', 'I', 'II', 'III', 'IV-A', 'MIMAROPA', 'V', 'VI', 'VII', 'NIR', 'VIII', 'IX', 'X', 'XI', 'XII', 'XIII', 'CO'];
  return { name: String(setting_('App Name', 'eFleet')), period: period_(), regions, offices: off,
    trial: String(setting_('Trial Enabled', 'TRUE')).toUpperCase() === 'TRUE' ? { office: (off.find(o => o.id === setting_('Trial Office', 'CO-MP')) || {}).name || 'Central Office' } : null };
}
function include(f) { return HtmlService.createHtmlOutputFromFile(f).getContent(); }

/* ---------------- JSON API ----------------
   The GitHub Pages build calls the web app with anonymous POST requests, so a visitor's other Google
   sign-ins never get in the way. Only the functions below can be called. */
const API_FNS = ['apiBoot', 'apiPeople', 'apiSendCode', 'apiSendBoeCode', 'apiVerify', 'apiVerifyBoe', 'apiTrial', 'apiSignOut',
  'apiHome', 'apiDashboard', 'apiReport', 'apiSaveReport', 'apiStep', 'apiInbox', 'apiBoard', 'apiFleet', 'apiUnit', 'apiTeam'];
function apiBoot() { return boot_(); }
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = String(body.fn || ''), args = Array.isArray(body.args) ? body.args : [];
    if (API_FNS.indexOf(fn) < 0) throw new Error('Unknown request: ' + fn);
    out = { ok: true, data: globalThis[fn].apply(null, args) };
  } catch (err) { out = { ok: false, error: (err && err.message) || String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- sign-in ---------------- */
function apiPeople(officeId) {   // who can sign in for an office: names and positions only
  return rows_('Users').filter(u => u.OfficeId === officeId).map((u, i) => ({ i, name: u.Name, pos: u.Position, email: mask_(u.Email) }));
}
function apiSendCode(officeId, idx) {
  const u = rows_('Users').filter(x => x.OfficeId === officeId)[idx]; if (!u) throw new Error('That person is not on the office account.');
  return sendCode_(u.Email, officeId);
}
function apiSendBoeCode(email) {
  email = String(email || '').trim().toLowerCase();
  const u = rows_('Users').find(x => String(x.Email).toLowerCase() === email && /BOE|Admin/.test(x.Roles));
  if (!u) throw new Error('That e-mail is not on the BOE list. Ask the Equipment Management Division to add you.');
  return sendCode_(u.Email, u.OfficeId);
}
function sendCode_(email, officeId) {
  const code = String(Math.floor(100000 + Math.random() * 900000)), exp = new Date(Date.now() + APP.codeMinutes * 60e3);
  append_('Codes', { Email: email, OfficeId: officeId, Code: code, Expires: exp, Used: '' });
  try { MailApp.sendEmail({ to: email, subject: 'eFleet sign-in code ' + code, body: 'Your eFleet sign-in code is ' + code + '. It works for ' + APP.codeMinutes + ' minutes.\n\nIf you did not ask for it, ignore this e-mail.' }); }
  catch (e) { log_(email, 'mail failed', String(e)); }
  log_(email, 'code sent', officeId);
  return { to: mask_(email), minutes: APP.codeMinutes };
}
function apiVerify(officeId, idx, code) {
  const u = rows_('Users').filter(x => x.OfficeId === officeId)[idx]; if (!u) throw new Error('Sign-in expired. Start again.');
  return verify_(u.Email, officeId, code);
}
function apiVerifyBoe(email, code) {
  const u = rows_('Users').find(x => String(x.Email).toLowerCase() === String(email).trim().toLowerCase()); if (!u) throw new Error('Sign-in expired. Start again.');
  return verify_(u.Email, u.OfficeId, code);
}
function verify_(email, officeId, code) {
  const now = Date.now(), c = rows_('Codes').filter(x => x.Email === email && String(x.Code) === String(code).trim() && !x.Used).pop();
  if (!c) throw new Error('That code is not right. Check the e-mail and try again.');
  if (new Date(c.Expires).getTime() < now) throw new Error('That code has expired. Send a new one.');
  c.Used = new Date(); update_('Codes', c);
  return session_(email, officeId, false);
}
function apiTrial() {
  if (String(setting_('Trial Enabled', 'TRUE')).toUpperCase() !== 'TRUE') throw new Error('The trial sign-in is switched off.');
  const email = String(setting_('Trial Email', 'trial.admin@dpwh.gov.ph')), officeId = String(setting_('Trial Office', 'CO-MP'));
  if (!rows_('Users').find(u => u.Email === email)) throw new Error('No trial account on the Users tab.');
  return session_(email, officeId, true);
}
function session_(email, officeId, trial) {
  const tok = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  append_('Sessions', { Token: tok, Email: email, OfficeId: officeId, Created: new Date(), Expires: new Date(Date.now() + APP.sessionDays * 864e5), Trial: trial ? 'TRUE' : '' });
  log_(email, trial ? 'trial sign-in' : 'sign-in', officeId);
  return { token: tok, ctx: ctx_(auth_(tok)), home: apiHome(tok) };   // the Home screen rides along, so sign-in is one round trip
}
function apiSignOut(token) { const s = rows_('Sessions').find(x => x.Token === token); if (s) { s.Expires = new Date(0); update_('Sessions', s); } return true; }
function auth_(token) {
  const s = rows_('Sessions').find(x => x.Token === token && new Date(x.Expires).getTime() > Date.now()); if (!s) throw new Error('SESSION');
  const u = rows_('Users').find(x => x.Email === s.Email) || { Email: s.Email, Name: s.Email, Position: '', OfficeId: s.OfficeId, Roles: '' };
  const o = rows_('Offices').find(x => x.OfficeId === s.OfficeId) || {};
  const roles = String(u.Roles || '').split(',').map(r => r.trim()).filter(Boolean);
  return { s, u, o, roles, trial: String(s.Trial).toUpperCase() === 'TRUE', national: /Admin|BOE/.test(u.Roles) };
}
function ctx_(A) { return { office: A.o.Office, officeId: A.o.OfficeId, region: String(A.o.Region), cat: A.o.Category, me: { name: A.u.Name, pos: A.u.Position, email: mask_(A.u.Email) }, roles: A.roles, national: A.national, trial: A.trial, period: period_() }; }
function mask_(e) { e = String(e || ''); const i = e.indexOf('@'); return i < 3 ? e : e.slice(0, 2) + '…' + e.slice(i - 1); }

/* ---------------- periods, working days, due dates ---------------- */
function period_() { const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1); return ym_(d); }
function ym_(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); }
function addM_(p, k) { const d = new Date(+p.slice(0, 4), +p.slice(5, 7) - 1 + k, 1); return ym_(d); }
function holidays_() { return String(setting_('Holidays', '')).split(',').map(s => s.trim()).filter(Boolean); }
function workingDays_(p) {   // weekdays in the month that are not holidays
  const H = holidays_(), y = +p.slice(0, 4), m = +p.slice(5, 7) - 1; let n = 0;
  for (let d = new Date(y, m, 1); d.getMonth() === m; d.setDate(d.getDate() + 1)) { const wd = d.getDay(); if (wd && wd < 6 && H.indexOf(iso_(d)) < 0) n++; }
  return n;
}
function nthWorkingDay_(p, n) {   // the n-th working day of the month after the period
  const H = holidays_(), q = addM_(p, 1), y = +q.slice(0, 4), m = +q.slice(5, 7) - 1; let k = 0;
  for (let d = new Date(y, m, 1); d.getMonth() === m; d.setDate(d.getDate() + 1)) { const wd = d.getDay(); if (wd && wd < 6 && H.indexOf(iso_(d)) < 0 && ++k === n) return iso_(d); }
  return '';
}
function iso_(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
function due_(p, cat) {
  const list = cat === 'District Engineering Office'
    ? [['To the Regional Office', 5], ['Validated by Chief, EMD', 8], ['Received by BOE', 10]]
    : [['Approved by head of office', 5], ['Received by BOE', 10]];
  const today = iso_(new Date());
  return list.map(([what, n]) => { const date = nthWorkingDay_(p, n); const left = Math.round((new Date(date) - new Date(today)) / 864e5); return { what, day: n, date, left }; });
}

/* ---------------- figures ---------------- */
function fig_(r) { const A = +r.DaysA || 0, B = +r.DaysB || 0, C = +r.DaysC || 0, D = +r.DaysD || 0, t = A + B + C + D || 1;
  return { A, B, C, D, total: A + B + C + D, util: B / t * 100, avail: (A + B + C) / t * 100, units: +r.Units || 0, hours: +r.Hours || 0, fuel: +r.Fuel || 0 }; }
function repView_(r) { return { id: r.ReportId, period: r.Period, officeId: r.OfficeId, status: r.Status, prepared: r.Prepared ? iso_(new Date(r.Prepared)) : '', preparedBy: r.PreparedBy, reviewed: r.Reviewed ? iso_(new Date(r.Reviewed)) : '', reviewedBy: r.ReviewedBy,
  approved: r.Approved ? iso_(new Date(r.Approved)) : '', approvedBy: r.ApprovedBy, validated: r.Validated ? iso_(new Date(r.Validated)) : '', validatedBy: r.ValidatedBy, received: r.Received ? iso_(new Date(r.Received)) : '', receivedBy: r.ReceivedBy, note: r.Note, f: fig_(r) }; }
function downDays_(e) { if (!e.DownSince) return 0; return Math.max(0, Math.round((Date.now() - new Date(e.DownSince).getTime()) / 864e5)); }

function apiHome(token) {
  const A = auth_(token), id = A.o.OfficeId, P = period_();
  const reps = rows_('Reports').filter(r => r.OfficeId === id).sort((a, b) => a.Period < b.Period ? 1 : -1).map(repView_);
  const eq = rows_('Equipment').filter(e => e.OfficeId === id);
  const cur = reps.find(r => r.period === P) || null, last = reps.find(r => r.status === 'Received' || r.status === 'Approved' || r.status === 'Validated') || reps[0] || null;
  const prev = last ? reps.find(r => r.period === addM_(last.period, -1)) : null;
  return { ctx: ctx_(A), period: P, periodName: pname_(P), current: cur, last, prev, due: due_(P, A.o.Category), onRegister: eq.length,
    officials: rows_('Users').filter(u => u.OfficeId === id && u.Email !== A.u.Email).slice(0, 5).map(u => ({ name: u.Name, pos: u.Position })),
    actions: actions_(id, eq, reps), reports: reps.slice(0, 8), caps: caps_(A) };
}
function pname_(p) { const M = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']; return p ? M[+p.slice(5, 7) - 1] + ' ' + p.slice(0, 4) : ''; }
function caps_(A) { const R = A.roles, adm = R.indexOf('Admin') >= 0; return { prepare: adm || R.indexOf('Preparer') >= 0, review: adm || R.indexOf('Reviewer') >= 0, approve: adm || R.indexOf('Approver') >= 0, validate: adm || R.indexOf('Validator') >= 0, receive: adm || R.indexOf('Receiver') >= 0 || R.indexOf('BOE') >= 0, admin: adm }; }

function actions_(officeId, eq, reps) {   // what to do next, from the unit rows of the last report on file and the register
  const out = [], lastR = reps[0]; if (!lastR) return out;
  const um = rows_('UnitMonth').filter(u => u.ReportId === lastR.id), prevUm = reps[1] ? rows_('UnitMonth').filter(u => u.ReportId === reps[1].id) : [];
  const wd = workingDays_(lastR.period), idle = um.filter(u => +u.DaysA >= wd && +u.DaysB === 0);
  if (idle.length) out.push({ kind: 'idle', title: idle.length + (idle.length === 1 ? ' unit idle all of ' : ' units idle all of ') + pname_(lastR.period), body: idle.map(u => u.DPCN).join(', ') + ' logged no working days. Reassign them or start disposal.', n: idle.length, unit: 'units', bad: false, units: idle.map(u => u.DPCN) });
  const down = eq.filter(e => /repair|unserviceable/i.test(e.Status)).map(e => ({ e, d: downDays_(e) })).sort((a, b) => b.d - a.d);
  if (down.length) out.push({ kind: 'down', title: down[0].e.Type + ' ' + down[0].e.DPCN + ' has waited ' + down[0].d + ' days for repair', body: (down.length > 1 ? down.length + ' units are down; this is the longest. ' : '') + 'Check whether the parts request reached BOE.', n: down[0].d, unit: 'days down', bad: true, units: down.map(x => x.e.DPCN) });
  const fuel = um.map(u => { const p = prevUm.find(x => x.DPCN === u.DPCN); if (!p || !+u.Hours || !+p.Hours) return null; const a = +u.Fuel / +u.Hours, b = +p.Fuel / +p.Hours; return { dpcn: u.DPCN, pct: (a - b) / b * 100 }; }).filter(x => x && x.pct >= 12).sort((a, b) => b.pct - a.pct);
  if (fuel.length) out.push({ kind: 'fuel', title: 'Fuel per working hour up ' + Math.round(fuel[0].pct) + '% on ' + (fuel.length === 1 ? fuel[0].dpcn : fuel.length + ' units'), body: fuel.slice(0, 3).map(f => f.dpcn).join(', ') + ' used more fuel for fewer hours than the month before. Verify the odometer and fuel readings before filing.', n: '+' + Math.round(fuel[0].pct), unit: '% vs ' + pname_(addM_(lastR.period, -1)).slice(0, 3), bad: false, units: fuel.map(f => f.dpcn) });
  return out.slice(0, 3);
}

function apiDashboard(token, scope) {
  const A = auth_(token); scope = scope || {}; const kind = scope.kind === 'nation' && A.national ? 'nation' : scope.kind === 'region' ? 'region' : 'office';
  const offs = rows_('Offices'), inScope = o => kind === 'nation' ? true : kind === 'region' ? String(o.Region) === String(scope.region || A.o.Region) : o.OfficeId === A.o.OfficeId;
  const ids = offs.filter(inScope).map(o => o.OfficeId);
  const reps = rows_('Reports').filter(r => ids.indexOf(r.OfficeId) >= 0 && r.Status !== 'Draft' && r.Status !== 'Returned');
  if (!reps.length) return { none: true, kind };
  const byP = {}; reps.forEach(r => { const f = fig_(r); const b = byP[r.Period] = byP[r.Period] || { A: 0, B: 0, C: 0, D: 0, units: 0, n: 0, hours: 0, fuel: 0 }; b.A += f.A; b.B += f.B; b.C += f.C; b.D += f.D; b.units += f.units; b.n++; b.hours += f.hours; b.fuel += f.fuel; });
  const periods = Object.keys(byP).sort(), latest = periods[periods.length - 1], prevP = periods[periods.length - 2];
  const K = p => { const b = byP[p]; if (!b) return null; const t = b.A + b.B + b.C + b.D || 1; return { period: p, util: b.B / t * 100, avail: (b.A + b.B + b.C) / t * 100, downShare: b.D / t * 100, units: b.units, reports: b.n, hours: b.hours, fuel: b.fuel }; };
  const eq = rows_('Equipment').filter(e => ids.indexOf(e.OfficeId) >= 0), thr = +setting_('Down Days Threshold', 30);
  const down = eq.filter(e => /repair|unserviceable/i.test(e.Status) && downDays_(e) >= thr).length;
  const latestIds = reps.filter(r => r.Period === latest).map(r => r.ReportId), um = rows_('UnitMonth').filter(u => latestIds.indexOf(u.ReportId) >= 0), wd = workingDays_(latest);
  const idle = um.filter(u => +u.DaysA >= wd && +u.DaysB === 0).length;
  const byType = {}; um.forEach(u => { const e = eq.find(x => x.DPCN === u.DPCN); const t = e ? e.Type : 'Other'; const b = byType[t] = byType[t] || { type: t, units: 0, B: 0, T: 0 }; b.units++; b.B += +u.DaysB; b.T += (+u.DaysA) + (+u.DaysB) + (+u.DaysC) + (+u.DaysD); });
  const types = Object.values(byType).map(b => ({ type: b.type, units: b.units, util: b.T ? b.B / b.T * 100 : 0 })).sort((a, b) => b.util - a.util);
  const offViews = offs.filter(inScope).map(o => ({ id: o.OfficeId, name: o.Office, region: String(o.Region) }));
  return { kind, latest, latestName: pname_(latest), kpi: K(latest), prev: K(prevP), trend: periods.slice(-6).map(K), types, down, idle, expected: offViews.length, downDays: thr,
    actions: kind === 'office' ? actions_(A.o.OfficeId, eq, rows_('Reports').filter(r => r.OfficeId === A.o.OfficeId).sort((a, b) => a.Period < b.Period ? 1 : -1).map(repView_)) : [] };
}

/* ---------------- the monthly report ---------------- */
function apiReport(token, period, officeId) {
  const A = auth_(token), id = (officeId && A.national) ? officeId : A.o.OfficeId, P = period || period_();
  const r = rows_('Reports').find(x => x.OfficeId === id && x.Period === P), eq = rows_('Equipment').filter(e => e.OfficeId === id);
  const um = r ? rows_('UnitMonth').filter(u => u.ReportId === r.ReportId) : [];
  const prevR = rows_('Reports').filter(x => x.OfficeId === id && x.Period < P).sort((a, b) => a.Period < b.Period ? 1 : -1)[0];
  const prevUm = prevR ? rows_('UnitMonth').filter(u => u.ReportId === prevR.ReportId) : [];
  const rows = eq.map(e => { const u = um.find(x => x.DPCN === e.DPCN), p = prevUm.find(x => x.DPCN === e.DPCN);
    return { dpcn: e.DPCN, type: e.Type, make: e.Make + ' ' + e.Model, year: e.Year, status: e.Status, downDays: downDays_(e),
      A: u ? +u.DaysA : '', B: u ? +u.DaysB : '', C: u ? +u.DaysC : '', D: u ? +u.DaysD : (/repair|unserviceable/i.test(e.Status) ? workingDays_(P) : ''),
      hours: u ? +u.Hours : '', reading: u ? +u.Reading : (p ? +p.Reading : ''), fuel: u ? +u.Fuel : '', repairs: u ? u.Repairs : '', remarks: u ? u.Remarks : '', lastReading: p ? +p.Reading : '' }; });
  const off = rows_('Offices').find(o => o.OfficeId === id) || A.o;
  return { period: P, periodName: pname_(P), workingDays: workingDays_(P), report: r ? repView_(r) : null, rows, caps: caps_(A), due: due_(P, off.Category), isDistrict: off.Category === 'District Engineering Office',
    officeId: id, office: off.Office, editable: C_editable_(A, r) };
}
function C_editable_(A, r) { const C = caps_(A); if (!C.prepare) return false; if (!r) return true; return C.admin || ['Draft', 'Returned'].indexOf(r.Status) >= 0; }
function apiSaveReport(token, period, rows, officeId) {
  const A = auth_(token), id = (officeId && A.national) ? officeId : A.o.OfficeId, C = caps_(A); if (!C.prepare) throw new Error('Only a preparer can edit the report.');
  let r = rows_('Reports').find(x => x.OfficeId === id && x.Period === period);
  if (r && ['Prepared', 'Reviewed', 'Approved', 'Validated', 'Received'].indexOf(r.Status) >= 0 && !C.admin) throw new Error('This report is already ' + r.Status.toLowerCase() + '. Ask for it to be returned before editing.');
  const rid = r ? r.ReportId : 'R-' + id + '-' + period, wd = workingDays_(period);
  const um = rows.map(x => { const o = { ReportId: rid, DPCN: x.dpcn, Period: period, DaysA: n_(x.A), DaysB: n_(x.B), DaysC: n_(x.C), DaysD: n_(x.D), Hours: n_(x.hours), Reading: n_(x.reading), Fuel: n_(x.fuel), Repairs: x.repairs || '', Remarks: x.remarks || '' };
    if (o.DaysA + o.DaysB + o.DaysC + o.DaysD > wd) throw new Error(x.dpcn + ': the days add up to more than the ' + wd + ' working days of the month.'); return o; });
  replaceWhere_('UnitMonth', u => u.ReportId === rid, um);
  const tot = um.reduce((a, u) => { a.A += u.DaysA; a.B += u.DaysB; a.C += u.DaysC; a.D += u.DaysD; a.h += u.Hours; a.f += u.Fuel; return a; }, { A: 0, B: 0, C: 0, D: 0, h: 0, f: 0 });
  const base = r || { ReportId: rid, OfficeId: id, Period: period, Status: 'Draft' };
  Object.assign(base, { Units: um.length, DaysA: tot.A, DaysB: tot.B, DaysC: tot.C, DaysD: tot.D, Hours: tot.h, Fuel: tot.f });
  if (base.Status === 'Returned') base.Status = 'Draft';
  if (r) update_('Reports', base); else append_('Reports', base);
  log_(A.u.Email, 'saved report', rid);
  return apiReport(token, period, id);
}
function n_(v) { const n = Number(String(v == null ? '' : v).replace(/,/g, '')); return isNaN(n) ? 0 : n; }
const STEP = { prepare: ['Draft', 'Prepared', 'prepare', 'Prepared', 'PreparedBy'], review: ['Prepared', 'Reviewed', 'review', 'Reviewed', 'ReviewedBy'], approve: ['Reviewed', 'Approved', 'approve', 'Approved', 'ApprovedBy'], validate: ['Approved', 'Validated', 'validate', 'Validated', 'ValidatedBy'], receive: ['*', 'Received', 'receive', 'Received', 'ReceivedBy'] };
function apiStep(token, period, action, note, officeId) {
  const A = auth_(token), C = caps_(A), oid = (officeId && A.national) ? officeId : A.o.OfficeId;
  const r = rows_('Reports').find(x => x.OfficeId === oid && x.Period === period);
  if (!r) throw new Error('There is no report for ' + pname_(period) + ' yet.');
  if (action === 'return') { if (!(C.review || C.approve || C.validate || C.receive)) throw new Error('You cannot return a report.'); r.Status = 'Returned'; r.Note = note || ''; update_('Reports', r); log_(A.u.Email, 'returned', r.ReportId + ' ' + (note || '')); return repView_(r); }
  const S = STEP[action]; if (!S) throw new Error('Unknown step.');
  if (!C[S[2]]) throw new Error('Your role cannot ' + action + ' a report.');
  const isDistrict = (rows_('Offices').find(o => o.OfficeId === r.OfficeId) || {}).Category === 'District Engineering Office';
  const from = action === 'receive' ? (isDistrict ? 'Validated' : 'Approved') : S[0];
  if (r.Status !== from && !C.admin) throw new Error('The report is ' + String(r.Status).toLowerCase() + '; it has to be ' + from.toLowerCase() + ' first.');
  if (action === 'prepare' && !+r.Units) throw new Error('Fill in the unit figures before preparing the report.');
  r.Status = S[1]; r[S[3]] = new Date(); r[S[4]] = A.u.Name; if (note) r.Note = note;
  update_('Reports', r); log_(A.u.Email, action, r.ReportId);
  return repView_(r);
}
function apiInbox(token) {   // reports waiting on one of my roles
  const A = auth_(token), C = caps_(A), offs = rows_('Offices');
  const mine = r => r.OfficeId === A.o.OfficeId;
  const waiting = rows_('Reports').map(repView_).filter(r => {
    const o = offs.find(x => x.OfficeId === r.officeId) || {}, dist = o.Category === 'District Engineering Office';
    if (r.status === 'Draft' || r.status === 'Returned') return mine(r) && C.prepare;
    if (r.status === 'Prepared') return mine(r) && C.review;
    if (r.status === 'Reviewed') return mine(r) && C.approve;
    if (r.status === 'Approved') return dist ? (A.national && C.validate) : (A.national && C.receive);
    if (r.status === 'Validated') return A.national && C.receive;
    return false;
  }).map(r => Object.assign(r, { office: (offs.find(x => x.OfficeId === r.officeId) || {}).Office, periodName: pname_(r.period) })).sort((a, b) => a.period < b.period ? 1 : -1);
  return { items: waiting, caps: C };
}
function apiBoard(token, period) {
  const A = auth_(token), P = period || period_(), offs = rows_('Offices'), reps = rows_('Reports').filter(r => r.Period === P);
  const regions = {}; offs.forEach(o => { const reg = String(o.Region); const b = regions[reg] = regions[reg] || { code: reg, offices: [], filed: 0, total: 0 };
    const r = reps.find(x => x.OfficeId === o.OfficeId); const reg_ = String(o.Registered).toUpperCase() === 'TRUE';
    b.offices.push({ id: o.OfficeId, name: o.Office, registered: reg_, status: r ? r.Status : 'Not started', util: r ? fig_(r).util : null, units: r ? +r.Units : 0 }); b.total++; if (r && r.Status !== 'Draft') b.filed++; });
  return { period: P, periodName: pname_(P), regions: Object.values(regions), national: A.national };
}
function apiFleet(token, q) {
  const A = auth_(token), offs = rows_('Offices'), eq = rows_('Equipment').filter(e => A.national || e.OfficeId === A.o.OfficeId);
  const s = String(q || '').trim().toLowerCase();
  const list = eq.filter(e => !s || [e.DPCN, e.Type, e.Make, e.Model, e.PlateNo, (offs.find(o => o.OfficeId === e.OfficeId) || {}).Office].join(' ').toLowerCase().indexOf(s) >= 0)
    .map(e => ({ dpcn: e.DPCN, type: e.Type, make: e.Make, model: e.Model, year: e.Year, plate: e.PlateNo, status: e.Status, downDays: downDays_(e), office: (offs.find(o => o.OfficeId === e.OfficeId) || {}).Office, officeId: e.OfficeId }));
  const byType = {}; eq.forEach(e => byType[e.Type] = (byType[e.Type] || 0) + 1);
  return { total: eq.length, offices: new Set(eq.map(e => e.OfficeId)).size, shown: list.slice(0, 300), types: Object.entries(byType).map(([type, n]) => ({ type, n })).sort((a, b) => b.n - a.n) };
}
function apiUnit(token, dpcn) {
  const A = auth_(token), e = rows_('Equipment').find(x => x.DPCN === dpcn); if (!e) throw new Error('No unit ' + dpcn + ' on the register.');
  if (!A.national && e.OfficeId !== A.o.OfficeId) throw new Error('That unit belongs to another office.');
  const hist = rows_('UnitMonth').filter(u => u.DPCN === dpcn).sort((a, b) => a.Period < b.Period ? -1 : 1).map(u => ({ period: u.Period, A: +u.DaysA, B: +u.DaysB, C: +u.DaysC, D: +u.DaysD, hours: +u.Hours, reading: +u.Reading, fuel: +u.Fuel, repairs: u.Repairs, remarks: u.Remarks }));
  return { dpcn: e.DPCN, type: e.Type, make: e.Make, model: e.Model, year: e.Year, plate: e.PlateNo, status: e.Status, downSince: e.DownSince, downDays: downDays_(e), office: (rows_('Offices').find(o => o.OfficeId === e.OfficeId) || {}).Office, history: hist };
}
function apiTeam(token) {
  const A = auth_(token);
  return { office: A.o.Office, people: rows_('Users').filter(u => u.OfficeId === A.o.OfficeId).map(u => ({ name: u.Name, pos: u.Position, email: mask_(u.Email), roles: String(u.Roles).split(',').map(s => s.trim()).filter(Boolean), me: u.Email === A.u.Email })), caps: caps_(A) };
}
