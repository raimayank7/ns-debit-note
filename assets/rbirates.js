/* NSRbi: Reserve Bank of India policy rates by effective date (gov-data, 3 Dec 2026). Pure data + look-ups, no screen.
   Used by: MSME payables (msme.js), interest on late payment (intcore.js / intbulk.js), the MSME 43B(h) check (m43.js),
   free tools "MSME interest" (ft-money.js) and the calc site's /rbi-rates/ page (rbipage.js).
   Sources (all read 3 Dec 2026, files kept in gov-data-src/inbox/B):
   - RBI Handbook of Statistics on the Indian Economy 2025-26, Table 40 "Major monetary policy rates and reserve requirements",
     dated 31 Jul 2026 (all 107 rows, 26 Apr 2008 to 5 Dec 2025, copied by script from the Excel file; the table has no change after 5 Dec 2025).
   - RBI press release 2026-2027/1264, 7 Oct 2026, Resolution of the Monetary Policy Committee: repo +25 bps to 5.50%,
     SDF 5.25%, MSF and Bank Rate 5.75% (taken as effective 7 Oct 2026, the day of the decision).
   - rbi.org.in home page "Current Rates" as at 2 Dec 2026: Repo 5.50, SDF 5.25, MSF 5.75, Bank Rate 5.75, CRR 3.00, SLR 18.00.
   RBI's copyright policy allows reproduction if accurate, unmodified and RBI is named as the source.
   TO UPDATE after each MPC meeting (dates in MEET): add one row to ROWS with only the rates that changed, set SEEN.
   A value of null = unchanged on that day. Designed & Developed by: Nivesh Sahayak (https://www.niveshsahayak.in/) */
(function (G) {
  'use strict';
  /* [effective date, bank rate, repo, reverse repo, SDF, MSF, CRR, SLR] */
  var ROWS = [
    ['2008-04-26', null, null, null, null, null, 7.75, null],
    ['2008-05-10', null, null, null, null, null, 8, null],
    ['2008-05-24', null, null, null, null, null, 8.25, null],
    ['2008-06-12', null, 8, null, null, null, null, null],
    ['2008-06-25', null, 8.5, null, null, null, null, null],
    ['2008-07-05', null, null, null, null, null, 8.5, null],
    ['2008-07-19', null, null, null, null, null, 8.75, null],
    ['2008-07-30', null, 9, null, null, null, null, null],
    ['2008-08-30', null, null, null, null, null, 9, null],
    ['2008-10-11', null, null, null, null, null, 6.5, null],
    ['2008-10-20', null, 8, null, null, null, null, null],
    ['2008-10-25', null, null, null, null, null, 6, null],
    ['2008-11-03', null, 7.5, null, null, null, null, null],
    ['2008-11-08', null, null, null, null, null, 5.5, 24],
    ['2008-12-08', null, 6.5, 5, null, null, null, null],
    ['2009-01-05', null, 5.5, 4, null, null, null, null],
    ['2009-01-17', null, null, null, null, null, 5, null],
    ['2009-03-05', null, 5, 3.5, null, null, null, null],
    ['2009-04-21', null, 4.75, 3.25, null, null, null, null],
    ['2009-11-07', null, null, null, null, null, null, 25],
    ['2010-02-13', null, null, null, null, null, 5.5, null],
    ['2010-02-27', null, null, null, null, null, 5.75, null],
    ['2010-03-19', null, 5, 3.5, null, null, null, null],
    ['2010-04-20', null, 5.25, 3.75, null, null, null, null],
    ['2010-04-24', null, null, null, null, null, 6, null],
    ['2010-07-02', null, 5.5, 4, null, null, null, null],
    ['2010-07-27', null, 5.75, 4.5, null, null, null, null],
    ['2010-09-16', null, 6, 5, null, null, null, null],
    ['2010-11-02', null, 6.25, 5.25, null, null, null, null],
    ['2010-12-18', null, null, null, null, null, null, 24],
    ['2011-01-25', null, 6.5, 5.5, null, null, null, null],
    ['2011-03-17', null, 6.75, 5.75, null, null, null, null],
    ['2011-05-03', null, 7.25, 6.25, null, 8.25, null, null],
    ['2011-06-16', null, 7.5, 6.5, null, 8.5, null, null],
    ['2011-07-26', null, 8, 7, null, 9, null, null],
    ['2011-09-16', null, 8.25, 7.25, null, 9.25, null, null],
    ['2011-10-25', null, 8.5, 7.5, null, 9.5, null, null],
    ['2012-01-28', null, null, null, null, null, 5.5, null],
    ['2012-02-13', 9.5, null, null, null, null, null, null],
    ['2012-03-10', null, null, null, null, null, 4.75, null],
    ['2012-04-17', 9, 8, 7, null, 9, null, null],
    ['2012-08-11', null, null, null, null, null, null, 23],
    ['2012-09-22', null, null, null, null, null, 4.5, null],
    ['2012-11-03', null, null, null, null, null, 4.25, null],
    ['2013-01-29', 8.75, 7.75, 6.75, null, 8.75, null, null],
    ['2013-02-09', null, null, null, null, null, 4, null],
    ['2013-03-19', 8.5, 7.5, 6.5, null, 8.5, null, null],
    ['2013-05-03', 8.25, 7.25, 6.25, null, 8.25, null, null],
    ['2013-07-15', 10.25, null, null, null, 10.25, null, null],
    ['2013-09-20', 9.5, 7.5, 6.5, null, 9.5, null, null],
    ['2013-10-07', 9, null, null, null, 9, null, null],
    ['2013-10-29', 8.75, 7.75, 6.75, null, 8.75, null, null],
    ['2014-01-28', 9, 8, 7, null, 9, null, null],
    ['2014-06-14', null, null, null, null, null, null, 22.5],
    ['2014-08-09', null, null, null, null, null, null, 22],
    ['2015-01-15', 8.75, 7.75, 6.75, null, 8.75, null, null],
    ['2015-02-07', null, null, null, null, null, null, 21.5],
    ['2015-03-04', 8.5, 7.5, 6.5, null, 8.5, null, null],
    ['2015-06-02', 8.25, 7.25, 6.25, null, 8.25, null, null],
    ['2015-09-29', 7.75, 6.75, 5.75, null, 7.75, null, null],
    ['2016-04-02', null, null, null, null, null, null, 21.25],
    ['2016-04-05', 7, 6.5, 6, null, 7, null, null],
    ['2016-07-09', null, null, null, null, null, null, 21],
    ['2016-10-01', null, null, null, null, null, null, 20.75],
    ['2016-10-04', 6.75, 6.25, 5.75, null, 6.75, null, null],
    ['2017-01-07', null, null, null, null, null, null, 20.5],
    ['2017-04-06', 6.5, null, 6, null, 6.5, null, null],
    ['2017-06-24', null, null, null, null, null, null, 20],
    ['2017-08-02', 6.25, 6, 5.75, null, 6.25, null, null],
    ['2017-10-14', null, null, null, null, null, null, 19.5],
    ['2018-06-06', 6.5, 6.25, 6, null, 6.5, null, null],
    ['2018-08-01', 6.75, 6.5, 6.25, null, 6.75, null, null],
    ['2019-01-05', null, null, null, null, null, null, 19.25],
    ['2019-02-07', 6.5, 6.25, 6, null, 6.5, null, null],
    ['2019-04-04', 6.25, 6, 5.75, null, 6.25, null, null],
    ['2019-04-13', null, null, null, null, null, null, 19],
    ['2019-06-06', 6, 5.75, 5.5, null, 6, null, null],
    ['2019-07-06', null, null, null, null, null, null, 18.75],
    ['2019-08-07', 5.65, 5.4, 5.15, null, 5.65, null, null],
    ['2019-10-04', 5.4, 5.15, 4.9, null, 5.4, null, null],
    ['2019-10-12', null, null, null, null, null, null, 18.5],
    ['2020-01-04', null, null, null, null, null, null, 18.25],
    ['2020-03-27', 4.65, 4.4, 4, null, 4.65, null, null],
    ['2020-03-28', null, null, null, null, null, 3, null],
    ['2020-04-11', null, null, null, null, null, null, 18],
    ['2020-04-17', null, 4.4, 3.75, null, null, null, null],
    ['2020-05-22', 4.25, 4, 3.35, null, 4.25, null, null],
    ['2021-03-27', null, null, null, null, null, 3.5, null],
    ['2021-05-22', null, null, null, null, null, 4, null],
    ['2022-04-08', null, null, null, 3.75, null, null, null],
    ['2022-05-04', 4.65, 4.4, null, 4.15, 4.65, null, null],
    ['2022-05-21', null, null, null, null, null, 4.5, null],
    ['2022-06-08', 5.15, 4.9, null, 4.65, 5.15, null, null],
    ['2022-08-05', 5.65, 5.4, null, 5.15, 5.65, null, null],
    ['2022-09-30', 6.15, 5.9, null, 5.65, 6.15, null, null],
    ['2022-12-07', 6.5, 6.25, null, 6, 6.5, null, null],
    ['2023-02-08', 6.75, 6.5, null, 6.25, 6.75, null, null],
    ['2024-12-14', null, null, null, null, null, 4.25, null],
    ['2024-12-28', null, null, null, null, null, 4, null],
    ['2025-02-07', 6.5, 6.25, null, 6, 6.5, null, null],
    ['2025-04-09', 6.25, 6, null, 5.75, 6.25, null, null],
    ['2025-06-06', 5.75, 5.5, null, 5.25, 5.75, null, null],
    ['2025-09-06', null, null, null, null, null, 3.75, null],
    ['2025-10-04', null, null, null, null, null, 3.5, null],
    ['2025-11-01', null, null, null, null, null, 3.25, null],
    ['2025-11-29', null, null, null, null, null, 3, null],
    ['2025-12-05', 5.5, 5.25, null, 5, 5.5, null, null],
    ['2026-10-07', 5.75, 5.5, null, 5.25, 5.75, null, null]
  ];
  var KEYS = ['bank', 'repo', 'rrepo', 'sdf', 'msf', 'crr', 'slr'];
  /* the newest day we checked the RBI site, and where; shown under every rate */
  var SEEN = '2026-12-03', SRC = 'Reserve Bank of India: Handbook of Statistics 2025-26 Table 40, MPC resolution of 7 Oct 2026, Current Rates on rbi.org.in';
  var SRC_URL = 'https://www.rbi.org.in/';
  /* MPC meeting days 2026-27 (RBI press release 2025-2026/2306, 23 Mar 2026): the rate can change on the last day */
  var MEET = ['2026-04-08', '2026-06-05', '2026-08-05', '2026-10-07', '2026-12-04', '2027-02-05'];
  /* a whole value table (each row carries every rate as it stood on that day) */
  var FULL = (function () {
    var cur = {}, out = [];
    ROWS.forEach(function (r) {
      var o = { date: r[0], changed: [] };
      KEYS.forEach(function (k, i) { var v = r[i + 1]; if (v != null) { cur[k] = v; o.changed.push(k); } o[k] = cur[k] == null ? null : cur[k]; });
      out.push(o);
    });
    return out;
  })();
  function day(d) { d = String(d || '').slice(0, 10); return /^\d{4}-\d{2}-\d{2}$/.test(d) ? d : new Date().toISOString().slice(0, 10); }
  /* the row in force on a day (the last row with date <= that day); null before a rate's first row */
  function on(d) { d = day(d); var hit = null; for (var i = 0; i < FULL.length; i++) { if (FULL[i].date <= d) hit = FULL[i]; else break; } return hit; }
  /* one rate on a day, with the day it started: { rate, from } */
  function rateOn(k, d) {
    d = day(d); var r = null, from = null;
    for (var i = 0; i < FULL.length && FULL[i].date <= d; i++) { if (FULL[i].changed.indexOf(k) >= 0) { r = FULL[i][k]; from = FULL[i].date; } }
    return r == null ? null : { rate: r, from: from };
  }
  function bankOn(d) { var x = rateOn('bank', d); return x ? x.rate : null; }
  function now() { return on(day()); }
  /* is the saved copy older than the latest MPC meeting that has already ended? (then a page says "may be out of date") */
  function stale(today) { today = day(today); var last = null; MEET.forEach(function (m) { if (m <= today) last = m; }); return !!(last && last > SEEN); }
  /* MSMED Act 2006 s.16: compound interest with monthly rests at three times the bank rate notified by RBI */
  function msmeRate(d) { var b = bankOn(d); return b == null ? null : Math.round(b * 3 * 100) / 100; }
  /* one line for screens and printed workings */
  function credit(d) { var x = rateOn('bank', d); return x ? 'RBI Bank Rate ' + x.rate + '% (in force from ' + x.from + '); source: ' + SRC + ', checked on ' + SEEN : ''; }
  var API = { ROWS: ROWS, FULL: FULL, KEYS: KEYS, SEEN: SEEN, SRC: SRC, SRC_URL: SRC_URL, MEET: MEET, on: on, rateOn: rateOn, bankOn: bankOn, now: now, stale: stale, msmeRate: msmeRate, credit: credit };
  G.NSRbi = API;
  if (typeof module === 'object' && module.exports) module.exports = API;
})(typeof window !== 'undefined' ? window : globalThis);
