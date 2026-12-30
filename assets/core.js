/* Rivercity By Winser - performance dashboard core
   File parsing, data merging and metric maths. No DOM access here.
   All dates are ISO strings (YYYY-MM-DD); date maths is done in UTC so the
   browser's time zone can never shift a day. */
(function (root) {
  'use strict';

  var CHANNELS = [
    { id: 'gsearch', label: 'Google Search', short: 'Search', paid: true },
    { id: 'gdg', label: 'Google Demand Gen', short: 'Demand Gen', paid: true },
    { id: 'meta', label: 'Meta', short: 'Meta', paid: true }
  ];
  var CH = {};
  CHANNELS.forEach(function (c) { CH[c.id] = c; });
  // Sources not mapped to a performance-marketing channel are dropped from every report.
  CH.other = { id: 'other', label: 'Not counted', short: 'Not counted', paid: false };

  function emptyPlan() {
    return {
      start: '2026-12-01',
      end: '2026-12-31',
      rows: {
        gsearch: { spend: 0, leads: 0, ql: 0, sv: 0, bk: 0 },
        gdg: { spend: 0, leads: 0, ql: 0, sv: 0, bk: 0 },
        meta: { spend: 0, leads: 0, ql: 0, sv: 0, bk: 0 }
      }
    };
  }
  // Each project: id, name, city, keywords (matched against campaign names and the CRM project / enquiry text).
  function defaultProjects() {
    return [
      { id: 'rivercity-winser-ahmedabad', name: 'Rivercity By Winser', city: 'Mankol, Ahmedabad', keywords: ['rivercity by winser', 'rivercity', 'river city', 'winser'] }
    ].map(function (p) { p.plan = emptyPlan(); return p; });
  }
  function defaultData() {
    return {
      version: 1,
      kind: 'rivercity',
      settingsVersion: 1,
      updatedAt: null,
      sources: {},
      projects: defaultProjects(),
      campaigns: {},
      spend: [],
      leads: [],
      manual: [],
      settings: {
        mapping: {
          'website': 'gsearch',
          'incoming_call_whatsapp': 'gsearch',
          'whatsapp': 'gsearch',
          'google-discovery': 'gdg',
          'facebook': 'meta'
        },
        fbEnquiryToMeta: false,
        excludeTest: true,
        excludeBroker: false
      }
    };
  }

  /* ---------- projects ---------- */
  // Returns the id of the project whose keyword best matches text (longest keyword wins), or ''.
  function matchProject(text, projects) {
    var hay = '-' + campaignKey(text) + '-';
    var best = '', bestLen = 0;
    (projects || []).forEach(function (p) {
      (p.keywords || []).forEach(function (kw) {
        var k = campaignKey(kw);
        if (k && hay.indexOf('-' + k + '-') >= 0 && k.length > bestLen) { best = p.id; bestLen = k.length; }
      });
    });
    return best;
  }
  function slug(text) { return campaignKey(text) || 'project'; }
  function projectById(data, id) { return ((data && data.projects) || []).filter(function (p) { return p.id === id; })[0] || null; }

  /* ---------- dates ---------- */
  var MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  var MON_LABEL = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  var DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function iso(y, m, d) {
    if (!(y > 1990 && y < 2200 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
    return y + '-' + pad(m) + '-' + pad(d);
  }
  function toUTC(isoStr) { return Date.UTC(+isoStr.slice(0, 4), +isoStr.slice(5, 7) - 1, +isoStr.slice(8, 10)); }
  function fromUTC(ms) { var t = new Date(ms); return iso(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate()); }
  function addDays(isoStr, n) { return fromUTC(toUTC(isoStr) + n * 86400000); }
  function dayDiff(a, b) { return Math.round((toUTC(b) - toUTC(a)) / 86400000); }
  function dow(isoStr) { return new Date(toUTC(isoStr)).getUTCDay(); }
  function weekStart(isoStr) { var w = dow(isoStr); return addDays(isoStr, -((w + 6) % 7)); }
  function monthKey(isoStr) { return isoStr.slice(0, 7); }
  function dateRange(a, b) {
    var out = [], cur = a, guard = 0;
    while (cur <= b && guard < 5000) { out.push(cur); var nx = addDays(cur, 1); if (nx <= cur) break; cur = nx; guard++; }
    return out;
  }
  function excelSerial(n) { return fromUTC(Math.round((n - 25569) * 86400000)); }

  function parseDate(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return (v > 20000 && v < 80000) ? excelSerial(v) : null;
    if (v instanceof Date && !isNaN(v)) return iso(v.getUTCFullYear(), v.getUTCMonth() + 1, v.getUTCDate());
    var s = String(v).trim();
    var m;
    if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) return iso(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/))) {
      var a = +m[1], b = +m[2], y = +m[3];
      if (y < 100) y += 2000;
      if (b > 12 && a <= 12) return iso(y, a, b); // clearly MM/DD
      return iso(y, b, a); // India: DD-MM-YYYY
    }
    if ((m = s.match(/^([A-Za-z]{3,})\.?\s+(\d{1,2}),?\s+(\d{4})/))) {
      var mi = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase());
      if (mi >= 0) return iso(+m[3], mi + 1, +m[2]);
    }
    if ((m = s.match(/^(\d{1,2})\s+([A-Za-z]{3,})\.?,?\s+(\d{4})/))) {
      var mj = MONTHS.indexOf(m[2].slice(0, 3).toLowerCase());
      if (mj >= 0) return iso(+m[3], mj + 1, +m[1]);
    }
    if (/^\d{5}(\.\d+)?$/.test(s)) return parseDate(+s);
    return null;
  }

  function fmtDay(d, withDow) {
    if (!d) return '';
    var s = (+d.slice(8, 10)) + ' ' + MON_LABEL[+d.slice(5, 7) - 1];
    return withDow ? DOW[dow(d)] + ' ' + s : s;
  }
  function fmtDayY(d) { return fmtDay(d) + ' ' + d.slice(0, 4); }
  function fmtMonth(mk) { return MON_LABEL[+mk.slice(5, 7) - 1] + ' ' + mk.slice(0, 4); }
  function fmtWeek(ws) { var we = addDays(ws, 6); return fmtDay(ws) + ' to ' + fmtDay(we); }

  /* ---------- text / table reading ---------- */
  function decodeBytes(buf) {
    var b = new Uint8Array(buf);
    var enc = 'utf-8', start = 0;
    if (b[0] === 0xFF && b[1] === 0xFE) { enc = 'utf-16le'; start = 2; }
    else if (b[0] === 0xFE && b[1] === 0xFF) { enc = 'utf-16be'; start = 2; }
    else if (b[0] === 0xEF && b[1] === 0xBB && b[2] === 0xBF) { start = 3; }
    else {
      var zeros = 0, n = Math.min(b.length, 400);
      for (var i = 1; i < n; i += 2) if (b[i] === 0) zeros++;
      if (n > 10 && zeros > n / 4) enc = 'utf-16le';
    }
    return new TextDecoder(enc).decode(b.subarray(start));
  }

  function detectDelimiter(text) {
    var lines = text.split(/\r?\n/).slice(0, 12);
    var best = ',', bestN = -1;
    [',', '\t', ';'].forEach(function (d) {
      var mx = 0;
      lines.forEach(function (l) { var c = l.split(d).length - 1; if (c > mx) mx = c; });
      if (mx > bestN) { bestN = mx; best = d; }
    });
    return best;
  }

  function parseDelimited(text, delim) {
    delim = delim || detectDelimiter(text);
    var rows = [], row = [], field = '', q = false, i = 0, n = text.length;
    while (i < n) {
      var c = text[i];
      if (q) {
        if (c === '"') {
          if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
          q = false; i++; continue;
        }
        field += c; i++; continue;
      }
      if (c === '"' && field === '') { q = true; i++; continue; }
      if (c === delim) { row.push(field); field = ''; i++; continue; }
      if (c === '\r') { i++; continue; }
      if (c === '\n') { row.push(field); rows.push(row); row = []; field = ''; i++; continue; }
      field += c; i++;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    return rows;
  }

  // Reads a File/ArrayBuffer into a 2D array. xlsxLib is SheetJS (window.XLSX or require('xlsx')).
  function readTable(buf, name, xlsxLib) {
    var lower = (name || '').toLowerCase();
    var b = new Uint8Array(buf);
    var isZip = b[0] === 0x50 && b[1] === 0x4B;
    if (/\.(xlsx|xlsm|xls)$/.test(lower) || isZip) {
      if (!xlsxLib) throw new Error('Excel reader did not load. Refresh the page and try again.');
      var wb = xlsxLib.read(b, { type: 'array' });
      var names = wb.SheetNames.slice();
      var pick = names.filter(function (s) { return /raw/i.test(s); })[0] || names[0];
      var sheets = [pick].concat(names.filter(function (s) { return s !== pick; }));
      return { rows: xlsxLib.utils.sheet_to_json(wb.Sheets[pick], { header: 1, raw: true, defval: '' }), sheet: pick, sheets: sheets, wb: wb, xlsx: xlsxLib };
    }
    return { rows: parseDelimited(decodeBytes(buf)) };
  }

  function norm(h) { return String(h == null ? '' : h).replace(/﻿/g, '').trim().toLowerCase().replace(/\s+/g, ' '); }
  function campaignKey(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, ''); }

  // Ads and CRM name the same campaign with or without a "Mandate-" prefix; drop it so both sides meet.
  function campKey(s) { return campaignKey(s).replace(/^mandate-/, ''); }

  function findHeader(rows, test) {
    for (var i = 0; i < Math.min(rows.length, 25); i++) {
      var h = rows[i].map(norm);
      var res = test(h);
      if (res) { res.headerRow = i; return res; }
    }
    return null;
  }
  function idx(h, names) {
    for (var k = 0; k < names.length; k++) { var j = h.indexOf(names[k]); if (j >= 0) return j; }
    return -1;
  }
  function money(v) {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var s = String(v == null ? '' : v).replace(/[₹,\s]|INR|Rs\.?/gi, '');
    if (s === '' || s === '--' || s === '-') return 0;
    var n = parseFloat(s);
    return isFinite(n) ? n : 0;
  }

  var DATE_COLS = ['day', 'date', 'reporting starts'];
  var COST_COLS = ['cost', 'amount spent (inr)', 'amount spent', 'spend', 'cost (inr)', 'amount spent (₹)'];
  var CAMP_COLS = ['campaign', 'campaign name'];

  /* ---------- spend reports ---------- */
  function googleChannel(type, name) {
    var t = norm(type), k = campaignKey(name);
    if (/search/.test(t)) return 'gsearch';
    if (/demand|discovery/.test(t)) return 'gdg';
    if (/-s-[a-z]/.test(k)) return 'gsearch';
    return 'gdg';
  }

  function parseSpend(table, platform, projects) {
    var rows = table.rows;
    var allHeads = rows.slice(0, 25).map(function (r) { return r.map(norm).join('|'); }).join('|');
    if (/lead number/.test(allHeads)) throw new Error('This is the CRM lead dump. Drop it in the CRM box.');
    var h = findHeader(rows, function (h) {
      var d = idx(h, DATE_COLS), c = idx(h, COST_COLS);
      var end = idx(h, ['reporting ends']), start = idx(h, ['reporting starts']);
      if (d < 0 && !(c >= 0 && idx(h, CAMP_COLS) >= 0)) return null;
      return (c >= 0) ? { date: d, start: start, end: end, cost: c, camp: idx(h, CAMP_COLS), type: idx(h, ['campaign type']), status: idx(h, ['campaign status', 'campaign state', 'status', 'campaign delivery', 'delivery']), heads: h } : null;
    });
    if (!h) throw new Error('Could not find a Cost / Amount spent column with a Day or Campaign column in this file.');
    if (!rows.slice(h.headerRow + 1).some(function (r) { return r.some(function (x) { return String(x == null ? '' : x).trim() !== ''; }); })) throw new Error('This file has only the column headings and no rows. Export it again with the campaign and dates selected.');
    // No Day column: Google writes the period on a line above the headings, e.g. "December 1, 2026 - December 30, 2026".
    var span = null;
    if (h.date < 0) {
      rows.slice(0, h.headerRow).forEach(function (r) {
        var m = r.join(', ').replace(/\s+/g, ' ').match(/([A-Za-z]{3,} \d{1,2}, ?\d{4}|\d{4}-\d{2}-\d{2})\s*[-–]\s*([A-Za-z]{3,} \d{1,2}, ?\d{4}|\d{4}-\d{2}-\d{2})/);
        if (m && parseDate(m[1]) && parseDate(m[2])) span = { from: parseDate(m[1]), to: parseDate(m[2]) };
      });
      if (!span) throw new Error('This file has no Day column and no date range line above the headings. Export it again with Day added.');
    }
    var isMetaShape = h.heads[h.cost].indexOf('amount spent') === 0 && h.type < 0;
    if (platform === 'google' && isMetaShape) throw new Error('This looks like the Meta report (it has "Amount spent"). Drop it in the Meta box.');
    if (platform === 'meta' && h.type >= 0) throw new Error('This looks like the Google Ads report (it has "Campaign type"). Drop it in the Google box.');
    // The Google CSV often has no "Campaign type" column, so also check the money column: Meta always says "Amount spent", Google says "Cost".
    if (platform === 'meta' && h.heads[h.cost].indexOf('amount spent') !== 0) throw new Error('This looks like the Google Ads report (it has "' + h.heads[h.cost] + '", not "Amount spent"). Drop it in the Google box.');

    var agg = {}, campaigns = {}, lastCamp = '', skipped = 0;
    for (var i = h.headerRow + 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r || !r.length) continue;
      var camp = h.camp >= 0 ? String(r[h.camp] == null ? '' : r[h.camp]).trim() : '';
      if (camp) lastCamp = camp; else camp = lastCamp; // Meta formatted sheet leaves campaign blank on child rows
      if (/^total/i.test(camp)) { skipped++; continue; }
      var d = h.date >= 0 ? parseDate(r[h.date]) : null, u = null;
      if (h.date < 0) u = span;
      else if (h.date === h.start && h.end >= 0 && d && parseDate(r[h.end]) > d) u = { from: d, to: parseDate(r[h.end]) }; // Meta total for a period, not a day
      if (u) { if (!String(r[h.camp] == null ? '' : r[h.camp]).trim()) { skipped++; continue; } d = u.from + '~' + u.to; }
      if (!d) { skipped++; continue; }
      var v = money(r[h.cost]);
      var name = camp || (platform === 'meta' ? 'Meta (no campaign name)' : 'Google (no campaign name)');
      var key = campKey(name);
      var ch = platform === 'meta' ? 'meta' : googleChannel(h.type >= 0 ? r[h.type] : '', name);
      if (!campaigns[key]) campaigns[key] = { name: name, ch: ch, type: platform === 'meta' ? 'Meta Ads' : String(h.type >= 0 ? r[h.type] : ''), p: matchProject(name, projects) };
      var ak = d + '|' + key;
      agg[ak] = (agg[ak] || 0) + v;
      // Optional status column (Google "Campaign status", Meta "Delivery"): keep the latest day's value.
      var stv = h.status >= 0 ? String(r[h.status] == null ? '' : r[h.status]).trim() : '';
      var sd = u ? u.to : d;
      if (stv && (!campaigns[key].stAt || sd >= campaigns[key].stAt)) { campaigns[key].st = stv; campaigns[key].stAt = sd; }
    }
    var out = [], from = null, to = null, total = 0;
    Object.keys(agg).forEach(function (k) {
      var p = k.split('|');
      var v = Math.round(agg[k] * 100) / 100;
      var pr = p[0].split('~'), a = pr[0], b = pr[1] || a;
      // A period total keeps its dates in from / to and has no d.
      out.push(pr[1] ? { from: a, to: b, c: p[1], v: v } : { d: a, c: p[1], v: v });
      total += v;
      if (!from || a < from) from = a;
      if (!to || b > to) to = b;
    });
    if (!out.length) throw new Error('No dated spend rows were found in this file.');
    out.sort(function (a, b) { var x = a.d || a.from, y = b.d || b.from; return x < y ? -1 : x > y ? 1 : a.c < b.c ? -1 : 1; });
    return {
      rows: out, campaigns: campaigns, from: from, to: to, total: Math.round(total * 100) / 100,
      undated: out.some(function (r) { return !r.d; }),
      mapping: { date: h.date >= 0 ? h.heads[h.date] : '(none)', cost: h.heads[h.cost], campaign: h.camp >= 0 ? h.heads[h.camp] : '(none)' },
      skipped: skipped
    };
  }

  // Meta exports sometimes split into "Formatted" and "Raw" sheets; try the others if the first fails.
  function parseSpendAnySheet(table, platform, projects) {
    try { return parseSpend(table, platform, projects); }
    catch (e) {
      if (!table.wb || !table.sheets || table.sheets.length < 2) throw e;
      for (var i = 1; i < table.sheets.length; i++) {
        try {
          var rows = table.xlsx.utils.sheet_to_json(table.wb.Sheets[table.sheets[i]], { header: 1, raw: true, defval: '' });
          return parseSpend({ rows: rows }, platform, projects);
        } catch (e2) { /* keep trying */ }
      }
      throw e;
    }
  }

  /* ---------- CRM dump ---------- */
  function parseCRM(table, settings, projects) {
    var rows = table.rows;
    var h = findHeader(rows, function (h) {
      return (h.indexOf('lead number') >= 0 && h.indexOf('source') >= 0) ? { heads: h } : null;
    });
    if (!h) {
      var heads = rows.slice(0, 25).map(function (r) { return r.map(norm).join('|'); }).join('|');
      if (/amount spent|campaign type|cost/.test(heads)) throw new Error('This is an ads spend report, not the CRM dump.');
      throw new Error('Could not find the "Lead Number" and "Source" columns. Is this the CRM lead export?');
    }
    var H = h.heads;
    // First header that exists wins; column names differ between CRM exports.
    var col = function () { for (var a = 0; a < arguments.length; a++) { var x = H.indexOf(arguments[a]); if (x >= 0) return x; } return -1; };
    var C = {
      id: col('lead number'), src: col('source'), st: col('lead status'), sub: col('lead sub status'), q: col('lead qualifying status'),
      created: col('created at date', 'created at', 'created date', 'created on'),
      camp: col('campaign_name', 'campaign name'), adset: col('ads set name', 'ads_set_name'),
      enq: col('enquiry'), proj: col('project name'),
      cust: col('customer'), dr: col('dead reason'), drc: col('dead reason comments'), vis: col('visited'),
      strat: col('ad strategy')
    };
    if (C.created < 0) throw new Error('The CRM file has no "Created At" or "Created At Date" column.');
    var seen = {}, agg = {}, n = 0, dropped = { otherProject: 0, noDate: 0, duplicate: 0 }, sources = {}, perProject = {};
    var plist = (projects || []).slice(), skippedNames = {};
    var get = function (r, i) { return i >= 0 && r[i] != null ? String(r[i]).trim() : ''; };
    for (var i = h.headerRow + 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r || r.length < 3) continue;
      var id = get(r, C.id);
      if (!id) continue;
      if (seen[id]) { dropped.duplicate++; continue; }
      seen[id] = 1;
      // Project: from the CRM project name / enquiry first, then from the campaign name.
      var pid = matchProject(get(r, C.proj) + ' ' + get(r, C.enq), plist) || matchProject(get(r, C.camp), plist);
      if (!pid) {
        var pn = get(r, C.proj) || get(r, C.enq);
        dropped.otherProject++; if (pn) skippedNames[pn] = (skippedNames[pn] || 0) + 1; continue;
      }
      var d = parseDate(get(r, C.created));
      if (!d) { dropped.noDate++; continue; }
      var src = get(r, C.src) || '(blank)';
      var status = get(r, C.st) || '(blank)';
      var q = (get(r, C.q) || 'TBD').toUpperCase().replace(/[^A-Z]/g, '');
      q = q === 'Q' || q === 'QUALIFIED' ? 'Q' : q === 'UQ' || q === 'UNQUALIFIED' || q === 'NOTQUALIFIED' ? 'UQ' : 'TBD';
      var fb = /-\s*fb\s*$/i.test(get(r, C.enq)) ? 1 : 0;
      var ck = campKey(get(r, C.camp));
      if (!ck && get(r, C.adset)) ck = campKey(get(r, C.adset).replace(/[-_\s]+\d+$/, '')); // "...-Ahmedabad-d-op-39" -> campaign
      if (!ck && get(r, C.strat)) {
        var pp = plist.filter(function (x) { return x.id === pid; })[0];
        ck = campaignKey((pp ? pp.name + ' ' + pp.city + '-' : '') + get(r, C.strat));
      }
      var isTest = status.toLowerCase() === 'test lead' || get(r, C.sub).toLowerCase() === 'test lead' || /\btest\b/i.test(get(r, C.drc)) || /\btest\b/i.test(get(r, C.cust));
      var isBroker = status.toLowerCase() === 'broker';
      var flags = (isTest ? 1 : 0) | (isBroker ? 2 : 0);
      var vis = get(r, C.vis).toLowerCase() === 'yes' ? 1 : 0;
      var dr = get(r, C.dr);
      var k = [d, src, fb, ck, status, q, dr, flags, vis, pid].join('\u0001');
      agg[k] = (agg[k] || 0) + 1;
      sources[src] = (sources[src] || 0) + 1;
      perProject[pid] = (perProject[pid] || 0) + 1;
      n++;
    }
    if (!n) throw new Error('No Rivercity By Winser leads were found in this file. Check the project keywords under Settings.');
    var out = [], from = null, to = null;
    Object.keys(agg).forEach(function (k) {
      var p = k.split('\u0001');
      out.push({ d: p[0], src: p[1], fb: +p[2], c: p[3], st: p[4], q: p[5], dr: p[6], f: +p[7], vis: +p[8], p: p[9], n: agg[k] });
      if (!from || p[0] < from) from = p[0];
      if (!to || p[0] > to) to = p[0];
    });
    out.sort(function (a, b) { return a.d < b.d ? -1 : a.d > b.d ? 1 : 0; });
    return { rows: out, from: from, to: to, total: n, dropped: dropped, sources: sources, perProject: perProject, skippedNames: skippedNames };
  }

  /* ---------- merging ---------- */
  function mergeSpend(data, parsed, platform, fileName) {
    var chs = platform === 'meta' ? ['meta'] : ['gsearch', 'gdg'];
    var chOf = function (row) { var c = data.campaigns[row.c] || parsed.campaigns[row.c]; return c ? c.ch : null; };
    // Remove old rows for this platform's dates, and any old row for a campaign that is in the new file
    // (even if it was once filed under the other platform), so a re-upload can never double the spend.
    data.spend = data.spend.filter(function (r) {
      if ((r.d || r.to) < parsed.from || (r.d || r.from) > parsed.to) return true;
      return !(chs.indexOf(chOf(r)) >= 0 || parsed.campaigns[r.c]);
    });
    Object.keys(parsed.campaigns).forEach(function (k) {
      var old = data.campaigns[k], nc = parsed.campaigns[k];
      if (old && old.pFixed) { nc.p = old.p; nc.pFixed = true; } // keep a project set by hand
      data.campaigns[k] = nc;
    });
    data.spend = data.spend.concat(parsed.rows);
    data.spend.sort(function (a, b) { var x = a.d || a.from, y = b.d || b.from; return x < y ? -1 : x > y ? 1 : 0; });
    data.sources[platform] = { file: fileName, rows: parsed.rows.length, from: parsed.from, to: parsed.to, total: parsed.total, at: new Date().toISOString(), costColumn: parsed.mapping.cost, undated: !!parsed.undated };
  }
  function mergeLeads(data, parsed, fileName) {
    data.leads = data.leads.filter(function (r) { return r.d < parsed.from || r.d > parsed.to; }).concat(parsed.rows);
    data.leads.sort(function (a, b) { return a.d < b.d ? -1 : a.d > b.d ? 1 : 0; });
    data.sources.crm = { file: fileName, rows: parsed.total, from: parsed.from, to: parsed.to, at: new Date().toISOString() };
  }

  /* ---------- metrics ---------- */
  function leadChannel(row, settings) {
    if (settings.fbEnquiryToMeta && row.fb) return 'meta';
    var m = settings.mapping[String(row.src).toLowerCase()];
    return m || 'other';
  }
  function emptyM() { return { spend: 0, leads: 0, ql: 0, dql: 0, uq: 0, tbd: 0, sv: 0, eoi: 0, bk: 0, other: 0, crmVis: 0 }; }
  function derive(m) {
    var hasSpend = m.spend > 0 && !m.part; // part: some of these leads have no spend loaded, so a cost per lead would be too low
    m.cpl = m.leads && hasSpend ? m.spend / m.leads : null;
    m.cpql = m.ql && hasSpend ? m.spend / m.ql : null;
    m.qlp = m.leads ? m.ql / m.leads : null;
    m.cpsv = m.sv && hasSpend ? m.spend / m.sv : null;
    m.cpb = m.bk && hasSpend ? m.spend / m.bk : null;
    return m;
  }

  // Builds a filtered fact set. f = { from, to, ch: 'all'|channel id, p: 'all'|project id }
  // Spend on campaigns that do not belong to Rivercity is left out of every number.
  function facts(data, f) {
    var s = data.settings;
    var inR = function (d) { return (!f.from || d >= f.from) && (!f.to || d <= f.to); };
    var chOk = function (ch) { return !f.ch || f.ch === 'all' || f.ch === ch; };
    var known = {}; (data.projects || []).forEach(function (p) { known[p.id] = 1; });
    var pOk = function (p) { return !!p && known[p] && (!f.p || f.p === 'all' || f.p === p); };
    var spend = [], leads = [], manual = [], spans = [];
    var first = null; data.leads.concat(data.spend).forEach(function (r) { if (r.d && (!first || r.d < first)) first = r.d; });
    data.spend.forEach(function (r) {
      var c = data.campaigns[r.c]; var ch = c ? c.ch : 'gsearch'; var p = c ? c.p : '';
      if (!r.d) {
        // Period total: counted only when the picked dates cover all of it (from the first day with data).
        if (!pOk(p)) return;
        spans.push({ pf: ch === 'meta' ? 'meta' : 'google', from: r.from, to: r.to });
        var start = first && first > r.from && first <= r.to ? first : r.from;
        if (chOk(ch) && (!f.from || f.from <= start) && (!f.to || f.to >= r.to)) spend.push({ d: 'x', from: start, to: r.to, c: r.c, ch: ch, p: p, v: r.v });
        return;
      }
      if (inR(r.d) && chOk(ch) && pOk(p)) spend.push({ d: r.d, c: r.c, ch: ch, p: p, v: r.v });
    });
    data.leads.forEach(function (r) {
      if (!inR(r.d) || !pOk(r.p)) return;
      if (s.excludeTest && (r.f & 1)) return;
      if (s.excludeBroker && (r.f & 2)) return;
      var ch = leadChannel(r, s);
      if (ch === 'other' || !chOk(ch)) return;
      leads.push({ d: r.d, ch: ch, c: r.c, p: r.p, st: r.st, q: r.q, dr: r.dr, src: r.src, vis: r.vis, n: r.n });
    });
    (data.manual || []).forEach(function (r) {
      if (inR(r.d) && CH[r.ch] && r.ch !== 'other' && chOk(r.ch) && pOk(r.p)) manual.push(r);
    });
    return { spans: spans, src: data.sources || {}, spend: spend, leads: leads, manual: manual, paidOnly: false, ch: f.ch || 'all', p: f.p || 'all' };
  }

  // Groups facts by keyFn(row, kind) -> key. Returns { key: metrics }
  function group(F, keyFn) {
    var out = {};
    var get = function (k) { return out[k] || (out[k] = emptyM()); };
    var countLead = function (ch) { return !F.paidOnly || ch !== 'other' || F.ch === 'other'; };
    var uk = {}, pfOf = function (ch) { return ch === 'meta' ? 'meta' : 'google'; };
    F.spend.forEach(function (r) { var k = keyFn(r, 'spend'); if (k != null) { get(k).spend += r.v; if (r.d === 'x') uk[pfOf(r.ch) + '|' + k] = 1; } });
    F.leads.forEach(function (r) {
      var k = keyFn(r, 'lead'); if (k == null) return;
      var m = get(k);
      if (!countLead(r.ch)) { m.other += r.n; return; }
      m.leads += r.n;
      var pf = pfOf(r.ch);
      if (!F.src[pf] || (!uk[pf + '|' + k] && F.spans.some(function (s) { return s.pf === pf && r.d >= s.from && r.d <= s.to; }))) { m.part = 1; }
      if (r.q === 'Q') { m.ql += r.n; if (String(r.st).toLowerCase() === 'dead') m.dql += r.n; } else if (r.q === 'UQ') m.uq += r.n; else m.tbd += r.n;
      m.crmVis += r.vis ? r.n : 0;
    });
    F.manual.forEach(function (r) {
      var k = keyFn(r, 'manual'); if (k == null) return;
      var m = get(k);
      m.sv += +r.sv || 0; m.eoi += +r.eoi || 0; m.bk += +r.bk || 0;
    });
    Object.keys(out).forEach(function (k) { derive(out[k]); });
    return out;
  }
  function total(F) { return group(F, function () { return 'all'; }).all || derive(emptyM()); }

  function periodKey(gran) {
    if (gran === 'week') return function (r) { return r.d === 'x' ? (weekStart(r.from) === weekStart(r.to) ? weekStart(r.to) : null) : weekStart(r.d); };
    if (gran === 'month') return function (r) { return r.d === 'x' ? (monthKey(r.from) === monthKey(r.to) ? monthKey(r.to) : null) : monthKey(r.d); };
    return function (r) { return r.d === 'x' ? null : r.d; };
  }
  function periodsBetween(from, to, gran) {
    var out = [], seen = {};
    dateRange(from, to).forEach(function (d) {
      var k = gran === 'week' ? weekStart(d) : gran === 'month' ? monthKey(d) : d;
      if (!seen[k]) { seen[k] = 1; out.push(k); }
    });
    return out;
  }
  function periodBounds(key, gran) {
    if (gran === 'week') return { from: key, to: addDays(key, 6) };
    if (gran === 'month') {
      var y = +key.slice(0, 4), m = +key.slice(5, 7);
      var last = fromUTC(Date.UTC(y, m, 1) - 86400000);
      return { from: key + '-01', to: last };
    }
    return { from: key, to: key };
  }
  function periodLabel(key, gran, long) {
    if (gran === 'week') return fmtWeek(key);
    if (gran === 'month') return fmtMonth(key);
    return long ? fmtDay(key, true) + ' ' + key.slice(0, 4) : fmtDay(key, true);
  }

  function dataSpan(data) {
    var from = null, to = null;
    data.spend.concat(data.leads).forEach(function (r) { if (!r.d) return; if (!from || r.d < from) from = r.d; if (!to || r.d > to) to = r.d; });
    (data.manual || []).forEach(function (r) { if (!from || r.d < from) from = r.d; if (!to || r.d > to) to = r.d; });
    return { from: from, to: to };
  }

  function planTotals(plan, ch) {
    var t = { spend: 0, leads: 0, ql: 0, sv: 0, bk: 0 };
    Object.keys(plan.rows || {}).forEach(function (k) {
      if (ch && ch !== 'all' && ch !== k) return;
      var r = plan.rows[k];
      t.spend += +r.spend || 0; t.leads += +r.leads || 0; t.ql += +r.ql || 0; t.sv += +r.sv || 0; t.bk += +r.bk || 0;
    });
    t.cpl = t.leads ? t.spend / t.leads : null;
    t.cpql = t.ql ? t.spend / t.ql : null;
    t.qlp = t.leads ? t.ql / t.leads : null;
    t.cpsv = t.sv ? t.spend / t.sv : null;
    t.cpb = t.bk ? t.spend / t.bk : null;
    return t;
  }

  // Plan totals for one project or, with pid 'all', the sum over every project.
  function projectPlans(data, pid) {
    return (data.projects || []).filter(function (p) { return pid === 'all' || !pid || p.id === pid; });
  }
  function planTotalsFor(data, pid, ch) {
    var t = { spend: 0, leads: 0, ql: 0, sv: 0, bk: 0 };
    projectPlans(data, pid).forEach(function (p) {
      var x = planTotals(p.plan || emptyPlan(), ch);
      t.spend += x.spend; t.leads += x.leads; t.ql += x.ql; t.sv += x.sv; t.bk += x.bk;
    });
    t.cpl = t.leads ? t.spend / t.leads : null;
    t.cpql = t.ql ? t.spend / t.ql : null;
    t.qlp = t.leads ? t.ql / t.leads : null;
    t.cpsv = t.sv ? t.spend / t.sv : null;
    t.cpb = t.bk ? t.spend / t.bk : null;
    return t;
  }

  /* ---------- campaign status and alerts ---------- */
  // Explicit status text from the ad report -> true (on) / false (off) / null (unknown).
  function statusWord(st) {
    var t = String(st || '').toLowerCase();
    if (!t) return null;
    if (/paused|removed|inactive|not delivering|off|ended|completed|deleted|archived|rejected|disapproved|suspended/.test(t)) return false;
    if (/enabled|active|eligible|delivering|learning|on\b|limited|running/.test(t)) return true;
    return null;
  }
  function reportTo(data, ch) { var s = data.sources && data.sources[ch === 'meta' ? 'meta' : 'google']; return s && s.to || null; }
  // For every campaign: on/off, how we know, last day with spend.
  function campaignStatus(data) {
    var last = {}, out = {};
    var noDay = {};
    data.spend.forEach(function (r) { if (!r.d) { noDay[r.c] = 1; return; } if (r.v > 0 && (!last[r.c] || r.d > last[r.c])) last[r.c] = r.d; });
    Object.keys(data.campaigns).forEach(function (k) {
      var c = data.campaigns[k], to = reportTo(data, c.ch) || last[k] || null;
      var ex = statusWord(c.st), on, how;
      if (ex !== null && (!c.stAt || !to || c.stAt >= to)) { on = ex; how = 'report'; }
      else { on = !!(last[k] && to && last[k] >= to); how = 'spend'; }
      out[k] = { on: on, unknown: how === 'spend' && !last[k] && !!noDay[k], how: how, st: c.st || '', last: last[k] || null, to: to,
        idle: last[k] && to ? dayDiff(last[k], to) : null };
    });
    return out;
  }
  function defaultAlertRules() { return { noLeadSpend: 5000, cplTimes: 2, noQlLeads: 8, spikeTimes: 2, spikeMin: 2000, staleDays: 2 }; }
  // Campaigns that need a look. Each alert: { level: 'high'|'medium'|'info', p, c, title, detail }.
  function campaignAlerts(data, onlyProject) {
    var R = Object.assign(defaultAlertRules(), (data.settings && data.settings.alerts) || {});
    var st = campaignStatus(data), out = [];
    var add = function (level, p, c, title, detail, kind) {
      if (onlyProject && onlyProject !== 'all' && p !== onlyProject) return;
      out.push({ level: level, p: p, c: c, title: title, detail: detail, kind: kind });
    };
    var gTo = reportTo(data, 'gsearch'), mTo = reportTo(data, 'meta');
    var anchor = gTo || mTo;
    if (!anchor) return out;
    var from7 = addDays(anchor, -6);
    var F = facts(data, { from: from7, to: anchor, ch: 'all', p: 'all' });
    var byC = group(F, function (x, kind) { return kind === 'manual' ? null : (x.c || '') + '|' + x.ch; });
    var byPch = group(F, function (x, kind) { return kind === 'manual' ? null : x.p + '|' + x.ch; });
    var daySpend = {};
    data.spend.forEach(function (r) { if (r.d) daySpend[r.c + '|' + r.d] = (daySpend[r.c + '|' + r.d] || 0) + r.v; });
    var inr0 = function (v) { return '₹' + Math.round(v).toLocaleString('en-IN'); };

    Object.keys(data.campaigns).forEach(function (k) {
      var c = data.campaigns[k], s = st[k];
      if (!c.p) return; // not a Rivercity campaign
      var m = byC[k + '|' + c.ch] || derive(emptyM());
      var to = s.to;
      // 1. stopped: spent in the 3 days before the report's last day, nothing on that day
      if (!s.on && s.last && to && s.idle >= 1 && s.idle <= 3) {
        add('high', c.p, k, 'Stopped spending', 'Last spend on ' + fmtDay(s.last) + '; nothing on ' + fmtDay(to) + (s.how === 'report' ? ' (report status: ' + s.st + ')' : '') + '.', 'stopped');
      } else if (!s.on && s.how === 'report' && s.last && s.idle === 0) {
        add('medium', c.p, k, 'Marked ' + s.st + ' but still spent today', 'Check whether it was switched off on purpose.', 'paused');
      }
      if (c.ch === 'meta' && !m.leads) return; // the Meta name may differ from the CRM tag, so don't call it lead-less
      // 2. spending, no leads (7 days)
      if (m.spend >= R.noLeadSpend && !m.leads && c.ch !== 'meta') add('high', c.p, k, 'Spend but no leads', inr0(m.spend) + ' spent in the last 7 days with no CRM leads.', 'noleads');
      // 3. CPL well above the project's average for that channel
      var pm = byPch[c.p + '|' + c.ch];
      if (m.leads && m.spend >= 3000 && pm && pm.cpl && m.cpl > pm.cpl * R.cplTimes && pm.leads > m.leads)
        add('medium', c.p, k, 'High CPL', 'CPL ' + inr0(m.cpl) + ' over 7 days, against ' + inr0(pm.cpl) + ' for this project on ' + CH[c.ch].short + '.', 'cpl');
      // 4. leads but no qualified lead
      if (m.leads >= R.noQlLeads && !m.ql) add('medium', c.p, k, 'No qualified leads', m.leads + ' leads in 7 days, none qualified.', 'noql');
      // 5. spend spike on the last full day
      if (to && s.on) {
        // compare the last full day with the days before it on which the campaign spent
        var y = addDays(to, -1), sy = daySpend[k + '|' + y] || 0, prev = 0, n = 0;
        for (var i = 2; i <= 7; i++) { var dv = daySpend[k + '|' + addDays(to, -i)] || 0; if (dv > 0) { prev += dv; n++; } }
        var avg = n >= 3 ? prev / n : 0;
        if (sy >= R.spikeMin && avg > 0 && sy > avg * R.spikeTimes)
          add('medium', c.p, k, 'Spend jump', inr0(sy) + ' on ' + fmtDay(y) + ', about ' + (sy / avg).toFixed(1) + '× its daily average of ' + inr0(avg) + '.', 'spike');
      }
    });
    // 6. leads tagged to a campaign the spend report doesn't have
    Object.keys(byC).forEach(function (key) {
      var kc = key.split('|'), ck = kc[0], ch = kc[1];
      if (!ck || data.campaigns[ck] || ch === 'meta') return;
      var m = byC[key], pid = '';
      F.leads.some(function (l) { if (l.c === ck) { pid = l.p; return true; } return false; });
      if (m.leads) add('info', pid, ck, 'Leads from a campaign missing in the spend report', m.leads + (m.leads === 1 ? ' lead' : ' leads') + ' in 7 days ' + (m.leads === 1 ? 'is' : 'are') + ' tagged "' + ck + '", which is not in the Google report. Check the campaign name.', 'orphan');
    });
    // 7. stale reports
    if (gTo && mTo && dayDiff(mTo, gTo) >= R.staleDays) add('info', '', '', 'Meta report is behind', 'Meta spend runs to ' + fmtDay(mTo) + ', Google to ' + fmtDay(gTo) + '. Upload the latest Meta report.', 'stale');
    var rank = { high: 0, medium: 1, info: 2 };
    out.sort(function (a, b) { return rank[a.level] - rank[b.level] || (a.p < b.p ? -1 : a.p > b.p ? 1 : 0); });
    return out;
  }

  var api = {
    CHANNELS: CHANNELS, CH: CH, defaultData: defaultData,
    parseDate: parseDate, addDays: addDays, dayDiff: dayDiff, dateRange: dateRange, weekStart: weekStart, monthKey: monthKey,
    fmtDay: fmtDay, fmtDayY: fmtDayY, fmtMonth: fmtMonth, fmtWeek: fmtWeek,
    readTable: readTable, parseDelimited: parseDelimited, decodeBytes: decodeBytes,
    parseSpend: parseSpendAnySheet, parseCRM: parseCRM, mergeSpend: mergeSpend, mergeLeads: mergeLeads,
    campaignKey: campaignKey, leadChannel: leadChannel, facts: facts, group: group, total: total,
    periodKey: periodKey, periodsBetween: periodsBetween, periodBounds: periodBounds, periodLabel: periodLabel,
    dataSpan: dataSpan, planTotals: planTotals, planTotalsFor: planTotalsFor, projectPlans: projectPlans, emptyM: emptyM, derive: derive,
    emptyPlan: emptyPlan, campaignStatus: campaignStatus, campaignAlerts: campaignAlerts, defaultAlertRules: defaultAlertRules, defaultProjects: defaultProjects, matchProject: matchProject, projectById: projectById, campKey: campKey, slug: slug
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.RCWCore = api;
})(typeof window !== 'undefined' ? window : this);
