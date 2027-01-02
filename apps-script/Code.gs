/*************************************************************
 * school-results — خدمة قراءة النتيجة (Apps Script)
 *
 * الشيت يفضل خاص (مش مشارك مع أي حد). السكربت هو اللي بيقراه
 * ويجيب بيانات التلميذ المطلوب بس، فمفيش حد يقدر يفتح الشيت
 * أو يسحب الجدول كله من الصفحة.
 *
 * المواد بتتقرا من رؤوس أعمدة الشيت نفسه، واللي بيضاف للمجموع
 * بيتحدد من عناوين المجموعات في الشيت:
 *   «مواد اساسية تضاف للمجموع»  /  «مواد اساسية لا تضاف للمجموع»
 * يعني لو اتضاف عمود مادة جديد تحت أي مجموعة، بيظهر في كارت
 * النتيجة وفي شهادة الطباعة على طول من غير أي تعديل في الكود.
 *
 * طريقة تحديث النسخة المنشورة (بعد أي تعديل في الملف ده):
 *   1) Extensions (إضافات) → Apps Script
 *   2) امسح الكود اللي موجود، والصق الكود ده كله
 *   3) Save (💾)
 *   4) Deploy → Manage deployments → ✏️ (تحت Deployment اللي شغال)
 *      → Version: New version → Deploy
 *      ⚠️ من غير New deployment، عشان اللينك يفضل هو هو
 *
 * الشيت: السكربت بيقرا الشيت اللي هو مربوط بيه لو كان bound،
 * وإلا بيرجع لرقم الشيت المكتوب تحت في CONFIG.SHEET_ID.
 *
 * النهاية العظمى: افتراضيًا كل مادة من 100. لو الدرجات مش من 100،
 * ضيف سطر تحت العناوين في ورقة "natiga" مكتوب في أول خانة فيه
 * «النهاية العظمى»، وحط تحت كل مادة رقم نهايتها العظمى.
 *************************************************************/

var CONFIG = {
  /* رقم شيت النتيجة. بيتستخدم لو السكربت مش مربوط بالشيت (standalone). */
  SHEET_ID: '15BfAcprwjyMx2qMfA1R1B8RA74G9WhDzRHW73voRBAw',
  DATA_SHEET: 'natiga',
  SCHOOL_SHEET: 'بيانات المدرسة',
  DEFAULT_MAX: 100,      // النهاية العظمى لأي مادة مش مكتوب لها نهاية في الشيت
  CACHE_SECONDS: 30,     // كاش قصير: الشيت يفضل شبه حي، ومش بنقراه مع كل ضغطة زرار
  MAX_RESULTS: 40,
  MAX_SUGGEST: 8,
  VERSION: '1.0.0'
};

/* الشيت اللي السكربت مربوط بيه */
function book_() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
  if (!ss && CONFIG.SHEET_ID) ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  if (!ss) {
    throw new Error('السكربت مش مربوط بشيت. افتحه من جوه الشيت: Extensions → Apps Script');
  }
  return ss;
}

/* =======================  نقطة الدخول  ======================= */

function doGet(e) {
  var p = (e && e.parameter) || {};
  var callback = p.callback || '';
  var out;
  try {
    var action = p.action || 'search';
    if (action === 'school') {
      out = { ok: true, info: schoolInfo_() };
    } else if (action === 'suggest') {
      out = { ok: true, list: suggest_(p.q) };
    } else if (action === 'ping') {
      out = { ok: true, version: CONFIG.VERSION };
    } else {
      out = search_(p);
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  var json = JSON.stringify(out);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* =======================  القراءة والكاش  ======================= */

function dataset_() {
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (err) {}
  if (cache) {
    var hit = cache.get('ds');
    if (hit) {
      try { return JSON.parse(hit); } catch (err) {}
    }
  }
  var ss = book_();
  var sh = ss.getSheetByName(CONFIG.DATA_SHEET) || ss.getSheets()[0];
  if (!sh) throw new Error('مش لاقي ورقة "' + CONFIG.DATA_SHEET + '" في الشيت');
  var values = sh.getDataRange().getValues();
  var map = buildMap_(values);
  var rows = [];
  for (var i = map.firstDataRow; i < values.length; i++) {
    var o = rowObject_(values[i], map);
    if (o && (o.name || o.seat)) rows.push(o);
  }
  /* ---- خطة مواد كل صف، من الشيت نفسه ----
     المادة بتتحسب من مواد الصف لو فيه رصد ليها عند أي تلميذ في نفس الصف.
     كده صف بيدرس 3 مواد وصف بيدرس 7 بيشتغلوا من نفس الشيت، من غير
     أي قايمة مواد ثابتة في الكود. */
  var plans = {};
  rows.forEach(function (o) {
    var k = gradeKeyOf_(o);
    var p = plans[k] || (plans[k] = {});
    Object.keys(o.subjects).forEach(function (n) {
      var s = o.subjects[n];
      if (s.outside) return;
      if (s.num !== null || s.absent) p[n] = 1;
    });
  });
  rows.forEach(function (o) {
    var p = plans[gradeKeyOf_(o)] || {};
    var names = Object.keys(p);
    o.plan = names.length ? names : Object.keys(o.subjects).filter(function (n) {
      return !o.subjects[n].outside;
    });
  });

  var ds = { rows: rows };
  if (cache) {
    try { cache.put('ds', JSON.stringify(ds), CONFIG.CACHE_SECONDS); } catch (err) {}
  }
  return ds;
}

function schoolInfo_() {
  var ss = book_();
  var sh = ss.getSheetByName(CONFIG.SCHOOL_SHEET);
  if (!sh) return {};
  var values = sh.getDataRange().getValues();
  var map = {
    'المديرية': 'ministry', 'الإدارة': 'department', 'الادارة': 'department',
    'اسم المدرسة': 'name', 'المدرسة': 'name',
    'رئيس الكنترول': 'control', 'وكيل المدرسة': 'deputy',
    'مدير المدرسة': 'principal', 'الفصل الدراسي': 'term'
  };
  var info = {};
  for (var i = 0; i < values.length; i++) {
    var k = map[clean_(values[i][0])];
    var v = clean_(values[i][1]);
    if (k && v) info[k] = v;
  }
  return info;
}

/* =======================  خريطة الأعمدة  ======================= */

/* بيقرا العناوين من الشيت نفسه (مش من أماكن الأعمدة)، عشان لو
   اتضاف عمود أو اتغير ترتيبها الصفحة تفضل شغالة. */
function buildMap_(values) {
  var headerRow = -1;
  for (var i = 0; i < Math.min(values.length, 10); i++) {
    var row = values[i].map(clean_);
    var hasName = false, hasSeat = false;
    for (var j = 0; j < row.length; j++) {
      if (/اسم/.test(row[j])) hasName = true;
      if (/جلوس/.test(row[j])) hasSeat = true;
    }
    if (hasName && hasSeat) { headerRow = i; break; }
  }
  if (headerRow < 0) throw new Error('مش لاقي صف العناوين (اسم التلميذ / رقم الجلوس) في الشيت');

  var subRow = -1;
  for (var r = headerRow + 1; r < Math.min(headerRow + 4, values.length); r++) {
    var sub = values[r].map(clean_);
    for (var c = 0; c < sub.length; c++) {
      if (sub[c] === 'المجموع' || sub[c] === 'التقدير' || /اجتاز/.test(sub[c])) { subRow = r; break; }
    }
    if (subRow >= 0) break;
  }

  var width = 0;
  var lastRow = (subRow >= 0 ? subRow : headerRow);
  for (var w = headerRow; w <= lastRow && w < values.length; w++) {
    width = Math.max(width, values[w].length);
  }

  /* عنوان المجموعة (مواد اساسية تضاف / لا تضاف) بيتكرر على الأعمدة اللي تحته */
  var group = [], lastGroup = '';
  for (var g = 0; g < width; g++) {
    var gv = clean_(values[headerRow][g]);
    if (gv) lastGroup = gv;
    group.push(lastGroup);
  }

  /* اسم المادة من الصف اللي بين العناوين وصف المجموع/التقدير */
  var names = [], types = [];
  for (var n = 0; n < width; n++) {
    var nm = '';
    for (var r2 = headerRow + 1; r2 < (subRow >= 0 ? subRow : headerRow + 1); r2++) {
      var v2 = clean_(values[r2] && values[r2][n]);
      if (v2) nm = v2;
    }
    names.push(nm);
    types.push(subRow >= 0 ? clean_(values[subRow] && values[subRow][n]) : '');
  }

  var labels = [];
  for (var k = 0; k < width; k++) {
    var parts = [];
    if (names[k] && types[k]) {
      if (group[k]) parts.push(group[k]);
      parts.push(names[k], types[k]);
    } else if (types[k]) {
      parts.push(types[k]);
    } else if (group[k]) {
      parts.push(group[k]);
    }
    labels.push(parts.join(' ').replace(/\s+/g, ' ').trim());
  }

  var map = { subjects: [], name: -1, seat: -1, klass: -1, sheetResult: -1, total: -1, totalGrade: -1, totalAct: -1, att: -1, overallGrade: -1 };
  var section = 'in', sawSection = false;
  for (var x = 0; x < labels.length; x++) {
    var L = labels[x];
    if (!L) continue;
    if (/لا\s*تضاف\s*للمجموع/.test(L)) { section = 'out'; sawSection = true; }
    else if (/تضاف\s*للمجموع/.test(L)) { section = 'in'; sawSection = true; }

    if (/اسم/.test(L) && map.name < 0) { map.name = x; continue; }
    if (/جلوس/.test(L) && map.seat < 0) { map.seat = x; continue; }
    if (/^الصف$|^الصف\s/.test(L) && map.klass < 0) { map.klass = x; continue; }
    if (/نتيجة\s*التلميذ/.test(L) && map.sheetResult < 0) { map.sheetResult = x; continue; }
    if (/المجموع\s*الكلى|المجموع\s*الكلي/.test(L) && map.total < 0) { map.total = x; continue; }
    if (/التقدير\s*العام/.test(L) && map.totalGrade < 0) { map.totalGrade = x; map.overallGrade = x; continue; }
    if (/الإجراء\s*العام/.test(L) && map.totalAct < 0) { map.totalAct = x; continue; }
    if (/حضور/.test(L) && map.att < 0) { map.att = x; continue; }

    if (/المجموع$/.test(L) || /اجتاز/.test(L)) {
      var name = L.replace(/^مواد\s*اساسية\s*(لا\s*)?تضاف\s*للمجموع\s*/, '')
                  .replace(/\s*المجموع$/, '')
                  .replace(/\s*اجتاز\/لم\s*يجتز$/, '')
                  .trim();
      if (name) {
        var gIdx = -1;
        for (var y = x + 1; y < Math.min(x + 3, labels.length); y++) {
          if (clean_(labels[y]) === 'التقدير') { gIdx = y; break; }
        }
        map.subjects.push({ idx: x, gradeIdx: gIdx, name: name, kind: /اجتاز/.test(L) ? 'passfail' : 'mark', section: section });
      }
    }
  }

  /* ---- اللي بيحدد مادة بتضاف للمجموع ولا لأ: عنوان المجموعة في الشيت ----
     فيه مجموعات مكتوبة (تضاف / لا تضاف) → بنمشي عليها زي ما هي.
     مفيش مجموعات خالص → الافتراضي: الدين والتوكاتسو وICT بره المجموع. */
  map.subjects.forEach(function (s) {
    var key = subjKey_(s.name);
    if (sawSection) s.outside = (s.section === 'out');
    else s.outside = (['re', 'to', 'ic'].indexOf(key) >= 0);
  });

  /* ---- سطر اختياري «النهاية العظمى» ----
     لو موجود، كل مادة بتاخد نهايتها العظمى من تحت عمودها. */
  var headEnd = (subRow >= 0 ? subRow : headerRow);
  var maxRow = -1;
  for (var mr = headEnd + 1; mr < Math.min(headEnd + 4, values.length); mr++) {
    var rowVals = values[mr] || [];
    var firstText = '';
    for (var fc = 0; fc < rowVals.length; fc++) {
      if (clean_(rowVals[fc]) !== '') { firstText = clean_(rowVals[fc]); break; }
    }
    if (/النهاية\s*العظمى|الدرجة\s*العظمى|^من$/.test(firstText)) { maxRow = mr; break; }
  }
  map.subjects.forEach(function (s) {
    var mv = (maxRow >= 0) ? toNum_(values[maxRow][s.idx]) : null;
    s.max = (mv !== null && mv > 0) ? mv : CONFIG.DEFAULT_MAX;
  });

  map.firstDataRow = Math.max(headEnd + 1, maxRow + 1);
  return map;
}

function rowObject_(cells, map) {
  function at(i) { return (i >= 0 && i < cells.length) ? cells[i] : null; }
  var o = {
    name: clean_(at(map.name)),
    seat: toAscii_(clean_(at(map.seat))).replace(/\.0+$/, ''),
    klass: clean_(at(map.klass)),
    sheetResult: clean_(at(map.sheetResult)),
    att: toNum_(at(map.att)),
    overallGrade: (map.overallGrade >= 0 ? clean_(at(map.overallGrade)) : ''),
    subjects: {}
  };
  map.subjects.forEach(function (s) {
    var v = at(s.idx);
    var gv = (s.gradeIdx >= 0) ? at(s.gradeIdx) : null;
    var absent = isAbsent_(v) || (clean_(v) === '' && isAbsent_(gv));
    o.subjects[s.name] = {
      name: s.name, key: subjKey_(s.name), outside: s.outside, kind: s.kind,
      max: s.max, raw: (v === '' ? null : v), num: toNum_(v), absent: absent
    };
  });
  return o;
}

/* =======================  البحث  ======================= */

function search_(p) {
  var ds = dataset_();
  var type = (String(p.type || '') === 'seat') ? 'seat' : 'name';
  var q = clean_(p.q);
  if (!q) return { ok: true, rows: [], ranks: [], count: 0 };
  var exact = String(p.exact || '') === '1';
  var found = [];

  if (type === 'seat') {
    var sq = toAscii_(q).replace(/\s/g, '').replace(/\.0+$/, '');
    found = ds.rows.filter(function (o) {
      return o.seat && o.seat.replace(/\s/g, '') === sq;
    });
  } else {
    var nq = normName_(q);
    found = ds.rows.filter(function (o) {
      var n = normName_(o.name);
      if (!n) return false;
      return exact ? (n === nq) : (n.indexOf(nq) >= 0);
    });
  }

  var total = found.length;
  if (found.length > CONFIG.MAX_RESULTS) found = found.slice(0, CONFIG.MAX_RESULTS);
  var byGrade = buildRank_(ds.rows);
  var ranks = found.map(function (o) { return rankFor_(o, byGrade); });
  return { ok: true, rows: found, ranks: ranks, count: total };
}

function suggest_(q) {
  var ds = dataset_();
  q = clean_(q || '');
  if (!q) return [];
  var nq = normName_(q), seen = {}, list = [];
  ds.rows.forEach(function (o) {
    if (!o.name) return;
    if (normName_(o.name).indexOf(nq) < 0) return;
    var k = o.name + '|' + o.seat;
    if (seen[k]) return;
    seen[k] = 1;
    list.push({ name: o.name, klass: o.klass, seat: o.seat });
  });
  return list.slice(0, CONFIG.MAX_SUGGEST);
}

/* =======================  الترتيب  ======================= */
/* نفس قواعد index.html: الترتيب جوه الصف الدراسي بالنسبة،
   واللي ناقص رصد أو غايب في مادة مابيدخلش الترتيب. */

function buildRank_(rows) {
  var byGrade = {};
  rows.forEach(function (o) {
    var k = gradeKeyOf_(o);
    var e = byGrade[k] || (byGrade[k] = { size: 0, list: [] });
    e.size++;
    var c = calcPct_(o);
    if (c.complete && !c.anyAbsent) e.list.push({ o: o, pct: c.pct });
  });
  Object.keys(byGrade).forEach(function (k) {
    var e = byGrade[k], rank = 0, prev = null;
    e.list.sort(function (a, b) { return b.pct - a.pct; });
    e.list.forEach(function (x, i) {
      if (prev === null || Math.abs(x.pct - prev) > 1e-9) { rank = i + 1; prev = x.pct; }
      x.rank = rank;
    });
    var cnt = {};
    e.list.forEach(function (x) { cnt[x.rank] = (cnt[x.rank] || 0) + 1; });
    e.list.forEach(function (x) { x.tied = cnt[x.rank] > 1; });
  });
  return byGrade;
}

function rankFor_(o, byGrade) {
  var e = byGrade[gradeKeyOf_(o)];
  if (!e) return { state: 'none', size: 0, ranked: 0 };
  var c = calcPct_(o);
  if (!c.complete) return { state: 'incomplete', size: e.size, ranked: e.list.length };
  if (c.anyAbsent) return { state: 'absent', size: e.size, ranked: e.list.length };
  var hit = e.list.filter(function (x) { return x.o === o; })[0];
  if (!hit) {
    hit = e.list.filter(function (x) { return x.o.name === o.name && x.o.seat === o.seat; })[0];
  }
  if (!hit) return { state: 'notfound', size: e.size, ranked: e.list.length };
  return { state: 'ranked', rank: hit.rank, tied: !!hit.tied, size: e.size, ranked: e.list.length };
}

function inPlan_(o, name) {
  if (!o.plan || !o.plan.length) return true;
  return o.plan.indexOf(name) >= 0;
}

function calcPct_(o) {
  var all = Object.keys(o.subjects).map(function (n) { return o.subjects[n]; });
  var planned = all.filter(function (s) { return !s.outside && inPlan_(o, s.name); });
  var filled = planned.filter(function (s) { return s.absent || s.num !== null; });
  var missing = planned.length - filled.length;

  if (!planned.some(function (s) { return s.num !== null; }) && isAbsent_(o.overallGrade)) {
    planned.forEach(function (s) { s.absent = true; });
    filled = planned.slice();
    missing = 0;
  }

  var total = 0, max = 0, anyAbsent = false;
  filled.forEach(function (s) {
    max += (s.max > 0 ? s.max : CONFIG.DEFAULT_MAX);
    if (s.absent) anyAbsent = true;
    else total += s.num;
  });
  var complete = filled.length > 0 && missing === 0;
  return { complete: complete, anyAbsent: anyAbsent, pct: (complete && max) ? total / max * 100 : null };
}

/* =======================  أدوات  ======================= */

function subjKey_(name) {
  var n = String(name || '').replace(/[\u0640\u064B-\u0652]/g, '');
  if (/عرب/.test(n)) return 'ar';
  if (/رياض/.test(n)) return 'ma';
  if (/انجليز|إنجليز|انجلش|إنجلش/.test(n)) return 'en';
  if (/علوم/.test(n)) return 'sc';
  if (/دراس/.test(n)) return 'so';
  if (/دين/.test(n)) return 're';
  if (/توكاتسو/.test(n)) return 'to';
  if (/ict|تكنولوجيا/i.test(n)) return 'ic';
  return 'x:' + n;
}

function gradeNo_(k) {
  var g = String(k || '');
  if (/الاول|الأول/.test(g)) return 1;
  if (/الثانى|الثاني/.test(g)) return 2;
  if (/الثالث/.test(g)) return 3;
  if (/الرابع/.test(g)) return 4;
  if (/الخامس/.test(g)) return 5;
  if (/السادس/.test(g)) return 6;
  return 0;
}

function gradeKeyOf_(o) {
  var n = gradeNo_(o.klass);
  return n ? ('g' + n) : ('x' + normName_(o.klass));
}

function clean_(v) {
  return String(v == null ? '' : v).replace(/[\u200e\u200f]/g, '').trim();
}

function toAscii_(s) {
  return String(s || '')
    .replace(/[\u0660-\u0669]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); })
    .replace(/[\u06F0-\u06F9]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); });
}

function isAbsent_(v) {
  var s = clean_(v);
  return s === 'غ' || s === 'غائب' || s === 'غايب';
}

function toNum_(v) {
  if (v === null || v === undefined) return null;
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var s = toAscii_(clean_(v)).replace(/%/g, '').replace(/,/g, '.').replace(/\s/g, '');
  if (s === '' || s === '-' || s === '—') return null;
  if (!/^-?\d+(\.\d+)?$/.test(s)) return null;
  return parseFloat(s);
}

function normName_(s) {
  return clean_(s)
    .replace(/[\u064B-\u0652\u0670]/g, '')
    .replace(/[أإآ]/g, 'ا')
    .replace(/ى/g, 'ي')
    .replace(/ة/g, 'ه')
    .replace(/\s+/g, ' ');
}
