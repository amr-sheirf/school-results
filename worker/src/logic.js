/* ===== نتيجة التلميذ: نفس قواعد الصفحة (منقولة حرفيًا) ===== */

export const SCALE = [
  { min: 85, label: "ممتاز",    act: "أنشطة إثرائية" },
  { min: 75, label: "جيد جدًا", act: "رعاية وتحفيز" },
  { min: 65, label: "جيد",      act: "رفع كفاءة" },
  { min: 50, label: "مقبول",    act: "رفع مستوى" },
  { min: 0,  label: "ضعيف",     act: "أنشطة علاجية" }
];

export function minFor(name){ return /دين/.test(String(name||"")) ? 70 : 50; }

export function planFor(grade){
  var g = String(grade||"");
  if (/الاول|الأول|الثانى|الثاني|الثالث/.test(g)) return { level:"low",  counted:["ar","ma","en"], name:"الصفوف الأول والثاني والثالث" };
  if (/الرابع|الخامس|السادس/.test(g))            return { level:"high", counted:["ar","ma","en","sc","so"], name:"الصفوف الرابع والخامس والسادس" };
  return { level:"unknown", counted:["ar","ma","en","sc","so"], name:"صف غير محدد" };
}

export function subjKey(name){
  var n = String(name||"").replace(/[\u0640\u064B-\u0652]/g,"");
  if (/عرب/.test(n)) return "ar";
  if (/رياض/.test(n)) return "ma";
  if (/انجليز|إنجليز|انجلش|إنجلش/.test(n)) return "en";
  if (/علوم/.test(n)) return "sc";
  if (/دراس/.test(n)) return "so";
  if (/دين/.test(n)) return "re";
  if (/توكاتسو/.test(n)) return "to";
  if (/ict|تكنولوجيا/i.test(n)) return "ic";
  return "x:" + n;
}

export function clean(v){ return String(v==null?"":v).replace(/[\u200e\u200f]/g,"").trim(); }
export function isAbsent(v){ var s = clean(v); return s === "غ" || s === "غائب" || s === "غايب"; }
export function toAscii(s){
  return String(s||"").replace(/[\u0660-\u0669]/g,function(d){return String(d.charCodeAt(0)-0x0660);})
                      .replace(/[\u06F0-\u06F9]/g,function(d){return String(d.charCodeAt(0)-0x06F0);});
}
export function toNum(v){
  if (v === null || v === undefined) return null;
  if (typeof v === "number") return isFinite(v) ? v : null;
  var s = toAscii(clean(v)).replace(/%/g,"").replace(/,/g,".").replace(/\s/g,"");
  if (s === "" || s === "-" || s === "—") return null;
  if (!/^-?\d+(\.\d+)?$/.test(s)) return null;
  return parseFloat(s);
}
export function band(pct){ for (var i=0;i<SCALE.length;i++) if (pct + 1e-9 >= SCALE[i].min) return SCALE[i]; return SCALE[SCALE.length-1]; }
export function bandLabel(pct){ return (pct===null||!isFinite(pct)) ? "" : band(pct).label; }
export function bandAct(pct){ return (pct===null||!isFinite(pct)) ? "" : band(pct).act; }
export function normName(s){
  return clean(s).replace(/[\u064B-\u0652\u0670]/g,"").replace(/[أإآ]/g,"ا").replace(/ى/g,"ي").replace(/ة/g,"ه").replace(/\s+/g," ");
}
export function gradeNo(k){
  var g = String(k || "");
  if (/الاول|الأول/.test(g)) return 1;
  if (/الثانى|الثاني/.test(g)) return 2;
  if (/الثالث/.test(g)) return 3;
  if (/الرابع/.test(g)) return 4;
  if (/الخامس/.test(g)) return 5;
  if (/السادس/.test(g)) return 6;
  return 0;
}
export function gradeKeyOf(o){
  var n = gradeNo(o.klass);
  return n ? ("g" + n) : ("x" + normName(o.klass));
}

/* ---- الحساب ---- */
export function calc(o){
  var plan = planFor(o.klass);
  var all = Object.keys(o.subjects).map(function(n){ return o.subjects[n]; });

  var planned = all.filter(function(s){ return plan.counted.indexOf(s.key) >= 0; });
  var filled  = planned.filter(function(s){ return s.absent || s.num !== null; });
  var missing = planned.length - filled.length;

  var others = all.filter(function(s){
    if (plan.counted.indexOf(s.key) >= 0) return false;
    return s.absent || s.num !== null || clean(s.raw) !== "";
  });

  if (!planned.some(function(s){ return s.num !== null; }) && isAbsent(o.overallGrade)) {
    planned.forEach(function(s){ s.absent = true; });
    filled = planned.slice();
    missing = 0;
  }

  var total = 0, max = 0, fails = [], rows = [], absentCount = 0;
  filled.forEach(function(s){
    var min = minFor(s.name), pass = null, status = "";
    max += 100;
    if (s.absent) { status = "غايب"; absentCount++; }
    else {
      pass = s.num + 1e-9 >= min;
      status = pass ? "ناجح" : "دون المستوى";
      if (!pass) fails.push(s.name);
      total += s.num;
    }
    rows.push({ s:s, min:min, pass:pass, status:status });
  });

  var complete = rows.length > 0 && missing === 0;
  var pct = complete && max ? total / max * 100 : null;
  var result;
  if (!complete) result = "غير مكتمل";
  else if (absentCount === rows.length) result = "غايب";
  else if (pct + 1e-9 < 50) result = "برنامج علاجي";
  else result = "ناجح";

  var attFail = false;
  if (o.att !== null && o.att + 1e-9 < 70 && result === "ناجح") { result = "راسب بسبب نسبة الحضور"; attFail = true; }

  return { plan:plan, rows:rows, others:others, total:total, max:max, pct:pct,
           grade: complete ? bandLabel(pct) : "", act: complete ? bandAct(pct) : "",
           result:result, fails:fails, missing:missing, complete:complete,
           allAbsent: complete && absentCount === rows.length,
           att:o.att, attFail:attFail };
}

/* ---- الترتيب على مستوى الصف ---- */
export function buildRanking(ROWS){
  var RANK = {};
  (ROWS || []).forEach(function(o){
    var k = gradeKeyOf(o);
    var e = RANK[k] || (RANK[k] = { size:0, list:[] });
    e.size++;
    var c = calc(o);
    var anyAbsent = c.rows.some(function(r){ return r.s.absent; });
    if (c.complete && !anyAbsent) e.list.push({ o:o, pct:c.pct, name:o.name, seat:o.seat });
  });
  Object.keys(RANK).forEach(function(k){
    var e = RANK[k], rank = 0, prev = null;
    e.list.sort(function(a, b){ return b.pct - a.pct; });
    e.list.forEach(function(x, i){
      if (prev === null || Math.abs(x.pct - prev) > 1e-9) { rank = i + 1; prev = x.pct; }
      x.rank = rank;
    });
    var cnt = {};
    e.list.forEach(function(x){ cnt[x.rank] = (cnt[x.rank] || 0) + 1; });
    e.list.forEach(function(x){ x.tied = cnt[x.rank] > 1; });
  });
  return RANK;
}

export function rankFor(RANK, o){
  var e = RANK[gradeKeyOf(o)];
  if (!e) return { state:"none", size:0, ranked:0 };
  var c = calc(o);
  var anyAbsent = c.rows.some(function(r){ return r.s.absent; });
  if (!c.complete) return { state:"incomplete", missing:c.missing, size:e.size, ranked:e.list.length };
  if (anyAbsent) return { state: c.allAbsent ? "absent-all" : "absent-some", size:e.size, ranked:e.list.length };
  var hit = e.list.filter(function(x){ return x.o === o; })[0];
  if (!hit) hit = e.list.filter(function(x){ return x.name === o.name && x.seat === o.seat; })[0];
  return hit ? { state:"ranked", rank:hit.rank, tied:!!hit.tied, size:e.size, ranked:e.list.length }
             : { state:"notfound", size:e.size, ranked:e.list.length };
}

/* ---- البحث ---- */
export function seatKey(v){
  return toAscii(clean(v)).replace(/\.0+$/,"").replace(/\s/g,"");
}

export function search(ROWS, by, q){
  if (by === "seat") {
    var k = seatKey(q);
    if (!k) return [];
    return ROWS.filter(function(o){ return o.seat && seatKey(o.seat) === k; });
  }
  var nq = normName(q);
  if (!nq) return [];
  return ROWS.filter(function(o){ return o.name && normName(o.name).indexOf(nq) >= 0; });
}
