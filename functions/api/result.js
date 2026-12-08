import DATA from '../_data.js';

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
  "Access-Control-Max-Age": "86400"
};

const enc = new TextEncoder();
const dec = new TextDecoder();

function json(body, status) {
  return new Response(JSON.stringify(body), {
    status: status || 200,
    headers: Object.assign({
      "Content-Type": "application/json; charset=utf-8",
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff"
    }, CORS)
  });
}

function clean(v){ return String(v == null ? "" : v).replace(/[\u200e\u200f]/g, "").trim(); }
function normName(s){
  return clean(s).replace(/[\u064B-\u0652\u0670]/g,"").replace(/[أإآ]/g,"ا").replace(/ى/g,"ي").replace(/ة/g,"ه").replace(/\s+/g," ");
}
function seatKeyOf(v){
  const s = clean(v)
    .replace(/[\u0660-\u0669]/g, d => String(d.charCodeAt(0) - 0x0660))
    .replace(/[\u06F0-\u06F9]/g, d => String(d.charCodeAt(0) - 0x06F0))
    .replace(/\s/g, "").replace(/\.0+$/, "");
  if (!/^\d+$/.test(s)) return "";
  return String(parseInt(s, 10));
}
const hex = (u8) => Array.from(u8).map(b => b.toString(16).padStart(2, "0")).join("");

async function sha256(str){
  return new Uint8Array(await crypto.subtle.digest("SHA-256", enc.encode(str)));
}
function unb64(s){
  const bin = atob(s);
  const u8 = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
  return u8;
}
async function open(blob, seed){
  const base = await crypto.subtle.importKey("raw", seed, "HKDF", false, ["deriveBits"]);
  const bits = await crypto.subtle.deriveBits({ name: "HKDF", hash: "SHA-256", salt: unb64(blob.s), info: enc.encode("school-results") }, base, 256);
  const key = await crypto.subtle.importKey("raw", bits, "AES-GCM", false, ["decrypt"]);
  const pt = await crypto.subtle.decrypt({ name: "AES-GCM", iv: unb64(blob.i) }, key, unb64(blob.b));
  return JSON.parse(dec.decode(pt));
}

const HITS = new Map();
function tooMany(ip){
  const now = Date.now(), win = 60000, max = 60;
  const rec = HITS.get(ip);
  if (!rec || now - rec.t > win) HITS.set(ip, { t: now, n: 1 });
  else rec.n++;
  if (HITS.size > 5000) { for (const [k, v] of HITS) if (now - v.t > win) HITS.delete(k); }
  const cur = HITS.get(ip);
  return cur && cur.n > max;
}

export async function onRequestOptions(){
  return new Response(null, { status: 204, headers: CORS });
}

export async function onRequestGet(context){
  const url = new URL(context.request.url);
  const ip = context.request.headers.get("cf-connecting-ip") || "unknown";
  if (tooMany(ip)) return json({ status: "error", error: "rate_limited" }, 429);

  const by = (url.searchParams.get("by") || "name").toLowerCase();
  const q = (url.searchParams.get("q") || "").trim();
  if (!q) return json({ status: "error", error: "empty" }, 400);

  if (by === "seat"){
    const seat = seatKeyOf(q);
    if (!seat) return json({ status: "none", count: 0, updatedAt: DATA.updatedAt });
    const rec = DATA.records.find(r => r.st === seat);
    if (!rec || !rec.sk) return json({ status: "none", count: 0, updatedAt: DATA.updatedAt });
    const row = await open(rec.sk, await sha256("seat|" + seat));
    return json({ status: "ok", count: 1, updatedAt: DATA.updatedAt, rows: [Object.assign({}, row, { rank: rec.rk })] });
  }

  const full = normName(q);
  const compact = full.replace(/\s+/g, "");
  if (compact.length < 4) return json({ status: "error", error: "short" }, 400);

  const seed = await sha256(compact);
  const keys = [hex(await sha256(full)), hex(seed)];

  for (const rec of DATA.records){
    if (rec.h.indexOf(keys[0]) >= 0 || rec.h.indexOf(keys[1]) >= 0){
      const row = await open(rec, seed);
      return json({ status: "ok", count: 1, updatedAt: DATA.updatedAt, rows: [Object.assign({}, row, { rank: rec.rk })] });
    }
  }
  return json({ status: "none", count: 0, updatedAt: DATA.updatedAt });
}
