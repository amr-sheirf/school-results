/* school-results API — a single student's result per query, never the whole sheet. */
const DATA = __DATA__;

const ROWS = DATA.rows;
const RANK = buildRanking(ROWS);
const UPDATED = DATA.updatedAt;

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
  "Access-Control-Max-Age": "86400"
};

function json(body, status){
  return new Response(JSON.stringify(body), {
    status: status || 200,
    headers: Object.assign({
      "Content-Type": "application/json; charset=utf-8",
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff"
    }, CORS)
  });
}

/* حد بسيط لعدد الطلبات لكل عنوان IP (لكل نسخة شغالة، مش حد صارم) */
const HITS = new Map();
function tooMany(ip){
  const now = Date.now();
  const win = 60000, max = 40;
  const rec = HITS.get(ip);
  if (!rec || now - rec.t > win) { HITS.set(ip, { t: now, n: 1 }); }
  else { rec.n++; }
  if (HITS.size > 5000) { for (const [k, v] of HITS) { if (now - v.t > win) HITS.delete(k); } }
  const cur = HITS.get(ip);
  return cur && cur.n > max;
}

export default {
  async fetch(request){
    const url = new URL(request.url);

    if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: CORS });

    if (url.pathname === "/api/health") {
      return json({ status: "ok", updatedAt: UPDATED, students: ROWS.length });
    }

    if (url.pathname !== "/api/result") {
      return json({ status: "error", error: "not_found" }, 404);
    }

    const ip = request.headers.get("cf-connecting-ip") || "unknown";
    if (tooMany(ip)) return json({ status: "error", error: "rate_limited" }, 429);

    const by = (url.searchParams.get("by") || "name").toLowerCase();
    const q = (url.searchParams.get("q") || "").trim();

    if (by !== "name") return json({ status: "error", error: "name_only" }, 400);
    if (!q) return json({ status: "error", error: "empty" }, 400);
    if (normName(q).replace(/\s/g, "").length < 4) return json({ status: "error", error: "short" }, 400);

    const hits = search(ROWS, "name", q);

    if (!hits.length) return json({ status: "none", count: 0, updatedAt: UPDATED });

    if (hits.length > 1) {
      return json({ status: "multiple", count: hits.length, updatedAt: UPDATED });
    }

    const row = hits[0];
    const out = Object.assign({}, row, { rank: rankFor(RANK, row) });
    return json({ status: "ok", count: 1, updatedAt: UPDATED, rows: [out] });
  }
};
