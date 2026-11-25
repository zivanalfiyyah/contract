export const BASE = process.env.IT_BASE || "http://localhost:3999";
export function client() {
  let cookie = "";
  const call = async (method, path, body, extraHeaders = {}) => {
    const r = await fetch(BASE + path, { method, headers: { "Content-Type": "application/json", ...(cookie ? { Cookie: cookie } : {}), ...extraHeaders }, body: body === undefined ? undefined : JSON.stringify(body), redirect: "manual" });
    const sc = r.headers.getSetCookie?.() || [];
    if (sc.length) cookie = [...new Set([...(cookie ? cookie.split("; ") : []), ...sc.map((x) => x.split(";")[0])])].join("; ");
    const ct = r.headers.get("content-type") || "";
    const data = ct.includes("json") ? await r.json() : Buffer.from(await r.arrayBuffer());
    return { status: r.status, data, headers: r.headers };
  };
  return { call, get: (p) => call("GET", p), post: (p, b) => call("POST", p, b ?? {}), put: (p, b) => call("PUT", p, b), login: async (email, password) => { const r = await call("POST", "/api/auth/login", { email, password }); if (r.status !== 200) throw new Error("login " + email + " " + JSON.stringify(r.data)); return r; } };
}
