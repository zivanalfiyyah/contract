// Audit carry-over approval (API nyata + Postgres uji). Jalankan via run-it.sh AUDIT=1
import { client } from "./it-lib.mjs";
let fails = 0, n = 0;
const ok = (c, msg, extra) => { n++; if (c) console.log("ok   :", msg); else { fails++; console.log("GAGAL:", msg, extra !== undefined ? JSON.stringify(extra).slice(0, 500) : ""); } };
const legal = client(); await legal.login("legal@semesta.co", "Legal#2026");
const A = client(); await A.login("manager@semesta.co", "Manager#2026");   // usr-manager
const B = client(); await B.login("rina@semesta.co", "Review2#2026");       // usr-rev2
const CL = () => ([
  { id: "c1", title: "Kerahasiaan", content: "Para pihak wajib menjaga kerahasiaan informasi." },
  { id: "c2", title: "Pembayaran", content: "Pihak B membayar paling lambat 30 hari sejak tagihan diterima." },
  { id: "c3", title: "Transportasi", content: "Pihak A wajib menyediakan layanan transportasi." },
]);
const create = async (title) => (await legal.post("/api/contracts", { title, party1Name: "PT A", party2Name: "PT Mitra", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-12-01", endDate: "2027-12-01", clauses: CL(), variables: {} })).data.contract;
const get = async (id) => { const r = (await legal.get(`/api/contracts/${id}`)).data; return r.contract || r; };
const keys = async (id) => Object.fromEntries((await legal.get(`/api/contracts/${id}/review-sections`)).data.sections.map((s) => [s.title, s.key]));
const editClause = async (id, cid, content) => { const c = await get(id); return legal.put(`/api/contracts/${id}`, { ...c, clauses: c.clauses.map((x) => x.id === cid ? { ...x, content } : x) }); };
const reqRevision = async (who, id, cid, quote, repl) => {
  const c = await get(id); const cl = c.clauses.find((x) => x.id === cid); const start = cl.content.indexOf(quote);
  const s = await who.post(`/api/contracts/${id}/comments`, { clauseId: cid, clauseTitle: cl.title, text: "revisi", clauseMarkup: true, kind: "replace", replacement: repl, anchor: { start, end: start + quote.length, quote } });
  const r = await who.post(`/api/contracts/${id}/approval-decision`, { decision: "rejected", comment: "revisi" });
  return { sugId: s.data.comment?.id || s.data.id, r };
};
const applySuggestion = async (id, sugId, cid, from, to) => { const c = await get(id); const cl = c.clauses.find((x) => x.id === cid); await editClause(id, cid, cl.content.replace(from, to)); return legal.put(`/api/contracts/${id}/comments/${sugId}`, { status: "accepted" }); };
const steps = (c) => (c.approvalSteps || []).map((s) => `${s.approverId}:${s.decision}${s.carriedOver ? "(carry)" : ""}`).join(" ");

// ---- 1. Cakupan: revisi di luar cakupan A → A tetap; revisi di dalam cakupan A → A ulang ----
{
  const c = await create("Audit cakupan"); const k = await keys(c.id);
  await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"], scopes: { "usr-manager": [k["Kerahasiaan"]], "usr-rev2": [k["Pembayaran"]] } });
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const { sugId } = await reqRevision(B, c.id, "c2", "30", "14");
  await applySuggestion(c.id, sugId, "c2", "30", "14");
  const r2 = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(steps(r2.data.contract) === "usr-manager:approved(carry) usr-rev2:pending", "1a revisi di luar cakupan A → approval A tetap berlaku, B ulang", steps(r2.data.contract));
  await B.post(`/api/contracts/${c.id}/comments`, { clauseId: "c1", clauseTitle: "Kerahasiaan", text: "ubah", clauseMarkup: true, kind: "replace", replacement: "rahasia", anchor: { start: 38, end: 47, quote: "informasi" } });
  const cc = await get(c.id); const sug = (await legal.get(`/api/contracts/${c.id}/comments`)).data;
  const sid = (Array.isArray(sug) ? sug : sug.comments || []).find((x) => x.replacement === "rahasia")?.id;
  await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "rejected", comment: "ubah c1" });
  await applySuggestion(c.id, sid, "c1", "informasi", "rahasia");
  const r3 = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(steps(r3.data.contract) === "usr-manager:pending usr-rev2:pending", "1b revisi di DALAM cakupan A → A wajib review ulang", steps(r3.data.contract));
}

// ---- 2. Nomor/posisi pasal saja yang berubah ----
{
  const c = await create("Audit posisi"); const k = await keys(c.id);
  await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"], scopes: { "usr-manager": [k["Transportasi"]] } });
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "rejected", comment: "urutan pasal" });
  const cur = await get(c.id);
  // pindahkan Transportasi ke posisi pertama tanpa mengubah teks
  const reordered = [cur.clauses[2], cur.clauses[0], cur.clauses[1]].map((x, i) => ({ ...x, order: i }));
  const put = await legal.put(`/api/contracts/${c.id}`, { ...cur, clauses: reordered });
  const r = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(put.status === 200 && r.data.contract.approvalSteps[0].carriedOver, "2a pasal dalam cakupan A hanya pindah posisi/nomor → A tetap berlaku", steps(r.data.contract));
}
{
  const c = await create("Audit posisi seluruh dokumen");
  await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "rejected", comment: "urutan pasal" });
  const cur = await get(c.id);
  const reordered = [cur.clauses[2], cur.clauses[0], cur.clauses[1]].map((x, i) => ({ ...x, order: i }));
  await legal.put(`/api/contracts/${c.id}`, { ...cur, clauses: reordered });
  const r = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(r.data.contract.approvalSteps[0].carriedOver, "2b reviewer seluruh dokumen: hanya posisi pasal berubah (teks sama) → A tetap berlaku", steps(r.data.contract));
}

// ---- 3. Perubahan isi di tengah ronde (setelah A menyetujui, sebelum B memutuskan) ----
{
  const c = await create("Audit tengah ronde"); const k = await keys(c.id);
  await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"], scopes: { "usr-manager": [k["Kerahasiaan"]] } });
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const ed = await editClause(c.id, "c1", "Para pihak boleh membuka informasi.");
  const c1now = (await get(c.id)).clauses.find((x) => x.id === "c1").content;
  ok(c1now === "Para pihak wajib menjaga kerahasiaan informasi.", "3a pasal terkunci selama Review Internal: edit langsung tidak mengubah isi", { status: ed.status, c1now });
  // Legal menambahkan usulan ganti di cakupan A saat giliran B → B tidak bisa Disetujui; harus Minta Revisi.
  await legal.post(`/api/contracts/${c.id}/comments`, { clauseId: "c1", clauseTitle: "Kerahasiaan", text: "ubah", clauseMarkup: true, kind: "replace", replacement: "data", anchor: { start: 38, end: 47, quote: "informasi" } });
  const bs = await B.get(`/api/contracts/${c.id}/review-session`);
  const fin = await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  ok(bs.data.canApprove === false && fin.status === 409, "3b usulan perubahan masuk di tengah ronde → reviewer berikutnya tidak bisa Disetujui (approval A tidak lolos diam-diam)", { gate: bs.data, fin: fin.status });
  const rj = await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "rejected", comment: "ada usulan baru" });
  const sid = ((await legal.get(`/api/contracts/${c.id}/comments`)).data.comments || (await legal.get(`/api/contracts/${c.id}/comments`)).data).find((x) => x.replacement === "data")?.id;
  await applySuggestion(c.id, sid, "c1", "informasi", "data");
  const r = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(rj.status === 200 && steps(r.data.contract) === "usr-manager:pending usr-rev2:pending", "3c setelah revisi, A (cakupannya berubah) wajib review ulang", steps(r.data.contract || {}));
}

// ---- 4. Revisi eksternal ----
async function toExternal(c, scopes) {
  await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"], scopes });
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const en = await legal.post(`/api/contracts/${c.id}/external-review/enable`, {});
  const tok = en.data.token || en.data.contract?.externalReviewToken; const code = en.data.accessCode || en.data.code;
  const g = client(); await g.post(`/api/external-review/${tok}/unlock`, { code });
  return { tok, g, en };
}
{
  // 4a: eksternal mengusulkan perubahan di cakupan A, usulan diterima → A ulang; B (cakupan lain) tetap
  const c = await create("Audit eksternal diterima"); const k = await keys(c.id);
  const { tok, g, en } = await toExternal(c, { "usr-manager": [k["Kerahasiaan"]], "usr-rev2": [k["Pembayaran"]] });
  const ec = await g.post(`/api/external-review/${tok}/comments`, { name: "Tamu", clauseId: "c1", clauseTitle: "Kerahasiaan", text: "ubah", clauseMarkup: true, kind: "replace", replacement: "data", anchor: { start: 38, end: 47, quote: "informasi" } });
  const rr = await g.post(`/api/external-review/${tok}/request-revision`, { name: "Tamu", note: "mohon ubah" });
  const sid = ec.data.comment?.id || ec.data.id;
  await applySuggestion(c.id, sid, "c1", "informasi", "data");
  const r = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(en.status === 200 && rr.status === 200 && steps(r.data.contract) === "usr-manager:pending usr-rev2:approved(carry)", "4a revisi eksternal di cakupan A (diterima) → A ulang, B tetap", { en: en.data?.error, ec: ec.data, rr: rr.data, steps: steps(r.data.contract || {}), err: r.data.error });
}
{
  // 4b: usulan eksternal di cakupan A BELUM diputuskan saat diajukan ulang → A tidak boleh carry
  const c = await create("Audit eksternal tertunda"); const k = await keys(c.id);
  const { tok, g } = await toExternal(c, { "usr-manager": [k["Kerahasiaan"]], "usr-rev2": [k["Pembayaran"]] });
  await g.post(`/api/external-review/${tok}/comments`, { name: "Tamu", clauseId: "c1", clauseTitle: "Kerahasiaan", text: "ubah", clauseMarkup: true, kind: "replace", replacement: "data", anchor: { start: 38, end: 47, quote: "informasi" } });
  await g.post(`/api/external-review/${tok}/request-revision`, { name: "Tamu", note: "mohon ubah" });
  const r = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(!(r.data.contract?.approvalSteps || [])[0]?.carriedOver, "4b usulan eksternal tertunda di cakupan A → approval A tidak dibawa", steps(r.data.contract || {}));
}
{
  // 4c: usulan eksternal DITOLAK → isi sama → A & B boleh carry (minimal 1 tetap ditinjau)
  const c = await create("Audit eksternal ditolak"); const k = await keys(c.id);
  const { tok, g } = await toExternal(c, { "usr-manager": [k["Kerahasiaan"]], "usr-rev2": [k["Pembayaran"]] });
  const ec = await g.post(`/api/external-review/${tok}/comments`, { name: "Tamu", clauseId: "c1", clauseTitle: "Kerahasiaan", text: "ubah", clauseMarkup: true, kind: "replace", replacement: "data", anchor: { start: 38, end: 47, quote: "informasi" } });
  await g.post(`/api/external-review/${tok}/request-revision`, { name: "Tamu", note: "mohon ubah" });
  await legal.put(`/api/contracts/${c.id}/comments/${ec.data.comment?.id || ec.data.id}`, { status: "rejected" });
  const r = await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  ok(r.data.contract?.approvalSteps?.[0]?.carriedOver, "4c usulan eksternal ditolak (isi tidak berubah) → approval A tetap berlaku", steps(r.data.contract || {}));
}
console.log(`\n${n - fails}/${n} lulus`);
process.exit(fails ? 1 : 0);
