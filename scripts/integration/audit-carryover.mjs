// Audit approval MANDIRI (tanpa cakupan pasal) (API nyata + Postgres uji). Jalankan via run-it.sh AUDIT=1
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
const editClause = async (id, cid, content) => { const c = await get(id); return legal.put(`/api/contracts/${id}`, { ...c, clauses: c.clauses.map((x) => x.id === cid ? { ...x, content } : x) }); };
const reqRevision = async (who, id, cid, quote, repl) => {
  const c = await get(id); const cl = c.clauses.find((x) => x.id === cid); const start = cl.content.indexOf(quote);
  const s = await who.post(`/api/contracts/${id}/comments`, { clauseId: cid, clauseTitle: cl.title, text: "revisi", clauseMarkup: true, kind: "replace", replacement: repl, anchor: { start, end: start + quote.length, quote } });
  const r = await who.post(`/api/contracts/${id}/approval-decision`, { decision: "rejected", comment: "revisi" });
  return { sugId: s.data.comment?.id || s.data.id, r };
};
const applySuggestion = async (id, sugId, cid, from, to) => { const c = await get(id); const cl = c.clauses.find((x) => x.id === cid); await editClause(id, cid, cl.content.replace(from, to)); return legal.put(`/api/contracts/${id}/comments/${sugId}`, { status: "accepted" }); };
const steps = (c) => (c.approvalSteps || []).map((s) => `${s.approverId}:${s.decision}${s.carriedOver ? "(carry)" : ""}`).join(" ");

const submit = (id) => legal.post(`/api/contracts/${id}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
const resubmit = (id) => legal.post(`/api/contracts/${id}/submit-review`, {});

// ---- 1. Kasus nyata BP (A) & AE (B): tektok dengan A, lalu B minta revisi → TIDAK balik ke A ----
{
  const c = await create("Audit BP-AE");
  await submit(c.id);
  // Ronde 1: A minta revisi
  const r1 = await reqRevision(A, c.id, "c1", "informasi", "data");
  await applySuggestion(c.id, r1.sugId, "c1", "informasi", "data");
  let r = await resubmit(c.id);
  ok(steps(r.data.contract) === "usr-manager:pending usr-rev2:pending", "1a A minta revisi → A meninjau hasilnya (B belum pernah memutuskan)", steps(r.data.contract));
  // Ronde 2: A setuju, B minta revisi — revisinya bahkan menyentuh pasal yang tadi direvisi A
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const r2 = await reqRevision(B, c.id, "c1", "data", "data rahasia");
  await applySuggestion(c.id, r2.sugId, "c1", "data", "data rahasia");
  r = await resubmit(c.id);
  ok(steps(r.data.contract) === "usr-manager:approved(carry) usr-rev2:pending", "1b B minta revisi → approval A TETAP, giliran langsung B", steps(r.data.contract));
  const turnA = await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  ok(turnA.status === 400, "1c A tidak ditanya lagi (langkahnya sudah diputuskan/carry, bukan wewenangnya lagi)", turnA.data);
  // Ronde 3: B minta revisi lagi (pasal lain) → A tetap
  const r3 = await reqRevision(B, c.id, "c2", "30", "21");
  await applySuggestion(c.id, r3.sugId, "c2", "30", "21");
  r = await resubmit(c.id);
  ok(steps(r.data.contract) === "usr-manager:approved(carry) usr-rev2:pending", "1d tektok berulang dengan B → approval A tetap dibawa terus", steps(r.data.contract));
  const fin = await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  ok(fin.status === 200 && fin.data.contract.status === "ApprovedInternal", "1e B menyetujui → Disetujui Internal", fin.data.contract?.status);
}

// ---- 2. Urutan terbalik: reviewer pertama minta revisi, reviewer kedua sudah? (belum sempat) ----
{
  const c = await create("Audit urutan");
  await legal.post(`/api/contracts/${c.id}/submit-review`, { approverIds: ["usr-rev2", "usr-manager"] });
  await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const rv = await reqRevision(A, c.id, "c3", "transportasi", "transportasi & akomodasi");
  await applySuggestion(c.id, rv.sugId, "c3", "transportasi", "transportasi & akomodasi");
  const r = await resubmit(c.id);
  ok(steps(r.data.contract) === "usr-rev2:approved(carry) usr-manager:pending", "2a reviewer terakhir minta revisi → reviewer pertama yang sudah setuju tidak diulang", steps(r.data.contract));
}

// ---- 3. Perubahan isi di tengah ronde (setelah A menyetujui, sebelum B memutuskan) ----
{
  const c = await create("Audit tengah ronde");
  await submit(c.id);
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const ed = await editClause(c.id, "c1", "Para pihak boleh membuka informasi.");
  const c1now = (await get(c.id)).clauses.find((x) => x.id === "c1").content;
  ok(c1now === "Para pihak wajib menjaga kerahasiaan informasi.", "3a pasal terkunci selama Review Internal: edit langsung tidak mengubah isi", { status: ed.status, c1now });
  await legal.post(`/api/contracts/${c.id}/comments`, { clauseId: "c1", clauseTitle: "Kerahasiaan", text: "ubah", clauseMarkup: true, kind: "replace", replacement: "data", anchor: { start: 38, end: 47, quote: "informasi" } });
  const bs = await B.get(`/api/contracts/${c.id}/review-session`);
  const fin = await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  ok(bs.data.canApprove === false && fin.status === 409, "3b usulan baru di tengah ronde → B tidak bisa Disetujui tanpa meninjaunya", { gate: bs.data, fin: fin.status });
}

// ---- 4. Tarik approval, lalu B memutuskan (PARALLEL REVIEW: B tidak menunggu A) ----
{
  const c = await create("Audit tarik approval");
  await submit(c.id);
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const rv = await reqRevision(B, c.id, "c2", "30", "14");
  await applySuggestion(c.id, rv.sugId, "c2", "30", "14");
  await resubmit(c.id);
  const t = await A.post(`/api/contracts/${c.id}/approval-revoke`, { reason: "tenggat terlalu pendek" });
  ok(t.status === 200 && steps(t.data.contract) === "usr-manager:pending usr-rev2:pending", "4a A menarik approval yang dibawa → kembali Menunggu", steps(t.data.contract || {}));
  // PARALLEL REVIEW: langkah B independen dari langkah A — B BISA langsung memutuskan meski A baru menarik
  // approval-nya dan belum menyetujui lagi (tidak ada "giliran" yang menghalangi).
  const bTry = await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  ok(bTry.status === 200 && bTry.data.contract.status === "OnReview", "4b B tetap bisa menyetujui tanpa menunggu A (kontrak belum lanjut karena A masih pending)", bTry.data);
  const again = await A.post(`/api/contracts/${c.id}/approval-revoke`, {});
  ok(again.status === 400, "4c tidak bisa menarik approval yang belum ada (A belum menyetujui lagi)", again.data);
}

// ---- 5. Revisi dari EKSTERNAL → semua reviewer internal meninjau ulang ----
{
  const c = await create("Audit revisi eksternal");
  await submit(c.id);
  await A.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  await B.post(`/api/contracts/${c.id}/approval-decision`, { decision: "approved" });
  const en = await legal.post(`/api/contracts/${c.id}/external-review/enable`, {});
  const tok = en.data.token || en.data.contract?.externalReviewToken; const code = en.data.accessCode || en.data.code;
  const g = client(); await g.post(`/api/external-review/${tok}/unlock`, { code });
  const ec = await g.post(`/api/external-review/${tok}/comments`, { name: "Tamu", clauseId: "c1", clauseTitle: "Kerahasiaan", text: "ubah", clauseMarkup: true, kind: "replace", replacement: "data", anchor: { start: 38, end: 47, quote: "informasi" } });
  const rr = await g.post(`/api/external-review/${tok}/request-revision`, { name: "Tamu", note: "mohon ubah" });
  await applySuggestion(c.id, ec.data.comment?.id || ec.data.id, "c1", "informasi", "data");
  const r = await resubmit(c.id);
  ok(en.status === 200 && rr.status === 200 && steps(r.data.contract) === "usr-manager:pending usr-rev2:pending", "5a revisi eksternal → semua reviewer internal meninjau perubahan eksternal", steps(r.data.contract || {}));
}
console.log(`\n${n - fails}/${n} lulus`);
process.exit(fails ? 1 : 0);
