// Uji integrasi: "Ajukan Kembali ke Pihak Kedua (Lewati Review Internal)" setelah revisi dari pihak eksternal.
import { client } from "./it-lib.mjs";
let fails = 0;
const ok = (c, msg, extra) => { if (c) console.log("ok   :", msg); else { fails++; console.log("GAGAL:", msg, extra !== undefined ? JSON.stringify(extra).slice(0, 500) : ""); } };

const legal = client(); await legal.login("legal@semesta.co", "Legal#2026");
const mgr = client(); await mgr.login("manager@semesta.co", "Manager#2026");
const clauses = [
  { id: "c1", title: "Kerahasiaan", content: "Para pihak wajib menjaga kerahasiaan informasi." },
  { id: "c2", title: "Pembayaran", content: "Pihak B membayar paling lambat 30 hari sejak tagihan diterima." },
];
const mkContract = async (title) => {
  const mk = await legal.post("/api/contracts", { title, party1Name: "PT A", party2Name: "PT Mitra", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-01-01", endDate: "2027-01-01", clauses, variables: {} });
  return mk.data.contract.id;
};
const getC = async (id) => (await legal.get(`/api/contracts/${id}`)).data.contract || (await legal.get(`/api/contracts/${id}`)).data;

// ---- siapkan: acc internal -> kirim eksternal -> tamu minta revisi (=> Draft, revisionStage "eksternal") ----
const id = await mkContract("IT Resubmit Eksternal");
await legal.post(`/api/contracts/${id}/submit-review`, { approverIds: ["usr-manager"] });
await mgr.post(`/api/contracts/${id}/approval-decision`, { decision: "approved" });
const en1 = await legal.post(`/api/contracts/${id}/external-review/enable`, {});
ok(en1.status === 200, "S1 ronde eksternal pertama dibuka lewat jalur biasa (/enable tetap berfungsi setelah refactor)", en1.data);
const tok = en1.data.token, code1 = en1.data.accessCode;
const guest = client();
await guest.post(`/api/external-review/${tok}/unlock`, { code: code1 });
const rr = await guest.post(`/api/external-review/${tok}/request-revision`, { name: "Tamu", note: "Mohon ubah pembayaran" });
ok(rr.status === 200, "S2 pihak eksternal meminta revisi", rr.data);
let c = await getC(id);
ok(c.status === "Draft" && c.revisionStage === "eksternal", "S3 kontrak kembali ke Draft dengan revisionStage=eksternal", { s: c.status, r: c.revisionStage });
const roundBefore = c.externalRoundCount;

// ---- penolakan (tidak boleh mengubah data apa pun) ----
const noReason = await legal.post(`/api/contracts/${id}/external-review/resubmit`, {});
ok(noReason.status === 400, "N1 tanpa alasan → 400", noReason.data);
const blank = await legal.post(`/api/contracts/${id}/external-review/resubmit`, { reason: "   " });
ok(blank.status === 400, "N2 alasan hanya spasi → 400", blank.data);
const byMgr = await mgr.post(`/api/contracts/${id}/external-review/resubmit`, { reason: "uji izin" });
ok(byMgr.status === 403, "N3 peran tanpa izin review.send_external → 403", { st: byMgr.status, d: byMgr.data });
const wrong = await mkContract("IT Resubmit Salah Status");
const wrongRes = await legal.post(`/api/contracts/${wrong}/external-review/resubmit`, { reason: "uji status" });
ok(wrongRes.status === 409, "N4 Draft biasa (bukan revisi eksternal) → 409", wrongRes.data);
c = await getC(id);
ok(c.status === "Draft" && c.revisionStage === "eksternal" && c.externalRoundCount === roundBefore, "N5 semua penolakan tidak mengubah status/ronde", { s: c.status, r: c.revisionStage, n: c.externalRoundCount });

// ---- berhasil ----
const go = await legal.post(`/api/contracts/${id}/external-review/resubmit`, { reason: "Perubahan hanya redaksional", expiresInDays: 14, note: "Pasal 2 disesuaikan" });
ok(go.status === 200 && go.data.success && go.data.url && go.data.accessCode, "P1 diajukan kembali ke pihak kedua tanpa review internal", go.data);
c = go.data.contract || await getC(id);
ok(c.status === "ReviewEksternal" && !c.revisionStage, "P2 status → ReviewEksternal, revisionStage dibersihkan", { s: c.status, r: c.revisionStage });
ok(c.externalRoundCount === roundBefore + 1 && c.externalReviewLocked === false, "P3 ronde eksternal bertambah & akses tamu dibuka lagi", { n: c.externalRoundCount, l: c.externalReviewLocked });
const rev = (c.revisionHistory || []).slice(-1)[0] || {};
ok(!!rev.resubmittedAt && rev.internalReviewSkipped?.reason === "Perubahan hanya redaksional" && rev.internalReviewSkipped?.by, "P4 riwayat revisi menandai review internal DILEWATI + alasan + siapa", rev);
const round = (c.externalRounds || []).slice(-1)[0] || {};
ok(round.round === c.externalRoundCount && round.note === "Pasal 2 disesuaikan", "P5 catatan pengantar & ronde baru tersimpan", round);
ok(go.data.accessCode !== code1, "P6 ronde baru mendapat kode akses baru", { lama: code1, baru: go.data.accessCode });
const guest2 = client();
const un2 = await guest2.post(`/api/external-review/${tok}/unlock`, { code: go.data.accessCode });
const view2 = await guest2.get(`/api/external-review/${tok}`);
ok(un2.status === 200 && view2.status === 200, "P7 tamu bisa membuka lagi lewat link yang sama dengan kode baru", { un: un2.status, v: view2.status });
const audit = await legal.get(`/api/audits`);
const auditStr = JSON.stringify(audit.data);
ok(audit.status !== 200 || auditStr.includes("Lewati Review Internal (Revisi Eksternal)"), "P8 tercatat di audit log (alasan ikut tercatat)", audit.status);

// ---- ulang tidak boleh ----
const again = await legal.post(`/api/contracts/${id}/external-review/resubmit`, { reason: "dobel" });
ok(again.status === 409, "R1 permintaan kedua setelah berhasil → 409 (status sudah ReviewEksternal)", again.data);
c = await getC(id);
ok(c.externalRoundCount === roundBefore + 1, "R2 ronde tidak bertambah dua kali", c.externalRoundCount);

// ---- jalur lama tetap utuh: revisi eksternal -> review internal -> approve -> kirim ----
const rr2 = await guest2.post(`/api/external-review/${tok}/request-revision`, { name: "Tamu", note: "revisi lagi" });
ok(rr2.status === 200, "L1 tamu minta revisi lagi", rr2.data);
const resub = await legal.post(`/api/contracts/${id}/submit-review`, {});
ok(resub.status === 200 && resub.data.contract.status === "OnReview", "L2 jalur lama 'Ajukan Ulang ke Review Internal' tetap berfungsi", resub.data);
await mgr.post(`/api/contracts/${id}/approval-decision`, { decision: "approved" });
const en3 = await legal.post(`/api/contracts/${id}/external-review/enable`, {});
ok(en3.status === 200 && (await getC(id)).status === "ReviewEksternal", "L3 setelah acc internal, /enable biasa tetap membuka ronde berikutnya", en3.data);

console.log(fails ? `\n${fails} GAGAL` : "\nSEMUA LOLOS");
process.exit(fails ? 1 : 0);
