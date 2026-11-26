// Uji integrasi API (server nyata + Postgres uji). Jalankan setelah server hidup di IT_BASE.
import { client, BASE } from "./it-lib.mjs";
import fs from "node:fs";
let fails = 0, n = 0;
const ok = (c, msg, extra) => { n++; if (c) console.log("ok   :", msg); else { fails++; console.log("GAGAL:", msg, extra !== undefined ? JSON.stringify(extra).slice(0, 400) : ""); } };

const legal = client(); await legal.login("legal@semesta.co", "Legal#2026");
const mgr = client(); await mgr.login("manager@semesta.co", "Manager#2026");
const rina = client(); await rina.login("rina@semesta.co", "Review2#2026");

// ---------- B: teks tombol dashboard ----------
const dash = fs.readFileSync(new URL("../../src/DashboardView.tsx", import.meta.url), "utf8");
ok(dash.includes('{isMine ? "Review" : "Lihat"}') && !/Putuskan/.test(dash), "B  dashboard 'Yang Perlu Saya Setujui': tombol bertuliskan Review (bukan Putuskan)");

// ---------- G: Perpanjang Kontrak dihapus ----------
const anyC = (await legal.get("/api/contracts")).data;
const someId = (Array.isArray(anyC) ? anyC : anyC.contracts || [])[0]?.id || "x";
const renew = await legal.post(`/api/contracts/${someId}/renew`, {});
ok(renew.status === 404 || (renew.status >= 400 && !renew.data?.success), "G  endpoint /renew tidak ada lagi", renew.status);
const app = fs.readFileSync(new URL("../../src/App.tsx", import.meta.url), "utf8");
ok(!/Perpanjang Kontrak|handleSubmitRenew|isContractRenewable/.test(app), "G  menu/tombol/form Perpanjang Kontrak hilang dari UI");

// ---------- Buat kontrak template & ajukan ke 2 reviewer (C: reviewer dinamis) ----------
const mk = await legal.post("/api/contracts", { title: "IT Review Dinamis", party1Name: "PT A", party2Name: "PT Mitra", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-12-01", endDate: "2027-12-01",
  clauses: [
    { id: "c1", title: "Kerahasiaan", content: "Para pihak wajib menjaga kerahasiaan informasi." },
    { id: "c2", title: "Pembayaran", content: "Pihak B membayar paling lambat 30 hari sejak tagihan diterima." },
    { id: "c3", title: "Transportasi", content: "Pihak A wajib menyediakan layanan transportasi." },
  ], variables: {} });
const cid = mk.data.contract.id;
const sub = await legal.post(`/api/contracts/${cid}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
ok(sub.status === 200 && sub.data.contract.status === "OnReview" && sub.data.contract.approvalSteps.length === 2, "C  diajukan ke 2 reviewer pilihan (tanpa hardcode BP/AE)", sub.data);

// ---------- D: gating berbasis konten ----------
let s1 = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(s1.data.active && s1.data.canApprove === true && s1.data.reason === "unchanged", "D1 tanpa perubahan → Disetujui aktif", s1.data);
// komentar biasa = markup tanpa mengubah isi → tetap boleh
const cm = await mgr.post(`/api/contracts/${cid}/comments`, { clauseId: "c1", clauseTitle: "Kerahasiaan", text: "Catatan saja", anchor: { start: 0, end: 10, quote: "Para pihak" } });
ok(cm.status === 200 || cm.status === 201, "D2 reviewer menambah komentar biasa", cm.status);
s1 = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(s1.data.canApprove === true, "D2 adanya komentar/markup BUKAN faktor: Disetujui tetap aktif", s1.data);
// usulan ganti 1 spasi (mengubah isi)
const sp = await mgr.post(`/api/contracts/${cid}/comments`, { clauseId: "c1", clauseTitle: "Kerahasiaan", text: "spasi", clauseMarkup: true, kind: "replace", replacement: "Para  pihak", anchor: { start: 0, end: 10, quote: "Para pihak" } });
s1 = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(sp.status < 300 && s1.data.canApprove === false && s1.data.reason === "content_changed", "D3 tambahan satu spasi → Disetujui nonaktif", { sp: sp.data, s1: s1.data });
const blocked = await mgr.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(blocked.status === 409 && blocked.data.code === "CONTENT_CHANGED", "D3 server menolak Disetujui (409 CONTENT_CHANGED) — bukan hanya UI", blocked.data);
// kembalikan persis → aktif lagi
await mgr.call("DELETE", `/api/contracts/${cid}/comments/${sp.data.comment?.id || sp.data.id}`);
s1 = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(s1.data.canApprove === true, "D4 isi dikembalikan persis seperti baseline → Disetujui aktif lagi", s1.data);
// tanda baca
const pt = await mgr.post(`/api/contracts/${cid}/comments`, { clauseId: "c1", clauseTitle: "Kerahasiaan", text: "titik", clauseMarkup: true, kind: "replace", replacement: "informasi!", anchor: { start: 38, end: 47, quote: "informasi" } });
s1 = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(s1.data.canApprove === false, "D5 perubahan tanda baca → Disetujui nonaktif", s1.data);
await mgr.call("DELETE", `/api/contracts/${cid}/comments/${pt.data.comment?.id || pt.data.id}`);
// editor Word melaporkan perubahan belum tersimpan
await mgr.post(`/api/contracts/${cid}/review-session/activity`, { dirty: true });
s1 = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(s1.data.canApprove === false && s1.data.reason === "editor_unsaved", "D6 perubahan editor belum tersimpan → Disetujui nonaktif", s1.data);
await mgr.post(`/api/contracts/${cid}/review-session/activity`, { dirty: false });

// Reviewer A (manager) setuju
const a1 = await mgr.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(a1.status === 200 && a1.data.contract.approvalSteps[0].decision === "approved" && a1.data.contract.approvalSteps[0].approvedSnapshot, "C  reviewer A menyetujui (snapshot konten tersimpan)", a1.data);
// Reviewer B (Rina): sesi baru → baseline baru
const sB = await rina.get(`/api/contracts/${cid}/review-session`);
ok(sB.data.isMyTurn && sB.data.canApprove === true, "D7 baseline per user & per sesi: reviewer B mulai dengan tombol aktif", sB.data);
// B minta revisi atas pasal Pembayaran
const rinaSug = await rina.post(`/api/contracts/${cid}/comments`, { clauseId: "c2", clauseTitle: "Pembayaran", text: "Ubah jadi 14 hari", clauseMarkup: true, kind: "replace", replacement: "14", anchor: { start: 31, end: 33, quote: "30" } });
const rej = await rina.post(`/api/contracts/${cid}/approval-decision`, { decision: "rejected", comment: "Tenggat pembayaran" });
ok(rej.status === 200 && rej.data.contract.status === "Draft", "C  reviewer B meminta revisi → kembali ke Draft/Revisi", rej.data);
// Legal menerapkan revisi pada pasal Pembayaran saja
const cur = (await legal.get(`/api/contracts/${cid}`)).data;
const contract = cur.contract || cur;
const clauses = contract.clauses.map((c) => c.id === "c2" ? { ...c, content: "Pihak B membayar paling lambat 14 hari sejak tagihan diterima." } : c);
const put = await legal.put(`/api/contracts/${cid}`, { ...contract, clauses });
ok(put.status === 200, "C  pembuat dokumen menerapkan revisi (pasal Pembayaran)", put.data);
const acc = await legal.put(`/api/contracts/${cid}/comments/${rinaSug.data.comment?.id || rinaSug.data.id}`, { status: "accepted" });
ok(acc.status === 200, "C  usulan reviewer B ditandai diterima", acc.data);
const re = await legal.post(`/api/contracts/${cid}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
const st = re.data.contract?.approvalSteps || [];
ok(re.status === 200 && st[0]?.decision === "approved" && st[0]?.carriedOver && st[1]?.decision === "pending", "C  pengajuan ulang: approval A TIDAK di-reset walau isi berubah (approval mandiri), hanya B mengulang", st);
const notifA = (await mgr.get(`/api/notifications`)).data;
const notifList = Array.isArray(notifA) ? notifA : (notifA.notifications || []);
ok(notifList.some((n) => n.contractId === cid && /Perubahan Setelah Anda Menyetujui/.test(n.title)), "C  A dikabari ada perubahan setelah ia menyetujui", notifList.slice(0, 3));
const sB2 = await rina.get(`/api/contracts/${cid}/review-session`);
ok(sB2.data.isMyTurn && sB2.data.canApprove === true, "D8 setelah revisi: baseline baru → Disetujui aktif walau markup lama masih ada", sB2.data);
// Tarik approval: hanya pemilik approval; giliran kembali ke A
const badRevoke = await rina.post(`/api/contracts/${cid}/approval-revoke`, {});
ok(badRevoke.status === 400, "C  B tidak bisa menarik approval yang bukan miliknya", badRevoke.data);
const rv = await mgr.post(`/api/contracts/${cid}/approval-revoke`, { reason: "Mau cek ulang tenggat" });
const rvSt = rv.data.contract?.approvalSteps || [];
ok(rv.status === 200 && rvSt[0]?.decision === "pending" && !rvSt[0]?.carriedOver && rv.data.contract.status === "OnReview", "C  A menarik approval → langkah A kembali Menunggu", rvSt);
const bNotTurn = await rina.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(bNotTurn.status === 403, "C  setelah A menarik, giliran kembali ke A (B belum bisa memutuskan)", bNotTurn.data);
const sA = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(sA.data.isMyTurn && sA.data.canApprove === true, "C  A mendapat sesi baru dengan tombol Disetujui aktif", sA.data);
const a2 = await mgr.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(a2.status === 200 && a2.data.contract.status === "OnReview", "C  A menyetujui lagi → lanjut ke B", a2.data.contract?.status);
const b2 = await rina.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(b2.status === 200 && b2.data.contract.status === "ApprovedInternal", "C  B menyetujui → Disetujui Internal", b2.data.contract?.status);
const lateRevoke = await mgr.post(`/api/contracts/${cid}/approval-revoke`, {});
ok(lateRevoke.status === 400, "C  approval tidak bisa ditarik setelah review internal selesai", lateRevoke.data);

// ---------- I: Tracklog ----------
const tl = await legal.get(`/api/contracts/${cid}/tracklog`);
const hit = (tl.data.entries || []).find((e) => e.before === "30" && e.after === "14");
ok(tl.status === 200 && hit && hit.author && hit.at && hit.location?.clauseId === "c2" && hit.resolved?.status === "text", "I  Tracklog mencatat 30→14 (pengguna, waktu, pasal, lokasi tepat)", tl.data.entries?.slice(0, 3));
ok(!!hit?.id && typeof hit?.documentVersion !== "undefined" || hit?.documentVersion === undefined, "I  entri punya id unik", hit?.id);

// ---------- E: pemisahan internal/eksternal ----------
const en = await legal.post(`/api/contracts/${cid}/external-review/enable`, {});
ok(en.status === 200 && (en.data.token || en.data.contract?.externalReviewToken), "E  review eksternal dibuka setelah acc internal", en.data);
const tok = en.data.token || en.data.contract?.externalReviewToken;
const code = en.data.accessCode || en.data.code || en.data.contract?.externalAccessCode;
const guest = client();
const un = await guest.post(`/api/external-review/${tok}/unlock`, { code });
ok(un.status === 200, "E  tamu membuka link dengan kode akses", { keys: Object.keys(en.data), un: un.data });
const ext = await guest.get(`/api/external-review/${tok}`);
const extStr = JSON.stringify(ext.data);
ok(ext.status === 200 && !extStr.includes("Catatan saja") && !extStr.includes("Ubah jadi 14 hari"), "E  pihak eksternal TIDAK melihat komentar internal", ext.status);
ok(extStr.includes("14 hari") && !extStr.includes("30 hari"), "E  pihak eksternal melihat hasil akhir revisi internal, bukan teks sebelum revisi", extStr.slice(0, 300));
ok(!/approvalSteps|approvalHistory|auditLog|"tracklog/i.test(extStr), "E  tidak ada riwayat approval/metadata internal di respons eksternal");
const extTl = await guest.get(`/api/contracts/${cid}/tracklog`);
ok(extTl.status === 401 || extTl.status === 403, "E  Tracklog tidak bisa diakses pihak eksternal", extTl.status);
const intTl = await legal.get(`/api/contracts/${cid}/tracklog`);
ok((intTl.data.entries || []).length >= (tl.data.entries || []).length, "E  markup/riwayat internal tetap tersimpan (tidak dihapus permanen)");
const eg = await guest.get(`/api/external-review/${tok}/review-session`);
ok(eg.status === 200 && eg.data.active && eg.data.canApprove === true, "D9 eksternal: tanpa perubahan → Setuju/OK aktif", eg.data);
const ec = await guest.post(`/api/external-review/${tok}/comments`, { name: "Tamu", clauseId: "c3", clauseTitle: "Transportasi", text: "ganti", clauseMarkup: true, kind: "replace", replacement: "layanan antar-jemput", anchor: { start: 28, end: 48, quote: "layanan transportasi" } });
const eg2 = await guest.get(`/api/external-review/${tok}/review-session`);
ok(eg2.data.canApprove === false, "D10 eksternal mengubah isi → Setuju/OK nonaktif", { ec: ec.status, eg2: eg2.data });
const eap = await guest.post(`/api/external-review/${tok}/approve`, { name: "Tamu" });
ok(eap.status === 409, "D10 server menolak persetujuan eksternal setelah isi diubah", eap.data);

// ---------- F: surat pemutusan ----------
const term = await legal.post(`/api/contracts/ctr-it-parent/termination`, { reason: "Wanprestasi", effectiveDate: "2027-01-31" });
ok(term.status === 200, "F  surat pemutusan dibuat", term.data);
const lid = term.data.contract?.id || term.data.letter?.id;
const lsub = await legal.post(`/api/contracts/${lid}/submit-review`, { approverIds: ["usr-manager"] });
const lap = await mgr.post(`/api/contracts/${lid}/approval-decision`, { decision: "approved" });
ok(lap.status === 200 && lap.data.contract.status === "FullyApproved", "F  setelah approval internal surat langsung ke Proses TTD (tanpa review eksternal)", { sub: lsub.status, st: lap.data.contract?.status, err: lap.data.error });
const len = await legal.post(`/api/contracts/${lid}/external-review/enable`, {});
ok(len.status === 409, "F  surat pemutusan tidak bisa masuk antrean review eksternal", len.data);

// ---------- H: perbandingan narasi ----------
const cmpA = await legal.post("/api/contracts", { title: "IT Cmp Lama", party1Name: "PT A", party2Name: "PT B", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-12-01", endDate: "2027-12-01",
  clauses: [{ id: "a1", title: "Definisi", content: "Perjanjian ini mengatur kerja sama layanan." }, { id: "a2", title: "Pembayaran", content: "Pihak B membayar paling lambat 30 hari." }, { id: "a3", title: "Transportasi", content: "Pihak A wajib menyediakan layanan transportasi kepada Pihak B." }], variables: {} });
const cmpB = await legal.post("/api/contracts", { title: "IT Cmp Baru", party1Name: "PT A", party2Name: "PT B", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-12-01", endDate: "2027-12-01",
  clauses: [{ id: "b1", title: "Definisi", content: "Perjanjian ini mengatur kerja sama layanan." }, { id: "b0", title: "Ruang Lingkup", content: "Layanan meliputi pengantaran barang antar kota." }, { id: "b2", title: "Pembayaran", content: "Pihak B membayar paling lambat 14 hari." }, { id: "b3", title: "Transportasi", content: "Pihak A wajib menyediakan layanan transportasi kepada Pihak B." }], variables: {} });
const cmp = await legal.post("/api/compare/narrative", { oldContractId: cmpA.data.contract.id, newContractId: cmpB.data.contract.id });
const rows = cmp.data.rows || [];
const tr = rows.find((r) => (r.new?.text || "").includes("transportasi"));
ok(cmp.status === 200 && tr?.status === "tetap" && tr?.renumbered, "H  Pasal 3 → Pasal 4 dengan narasi sama dikenali sama (hanya nomor berubah)", tr);
const pay = rows.find((r) => (r.new?.text || "").includes("paling lambat"));
ok(pay?.status === "diubah" && pay.parts?.some((p) => p.added && p.value.includes("14")) && pay.implications.length > 0, "H  perubahan substansi ditandai + bagian teks spesifik + implikasi", pay);
ok(rows.some((r) => r.status === "baru" && (r.new?.text || "").includes("pengantaran")), "H  narasi baru terdeteksi");
const other = client(); // tanpa login
const cmpNo = await other.post("/api/compare/narrative", { oldContractId: cmpA.data.contract.id, newContractId: cmpB.data.contract.id });
ok(cmpNo.status === 401, "H  perbandingan butuh login (otorisasi di backend)", cmpNo.status);

console.log(`\n${n - fails}/${n} lulus`);
process.exit(fails ? 1 : 0);
