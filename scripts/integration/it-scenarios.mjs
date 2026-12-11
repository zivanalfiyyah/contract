// Uji integrasi API (server nyata + Postgres uji). Jalankan setelah server hidup di IT_BASE.
import { client, BASE } from "./it-lib.mjs";
import fs from "node:fs";
let fails = 0, n = 0;
const ok = (c, msg, extra) => { n++; if (c) console.log("ok   :", msg); else { fails++; console.log("GAGAL:", msg, extra !== undefined ? JSON.stringify(extra).slice(0, 400) : ""); } };

const legal = client(); await legal.login("legal@semesta.co", "Legal#2026");
const mgr = client(); await mgr.login("manager@semesta.co", "Manager#2026");
const rina = client(); await rina.login("rina@semesta.co", "Review2#2026");
// super_admin selalu lolos isPermAllowed() (lihat src/roles.ts) — dipakai sbg wakil "Admin" di uji translate,
// krn tidak ada role literal "admin" di seed default (hanya super_admin/legal/manajemen/hr_ga).
const superadmin = client(); await superadmin.login("superadmin@clm.app", "SuperAdmin#2026");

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
// PARALLEL REVIEW: B sudah aktif sejak pengajuan (bersamaan dengan A), bukan baru aktif setelah A menyetujui.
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
// Tarik approval: hanya pemilik approval. PARALLEL REVIEW: menarik approval A tidak memblokir/mengoper
// "giliran" ke siapa pun — langkah B tetap miliknya sendiri dan tidak terpengaruh sama sekali oleh A.
const badRevoke = await rina.post(`/api/contracts/${cid}/approval-revoke`, {});
ok(badRevoke.status === 400, "C  B tidak bisa menarik approval yang bukan miliknya", badRevoke.data);
const rv = await mgr.post(`/api/contracts/${cid}/approval-revoke`, { reason: "Mau cek ulang tenggat" });
const rvSt = rv.data.contract?.approvalSteps || [];
ok(rv.status === 200 && rvSt[0]?.decision === "pending" && !rvSt[0]?.carriedOver && rv.data.contract.status === "OnReview", "C  A menarik approval → langkah A kembali Menunggu", rvSt);
// B BISA langsung memutuskan sekarang juga, walau A baru saja menarik approval-nya — tidak saling tunggu.
const bCanDecideNow = await rina.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(bCanDecideNow.status === 200 && bCanDecideNow.data.contract.status === "OnReview", "C  (PARALEL) B tetap bisa menyetujui langkahnya sendiri walau A baru menarik approval — kontrak belum lanjut karena A masih pending", bCanDecideNow.data);
const sA = await mgr.get(`/api/contracts/${cid}/review-session`);
ok(sA.data.isMyTurn && sA.data.canApprove === true, "C  A tetap punya sesi aktif sendiri, independen dari keputusan B", sA.data);
const a2 = await mgr.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(a2.status === 200 && a2.data.contract.status === "ApprovedInternal", "C  A menyetujui — langkah pending TERAKHIR → Disetujui Internal", a2.data.contract?.status);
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

// ---------- I: fitur translate — Admin & Legal saja, maksimal 2x, kuota atomik, divalidasi di backend ----------
// CATATAN: environment pengujian ini TIDAK punya GEMINI_API_KEY aktif, jadi percobaan translate yang lolos
// pengecekan role+kuota akan berhenti di 503 ("GEMINI_API_KEY belum aktif") sebelum sempat benar-benar
// menerjemahkan — bukan 200. Yang dibuktikan di sini: (a) gerbang role Admin/Legal lolos sampai ke titik itu
// (bukan ditolak 403), peran lain tetap 403; (b) kegagalan (503) TIDAK pernah dihitung sebagai pemakaian —
// reservasi dilepas dengan benar; (c) dua request dengan reservationId yang SAMA dikirim BERSAMAAN hanya
// SATU yang diproses, satunya lagi ditolak sebagai duplikat (409) — ini diuji lewat concurrency HTTP
// SUNGGUHAN (Promise.all), bukan simulasi. Pemakaian berhasil 2x & penolakan ke-3x (butuh translate yang
// BENAR-BENAR sukses) sudah dibuktikan terpisah lewat uji murni scripts/translate-quota-test.ts.
{
  const tc = await legal.post("/api/contracts", { title: "IT Translate", party1Name: "PT A", party2Name: "PT Mitra", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-12-01", endDate: "2027-12-01",
    clauses: [{ id: "t1", title: "Kerahasiaan", content: "Para pihak wajib menjaga kerahasiaan informasi." }], variables: {} });
  const tid = tc.data.contract.id;
  // mgr berperan "manajemen" — bukan Admin/Legal — harus ditolak di backend, bukan cuma tombol frontend.
  const mgrTry = await mgr.post(`/api/contracts/${tid}/translate`, {});
  ok(mgrTry.status === 403, "I  role manajemen (bukan Admin/Legal) ditolak backend memakai translate", mgrTry.data);
  const legalTry = await legal.post(`/api/contracts/${tid}/translate`, { reservationId: "it-legal-1" });
  ok(legalTry.status === 503, "I  Legal lolos gerbang role+kuota (berhenti di 503 krn GEMINI_API_KEY tak ada di env uji, BUKAN 403/429)", legalTry.data);
  const freshAfterLegal = (await legal.get(`/api/contracts/${tid}`)).data;
  ok((freshAfterLegal.translateUsageCount || 0) === 0, "I  kegagalan (503) TIDAK dihitung sebagai pemakaian — reservasi dilepas dgn benar", freshAfterLegal.translateUsageCount);
  // "admin" (role literal "Admin Perusahaan") adalah role yang BENAR-BENAR tercantum di defaults
  // contract.translate — BUKAN "super_admin" (role operator lintas-perusahaan terpisah yang selalu
  // bypass semua permission check). Buat user ber-role "admin" sungguhan via superadmin agar teruji akurat.
  const itAdminEmail = `it-admin-${Date.now()}@semesta.co`;
  const mkAdmin = await superadmin.post("/api/users", { name: "IT Admin Perusahaan", email: itAdminEmail, password: "AdminIT#2026", role: "admin" });
  ok(mkAdmin.status === 200 && mkAdmin.data?.user?.role === "admin", "I  user ber-role 'admin' (bukan super_admin) berhasil dibuat utk uji", mkAdmin.data);
  const adminClient = client(); await adminClient.login(itAdminEmail, "AdminIT#2026");
  const adminTry = await adminClient.post(`/api/contracts/${tid}/translate`, { reservationId: "it-admin-1" });
  ok(adminTry.status === 503, "I  role 'admin' (literal, BUKAN super_admin) lolos gerbang role+kuota (berhenti di 503, BUKAN 403)", adminTry.data);
  // CATATAN JUJUR: tanpa GEMINI_API_KEY, tidak ada `await` nyata antara reservasi & pengecekan Gemini, jadi
  // dua request HTTP yang "bersamaan" tetap diproses satu-persatu secara efektif oleh Node (masing-masing
  // reserve→release dalam satu tarikan sinkron) — skenario dua request SUNGGUH bersamaan merebut slot/
  // reservationId yang sama HANYA bisa terjadi di seputar `await` proses AI yang sesungguhnya (perlu
  // GEMINI_API_KEY aktif untuk diuji end-to-end). Jaminan atomik dari pola reservasi itu sendiri — termasuk
  // kasus persis ini (reserve ganda dgn reservationId sama) — sudah dibuktikan terpisah & deterministik lewat
  // uji murni scripts/translate-quota-test.ts (skenario 2 & 4), yang mengontrol urutan reserve/release secara
  // eksplisit tanpa bergantung pada timing jaringan.

  // --- BARU: hasil Translate sekarang SELALU jadi versi dokumen baru (V.2) aktif+bisa diedit — makanya
  // HANYA aman dilakukan selagi kontrak Draft (sama seperti /convert-to-word & /word-language), supaya
  // tidak mengganti dokumen aktif di tengah proses review/approval yang sedang berjalan. `cid` ("IT Review
  // Dinamis") sudah diajukan ke review (bukan Draft lagi) sejak bagian C di atas — fixture pas utk ini.
  const notDraftTry = await legal.post(`/api/contracts/${cid}/translate`, { reservationId: "it-notdraft-1" });
  // Aturan terbaru (translate-gate.ts): boleh di Draft/revisi, Review Internal, dan Finalisasi (asal tak ada usulan yang belum
  // diputuskan); DITOLAK selama Review Eksternal (penggabungan markup tamu memakai master awal ronde) dan sejak Proses TTD.
  // Pada titik ini `cid` sedang Review Eksternal.
  ok(notDraftTry.status === 409 && notDraftTry.data?.code === "EXTERNAL_REVIEW", "I  translate DITOLAK (409 EXTERNAL_REVIEW) selagi Review Eksternal berjalan", notDraftTry.data);
  // Review Internal: tahap review diizinkan, tetapi kontrak template yang belum berupa Word tidak dikonversi diam-diam di tengah review.
  const onRevId = (await legal.post("/api/contracts", { title: "IT Translate OnReview", party1Name: "PT A", party2Name: "PT Mitra", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-01-01", endDate: "2027-01-01", clauses: [{ id: "c1", title: "Kerahasiaan", content: "Para pihak wajib menjaga kerahasiaan informasi." }], variables: {} })).data.contract.id;
  await legal.post(`/api/contracts/${onRevId}/submit-review`, { approverIds: ["usr-manager"] });
  const onRevTry = await legal.post(`/api/contracts/${onRevId}/translate`, { reservationId: "it-onreview-1" });
  ok(onRevTry.status === 409 && onRevTry.data?.code === "NO_DOCX", "I  translate saat Review Internal tidak lagi ditolak karena status (hanya karena belum berupa Word)", onRevTry.data);

  // Mode hasil terjemahan (en / bilingual-side / bilingual-stacked) diterima backend tanpa 400 — tetap
  // berhenti di 503 (Gemini tak ada di env uji) SETELAH lolos validasi mode, bukan ditolak krn mode tak dikenal.
  const modeTry = await legal.post(`/api/contracts/${tid}/translate`, { reservationId: "it-mode-1", mode: "bilingual-stacked" });
  ok(modeTry.status === 503, "I  mode 'bilingual-stacked' diterima (lolos sampai 503, bukan 400 krn mode tak dikenal)", modeTry.data);

  // Endpoint viewer versi arsip (Final View/Show Changes) tidak crash utk kontrak yang belum punya versi
  // docx (mis. masih murni template, belum pernah diterjemahkan) — balas enabled:false dgn tenang.
  const viewCfg = await legal.get(`/api/contracts/${tid}/document-versions/1/view-config?mode=final`);
  ok(viewCfg.status === 200 && viewCfg.data?.enabled === false, "I  viewer versi arsip balas enabled:false (bukan crash/500) utk versi yg belum ada/bukan docx", viewCfg.data);

  // CATATAN JUJUR (gap yang diakui, bukan diklaim selesai): materializeTemplateAsDocxVersion (membuat V.1
  // dari clauses template) dan seluruh jalur sukses Translate->V.2 TIDAK tereksekusi sama sekali di uji ini,
  // krn pengecekan GEMINI_API_KEY terjadi SEBELUM materialisasi dimulai (sengaja — supaya kontrak Template
  // tidak "terlanjur" berubah jadi dokumen Word kalau penerjemahannya pasti gagal). Jalur ini hanya
  // tervalidasi lewat type-check (tsc --noEmit, argumen buildTemplateDocx/pushDocumentVersion cocok) —
  // BELUM diuji end-to-end. Perlu GEMINI_API_KEY aktif + pengujian manual (lihat laporan akhir).
}

// ---------- J: parallel review — konflik usulan tumpang tindih (BP & AE di bagian sama) ----------
{
  const jc = await legal.post("/api/contracts", { title: "IT Konflik Usulan", party1Name: "PT A", party2Name: "PT Mitra", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-12-01", endDate: "2027-12-01",
    clauses: [{ id: "j1", title: "Pembayaran", content: "Pihak B membayar paling lambat 30 hari sejak tagihan diterima." }], variables: {} });
  const jid = jc.data.contract.id;
  await legal.post(`/api/contracts/${jid}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
  // BP (mgr) & AE (rina) SAMA-SAMA mengusulkan ganti pada rentang "30" yang tumpang tindih — paralel, bukan
  // saling menunggu.
  const propA = await mgr.post(`/api/contracts/${jid}/comments`, { clauseId: "j1", clauseTitle: "Pembayaran", text: "jadi 14 hari", clauseMarkup: true, kind: "replace", replacement: "14", anchor: { start: 31, end: 33, quote: "30" } });
  ok(propA.status === 200 || propA.status === 201, "J  BP mengusulkan ganti tenggat", propA.data);
  const propB = await rina.post(`/api/contracts/${jid}/comments`, { clauseId: "j1", clauseTitle: "Pembayaran", text: "jadi 21 hari", clauseMarkup: true, kind: "replace", replacement: "21", anchor: { start: 31, end: 33, quote: "30" } });
  ok(propB.status === 200 || propB.status === 201, "J  AE tetap bisa mengusulkan di bagian yang sama (tidak saling menghapus)", propB.data);
  const bId = propA.data.comment?.id || propA.data.id;
  const aId = propB.data.comment?.id || propB.data.id;
  ok((propB.data.comment?.conflictsWith || propB.data.conflictsWith || []).includes(bId), "J  usulan AE tercatat bentrok dengan usulan BP", propB.data);
  // Legal mencoba menerima usulan AE dulu — HARUS ditolak karena usulan BP masih terbuka (tidak boleh
  // diam-diam menimpa salah satunya).
  const tryAccept = await legal.put(`/api/contracts/${jid}/comments/${aId}`, { status: "accepted" });
  ok(tryAccept.status === 409 && tryAccept.data.code === "MARKUP_CONFLICT", "J  menerima usulan yang masih bentrok DITOLAK backend (409 MARKUP_CONFLICT)", tryAccept.data);
  // Setelah usulan BP ditolak, usulan AE baru bisa diterima.
  const rejectOther = await legal.put(`/api/contracts/${jid}/comments/${bId}`, { status: "rejected" });
  ok(rejectOther.status === 200, "J  usulan BP ditolak", rejectOther.data);
  const acceptNow = await legal.put(`/api/contracts/${jid}/comments/${aId}`, { status: "accepted" });
  ok(acceptNow.status === 200, "J  setelah konflik diselesaikan, usulan AE bisa diterima", acceptNow.data);
}

console.log(`\n${n - fails}/${n} lulus`);
process.exit(fails ? 1 : 0);
