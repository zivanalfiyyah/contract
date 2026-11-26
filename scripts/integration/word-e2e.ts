// Uji alur penuh dokumen Word (.docx) lewat jalur integrasi ONLYOFFICE di server aplikasi.
// Document Server ASLI tidak tersedia di lingkungan uji → dipakai DS TIRUAN: server HTTP kecil yang
//  (1) mengunduh berkas lewat document.url di konfigurasi editor (persis seperti DS),
//  (2) menyajikan hasil "edit" (berkas .docx berisi Track Changes atas nama pengguna dari konfigurasi editor),
//  (3) mengirim callback bertanda tangan JWT ke editorConfig.callbackUrl (status 2 = simpan).
// Editor ONLYOFFICE sendiri (UI, plugin, penyimpanan otomatis) TIDAK diuji di sini.
import http from "node:http";
import JSZip from "jszip";
import jwt from "jsonwebtoken";
import { docx, p, r, ins, del } from "../test-docx.js";
import { docxFinalParagraphs } from "../../content-baseline.js";
// @ts-ignore
import { client } from "./it-lib.mjs";

const SECRET = process.env.ONLYOFFICE_JWT_SECRET!;
const DS_PORT = Number(process.env.DS_PORT || 3998);
let fails = 0, n = 0;
const ok = (c: unknown, msg: string, extra?: unknown) => { n++; if (c) console.log("ok   :", msg); else { fails++; console.log("GAGAL:", msg, extra !== undefined ? JSON.stringify(extra).slice(0, 600) : ""); } };

// ---------- DS tiruan ----------
const files = new Map<string, Buffer>();
const ds = http.createServer((req, res) => {
  const f = files.get(String(req.url).replace(/^\/files\//, ""));
  if (!f) { res.statusCode = 404; return res.end(); }
  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"); res.end(f);
});
await new Promise<void>((ok) => ds.listen(DS_PORT, ok));
let seq = 0;
async function dsOpen(config: any): Promise<Buffer> { // DS mengambil berkas dari aplikasi
  const r = await fetch(config.document.url); if (!r.ok) throw new Error("DS gagal mengambil berkas: " + r.status);
  return Buffer.from(await r.arrayBuffer());
}
async function dsSave(config: any, edited: Buffer, status = 2) { // DS mengirim callback simpan
  const name = `edit-${++seq}.docx`; files.set(name, edited);
  const body = { key: config.document.key, status, url: `http://localhost:${DS_PORT}/files/${name}`, users: [config.editorConfig.user.id] };
  const r = await fetch(config.editorConfig.callbackUrl, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ token: jwt.sign(body, SECRET) }) });
  return r.json();
}
async function inspect(buf: Buffer) {
  const z = await JSZip.loadAsync(buf);
  const xml = (await z.file("word/document.xml")?.async("string")) || "";
  const authors = [...xml.matchAll(/w:author="([^"]+)"/g)].map((m) => m[1]);
  return { authors: [...new Set(authors)], hasMarkup: /<w:(ins|del)\b/.test(xml), comments: !!z.file("word/comments.xml") || /commentRangeStart|commentReference/.test(xml), people: !!z.file("word/people.xml"), text: (await docxFinalParagraphs(buf)).join("\n") };
}
const IN_A = (a: string) => `w:author="${a}" w:date="2026-11-20T08:00:00Z"`;

// ---------- Dokumen awal ----------
const P1 = (amount: string) => p(r("Pasal 1 Pembayaran")) + p(r(`Pihak Kedua membayar paling lambat ${amount} hari sejak tagihan diterima.`));
const P2 = (txt: string) => p(r("Pasal 2 Kerahasiaan")) + p(r(txt));
const P3 = p(r("Pasal 3 Transportasi")) + p(r("Pihak Pertama menyediakan layanan transportasi."));
const original = await docx(p(r("PERJANJIAN KERJA SAMA LAYANAN")) + P1("30") + P2("Para pihak wajib menjaga kerahasiaan informasi.") + P3);

const legal = client(); await legal.login("legal@semesta.co", "Legal#2026");
const A = client(); await A.login("manager@semesta.co", "Manager#2026");
const B = client(); await B.login("rina@semesta.co", "Review2#2026");
const BASE = process.env.IT_BASE || "http://localhost:3999";

// 1. Unggah & buat kontrak (mode Upload Dokumen)
const fd = new FormData(); fd.append("file", new Blob([original]), "perjanjian.docx");
const up = await fetch(BASE + "/api/master-contracts/upload", { method: "POST", body: fd, headers: { Cookie: (legal as any).cookie?.() || "" } }).catch(() => null);
// it-lib tidak mengekspos cookie → unggah lewat call() khusus multipart
async function uploadDocx(cl: any, buf: Buffer, name: string) {
  const f = new FormData(); f.append("file", new Blob([buf]), name);
  const login = await fetch(BASE + "/api/auth/login", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ email: "legal@semesta.co", password: "Legal#2026" }) });
  const cookie = (login.headers.getSetCookie?.() || []).map((x) => x.split(";")[0]).join("; ");
  const r = await fetch(BASE + "/api/master-contracts/upload", { method: "POST", body: f, headers: { Cookie: cookie } });
  return r.json();
}
void up;
const upl = await uploadDocx(legal, original, "perjanjian.docx");
ok(upl.document?.key, "1  berkas .docx diunggah", upl);
const mk = await legal.post("/api/contracts", { creationMode: "upload", uploadedDocument: { key: upl.document.key, url: upl.document.url, fileName: "perjanjian.docx" }, title: "E2E Word", party1Name: "PT A", party2Name: "PT Mitra", party2Type: "Vendor", category: "Vendor", docType: "Perjanjian Kerjasama", startDate: "2026-12-01", endDate: "2027-12-01", clauses: [], variables: {} });
const cid = mk.data.contract?.id;
ok(mk.status === 200 && cid, "1  kontrak Upload Dokumen dibuat", mk.data);
const get = async () => { const x = (await legal.get(`/api/contracts/${cid}`)).data; return x.contract || x; };
const steps = (c: any) => (c.approvalSteps || []).map((s: any) => `${s.approverId}:${s.decision}${s.carriedOver ? "(carry)" : ""}`).join(" ");

// 2. Pengajuan review internal (tanpa cakupan pasal — approval mandiri)
const sub = await legal.post(`/api/contracts/${cid}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
ok(sub.data.contract?.status === "OnReview", "2  diajukan ke Review Internal (A lalu B)", sub.data);

// 3. A membuka editor tinjau (DS mengambil berkas master), tidak mengubah apa pun → Disetujui
const cfgA = (await A.get(`/api/contracts/${cid}/review-doc/config`)).data;
ok(cfgA.enabled && cfgA.config?.document?.url, "3  konfigurasi editor tinjau internal diterbitkan", cfgA);
const masterA = await dsOpen(cfgA.config);
ok((await inspect(masterA)).text.includes("30 hari"), "3  DS menerima berkas master versi berjalan");
ok((cfgA.config.editorConfig.plugins?.pluginsData || []).some((u: string) => u.includes("tracklog-nav")), "3  plugin navigasi Tracklog terpasang di editor tinjau internal");
await dsSave(cfgA.config, masterA, 4); // editor ditutup tanpa perubahan
const aGate = (await A.get(`/api/contracts/${cid}/review-session`)).data;
ok(aGate.canApprove, "3  A tanpa perubahan → Disetujui aktif", aGate);
const aOk = await A.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(aOk.status === 200, "3  A menyetujui", aOk.data);

// 4. B mengubah Pasal 2 dengan Track Changes di editor → tersimpan ke master; B tidak bisa Disetujui → Minta Revisi
const cfgB = (await B.get(`/api/contracts/${cid}/review-doc/config`)).data;
const nameB = cfgB.config.editorConfig.user.name;
await B.post(`/api/contracts/${cid}/review-session/activity`, { dirty: true });
const bDirty = (await B.get(`/api/contracts/${cid}/review-session`)).data;
ok(bDirty.canApprove === false && bDirty.reason === "editor_unsaved", "4  editor B kotor (belum tersimpan) → Disetujui nonaktif", bDirty);
const editedB = await docx(p(r("PERJANJIAN KERJA SAMA LAYANAN")) + P1("30") + p(r("Pasal 2 Kerahasiaan")) + p(r("Para pihak wajib menjaga kerahasiaan "), del(11, IN_A(nameB), "informasi"), ins(12, IN_A(nameB), "data dan dokumen"), r(".")) + P3);
const cbB = await dsSave(cfgB.config, editedB);
ok(cbB.error === 0, "4  callback simpan B diterima server", cbB);
const bGate = (await B.get(`/api/contracts/${cid}/review-session`)).data;
ok(bGate.canApprove === false && bGate.reason === "content_changed", "4  isi berubah (Track Changes B) → Disetujui nonaktif", bGate);
const bApprove = await B.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(bApprove.status === 409, "4  server menolak Disetujui B (409)", bApprove.data);
const bRej = await B.post(`/api/contracts/${cid}/approval-decision`, { decision: "rejected", comment: "Ubah objek kerahasiaan" });
ok(bRej.data.contract?.status === "Draft", "4  B Minta Revisi → Draft (revisi internal)", bRej.data);
const tl1 = (await legal.get(`/api/contracts/${cid}/tracklog`)).data.entries || [];
ok(tl1.some((e: any) => e.before === "informasi" && e.after === "data dan dokumen" && e.author === nameB), "4  Tracklog mencatat perubahan B (sebelum/sesudah, penulis)", tl1.slice(0, 3));

// 5. Pemilik merevisi di editor utama: menerima perubahan B (markup hilang dari berkas) → Tracklog tetap ada
const cfgOwner = (await legal.get(`/api/contracts/${cid}/onlyoffice/config`)).data;
ok(cfgOwner.canEdit, "5  pemilik bisa mengedit saat Draft", cfgOwner);
const revised = await docx(p(r("PERJANJIAN KERJA SAMA LAYANAN")) + P1("30") + P2("Para pihak wajib menjaga kerahasiaan data dan dokumen.") + P3);
const cbO = await dsSave(cfgOwner.config, revised);
ok(cbO.error === 0, "5  revisi pemilik tersimpan", cbO);
const tl2 = (await legal.get(`/api/contracts/${cid}/tracklog`)).data.entries || [];
ok(tl2.some((e: any) => e.after === "data dan dokumen"), "5  setelah markup diterima, riwayat perubahan B tetap ada di Tracklog");

// 6. Ajukan ulang: A sudah setuju → tetap berlaku; B (peminta revisi) wajib review ulang
const prev = null;
const re = await legal.post(`/api/contracts/${cid}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
ok(steps(re.data.contract || {}) === "usr-manager:approved(carry) usr-rev2:pending", "6  pengajuan ulang: approval A tetap berlaku, B ulang", { prev, steps: steps(re.data.contract || {}), err: re.data.error });
const bGate2 = (await B.get(`/api/contracts/${cid}/review-session`)).data;
ok(bGate2.isMyTurn && bGate2.canApprove, "6  baseline baru untuk B → Disetujui aktif", bGate2);
const bOk = await B.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(bOk.data.contract?.status === "ApprovedInternal", "6  B menyetujui → Disetujui Internal", bOk.data.contract?.status);

// 7. Kirim ke pihak eksternal: tamu hanya menerima berkas bersih hasil akhir
const master1 = await legal.call("GET", `/api/contracts/${cid}/review-doc/file?kind=marked`);
const en = await legal.post(`/api/contracts/${cid}/external-review/enable`, {});
ok(en.status === 200, "7  review eksternal dibuka", en.data);
const tok = en.data.token || en.data.contract?.externalReviewToken;
const guest = client(); await guest.post(`/api/external-review/${tok}/unlock`, { code: en.data.accessCode || en.data.code });
const gcfg = (await guest.get(`/api/external-review/${tok}/review-doc/config?name=Sari`)).data;
ok(gcfg.enabled, "7  editor tinjau eksternal diterbitkan", gcfg);
const gFile = await dsOpen(gcfg.config);
const gi = await inspect(gFile);
ok(!gi.hasMarkup && !gi.comments && !gi.people && gi.authors.length === 0, "7  berkas yang diterima DS untuk tamu: tanpa Track Changes, komentar, atau daftar penulis internal", gi);
ok(gi.text.includes("data dan dokumen") && !gi.text.includes("informasi"), "7  tamu melihat hasil akhir revisi internal, bukan teks sebelum revisi", gi.text);
ok(!(gcfg.config.editorConfig.plugins?.pluginsData || []).some((u: string) => u.includes("tracklog-nav")), "7  plugin Tracklog TIDAK dipasang di editor tamu");
const gDoc = await guest.call("GET", `/api/external-review/${tok}/document`);
const gdi = await inspect(gDoc.data as Buffer);
ok(gDoc.status === 200 && !gdi.hasMarkup && !gdi.comments, "7  unduhan /document untuk tamu juga bersih", { status: gDoc.status, gdi });
const gTl = await guest.get(`/api/contracts/${cid}/tracklog`);
ok(gTl.status === 401 || gTl.status === 403, "7  Tracklog tidak bisa diakses tamu", gTl.status);

// 8. Tamu merevisi Pasal 1 (Track Changes) → digabung ke master; master tetap memuat riwayat internal
const gName = gcfg.config.editorConfig.user.name;
// ONLYOFFICE kadang menambah spasi saat menyimpan (kasus nyata: isian kosong "Pada hari ini, , kami" jadi 5 spasi) →
// judul dikembalikan dengan spasi ekstra; ini tidak boleh menggagalkan penggabungan.
const gEdit = await docx(p(r("PERJANJIAN  KERJA     SAMA LAYANAN")) + p(r("Pasal 1 Pembayaran")) + p(r("Pihak Kedua membayar paling lambat "), del(21, IN_A(gName), "30"), ins(22, IN_A(gName), "45"), r(" hari sejak tagihan diterima.")) + P2("Para pihak wajib menjaga kerahasiaan data dan dokumen.") + P3);
const cbG = await dsSave(gcfg.config, gEdit);
ok(cbG.error === 0, "8  callback simpan tamu diterima & digabung", cbG);
const masterAfter = await legal.call("GET", `/api/contracts/${cid}/review-doc/file?kind=marked`);
const mi = await inspect(masterAfter.data as Buffer);
ok(mi.authors.includes(gName), "8  master memuat markup tamu (atas nama Pihak Eksternal) — walau ONLYOFFICE menambah spasi", mi.authors);
ok(!((await get()).externalUnmerged?.length), "8  tidak ada berkas eksternal yang tertunda digabung");
const noRetry = await legal.post(`/api/contracts/${cid}/external-unmerged/retry`, {});
ok(noRetry.status === 400, "8  'Coba gabung lagi' tanpa berkas tertunda → ditolak", noRetry.data);
const internalNow = await legal.call("GET", `/api/contracts/${cid}/review-doc/file?kind=marked`);
ok(internalNow.status === 200, "8  pihak internal tetap mengunduh versi bermarkup lengkap");
const gGate = (await guest.get(`/api/external-review/${tok}/review-session`)).data;
ok(gGate.canApprove === false, "8  isi diubah tamu → Setuju/OK nonaktif", gGate);
const gAp = await guest.post(`/api/external-review/${tok}/approve`, { name: "Sari" });
ok(gAp.status === 409, "8  server menolak Setuju/OK setelah tamu mengubah isi", gAp.data);
// Selama Review Eksternal, master internal dikunci
const cfgL = (await legal.get(`/api/contracts/${cid}/onlyoffice/config`)).data;
ok(cfgL.canEdit === false, "8  editor utama dibuka hanya-baca selama Review Eksternal", { canEdit: cfgL.canEdit });
// Editor yang terlanjur terbuka (config lama dari Draft) mencoba menyimpan → ditolak.
const lockTry = await dsSave(cfgOwner.config, revised);
const masterStill = await inspect((await legal.call("GET", `/api/contracts/${cid}/review-doc/file?kind=marked`)).data as Buffer);
ok(lockTry.error !== 0 && masterStill.authors.includes(gName), "8  simpanan editor utama ditolak; markup tamu di master tetap utuh", { cb: lockTry, authors: masterStill.authors });
const gRev = await guest.post(`/api/external-review/${tok}/request-revision`, { name: "Sari", note: "Tenggat 45 hari" });
ok(gRev.status === 200 && (await get()).status === "Draft", "8  tamu Ajukan Revisi → kembali ke revisi internal", gRev.data);

// 9. Pemilik menerima revisi tamu (Pasal 1) → revisi eksternal: semua reviewer internal meninjau ulang
const cfgO2 = (await legal.get(`/api/contracts/${cid}/onlyoffice/config`)).data;
const rev2 = await docx(p(r("PERJANJIAN KERJA SAMA LAYANAN")) + P1("45") + P2("Para pihak wajib menjaga kerahasiaan data dan dokumen.") + P3);
await dsSave(cfgO2.config, rev2);
// Edit langsung TANPA Track Changes di editor utama (Pasal 3) → harus tetap tercatat di Tracklog
const rev2b = await docx(p(r("PERJANJIAN KERJA SAMA LAYANAN")) + P1("45") + P2("Para pihak wajib menjaga kerahasiaan data dan dokumen.") + p(r("Pasal 3 Transportasi")) + p(r("Pihak Pertama menyediakan layanan transportasi dan akomodasi.")));
const cfgO3 = (await legal.get(`/api/contracts/${cid}/onlyoffice/config`)).data;
await dsSave(cfgO3.config, rev2b);
const tlDirect = (await legal.get(`/api/contracts/${cid}/tracklog`)).data.entries || [];
ok(tlDirect.some((e: any) => (e.after || "").includes("akomodasi")), "9  edit langsung tanpa Track Changes oleh pemilik tercatat di Tracklog", tlDirect.map((e: any) => `${e.source}:${e.before}->${e.after}`));
const re2 = await legal.post(`/api/contracts/${cid}/submit-review`, { approverIds: ["usr-manager", "usr-rev2"] });
ok(steps(re2.data.contract || {}) === "usr-manager:pending usr-rev2:pending", "9  revisi eksternal → A dan B meninjau ulang", steps(re2.data.contract || {}));
const a2a = await A.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
const a2 = await B.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" });
ok(a2a.status === 200 && a2.data.contract?.status === "ApprovedInternal", "9  A lalu B menyetujui → Disetujui Internal", a2.data.contract?.status || a2.data);

// 10. Ronde eksternal 2: tamu setuju tanpa mengubah → Review Final → Proses TTD
const en2 = await legal.post(`/api/contracts/${cid}/external-review/enable`, {});
const tok2 = en2.data.token || en2.data.contract?.externalReviewToken;
const guest2 = client(); await guest2.post(`/api/external-review/${tok2}/unlock`, { code: en2.data.accessCode || en2.data.code });
const g2cfg = (await guest2.get(`/api/external-review/${tok2}/review-doc/config?name=Sari`)).data;
const g2File = await inspect(await dsOpen(g2cfg.config));
ok(!g2File.hasMarkup && g2File.text.includes("45 hari"), "10 ronde 2: tamu menerima berkas bersih berisi hasil revisi terbaru", g2File);
const g2Gate = (await guest2.get(`/api/external-review/${tok2}/review-session`)).data;
const g2Ap = await guest2.post(`/api/external-review/${tok2}/approve`, { name: "Sari" });
const afterExt = await get();
ok(g2Gate.canApprove && g2Ap.status === 200 && afterExt.status === "FinalReview", "10 tamu Setuju/OK → Review Final Internal", { gate: g2Gate, ap: g2Ap.data, st: afterExt.status });
for (const who of [A, B]) {
  const s = (await who.get(`/api/contracts/${cid}/review-session`)).data;
  if (s.isMyTurn) { const d = await who.post(`/api/contracts/${cid}/approval-decision`, { decision: "approved" }); if (d.status !== 200) console.log("   catatan final:", d.data); }
}
const fin = await get();
ok(fin.status === "FullyApproved", "10 Review Final disetujui → Proses TTD (FullyApproved)", { status: fin.status, steps: steps(fin) });
// Berkas untuk TTD yang dapat dilihat pihak luar harus bersih
const signDoc = await legal.call("GET", `/api/contracts/${cid}/document`);
ok(signDoc.status === 200, "10 dokumen siap TTD dapat diunduh internal", signDoc.status);
// Cetak untuk TTD basah: versi bersih; master tidak berubah
const masterBefore = (await legal.call("GET", `/api/contracts/${cid}/review-doc/file?kind=marked`)).data as Buffer;
const printOut = await legal.call("GET", `/api/contracts/${cid}/view-pdf?download=1&print=1`);
const pct = String(printOut.headers.get("content-type"));
let printClean = false;
if (pct.includes("pdf")) printClean = (printOut.data as Buffer).subarray(0, 4).toString() === "%PDF";
else { const pi = await inspect(printOut.data as Buffer); printClean = !pi.hasMarkup && !pi.comments; }
const masterAfterPrint = (await legal.call("GET", `/api/contracts/${cid}/review-doc/file?kind=marked`)).data as Buffer;
ok(printOut.status === 200 && printClean, "10 unduhan TTD basah = versi final bersih", { status: printOut.status, pct });
ok(Buffer.compare(masterBefore, masterAfterPrint) === 0, "10 mencetak tidak mengubah berkas master (Track Changes & komentar tetap)");
const tlEnd = (await legal.get(`/api/contracts/${cid}/tracklog`)).data.entries || [];
ok(tlEnd.some((e: any) => e.after === "45" && e.authorSide === "external") && tlEnd.some((e: any) => e.after === "data dan dokumen"), "10 Tracklog akhir memuat perubahan internal & eksternal", tlEnd.map((e: any) => `${e.authorSide}:${e.before}->${e.after}`));

const dup = tlEnd.filter((e: any) => e.before === "30" && e.after === "45").length;
ok(dup === 1 && tlEnd.filter((e: any) => e.after === "data dan dokumen").length === 1, "10 menerima perubahan terlacak tidak menggandakan entri Tracklog", tlEnd.map((e: any) => `${e.source}:${e.before}->${e.after}`));
ds.close();
console.log(`\n${n - fails}/${n} lulus`);
process.exit(fails ? 1 : 0);
