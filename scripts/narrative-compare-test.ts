// Uji perbandingan narasi. Jalankan: npx tsx scripts/narrative-compare-test.ts
import { compareNarratives, unitsFromParagraphs, unitsFromClauses } from "../src/narrative-compare.js";
import { makeChecker } from "./test-docx.js";

const { ok, done } = makeChecker();
const oldDoc = unitsFromParagraphs([
  "Pasal 1", "Definisi", "Perjanjian ini mengatur kerja sama layanan.",
  "Pasal 2", "Pembayaran", "Pihak B membayar biaya layanan paling lambat 30 hari sejak tagihan diterima.",
  "Pasal 3", "Transportasi", "Pihak A wajib menyediakan layanan transportasi kepada Pihak B.",
  "Pasal 4", "Kerahasiaan", "Para pihak wajib menjaga kerahasiaan informasi.",
  "Pasal 5", "Lain-lain", "Hal yang belum diatur akan dibicarakan kemudian.",
]);
const newDoc = unitsFromParagraphs([
  "Pasal 1", "Definisi", "Perjanjian ini mengatur kerja sama layanan.",
  "Pasal 2", "Ruang Lingkup", "Layanan meliputi pengantaran barang antar kota.",
  "Pasal 3", "Pembayaran", "Pihak B membayar biaya layanan paling lambat 14 hari sejak tagihan diterima.",
  "Pasal 4", "Transportasi", "Pihak A wajib menyediakan layanan transportasi kepada Pihak B.",
  "Pasal 5", "Lain-lain", "Para pihak wajib menjaga kerahasiaan informasi.",
]);
const res = compareNarratives(oldDoc, newDoc);
const find = (needle: string) => res.rows.find((x) => (x.new?.text || x.old?.text || "").includes(needle))!;
const transport = find("transportasi");
ok(transport.status === "tetap" && transport.renumbered && transport.old!.label === "Pasal 3" && transport.new!.label === "Pasal 4", "narasi sama Pasal 3 → Pasal 4: dikenali sama (hanya nomor berubah)");
ok(transport.implications.some((i) => /nomor pasal/.test(i)), "implikasi menyebut hanya nomor pasal yang berubah");
const pay = find("paling lambat");
ok(pay.status === "diubah" && pay.parts!.some((x) => x.removed && x.value.includes("30")) && pay.parts!.some((x) => x.added && x.value.includes("14")), "perubahan substansi terdeteksi + bagian teks spesifik (30 → 14)");
ok(pay.implications.some((i) => /30/.test(i) && /14/.test(i)), "implikasi perubahan angka/tenggat dijelaskan");
ok(pay.categories.includes("Perubahan pembayaran"), "kategori status: pembayaran terdeteksi pada perubahan tenggat biaya");
const dur = compareNarratives(unitsFromClauses([{ title: "X", text: "Jangka waktu perjanjian ini berlaku selama 1 tahun." }]), unitsFromClauses([{ title: "X", text: "Jangka waktu perjanjian ini berlaku selama 2 tahun." }]));
ok(dur.rows[0].categories.includes("Perubahan jangka waktu"), "kategori status: jangka waktu terdeteksi via kata kunci");
ok(find("pengantaran").categories.includes("Penambahan"), "kategori status: narasi baru → Penambahan");
ok(find("belum diatur").categories.includes("Penghapusan"), "kategori status: narasi dihapus → Penghapusan");
ok(find("pengantaran").status === "baru", "narasi baru terdeteksi");
ok(find("belum diatur").status === "dihapus", "narasi dihapus terdeteksi");
const conf = find("kerahasiaan informasi");
ok(conf.status === "tetap" && conf.renumbered, "narasi kerahasiaan (Pasal 4 → Pasal 5) tetap sama");
ok(res.summary.diubah === 1 && res.summary.baru === 1 && res.summary.dihapus === 1, "ringkasan status benar");

// Urutan relatif berubah → "pindah".
const a = unitsFromClauses([{ title: "A", text: "Satu satu satu." }, { title: "B", text: "Dua dua dua." }, { title: "C", text: "Tiga tiga tiga." }]);
const b = unitsFromClauses([{ title: "C", text: "Tiga tiga tiga." }, { title: "A", text: "Satu satu satu." }, { title: "B", text: "Dua dua dua." }]);
const mv = compareNarratives(a, b);
ok(mv.rows.filter((x) => x.status === "pindah").length === 1 && mv.rows.filter((x) => x.status === "tetap").length === 2, "narasi yang urutannya berpindah ditandai 'pindah' (minimal)");
// Kewajiban → larangan.
const k = compareNarratives(unitsFromClauses([{ title: "X", text: "Pihak B wajib membayar denda keterlambatan." }]), unitsFromClauses([{ title: "X", text: "Pihak B dapat membayar denda keterlambatan." }]));
ok(k.rows[0].status === "diubah" && k.rows[0].implications.some((i) => /kewajiban/i.test(i)), "perubahan wajib → dapat menghasilkan implikasi kewajiban");
// ---------------------------------------------------------------------------------------------------------------
// Matriks gaya JDIH: Identitas Dokumen satu baris, ketentuan ditulis ulang = satu baris "Diubah", implikasi spesifik.
// ---------------------------------------------------------------------------------------------------------------
const idOld = unitsFromParagraphs(["COOPERATION AGREEMENT", "QnTrans Cooperation Agreement", "PT SEMESTA DIGITAL TERPADU", "Jakarta Selatan", "031-5552-4067", "Pasal 1", "Ruang Lingkup", "Para pihak sepakat bekerja sama dalam layanan antar kota."]);
const idNew = unitsFromParagraphs(["PERJANJIAN KERJASAMA", "PT SEMESTA DIGITAL TERPADU", "Jakarta Selatan", "031-5552-4067", "Pasal 1", "Ruang Lingkup", "Para pihak sepakat bekerja sama dalam layanan antar kota."]);
const idRes = compareNarratives(idOld, idNew);
ok(idRes.rows.length === 2, "paragraf Pembukaan digabung: hanya 1 baris identitas + 1 baris pasal (bukan baris per paragraf)");
const idRow = idRes.rows[0];
ok(idRow.old?.heading === "Identitas Dokumen" && idRow.new?.heading === "Identitas Dokumen" && idRow.status === "diubah", "baris Identitas Dokumen berstatus Diubah (judul berubah), bukan Dihapus + Baru");
ok(idRes.summary.dihapus === 0 && idRes.summary.baru === 0 && idRes.summary.tetap === 1, "ringkasan: tidak ada Dihapus/Baru palsu dari paragraf pembukaan");
const idSame = compareNarratives(idNew, idNew);
ok(idSame.rows[0].status === "tetap" && idSame.summary.tetap === 2, "identitas tidak berubah → Tetap (bisa disembunyikan)");
const idForce = compareNarratives(
  unitsFromParagraphs(["AGREEMENT", "Acme Ltd", "Singapore", "Pasal 1", "Umum", "Isi pasal satu yang sama persis."]),
  unitsFromParagraphs(["PERJANJIAN", "PT Beta Makmur", "Bandung", "Pasal 1", "Umum", "Isi pasal satu yang sama persis."]),
);
ok(idForce.rows.length === 2 && idForce.rows[0].status === "diubah", "identitas yang sangat berbeda tetap dipasangkan sebagai satu baris Diubah");
ok(idForce.rows[0].implications.some((i) => /Identitas dokumen|Nama pihak/.test(i)), "implikasi identitas menyebut identitas/nama pihak");
const noPasal = compareNarratives(unitsFromParagraphs(["Satu baris.", "Dua baris."]), unitsFromParagraphs(["Satu baris.", "Dua baris."]));
ok(noPasal.rows.length === 2, "dokumen tanpa Pasal tidak digabung menjadi satu baris raksasa");

// Ketentuan ditulis ulang di pasal yang sama → satu baris Diubah (bukan Dihapus + Baru), dengan nominal & tenggat spesifik.
const rwOld = unitsFromParagraphs([
  "Pasal 1", "Umum", "Perjanjian ini mengatur kerja sama layanan.",
  "Pasal 2", "Pembayaran", "Pihak B membayar biaya layanan sebesar Rp 10.000.000 paling lambat 30 hari sejak tagihan diterima melalui transfer bank.",
  "Pasal 3", "Penutup", "Hal lain diatur kemudian.",
]);
const rwNew = unitsFromParagraphs([
  "Pasal 1", "Umum", "Perjanjian ini mengatur kerja sama layanan.",
  "Pasal 2", "Pembayaran", "Pembayaran dilakukan oleh Pihak B dengan nilai Rp 12.500.000 selambatnya 14 hari setelah invoice diterima.",
  "Pasal 3", "Penutup", "Hal lain diatur kemudian.",
]);
const rw = compareNarratives(rwOld, rwNew);
ok(rw.summary.diubah === 1 && rw.summary.baru === 0 && rw.summary.dihapus === 0 && rw.summary.tetap === 2, "ketentuan ditulis ulang di pasal yang sama → 1 baris Diubah (bukan Dihapus + Baru)");
const rwRow = rw.rows.find((r) => r.status === "diubah")!;
ok(rwRow.implications.some((i) => /Nominal berubah/.test(i) && /rp 10\.000\.000/.test(i) && /rp 12\.500\.000/.test(i)), "implikasi menyebut perubahan nominal secara spesifik");
ok(rwRow.implications.some((i) => /Jangka waktu\/tenggat berubah/.test(i) && /30 hari/.test(i) && /14 hari/.test(i)), "implikasi menyebut perubahan tenggat (30 hari → 14 hari)");
ok(rwRow.categories.includes("Perubahan pembayaran"), "kategori pembayaran terdeteksi");

// Tanggal & nama pihak.
const dp = compareNarratives(
  unitsFromClauses([{ title: "Para Pihak", text: "Perjanjian dibuat antara PT Alfa Sejahtera dan Pihak Kedua, berlaku sejak 1 Januari 2026." }]),
  unitsFromClauses([{ title: "Para Pihak", text: "Perjanjian dibuat antara PT Beta Makmur dan Pihak Kedua, berlaku sejak 1 Maret 2026." }]),
);
ok(dp.rows[0].implications.some((i) => /Tanggal berubah: 1 januari 2026 → 1 maret 2026/.test(i)), "implikasi menyebut perubahan tanggal");
ok(dp.rows[0].implications.some((i) => /Nama pihak berubah: pt alfa sejahtera → pt beta makmur/.test(i)), "implikasi menyebut perubahan nama pihak");

// Isi yang benar-benar tidak berhubungan di pasal berbeda tidak dipaksa berpasangan.
const un = compareNarratives(
  unitsFromParagraphs(["Pasal 1", "Armada", "Ketentuan mengenai pemeliharaan armada kendaraan operasional.", "Pasal 2", "B", "Teks tetap yang sama."]),
  unitsFromParagraphs(["Pasal 1", "Sengketa", "Sengketa diselesaikan melalui arbitrase di Jakarta.", "Pasal 2", "B", "Teks tetap yang sama."]),
);
ok(un.summary.baru === 1 && un.summary.dihapus === 1 && un.summary.diubah === 0, "isi tidak berhubungan dengan judul berbeda tetap Dihapus + Baru (tidak dipaksa jadi Diubah)");

// Tanpa Pasal terdeteksi (semua berlabel Pembukaan): baris pendek di awal tetap digabung jadi satu Identitas Dokumen.
const flat = (extra: string[]) => unitsFromParagraphs(["COOPERATION AGREEMENT", "QnTrans Cooperation Agreement", "NUMBER 173/PKS-TIKETUX/TBK/XII/2026", "PT SEMESTA DIGITAL TERPADU", "Jakarta Selatan", ...extra]);
const flatOld = flat(["Para pihak sepakat untuk bekerja sama dalam layanan antar kota sesuai ketentuan perjanjian ini."]);
const flatNew = unitsFromParagraphs(["PERJANJIAN KERJASAMA", "Perjanjian Kerjasama QnTrans v2", "NOMOR 174/PKS-TIKETUX/TBK/XII/2026", "PT SEMESTA DIGITAL TERPADU", "Jakarta Selatan", "Para pihak sepakat untuk bekerja sama dalam layanan antar kota sesuai ketentuan perjanjian ini."]);
const fl = compareNarratives(flatOld, flatNew);
ok(fl.rows.length === 2 && fl.rows[0].new?.heading === "Identitas Dokumen" && fl.rows[0].status === "diubah", "tanpa Pasal terdeteksi: baris pendek awal tetap jadi satu Identitas Dokumen (Diubah)");
ok(fl.rows[1].status === "tetap", "tanpa Pasal terdeteksi: paragraf isi tidak ikut tergabung ke identitas");
const vn = compareNarratives(unitsFromClauses([{ title: "X", text: "Perjanjian Kerjasama QnTrans nomor 173/PKS-TIKETUX/TBK/XII/2026 berlaku." }]), unitsFromClauses([{ title: "X", text: "Perjanjian Kerjasama QnTrans v2 nomor 174/PKS-TIKETUX/TBK/XII/2026 berlaku." }]));
ok(vn.rows[0].implications.some((i) => /Nomor dokumen berubah: 173\/pks/.test(i)) && vn.rows[0].implications.some((i) => /Versi berubah: — → v2/.test(i)), "implikasi menyebut perubahan nomor dokumen dan versi");

done();
