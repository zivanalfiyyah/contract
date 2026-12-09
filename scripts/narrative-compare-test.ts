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
done();
