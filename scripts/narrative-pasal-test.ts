// Uji matriks "hanya Pasal" (pasalOnlyUnits). Jalankan: npx tsx scripts/narrative-pasal-test.ts
import { unitsFromParagraphs, unitsFromClauses, pasalOnlyUnits, compareNarratives, anchorClauseTitles } from "../src/narrative-compare";

let fail = 0;
const ok = (cond: boolean, msg: string) => { console.log(`${cond ? "✓" : "✗"} ${msg}`); if (!cond) fail++; };

const doc = unitsFromParagraphs([
  "PT SEMESTA DIGITAL TERPADU", "PERJANJIAN KERJASAMA", "NOMOR: 190/PKS-ASMAT/TBK/XII/2026",
  "Pada hari ini, Kamis, 10 Desember 2026, kami yang bertandatangan di bawah ini:",
  "PIHAK KEDUA: sasa, berdomisili di Bandung, selanjutnya disebut sebagai Pihak Kedua.",
  "BAB I", "KETENTUAN UMUM",
  "Pasal 1", "Definisi",
  "Dalam perjanjian ini yang dimaksud dengan:",
  "1. Pekerjaan adalah jasa yang diberikan Pihak Kedua.",
  "2. Upah adalah imbalan dalam bentuk uang.",
  "Pasal 2: Pembayaran",
  "(1) Pembayaran dilakukan dalam 14 hari kalender.",
  "(2) Denda keterlambatan sebagai berikut:",
  "a. 1% per hari;",
  "b. paling banyak 5%.",
  "Pasal 3 Penutup",
  "Demikian Perjanjian ini dibuat dalam rangkap dua.",
  "PIHAK PERTAMA", "PIHAK KEDUA", "Budi Santoso", "Direktur",
]);
const r = pasalOnlyUnits(doc);
const labels = r.units.map((u) => u.label);
ok(r.detected, "Pasal terdeteksi");
ok(!r.units.some((u) => /SEMESTA|Pada hari ini|PIHAK KEDUA: sasa|KETENTUAN UMUM/.test(u.text)), "pembukaan, komparisi & judul Bab dibuang");
ok(labels.every((l) => l.startsWith("Pasal")), "semua baris berlabel Pasal");
ok(labels.includes("Pasal 1 angka 1") && labels.includes("Pasal 1 angka 2"), "angka terdeteksi (Pasal 1 angka 1/2)");
ok(labels.includes("Pasal 2 ayat (1)") && labels.includes("Pasal 2 ayat (2) huruf a") && labels.includes("Pasal 2 ayat (2) huruf b"), "ayat & huruf terdeteksi");
ok(r.units.find((u) => u.label === "Pasal 1 angka 1")?.text === "Pekerjaan adalah jasa yang diberikan Pihak Kedua.", "penanda angka dipindah dari teks ke label");
ok(!r.units.some((u) => /Budi Santoso|Direktur|^PIHAK PERTAMA$/.test(u.text)), "blok tanda tangan setelah \"Demikian\" dibuang");
ok(r.units.some((u) => u.label === "Pasal 3" && /^Demikian/.test(u.text)), "kalimat penutup tetap ada");

const tpl = pasalOnlyUnits(unitsFromClauses([{ title: "Ruang Lingkup", text: "Pihak Kedua menyediakan jasa." }], { preamble: "PT A\nPada hari ini kami:" }));
ok(tpl.units.length === 1 && tpl.units[0].label === "Pasal 1", "dokumen template: pembukaan dibuang, Pasal 1 tetap");

const none = pasalOnlyUnits(unitsFromParagraphs(["Paragraf satu.", "Paragraf dua."]));
ok(!none.detected && none.units.length === 2, "tanpa judul Pasal: dikembalikan apa adanya");

const a = pasalOnlyUnits(unitsFromParagraphs(["Pasal 1", "1. Ketenagakerjaan adalah segala hal yang berhubungan dengan tenaga kerja."])).units;
const b = pasalOnlyUnits(unitsFromParagraphs(["Pasal 1", "1. Ketenagakerjaan adalah segala hal yang berhubungan dengan tenaga kerja dan/atau pemberi kerja.", "4. Tenaga Kerja Sektor Informal adalah setiap orang yang bekerja pada usaha sektor informal."])).units;
const cmp = compareNarratives(a, b);
ok(cmp.summary.diubah === 1 && cmp.summary.baru === 1, "contoh JDIH: Pasal 1 angka 1 diubah, Pasal 1 angka 4 baru");

// Kasus nyata (190, teks PDF bertanda tangan): blok tanda tangan tersambung ke pasal terakhir.
const signed = [
  "PT SEMESTA DIGITAL TERPADU", "PERJANJIAN KERJASAMA", "NOMOR: 190/PKS-ASMAT/TBK/XII/2026",
  "Definisi & Penafsiran", "Kecuali ditentukan lain dalam Perjanjian ini, seluruh istilah memiliki arti sesuai hukum.",
  "Ruang Lingkup Pekerjaan", "Pihak Kedua sepakat untuk menyediakan jasa sesuai spesifikasi teknis.",
  "Nilai Kontrak & Pembayaran", "Nilai Kontrak yang disepakati adalah sebesar Rp 5.000.000 dan dibayar setelah BAST diterima oleh Pihak Kesatu.",
  "Rangkap tunggal — bermeterai pada Pihak Pertama PIHAK PERTAMA PIHAK KEDUA METERAI Rp10.000 ( BP ) ( aklep )",
];
const sysTitles = ["Definisi & Penafsiran", "Ruang Lingkup Pekerjaan", "Nilai Kontrak & Pembayaran"];
const sysContents = ["Kecuali ditentukan lain dalam Perjanjian ini, seluruh istilah memiliki arti sesuai hukum.", "Pihak Kedua sepakat untuk menyediakan jasa sesuai spesifikasi teknis.", "Nilai Kontrak yang disepakati adalah sebesar {{ContractValue}} dan dibayar setelah BAST diterima oleh Pihak Kesatu."];
const anch = anchorClauseTitles(signed, sysTitles, sysContents)!;
const sp = pasalOnlyUnits(unitsFromParagraphs(anch)).units;
ok(sp.length === 3 && sp.map((u) => u.label).join("|") === "Pasal 1|Pasal 2|Pasal 3", "190: tepat 3 pasal");
ok(!sp.some((u) => /Rangkap|METERAI|PIHAK PERTAMA|aklep/.test(u.text)), "190: blok tanda tangan tidak masuk Pasal 3");
// Tanpa daftar pasal di sistem (dokumen upload): blok tanda tangan yang TERSAMBUNG di paragraf tetap dipotong.
const up = pasalOnlyUnits(unitsFromParagraphs(["Pasal 1", "Ketentuan", "Para pihak sepakat atas ketentuan ini. Rangkap 1 dari 2 — dipegang Pihak Pertama PIHAK PERTAMA PIHAK KEDUA ( Budi ) ( Sasa )"])).units;
ok(up.length === 1 && up[0].text === "Para pihak sepakat atas ketentuan ini.", "upload: tanda tangan tersambung dipotong");
// Kalimat pasal biasa yang menyebut meterai/rangkap tidak terpotong.
const legit = pasalOnlyUnits(unitsFromParagraphs(["Pasal 9", "Bea meterai ditanggung Pihak Pertama dan perjanjian dibuat dalam rangkap dua."])).units;
ok(legit[0]?.text === "Bea meterai ditanggung Pihak Pertama dan perjanjian dibuat dalam rangkap dua.", "kalimat pasal yang menyebut meterai/rangkap tetap utuh");

console.log(fail ? `\n${fail} gagal` : "\nSemua lulus");
process.exit(fail ? 1 : 0);
