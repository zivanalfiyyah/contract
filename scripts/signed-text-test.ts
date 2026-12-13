// Uji teks berkas bertanda tangan (Bandingkan dengan Dokumen). Jalankan: npx tsx scripts/signed-text-test.ts
import { signedSourceKeyOf, isSignedTextReady, reflowPdfText, hasUsableTextLayer } from "../src/signed-text";

let fail = 0;
const ok = (cond: boolean, msg: string) => { console.log(`${cond ? "✓" : "✗"} ${msg}`); if (!cond) fail++; };

ok(signedSourceKeyOf({ activationProofKey: "file-1.pdf", masterPdfUrl: "/uploads/x.pdf" }) === "file-1.pdf", "kunci = activationProofKey bila ada");
ok(signedSourceKeyOf({ masterPdfUrl: "https://cdn/a/file-2.pdf?sig=1" }) === "file-2.pdf", "tanpa activationProofKey: nama berkas masterPdfUrl");
ok(signedSourceKeyOf({}) === "", "tanpa berkas: kosong");
const ref = { key: "t.txt", url: "/uploads/t.txt", sourceKey: "file-1.pdf", method: "ocr" as const, at: "", chars: 10 };
ok(isSignedTextReady({ activationProofKey: "file-1.pdf", signedText: ref }), "siap bila berkas sama");
ok(!isSignedTextReady({ activationProofKey: "file-9.pdf", signedText: ref }), "kedaluwarsa bila berkas bertanda tangan diganti");
ok(!isSignedTextReady({ activationProofKey: "file-1.pdf" }), "belum siap bila belum dibaca");

const raw = [
  "PERJANJIAN KERJA SAMA",
  "Nomor: 190/PKS",
  "",
  "Pasal 1",
  "KERAHASIAAN",
  "Para Pihak wajib menjaga kerahasiaan",
  "informasi selama perjanjian berlaku.",
  "-- 1 of 2 --",
  "Halaman 1 dari 2",
  "Pasal 2 Pembayaran",
  "1. Pembayaran dilakukan dalam 14",
  "hari kalender.",
  "2. Denda keterlambatan 1%.",
].join("\n");
const paras = reflowPdfText(raw);
ok(paras.includes("Para Pihak wajib menjaga kerahasiaan informasi selama perjanjian berlaku."), "baris terpotong disatukan jadi satu paragraf");
ok(paras.includes("Pasal 1") && paras.includes("KERAHASIAAN"), "judul pasal & judul kapital berdiri sendiri");
ok(!paras.some((p) => /of 2|Halaman 1 dari/.test(p)), "penanda halaman dibuang");
ok(paras.includes("1. Pembayaran dilakukan dalam 14 hari kalender.") && paras.includes("2. Denda keterlambatan 1%."), "butir daftar terpisah");
ok(paras.includes("Pasal 2 Pembayaran"), "judul pasal satu baris tetap utuh");

ok(!hasUsableTextLayer([], 3), "scan tanpa teks → perlu OCR");
ok(hasUsableTextLayer(["Lorem ipsum dolor sit amet ".repeat(40)], 2), "PDF digital ber-teks → pakai teks PDF");

console.log(fail ? `\n${fail} gagal` : "\nSemua lulus");
process.exit(fail ? 1 : 0);
