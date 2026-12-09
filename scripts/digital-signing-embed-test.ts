// Uji penyisipan TTD Digital per pihak ke AREA tanda tangan dokumen (template-docx.ts: sigTable/
// signatureBlockXml/patchLayout), termasuk dokumen "upload" yang BELUM pernah dibangun sistem ini
// (tidak punya blok w:sdt "ttd" sebelumnya) dan kasus dua rangkap.
// Jalankan: npx tsx scripts/digital-signing-embed-test.ts
import assert from "node:assert/strict";
import JSZip from "jszip";
import zlib from "node:zlib";
import { docx, p, r, makeChecker } from "./test-docx.js";
import { patchLayout, readLayout, hasTwoCopies, type DigitalSignatureInput, type SignatureInput } from "../template-docx.js";

const { ok, done } = makeChecker();

// PNG 1x1 merah & biru (header valid, cukup untuk imageInfo()).
function onePxPng(r_: number, g: number, b: number): Buffer {
  // PNG minimal 1x1 dibuat manual (IHDR+IDAT+IEND) — cukup untuk dibaca imageInfo() (lebar/tinggi dari IHDR).
  const sig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(1, 0); ihdr.writeUInt32BE(1, 4); ihdr[8] = 8; ihdr[9] = 6; // 1x1, 8-bit RGBA
  const crc32 = (buf: Buffer) => { let c = ~0; for (const b of buf) { c ^= b; for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1)); } return ~c >>> 0; };
  const chunk = (type: string, data: Buffer) => {
    const len = Buffer.alloc(4); len.writeUInt32BE(data.length, 0);
    const typeData = Buffer.concat([Buffer.from(type, "ascii"), data]);
    const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(typeData), 0);
    return Buffer.concat([len, typeData, crc]);
  };
  const raw = Buffer.concat([Buffer.from([0]), Buffer.from([r_, g, b, 255])]);
  const idatData = zlib.deflateSync(raw);
  return Buffer.concat([sig, chunk("IHDR", ihdr), chunk("IDAT", idatData), chunk("IEND", Buffer.alloc(0))]);
}

(async () => {
  const base = await docx(p(r("Pasal 1. Isi perjanjian yang tidak boleh berubah.")));
  const sigs: SignatureInput[] = [{ role: "Pihak Pertama", name: "Budi" }, { role: "Pihak Kedua", name: "Sari" }];
  const img1: DigitalSignatureInput = { bytes: onePxPng(200, 20, 20) };
  const img2: DigitalSignatureInput = { bytes: onePxPng(20, 20, 200) };

  // 1) Dokumen "upload" TANPA blok ttd sebelumnya: patchLayout tetap bisa menambahkan blok tanda tangan
  //    baru (bukan menebak lokasi di tengah teks asli) tanpa merusak paragraf yang sudah ada.
  const before = await readLayout(base);
  ok(before.ttd === false, "dokumen upload awal belum punya blok tanda tangan");
  const signedOnce = await patchLayout(base, { ttd: { signatures: sigs, options: { copies: 1, meterai: false }, digital: [img1, img2] } });
  const afterOnce = await readLayout(signedOnce);
  ok(afterOnce.ttd === true && afterOnce.digital === true, "blok tanda tangan + gambar TTD berhasil disisipkan");
  const zip1 = await JSZip.loadAsync(signedOnce);
  const xml1 = await zip1.file("word/document.xml")!.async("string");
  ok(xml1.includes("Isi perjanjian yang tidak boleh berubah"), "teks pasal asli tetap utuh, tidak ditimpa");
  ok(xml1.includes("Budi") && xml1.includes("Sari"), "nama kedua pihak muncul di blok tanda tangan");
  const mediaFiles1 = Object.keys(zip1.files).filter((f) => f.startsWith("word/media/") && f !== "word/media/");
  ok(mediaFiles1.length === 2, `dua gambar TTD berbeda tersimpan sebagai media terpisah (ditemukan ${mediaFiles1.length})`);

  // 2) Dua rangkap: setiap rangkap dibangun ulang (bukan ditebak dari teks), sehingga gambar tiap pihak
  //    otomatis muncul independen di KEDUA rangkap.
  const signedTwo = await patchLayout(base, { ttd: { signatures: sigs, options: { copies: 2, meterai: true }, digital: [img1, img2] } });
  ok(await hasTwoCopies(signedTwo), "dua rangkap terbentuk saat copies:2");
  const zip2 = await JSZip.loadAsync(signedTwo);
  const xml2 = await zip2.file("word/document.xml")!.async("string");
  const rangkap1Count = (xml2.match(/Rangkap 1 dari 2/g) || []).length;
  const rangkap2Count = (xml2.match(/Rangkap 2 dari 2/g) || []).length;
  ok(rangkap1Count === 1 && rangkap2Count === 1, "kedua rangkap (1 dari 2, 2 dari 2) masing-masing terbentuk satu kali");
  const mediaFiles2 = Object.keys(zip2.files).filter((f) => f.startsWith("word/media/") && f !== "word/media/");
  ok(mediaFiles2.length === 2, "gambar TTD tetap 2 berkas media (dipakai ulang di kedua rangkap, bukan digandakan per rangkap)");

  // 3) Tanda tangan ulang (re-sign) MENGGANTI blok lama, bukan menumpuk: hanya ada satu blok ttd & dua media.
  const resigned = await patchLayout(signedOnce, { ttd: { signatures: sigs, options: { copies: 1, meterai: false }, digital: [img2, img1] } });
  const zip3 = await JSZip.loadAsync(resigned);
  const xml3 = await zip3.file("word/document.xml")!.async("string");
  ok((xml3.match(/w:tag w:val="layout:ttd"/g) || []).length === 1, "menandatangani ulang mengganti blok lama (tidak menumpuk dua blok ttd)");
  const mediaFiles3 = Object.keys(zip3.files).filter((f) => f.startsWith("word/media/") && f !== "word/media/");
  ok(mediaFiles3.length === 2, "media lama ikut diganti (tidak menyisakan gambar lama yang menumpuk)");

  // 4) Hanya satu pihak yang sudah menandatangani: hanya kolomnya yang terisi, tidak dipaksakan untuk pihak lain.
  const partial = await patchLayout(base, { ttd: { signatures: sigs, options: { copies: 1, meterai: false }, digital: [img1, undefined] } });
  const zip4 = await JSZip.loadAsync(partial);
  const mediaFiles4 = Object.keys(zip4.files).filter((f) => f.startsWith("word/media/") && f !== "word/media/");
  ok(mediaFiles4.length === 1, "hanya satu gambar TTD tersisip ketika baru satu pihak menandatangani");

  done();
})();
