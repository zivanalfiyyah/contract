// TEKS DOKUMEN BERTANDA TANGAN — dipakai fitur "Bandingkan dengan Dokumen" (Matriks Sandingan).
//
// Isi kontrak yang SAH adalah berkas bertanda tangan (scan TTD basah atau PDF final TTD digital), yaitu
// `masterPdfUrl` / `activationProofKey` yang diisi saat aktivasi. Teks berkas itu dibaca SEKALI (teks PDF
// langsung bila ada, selain itu OCR), disimpan sebagai berkas .txt di penyimpanan, dan kontrak hanya
// menyimpan rujukannya (`contract.signedText`) supaya daftar kontrak tidak membengkak.
//
// `sourceKey` mengikat hasil baca ke berkas bertanda tangan yang dibaca. Kalau berkasnya diganti, hasil lama
// otomatis dianggap TIDAK berlaku (isSignedTextReady → false) dan harus dibaca ulang.
//
// Modul ini murni (tanpa DB/HTTP) dan dipakai bersama server.ts & App.tsx. Uji: scripts/signed-text-test.ts.

export interface SignedTextRef {
  /** Berkas .txt hasil baca (satu paragraf per baris) di penyimpanan. */
  key: string;
  url: string;
  /** Kunci berkas bertanda tangan yang dibaca (lihat signedSourceKeyOf). */
  sourceKey: string;
  /** pdf-text = teks asli PDF (TTD digital), ocr = dibaca AI dari scan, docx = berkas Word. */
  method: "pdf-text" | "ocr" | "docx";
  at: string;
  chars: number;
}

interface SignedLike {
  activationProofKey?: string;
  masterPdfUrl?: string | null;
  signedText?: SignedTextRef;
}

/** Kunci berkas bertanda tangan kontrak ini (kosong = belum punya berkas). Sama dengan loadOcrSourceFile. */
export function signedSourceKeyOf(c: SignedLike): string {
  if (c.activationProofKey) return c.activationProofKey;
  const url = c.masterPdfUrl || "";
  if (!url) return "";
  return url.split("?")[0].split("/").pop() || "";
}

/** Teks berkas bertanda tangan sudah dibaca DAN masih sesuai berkas yang sekarang. */
export function isSignedTextReady(c: SignedLike): boolean {
  const key = signedSourceKeyOf(c);
  return !!key && !!c.signedText && c.signedText.sourceKey === key;
}

const PAGE_MARK_RE = /^\s*--\s*\d+\s+of\s+\d+\s*--\s*$/i;
const PAGE_NO_RE = /^\s*(halaman|page)\s+\d+\s+(dari|of)\s+\d+\s*$/i;
const HEADING_RE = /^\s*(pasal|article|bab|chapter|bagian)\s+([0-9ivxlcdm]+)\b/i;
const BARE_HEADING_RE = /^\s*(pasal|article)\s+[0-9ivxlcdm]+\s*[.:]?\s*$/i;
const LIST_RE = /^\s*(\(?\d{1,2}[.)]|\(?[a-z][.)]|[-•])\s+/i;

/**
 * Teks PDF dibaca per BARIS TAMPILAN (kalimat terpotong di ujung baris). Satukan kembali menjadi paragraf:
 * baris baru dimulai bila baris kosong, judul (Pasal/Bab), butir daftar, atau baris sebelumnya selesai
 * dengan tanda akhir kalimat. Penanda halaman ("-- 1 of 3 --", "Halaman 1 dari 3") dibuang.
 */
export function reflowPdfText(raw: string): string[] {
  const out: string[] = [];
  let cur = "";
  let titleSlot = false; // baris berikutnya tepat sesudah "Pasal N" yang berdiri sendiri = judul pasal
  const flush = () => { const t = cur.replace(/\s+/g, " ").trim(); if (t) out.push(t); cur = ""; };
  for (const line0 of String(raw || "").split(/\r?\n/)) {
    const line = line0.trim();
    if (!line) { flush(); continue; }
    if (PAGE_MARK_RE.test(line) || PAGE_NO_RE.test(line)) continue;
    if (HEADING_RE.test(line) || LIST_RE.test(line)) { flush(); cur = line; titleSlot = BARE_HEADING_RE.test(line); continue; }
    if (titleSlot) {
      titleSlot = false;
      flush();
      // Judul pasal (mis. "Definisi") berdiri sendiri, tidak disambung ke isi.
      if (line.length <= 80 && !/[.;:]$/.test(line) && /^[A-Z]/.test(line)) { out.push(line); continue; }
      cur = line; continue;
    }
    if (cur && /[.;:!?]$/.test(cur.trim())) flush();
    // Baris sebelumnya judul pendek (mis. "Pasal 2 Pembayaran") → judul berdiri sendiri.
    if (cur && HEADING_RE.test(cur) && cur.length <= 80) flush();
    // Baris sebelumnya judul pasal huruf kapital (mis. "KERAHASIAAN") → berdiri sendiri.
    if (cur && cur.length <= 80 && /[A-Z]/.test(cur) && cur === cur.toUpperCase()) flush();
    cur = cur ? `${cur} ${line}` : line;
  }
  flush();
  return out;
}

/**
 * Apakah teks PDF bisa dipakai langsung (PDF digital), atau berkasnya hasil scan (perlu OCR).
 * Scan biasanya tidak punya lapisan teks sama sekali; PDF digital berisi ratusan huruf per halaman.
 */
export function hasUsableTextLayer(paragraphs: string[], pageCount: number): boolean {
  const letters = paragraphs.join(" ").replace(/[^A-Za-z]/g, "").length;
  return letters >= Math.max(200, 150 * Math.max(1, pageCount));
}
