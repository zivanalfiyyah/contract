// Aturan: kapan fitur "Terjemahkan (AI)" boleh dipakai berdasarkan status kontrak.
// Fungsi MURNI (tanpa akses DB/berkas) supaya mudah diuji; server.ts yang mengumpulkan datanya.
//
//  - Draft (termasuk "revisi", yaitu Draft dengan revisionStage) : boleh.
//  - OnReview (Review Internal), ApprovedInternal, FinalReview ("Finalisasi" / Review Final Internal) : boleh, TAPI
//      hanya bila TIDAK ada usulan yang belum diputuskan (Track Changes di dokumen atau usulan coret/ganti), karena
//      Translate menerima semua Track Changes pada versi baru; dan dokumen harus sudah berupa Word (tidak membuat
//      dokumen Word baru di tengah review).
//  - ReviewEksternal : DITOLAK. Penggabungan markup pihak eksternal dibangun dari master awal ronde, sehingga
//      terjemahan yang dibuat di tengah ronde tidak ikut terbawa.
//  - Status lain (FullyApproved/Proses TTD, Arsip, Distribusi, ...) : DITOLAK. Dokumen sudah masuk penandatanganan.
// Kuota maksimal (translate-quota.ts) tetap berlaku di semua status; itu dicek terpisah.

/** Status yang memerlukan pemeriksaan usulan/Track Changes + berkas docx sebelum Translate boleh jalan. */
export const TRANSLATE_REVIEW_STATUSES = ["OnReview", "ApprovedInternal", "FinalReview"] as const;
export const TRANSLATE_STATUSES = ["Draft", ...TRANSLATE_REVIEW_STATUSES] as const;
export const isTranslateReviewStatus = (status: string): boolean => (TRANSLATE_REVIEW_STATUSES as readonly string[]).includes(status);

export interface TranslateGateInput {
  status: string;
  /** Dibaca hanya pada status review (lihat TRANSLATE_REVIEW_STATUSES). */
  pendingSuggestions?: number;
  /** Dibaca hanya pada status review: ada Track Changes di dokumen Word aktif. */
  trackedChanges?: boolean;
  /** Dibaca hanya pada status review: versi aktif sudah berupa .docx. */
  hasDocx?: boolean;
}

export type TranslateGateCode = "STATUS_BLOCKED" | "EXTERNAL_REVIEW" | "PENDING_MARKUP" | "NO_DOCX";
// Sengaja BUKAN union diskriminan (sama seperti ReserveResult di translate-quota.ts): narrowing `if (!r.ok)` tidak
// konsisten di proyek berkas-raksasa ini, jadi `code`/`message` selalu ada di tipe dan terisi bila ok === false.
export interface TranslateGateResult { ok: boolean; code?: TranslateGateCode; message?: string }

export function translateGate(i: TranslateGateInput): TranslateGateResult {
  if (i.status === "Draft") return { ok: true };
  if (i.status === "ReviewEksternal") {
    return {
      ok: false, code: "EXTERNAL_REVIEW",
      message: "Translate tidak bisa dipakai selama Review Eksternal berjalan, karena hasil review pihak eksternal digabung ke dokumen awal ronde. Gunakan setelah ronde eksternal selesai dan dokumen kembali ke tahap revisi.",
    };
  }
  if (!isTranslateReviewStatus(i.status)) {
    return {
      ok: false, code: "STATUS_BLOCKED",
      message: "Translate hanya bisa dipakai sampai tahap Finalisasi (Draft/revisi, Review Internal, dan Finalisasi). Setelah dokumen masuk Proses TTD, isinya tidak boleh berubah lagi.",
    };
  }
  if (!i.hasDocx) {
    return {
      ok: false, code: "NO_DOCX",
      message: "Pada tahap review, Translate hanya bisa dipakai pada dokumen yang sudah berupa Word (.docx).",
    };
  }
  const pending = i.pendingSuggestions || 0;
  if (pending > 0 || i.trackedChanges) {
    const what = pending > 0 && i.trackedChanges
      ? `${pending} usulan coret/ganti dan perubahan Track Changes`
      : pending > 0 ? `${pending} usulan coret/ganti` : "usulan perubahan (Track Changes)";
    return {
      ok: false, code: "PENDING_MARKUP",
      message: `Masih ada ${what} yang belum diputuskan. Terima atau tolak dulu semuanya (dan pastikan perubahan terakhir di editor sudah tersimpan), lalu coba lagi. Ini mencegah usulan reviewer ikut diterima otomatis saat diterjemahkan.`,
    };
  }
  return { ok: true };
}
