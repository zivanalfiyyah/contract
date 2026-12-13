// PENGAMAN STATUS: kontrak yang sudah DITANDATANGANI tidak boleh kembali ke status sebelum tanda tangan.
//
// Siklus hidup kontrak satu arah: Draft → … → FullyApproved → (TTD) → Arsip → Distribusi → Aktif → TidakAktif/Archived/
// Terminated. Tidak ada alur sah yang mengembalikan kontrak bertanda tangan ke Draft/Review (revisi = Addendum atau
// kontrak baru). Modul ini dipanggil tepat sebelum data disimpan (db.saveDB): bila ada kode mana pun — termasuk yang
// belum ketahuan — yang menurunkan status seperti itu, status dikembalikan ke nilai terakhir yang sah dan kejadiannya
// dicatat lengkap dengan jejak pemanggilnya (stack) supaya penyebabnya bisa dilacak.
//
// Murni (tanpa DB/HTTP). Uji: scripts/status-guard-test.ts.

export const SIGNED_STATUSES: ReadonlySet<string> = new Set(["Arsip", "Distribusi", "Aktif", "TidakAktif", "Archived", "Terminated"]);
export const PRE_SIGNING_STATUSES: ReadonlySet<string> = new Set(["Draft", "OnReview", "ApprovedInternal", "ReviewEksternal", "FinalReview", "FullyApproved"]);

export interface StatusRegression { contractId: string; contractNumber?: string; from: string; to: string }

export class StatusGuard {
  private known = new Map<string, string>();

  /** Catat status saat ini sebagai acuan (dipanggil sesudah data dimuat dari database). */
  seed(contracts: Array<{ id: string; status: string }> | undefined) {
    this.known.clear();
    for (const c of contracts || []) this.known.set(c.id, c.status);
  }

  /**
   * Periksa daftar kontrak sebelum disimpan. Kontrak yang statusnya turun dari "sudah bertanda tangan" ke "sebelum
   * tanda tangan" DIKEMBALIKAN ke status acuan (diubah di tempat). Mengembalikan daftar kejadian untuk dicatat.
   */
  enforce(contracts: Array<{ id: string; status: string; contractNumber?: string }> | undefined): StatusRegression[] {
    const found: StatusRegression[] = [];
    for (const c of contracts || []) {
      const prev = this.known.get(c.id);
      if (prev && SIGNED_STATUSES.has(prev) && PRE_SIGNING_STATUSES.has(c.status)) {
        found.push({ contractId: c.id, contractNumber: c.contractNumber, from: prev, to: c.status });
        c.status = prev;
      }
      this.known.set(c.id, c.status);
    }
    return found;
  }
}
