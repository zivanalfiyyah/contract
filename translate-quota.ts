// KUOTA TRANSLATE — ATOMIK TERHADAP REQUEST BERSAMAAN
//
// Masalah yang diperbaiki (temuan audit): endpoint /translate sebelumnya membaca
// `translateUsageCount` SEBELUM `await ai.models.generateContent(...)`, lalu menambah
// hitungan berdasarkan nilai lama itu SETELAH await selesai. Dua request bersamaan saat
// sisa pemakaian tinggal 1x bisa SAMA-SAMA lolos cek (keduanya membaca nilai lama yang
// sama), sehingga batas 2x bisa terlewati.
//
// Perbaikan: pola RESERVASI. Sebelum proses AI (yang memakai waktu lewat `await`) dimulai,
// ambil "slot" secara SINKRON (cek + catat reservasi dalam satu blok kode tanpa `await` di
// tengahnya). Karena Node.js single-threaded dan tidak ada context-switch di tengah kode
// sinkron, dua request yang datang hampir bersamaan tetap diproses SATU PER SATU pada titik
// reservasi ini — race window yang lama (di seputar `await`) tertutup.
//
//   1. reserveTranslateSlot()  — sinkron, sebelum panggilan AI. Gagal kalau slot (terpakai +
//      yang sedang direservasi) sudah mencapai batas.
//   2. ...proses AI (await)...
//   3. confirmTranslateSlot()  — kalau AI berhasil: reservasi jadi pemakaian permanen.
//      releaseTranslateSlot()  — kalau AI gagal: reservasi dilepas, TIDAK dihitung sbg pemakaian.
//
// Reservasi yang "nyangkut" (proses server mati sebelum sempat confirm/release, mis. restart
// di tengah panggilan AI) otomatis dianggap kedaluwarsa setelah RESERVATION_TTL_MS, supaya
// tidak mengunci slot selamanya — tanpa perlu migration/cleanup job terpisah, karena ini cuma
// soal MENGABAIKAN entri lama saat menghitung, bukan mekanisme penyimpanan baru.
//
// Modul ini murni (tanpa DB/HTTP) supaya bisa diuji langsung: scripts/translate-quota-test.ts.
// Dipakai bersama oleh translate dokumen template/klausul MAUPUN upload .docx — satu
// penghitung kuota per kontrak, bukan dua sistem terpisah.

export const TRANSLATE_MAX_USES = 2;
export const RESERVATION_TTL_MS = 5 * 60 * 1000; // 5 menit

export interface TranslateReservation {
  id: string;
  byId: string;
  byName: string;
  at: string;
}

export interface TranslateUsageLogEntry {
  at: string;
  byId: string;
  byName: string;
}

/** Subset field Contract yang relevan — supaya modul ini tidak perlu import tipe Contract penuh. */
export interface TranslateQuotaState {
  translateUsageCount?: number;
  translateUsageLog?: TranslateUsageLogEntry[];
  translatePendingReservations?: TranslateReservation[];
}

function liveReservations(c: TranslateQuotaState, now: number): TranslateReservation[] {
  return (c.translatePendingReservations || []).filter((r) => now - new Date(r.at).getTime() < RESERVATION_TTL_MS);
}

/** Buang reservasi yang sudah kedaluwarsa dari state (dipanggil di awal setiap operasi). */
export function pruneReservations(c: TranslateQuotaState, now: number = Date.now()): void {
  const live = liveReservations(c, now);
  if (live.length !== (c.translatePendingReservations || []).length) c.translatePendingReservations = live;
}

/** Slot efektif terpakai: pemakaian permanen + reservasi yang masih hidup (belum confirm/release/kedaluwarsa). */
export function effectiveTranslateUsage(c: TranslateQuotaState, now: number = Date.now()): number {
  return (c.translateUsageCount || 0) + liveReservations(c, now).length;
}

/** Reservasi sudah ada & masih hidup dengan id yang sama → ini permintaan yang sama (retry/duplikat), bukan baru. */
export function hasLiveReservation(c: TranslateQuotaState, reservationId: string, now: number = Date.now()): boolean {
  return liveReservations(c, now).some((r) => r.id === reservationId);
}

// `reason`/`used` SELALU ada di tipe ini (opsional, bukan union diskriminasi) dengan sengaja — supaya
// pemanggil tidak bergantung pada TypeScript's control-flow narrowing (yang di proyek berkas tunggal
// raksasa seperti server.ts kadang tidak konsisten); cukup `if (!r.ok)` lalu baca `r.reason`/`r.used` langsung.
export interface ReserveResult { ok: boolean; reason?: "LIMIT_REACHED" | "DUPLICATE_REQUEST"; used?: number }

/**
 * Reservasi slot — panggil SEBELUM `await` proses AI dimulai, dan SINKRON (tidak ada `await`
 * antara pemanggil membaca state dan memanggil fungsi ini) supaya atomik.
 */
export function reserveTranslateSlot(
  c: TranslateQuotaState,
  who: { id: string; name: string },
  reservationId: string,
  now: number = Date.now(),
): ReserveResult {
  pruneReservations(c, now);
  if (hasLiveReservation(c, reservationId, now)) return { ok: false, reason: "DUPLICATE_REQUEST", used: effectiveTranslateUsage(c, now) };
  const used = effectiveTranslateUsage(c, now);
  if (used >= TRANSLATE_MAX_USES) return { ok: false, reason: "LIMIT_REACHED", used };
  c.translatePendingReservations = [...(c.translatePendingReservations || []), { id: reservationId, byId: who.id, byName: who.name, at: new Date(now).toISOString() }];
  return { ok: true };
}

/** Lepas reservasi — proses AI gagal; slot kembali tersedia, TIDAK pernah dihitung sebagai pemakaian. */
export function releaseTranslateSlot(c: TranslateQuotaState, reservationId: string): void {
  c.translatePendingReservations = (c.translatePendingReservations || []).filter((r) => r.id !== reservationId);
}

/** Konfirmasi reservasi — proses AI berhasil; pindah dari "sedang diproses" ke pemakaian permanen & tercatat di log. */
export function confirmTranslateSlot(c: TranslateQuotaState, reservationId: string, who: { id: string; name: string }, at: string): void {
  c.translatePendingReservations = (c.translatePendingReservations || []).filter((r) => r.id !== reservationId);
  c.translateUsageCount = (c.translateUsageCount || 0) + 1;
  c.translateUsageLog = [...(c.translateUsageLog || []), { at, byId: who.id, byName: who.name }];
}
