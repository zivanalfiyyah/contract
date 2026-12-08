// Uji kuota translate (atomik terhadap request bersamaan). Jalankan: npx tsx scripts/translate-quota-test.ts
import {
  reserveTranslateSlot, releaseTranslateSlot, confirmTranslateSlot, effectiveTranslateUsage,
  hasLiveReservation, pruneReservations, TranslateQuotaState, TRANSLATE_MAX_USES, RESERVATION_TTL_MS,
} from "../translate-quota.js";

function makeChecker() {
  let failed = 0;
  const ok = (cond: boolean, msg: string) => { if (!cond) { failed++; console.error("GAGAL:", msg); } else console.log("ok   :", msg); };
  return { ok, done: () => { if (failed) { console.error(`\n${failed} uji GAGAL`); process.exit(1); } console.log("\nSemua uji lulus."); } };
}
const { ok, done } = makeChecker();

const BP = { id: "u-bp", name: "Budi (BP)" };
const AE = { id: "u-ae", name: "Ani (AE)" };

// 1. Pemakaian sekuensial normal: reserve → confirm dua kali tepat mencapai batas, ketiga ditolak.
{
  const c: TranslateQuotaState = {};
  const r1 = reserveTranslateSlot(c, BP, "req-1");
  ok(r1.ok === true, "1a reservasi pertama berhasil");
  confirmTranslateSlot(c, "req-1", BP, new Date().toISOString());
  ok(effectiveTranslateUsage(c) === 1, "1b setelah confirm pertama, pemakaian = 1");

  const r2 = reserveTranslateSlot(c, AE, "req-2");
  ok(r2.ok === true, "1c reservasi kedua berhasil");
  confirmTranslateSlot(c, "req-2", AE, new Date().toISOString());
  ok(effectiveTranslateUsage(c) === TRANSLATE_MAX_USES, "1d setelah confirm kedua, pemakaian = batas maksimal (2)");

  const r3 = reserveTranslateSlot(c, BP, "req-3");
  ok(r3.ok === false && !r3.ok && r3.reason === "LIMIT_REACHED", "1e pemakaian ketiga DITOLAK (sudah mencapai batas)");
}

// 2. REGRESI race condition: dua request "bersamaan" (reserve dipanggil dua-duanya SEBELUM salah satu confirm)
//    ketika sisa slot tinggal 1 — hanya SATU yang boleh berhasil mendapat slot terakhir.
{
  const c: TranslateQuotaState = { translateUsageCount: 1 }; // sudah terpakai 1x, tersisa 1 slot
  const reqA = reserveTranslateSlot(c, BP, "race-a"); // request A reservasi dulu (meniru: lolos cek SEBELUM await AI)
  const reqB = reserveTranslateSlot(c, AE, "race-b"); // request B datang SAAT A masih "diproses" (belum confirm/release)
  ok(reqA.ok === true, "2a request A (datang lebih dulu) berhasil ambil slot terakhir");
  ok(reqB.ok === false && !reqB.ok && reqB.reason === "LIMIT_REACHED", "2b request B (bersamaan) DITOLAK — tidak ikut lolos walau A belum confirm");
  // A akhirnya berhasil diterjemahkan → confirm. Total pemakaian tetap 2, TIDAK melebihi batas.
  confirmTranslateSlot(c, "race-a", BP, new Date().toISOString());
  ok(effectiveTranslateUsage(c) === 2, "2c total pemakaian akhir tetap 2 (tidak terlewati walau 2 request bersamaan)");
}

// 3. Kegagalan proses AI → reservasi dilepas, slot kembali tersedia, TIDAK terhitung sebagai pemakaian.
{
  const c: TranslateQuotaState = { translateUsageCount: 1 };
  const r1 = reserveTranslateSlot(c, BP, "fail-1");
  ok(r1.ok === true, "3a reservasi untuk percobaan yang akan gagal berhasil diambil");
  ok(effectiveTranslateUsage(c) === 2, "3b sementara direservasi, pemakaian efektif terhitung penuh (2)");
  releaseTranslateSlot(c, "fail-1"); // proses AI gagal (mis. error Gemini / timeout)
  ok(effectiveTranslateUsage(c) === 1, "3c setelah dilepas (gagal), pemakaian kembali ke 1 — tidak dihitung sbg pemakaian sah");
  ok((c.translateUsageCount || 0) === 1, "3d translateUsageCount permanen TIDAK bertambah akibat kegagalan");
  // Slot yang dilepas bisa dipakai lagi oleh percobaan berikutnya.
  const r2 = reserveTranslateSlot(c, BP, "retry-1");
  ok(r2.ok === true, "3e setelah dilepas, percobaan ulang (reservationId baru) berhasil ambil slot");
  confirmTranslateSlot(c, "retry-1", BP, new Date().toISOString());
  // Awal skenario ini di-seed translateUsageCount:1 (pemakaian sebelumnya, di luar skenario ini) + log kosong;
  // hanya SATU confirm yang terjadi di sini (retry-1) setelah kegagalan dilepas, jadi log bertambah SATU entri.
  ok((c.translateUsageCount || 0) === 2 && (c.translateUsageLog || []).length === 1, "3f percobaan ulang yang berhasil tercatat sebagai 1 pemakaian sah (log akurat)");
}

// 4. Retry dengan reservationId yang SAMA (klien mengirim ulang permintaan yang sama persis, mis. karena
//    jaringan terputus sebelum respons diterima) → TIDAK dihitung dua kali, ditolak sebagai duplikat selama
//    reservasi pertama masih hidup.
{
  const c: TranslateQuotaState = {};
  const r1 = reserveTranslateSlot(c, BP, "same-key");
  ok(r1.ok === true, "4a permintaan pertama berhasil reservasi");
  const r2 = reserveTranslateSlot(c, BP, "same-key"); // retry — reservationId sama, request pertama belum confirm/release
  ok(r2.ok === false && !r2.ok && r2.reason === "DUPLICATE_REQUEST", "4b retry dengan id sama DITOLAK sbg duplikat, bukan reservasi baru");
  ok(effectiveTranslateUsage(c) === 1, "4c pemakaian efektif tetap 1 (retry tidak menambah slot kedua)");
  ok(hasLiveReservation(c, "same-key"), "4d hasLiveReservation mengenali reservasi yang masih hidup");
}

// 5. Reservasi yang "nyangkut" (server mati sebelum confirm/release) kedaluwarsa otomatis setelah TTL —
//    tidak mengunci slot selamanya.
{
  const longAgo = Date.now() - RESERVATION_TTL_MS - 1000;
  const c: TranslateQuotaState = { translatePendingReservations: [{ id: "orphan", byId: BP.id, byName: BP.name, at: new Date(longAgo).toISOString() }] };
  ok(effectiveTranslateUsage(c) === 0, "5a reservasi kedaluwarsa tidak dihitung dalam pemakaian efektif");
  pruneReservations(c);
  ok((c.translatePendingReservations || []).length === 0, "5b pruneReservations membuang reservasi kedaluwarsa dari state");
  const r1 = reserveTranslateSlot(c, AE, "after-expiry");
  ok(r1.ok === true, "5c slot yang tadinya 'nyangkut' bisa dipakai lagi setelah kedaluwarsa");
}

done();
