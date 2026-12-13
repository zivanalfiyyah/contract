// Pulihkan status kontrak yang SUDAH bertanda tangan tapi tercatat kembali ke Draft/Review.
//
// Bawaan = DRY-RUN (hanya menampilkan kandidat, tidak mengubah apa pun):
//   npx tsx scripts/repair-signed-status.ts
// Pulihkan satu kontrak (nomor dokumen ATAU id), status tujuan default "Arsip":
//   npx tsx scripts/repair-signed-status.ts --id 194/PKS-ASMAT/TBK/XII/2026 --apply
//   npx tsx scripts/repair-signed-status.ts --id 194/PKS-ASMAT/TBK/XII/2026 --to Distribusi --apply
// Server sebaiknya dimatikan dulu (docker stop / Ctrl+C) supaya tidak menimpa hasilnya.
//
// Kandidat = status sebelum tanda tangan TETAPI punya bukti sudah ditandatangani (activationProofKey /
// activationProofHash, atau digitalSigning.finalizedAt). Pemulihan hanya dilakukan untuk satu kontrak yang
// disebut lewat --id; tidak pernah massal.
import { initDB, loadDB, saveDB, flushPendingWrites, pool } from "../db";
import { PRE_SIGNING_STATUSES, SIGNED_STATUSES } from "../status-guard";

const args = process.argv.slice(2);
const flag = (n: string) => args.includes(n);
const opt = (n: string) => { const i = args.indexOf(n); return i >= 0 ? args[i + 1] : undefined; };

(async () => {
  await initDB(() => { throw new Error("Database kosong — skrip ini hanya untuk database yang sudah berisi data."); });
  const db = loadDB();
  const contracts = (db.contracts || []) as any[];
  const proof = (c: any) => !!(c.activationProofKey || c.activationProofHash || c.digitalSigning?.finalizedAt);
  const candidates = contracts.filter((c) => PRE_SIGNING_STATUSES.has(c.status) && proof(c));

  const id = opt("--id");
  if (!id) {
    console.log(`Kandidat (status sebelum TTD tetapi punya bukti sudah ditandatangani): ${candidates.length}`);
    for (const c of candidates) {
      console.log(`- ${c.contractNumber}  "${c.title}"  status=${c.status}  TTD digital=${c.digitalSigning?.finalizedAt || "-"}  bukti=${c.activationProofKey || "-"}`);
    }
    console.log("\nTambahkan --id <nomor dokumen> --apply untuk memulihkan satu kontrak.");
    await pool.end();
    return;
  }

  const target = contracts.find((c) => c.id === id || c.contractNumber === id);
  if (!target) { console.error(`Kontrak "${id}" tidak ditemukan.`); await pool.end(); process.exit(1); }
  const to = opt("--to") || "Arsip";
  if (!SIGNED_STATUSES.has(to)) { console.error(`Status tujuan harus salah satu dari: ${[...SIGNED_STATUSES].join(", ")}`); await pool.end(); process.exit(1); }
  if (!proof(target)) { console.error(`${target.contractNumber} tidak punya bukti tanda tangan (activationProofKey/finalizedAt) — tidak dipulihkan.`); await pool.end(); process.exit(1); }
  if (!PRE_SIGNING_STATUSES.has(target.status)) { console.log(`${target.contractNumber} sudah berstatus ${target.status} — tidak ada yang perlu dipulihkan.`); await pool.end(); return; }

  console.log(`${target.contractNumber} "${target.title}": ${target.status} → ${to}${flag("--apply") ? "" : "   (DRY-RUN, tambahkan --apply untuk menyimpan)"}`);
  if (flag("--apply")) {
    const from = target.status;
    target.status = to;
    target.updatedAt = new Date().toISOString();
    db.audits.unshift({
      id: "aud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
      tenantId: target.tenantId, userId: "system", userName: "Skrip pemulihan", userRole: "system",
      timestamp: target.updatedAt, ipAddress: "127.0.0.1",
      contractId: target.id, contractNumber: target.contractNumber,
      action: "Pemulihan Status", details: `Status dipulihkan ${from} → ${to} (kontrak sudah bertanda tangan; scripts/repair-signed-status.ts).`,
    });
    saveDB(db);
    await flushPendingWrites();
    console.log("Tersimpan.");
  }
  await pool.end();
})().catch((e) => { console.error(e); process.exit(1); });
