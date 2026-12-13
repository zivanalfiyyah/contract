// DIAGNOSIS BACA-SAJA: kapan terakhir data benar-benar tersimpan di Postgres, dan kontrak mana yang statusnya
// tertinggal dari catatan audit. TIDAK mengubah apa pun.
//   npx tsx scripts/diagnose-persistence.ts            (memakai DATABASE_URL dari .env)
//   npx tsx scripts/diagnose-persistence.ts 194 175 190  (nomor urut kontrak yang ingin diperiksa)
import "dotenv/config";
import pg from "pg";

const url = process.env.DATABASE_URL;
if (!url) { console.error("DATABASE_URL belum diset (.env)."); process.exit(2); }
const pool = new pg.Pool({ connectionString: url, ssl: /sslmode=require|neon\.tech/.test(url) ? { rejectUnauthorized: false } : undefined });
const want = process.argv.slice(2);

(async () => {
  const q = async (sql: string, p: any[] = []) => (await pool.query(sql, p)).rows;
  console.log("== 1. Terakhir data tersimpan di database ==");
  console.log("kontrak terakhir diubah :", (await q(`SELECT max(data->>'updatedAt') AS t FROM contracts`))[0].t);
  console.log("audit terakhir          :", (await q(`SELECT max(data->>'timestamp') AS t FROM audits`))[0].t);
  console.log("\n== 2. Jumlah catatan audit per hari (7 hari terakhir tersimpan) ==");
  for (const r of await q(`SELECT substr(data->>'timestamp',1,10) AS d, count(*)::int AS n FROM audits GROUP BY 1 ORDER BY 1 DESC LIMIT 7`)) console.log(r.d, r.n);

  console.log("\n== 3. Kontrak yang punya audit 'Activate Contract' tetapi status di database BUKAN Arsip/Distribusi/Aktif ==");
  const mism = await q(`
    SELECT c.data->>'contractNumber' AS no, c.data->>'title' AS title, c.data->>'status' AS status, max(a.data->>'timestamp') AS audit_terakhir
    FROM contracts c JOIN audits a ON a.data->>'contractId' = c.id AND a.data->>'action' = 'Activate Contract'
    WHERE c.data->>'status' NOT IN ('Arsip','Distribusi','Aktif','TidakAktif','Archived','Terminated')
    GROUP BY 1,2,3 ORDER BY 4 DESC`);
  if (!mism.length) console.log("(tidak ada)");
  for (const r of mism) console.log(`${r.no} | ${r.title} | status DB: ${r.status} | audit aktivasi: ${r.audit_terakhir}`);

  console.log("\n== 4. Nomor kontrak ganda ==");
  const dup = await q(`SELECT data->>'contractNumber' AS no, count(*)::int AS n, string_agg(data->>'title', ' / ') AS titles FROM contracts GROUP BY 1 HAVING count(*) > 1 ORDER BY 1 DESC LIMIT 10`);
  if (!dup.length) console.log("(tidak ada)");
  for (const r of dup) console.log(`${r.no} ×${r.n}: ${r.titles}`);

  for (const w of want) {
    console.log(`\n== 5. Kontrak berakhiran nomor ${w} ==`);
    for (const c of await q(`SELECT id, data->>'contractNumber' AS no, data->>'title' AS title, data->>'status' AS status, data->>'updatedAt' AS upd FROM contracts WHERE data->>'contractNumber' LIKE $1`, [`${w}/%`])) {
      console.log(`${c.no} | ${c.title} | status DB: ${c.status} | updatedAt: ${c.upd}`);
      for (const a of await q(`SELECT data->>'timestamp' AS t, data->>'action' AS act, left(data->>'details', 90) AS d FROM audits WHERE data->>'contractId' = $1 ORDER BY 1 DESC LIMIT 6`, [c.id])) console.log(`   ${a.t} ${a.act} — ${a.d}`);
    }
  }
  await pool.end();
})().catch((e) => { console.error(e.message); process.exit(1); });
