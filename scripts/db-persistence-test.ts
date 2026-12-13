// Uji ketahanan penyimpanan Postgres (db.ts). Butuh Postgres KOSONG khusus uji:
//   TEST_DATABASE_URL=postgresql://postgres:pw@localhost/clmtest npx tsx scripts/db-persistence-test.ts
// Skrip ini MENGHAPUS isi tabel di database tersebut — jangan arahkan ke database sungguhan.
process.env.DATABASE_URL = process.env.TEST_DATABASE_URL || "";
process.env.PERSIST_RETRY_MS = "300";
if (!process.env.DATABASE_URL) { console.error("Set TEST_DATABASE_URL ke database uji."); process.exit(2); }

let fail = 0;
const ok = (cond: boolean, msg: string) => { console.log(`${cond ? "✓" : "✗"} ${msg}`); if (!cond) fail++; };
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

(async () => {
  // db.ts mengimpor ./database.json (data lama) bila DB kosong — pindah ke folder kosong supaya yang dipakai seed uji.
  const fs = await import("fs"); const os = await import("os"); const path = await import("path");
  const origin = process.cwd();
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "clm-db-test-")); process.chdir(tmp);
  const { initDB, loadDB, saveDB, flushPendingWrites, pool } = await import(path.join(origin, "db.ts"));
  const t = (await pool.query(`SELECT tablename FROM pg_tables WHERE schemaname='public'`)).rows.map((r) => r.tablename);
  for (const name of t) await pool.query(`DROP TABLE IF EXISTS "${name}" CASCADE`);

  await initDB(() => ({
    contracts: [{ id: "c1", tenantId: "t-01", status: "Draft", title: "Kontrak A" }, { id: "c2", tenantId: "t-01", status: "Draft", title: "Kontrak B" }],
    audits: [], notifications: [], clauseCategories: [], settings: {},
  }));
  const statusInDb = async (id: string) => (await pool.query(`SELECT data->>'status' AS s FROM contracts WHERE id=$1`, [id])).rows[0]?.s;

  // Pemicu: baris audit ber-details "boom" membuat penulisan GAGAL (meniru gangguan koneksi/DB sesaat).
  await pool.query(`CREATE OR REPLACE FUNCTION boom() RETURNS trigger AS $$ BEGIN IF NEW.data->>'details' = 'boom' THEN RAISE EXCEPTION 'boom'; END IF; RETURN NEW; END $$ LANGUAGE plpgsql`);
  await pool.query(`CREATE TRIGGER audits_boom BEFORE INSERT OR UPDATE ON audits FOR EACH ROW EXECUTE FUNCTION boom()`);

  // 1. Satu penulisan gagal di koleksi SESUDAH contracts (audits). Kontrak yang berubah di penulisan itu tidak boleh hilang.
  let db = loadDB();
  db.contracts[0].status = "Arsip";
  db.audits.unshift({ id: "a-bad", tenantId: "t-01", details: "boom", timestamp: new Date().toISOString() });
  saveDB(db);
  await flushPendingWrites();
  ok((await statusInDb("c1")) === "Draft", "penulisan gagal di-rollback (DB tetap Draft)");

  db = loadDB();
  db.audits = db.audits.filter((a: any) => a.id !== "a-bad");
  saveDB(db); // penulisan berikutnya BERHASIL — harus ikut menyimpan perubahan c1 yang tadi gagal
  await flushPendingWrites();
  ok((await statusInDb("c1")) === "Arsip", "setelah penulisan berikutnya berhasil, status Arsip tersimpan di DB (tidak hilang)");

  // 2. Gangguan sesaat tanpa penulisan baru: harus dicoba ulang otomatis sampai tersimpan.
  db = loadDB();
  db.contracts[1].status = "Arsip";
  db.audits.unshift({ id: "a-bad2", tenantId: "t-01", details: "boom", timestamp: new Date().toISOString() });
  saveDB(db);
  await flushPendingWrites();
  ok((await statusInDb("c2")) === "Draft", "gangguan sesaat: belum tersimpan");
  db = loadDB();
  db.audits = db.audits.filter((a: any) => a.id !== "a-bad2"); // "gangguan" hilang, TANPA saveDB baru
  await sleep(1500);
  await flushPendingWrites();
  ok((await statusInDb("c2")) === "Arsip", "dicoba ulang otomatis: status Arsip akhirnya tersimpan tanpa menunggu penulisan lain");

  // 3. Karakter NUL (\u0000) dari hasil baca PDF/OCR tidak boleh membuat penulisan gagal selamanya.
  db = loadDB();
  db.contracts[0].ocrText = "halo\u0000dunia";
  db.contracts[0].status = "Aktif";
  saveDB(db);
  await flushPendingWrites();
  ok((await statusInDb("c1")) === "Aktif", "teks ber-NUL tidak menggagalkan penyimpanan");
  const txt = (await pool.query(`SELECT data->>'ocrText' AS t FROM contracts WHERE id='c1'`)).rows[0]?.t;
  ok(txt === "halodunia", "NUL dibuang, sisanya utuh");

  // 4. Mati dengan rapi: penulisan yang sempat gagal dicoba sekali lagi sebelum proses berhenti.
  const { flushForShutdown } = await import(path.join(origin, "db.ts"));
  db = loadDB();
  db.contracts[1].status = "Distribusi";
  db.audits.unshift({ id: "a-bad3", tenantId: "t-01", details: "boom", timestamp: new Date().toISOString() });
  saveDB(db);
  await flushPendingWrites();
  db = loadDB();
  db.audits = db.audits.filter((a: any) => a.id !== "a-bad3");
  ok(await flushForShutdown(), "flushForShutdown berhasil menyimpan penulisan yang tertunda");
  ok((await statusInDb("c2")) === "Distribusi", "perubahan terakhir tersimpan saat shutdown");

  console.log(fail ? `\n${fail} gagal` : "\nSemua lulus");
  await pool.end();
  process.exit(fail ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
