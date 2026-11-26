// Diagnosis gagal-gabung markup eksternal (HANYA BACA — tidak mengubah database/berkas).
// Pakai:  npx tsx scripts/diagnose-ext-merge.ts "<judul kontrak atau id>"
import path from "path";
import JSZip from "jszip";
import { pool } from "../db.js";
import { readStoredDocument } from "../contract-documents.js";
import { mergeExternalMarkup, buildExternalCopy } from "../review-isolation.js";

const q = process.argv[2];
if (!q) { console.log('Pakai: npx tsx scripts/diagnose-ext-merge.ts "<judul kontrak atau id>"'); process.exit(1); }
const uploadDir = path.join(process.cwd(), "uploads");
const { rows } = await pool.query(`SELECT data FROM contracts WHERE id = $1 OR data->>'title' ILIKE $2`, [q, `%${q}%`]);
if (!rows.length) { console.log("Kontrak tidak ditemukan."); process.exit(1); }
for (const { data: c } of rows) {
  console.log(`\n== ${c.title} (${c.id}) status=${c.status}`);
  const copy = c.externalReviewCopy;
  if (!copy) { console.log("Tidak ada salinan review eksternal."); continue; }
  const master = await readStoredDocument(copy.masterFile, uploadDir);
  const baseline = await readStoredDocument(copy.baselineFile, uploadDir);
  const unmerged = (c.externalUnmerged || []).slice(-1)[0];
  const returned = await readStoredDocument(unmerged?.file || copy.workFile || copy.baselineFile, uploadDir);
  console.log("Alasan tersimpan :", unmerged?.reason || "(tidak ada — terakhir berhasil digabung)");
  const r = await mergeExternalMarkup({ master, baseline, returned });
  console.log("Gabung ulang    :", r.ok ? `BERHASIL (${JSON.stringify(r.stats)})` : r.reason);
  // Salinan yang dibuat ulang dari master vs salinan yang benar-benar dikirim: beda = berubah saat dibuka/simpan editor.
  const paras = async (b: Buffer) => {
    const x = await (await JSZip.loadAsync(b)).file("word/document.xml")!.async("string");
    return [...x.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/g)].map((t) => t[1] ?? "\t").join(""));
  };
  const a = await paras(await buildExternalCopy(master)), b = await paras(baseline);
  console.log(`Paragraf salinan: dibuat-ulang=${a.length}, dikirim=${b.length}`);
  for (let i = 0; i < Math.max(a.length, b.length); i++) if (a[i] !== b[i]) { console.log(`  beda pertama di paragraf ${i + 1}:\n   dari master: ${JSON.stringify(a[i])}\n   dikirim    : ${JSON.stringify(b[i])}`); break; }
}
await pool.end();
