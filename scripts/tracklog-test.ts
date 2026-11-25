// Uji Tracklog (riwayat independen dari markup). Jalankan: npx tsx scripts/tracklog-test.ts
import { extractTrackedChanges, newChanges, clauseChanges, resolveLocation } from "../tracklog.js";
import { docxFinalParagraphs } from "../content-baseline.js";
import { acceptAllChanges } from "../review-changes.js";
import { docx, p, r, ins, del, IN, EX, makeChecker } from "./test-docx.js";

const { ok, done } = makeChecker();
(async () => {
  const v1 = await docx(p(r("Pasal 1 Kerahasiaan")) + p(r("Pihak A memberikan cinta kepada Pihak B.")));
  const v2 = await docx(p(r("Pasal 1 Kerahasiaan")) + p(r("Pihak A memberikan "), del(1, IN, "cinta"), ins(2, IN, "benci"), r(" kepada Pihak B.")));
  const ch = await extractTrackedChanges(v2);
  ok(ch.length === 1 && ch[0].kind === "replace" && ch[0].before === "cinta" && ch[0].after === "benci", "ganti kata terbaca sebagai satu perubahan (sebelum/sesudah)");
  ok(ch[0].author === "Budi (Internal)" && ch[0].paragraphIndex === 1 && ch[0].section.startsWith("Pasal 1"), "penulis, paragraf & bagian tercatat");
  ok(ch[0].prefix.endsWith("memberikan ") && ch[0].suffix.startsWith(" kepada"), "konteks sebelum/sesudah tercatat");
  ok(newChanges(await extractTrackedChanges(v1), ch).length === 1, "perubahan baru dibanding simpanan sebelumnya terdeteksi");
  ok(newChanges(ch, ch).length === 0, "simpan ulang tanpa perubahan tidak menggandakan entri");
  const v3 = await docx(p(r("Pasal 1 Kerahasiaan")) + p(r("Pihak A memberikan "), del(1, IN, "cinta"), ins(2, IN, "benci"), r(" kepada Pihak B."), ins(5, EX, " Dengan tulus.")));
  const fresh = newChanges(ch, await extractTrackedChanges(v3));
  ok(fresh.length === 1 && fresh[0].author.includes("Pihak Eksternal") && fresh[0].kind === "insert", "revisi eksternal tercatat terpisah");

  // Lokasi tepat di dokumen sekarang.
  const entry = { kind: ch[0].kind, before: ch[0].before, after: ch[0].after, location: { paragraphIndex: ch[0].paragraphIndex, paragraphText: ch[0].paragraphText, prefix: ch[0].prefix, suffix: ch[0].suffix } };
  const paras2 = await docxFinalParagraphs(v2);
  const loc = resolveLocation(entry, paras2);
  ok(loc.status === "text" && loc.paragraphIndex === 1 && paras2[1].slice(loc.start!, loc.end!) === "benci", "lokasi tepat ditemukan (teks spesifik)");
  // Setelah markup diterima, riwayat tetap ada & lokasinya tetap ditemukan dari teks.
  const accepted = await acceptAllChanges(v2);
  ok((await extractTrackedChanges(accepted)).length === 0, "markup hilang setelah diterima (makanya butuh Tracklog)");
  ok(resolveLocation(entry, await docxFinalParagraphs(accepted)).status === "text", "lokasi masih ditemukan setelah markup diterima");
  // Dokumen diterjemahkan: teks tepat tidak ada → paragraf (bila masih mirip) atau not_found, entri tetap ada.
  const translatedParas = ["Article 1 Confidentiality", "Party A gives hatred to Party B."];
  const locT = resolveLocation(entry, translatedParas);
  ok(locT.status === "not_found" || locT.status === "paragraph", "setelah diterjemahkan: lokasi fallback tanpa menghapus entri");
  // Fallback paragraf: kalimat berubah sedikit di sekitar, teks hasil sudah diganti lagi.
  const locP = resolveLocation(entry, ["Pasal 1 Kerahasiaan", "Pihak A memberikan rasa sayang kepada Pihak B."]);
  ok(locP.status === "paragraph" && locP.paragraphIndex === 1, "fallback ke paragraf paling mirip bila teks tepat hilang");

  // Pasal template (tanpa markup di berkas).
  const cc = clauseChanges([{ id: "c1", title: "A", text: "Pihak A memberikan cinta kepada Pihak B." }], [{ id: "c1", title: "A", text: "Pihak A memberikan benci kepada Pihak B." }, { id: "c2", title: "B", text: "Baru." }]);
  ok(cc.some((x) => x.kind === "replace" && x.before === "cinta" && x.after === "benci"), "diff pasal template: ganti kata");
  ok(cc.some((x) => x.kind === "insert" && x.clauseId === "c2"), "diff pasal template: pasal baru");
  done();
})().catch((e) => { console.error(e); process.exit(1); });
