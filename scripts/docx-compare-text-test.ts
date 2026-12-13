// Uji teks .docx untuk Matriks Sandingan. Jalankan: npx tsx scripts/docx-compare-text-test.ts
import JSZip from "jszip";
import { buildTemplateDocx } from "../template-docx";
import { docxCompareParagraphs } from "../docx-compare-text";
import { unitsFromParagraphs, pasalOnlyUnits, anchorClauseTitles, detectLanguage } from "../src/narrative-compare";

let fail = 0;
const ok = (cond: boolean, msg: string) => { console.log(`${cond ? "✓" : "✗"} ${msg}`); if (!cond) fail++; };

(async () => {
  // 1. Dokumen buatan sistem: judul pasal tanpa "Pasal N", kop & pembukaan & TTD di luar pasal.
  const sys = await buildTemplateDocx({
    title: "Perkerjaan Pertama", docType: "PERJANJIAN KERJASAMA", numberLine: "NOMOR: 190/PKS-ASMAT/TBK/XII/2026",
    opening: "Pada hari ini, Kamis, 10 Desember 2026, kami yang bertandatangan di bawah ini:",
    clauses: [
      { id: "c1", title: "Definisi & Penafsiran", content: "<p>Kecuali ditentukan lain, seluruh istilah memiliki arti sesuai hukum.</p>" } as any,
      { id: "c2", title: "Nilai Kontrak & Pembayaran", content: "<p>Nilai Kontrak yang disepakati adalah sebesar Rp 5.000.000.</p>" } as any,
    ],
    signatures: [{ role: "PIHAK PERTAMA", name: "Budi" }, { role: "PIHAK KEDUA", name: "Sasa" }],
  });
  const r1 = await docxCompareParagraphs(sys);
  ok(r1.clauseMode, "dokumen sistem: content control pasal terdeteksi");
  const u1 = pasalOnlyUnits(unitsFromParagraphs(r1.paragraphs));
  ok(u1.detected, "Pasal terdeteksi walau dokumen tidak menulis \"Pasal N\"");
  ok(u1.units.length === 2 && u1.units[0].label === "Pasal 1" && u1.units[1].label === "Pasal 2", "label Pasal 1 & Pasal 2 sesuai urutan");
  ok(u1.units[1].heading === "Nilai Kontrak & Pembayaran", "judul pasal terbaca sebagai judul");
  ok(!r1.paragraphs.some((p) => /Pada hari ini|NOMOR:|Budi/.test(p)), "kop, pembukaan & tanda tangan tidak diambil");

  // 2. Word dengan penomoran otomatis: "Pasal %1" dan daftar "%1." / "%2.".
  const zip = await JSZip.loadAsync(sys);
  const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="Pasal %1"/></w:lvl></w:abstractNum>
<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/></w:lvl></w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num></w:numbering>`;
  const P = (t: string, num?: [number, number]) => `<w:p>${num ? `<w:pPr><w:numPr><w:ilvl w:val="${num[1]}"/><w:numId w:val="${num[0]}"/></w:numPr></w:pPr>` : ""}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
  const body = [P("PERJANJIAN KERJASAMA"), P("Pada hari ini kami:"), P("", [1, 0]).replace("<w:r><w:t xml:space=\"preserve\"></w:t></w:r>", "<w:r><w:t>Definisi</w:t></w:r>"),
    P("Pekerjaan adalah jasa.", [2, 0]), P("Upah adalah imbalan.", [2, 0]), P("berupa uang;", [2, 1]), P("Pembayaran", [1, 0]), P("Dibayar dalam 14 hari.")].join("");
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`);
  zip.file("word/numbering.xml", numbering);
  const word = await zip.generateAsync({ type: "nodebuffer" });
  const r2 = await docxCompareParagraphs(word);
  ok(!r2.clauseMode, "Word biasa: bukan mode pasal sistem");
  ok(r2.paragraphs.includes("Pasal 1 Definisi") && r2.paragraphs.includes("Pasal 2 Pembayaran"), "penomoran otomatis \"Pasal %1\" dirender");
  ok(r2.paragraphs.includes("1. Pekerjaan adalah jasa.") && r2.paragraphs.includes("2. Upah adalah imbalan.") && r2.paragraphs.includes("a. berupa uang;"), "daftar 1./2./a. dirender");
  const labels = pasalOnlyUnits(unitsFromParagraphs(r2.paragraphs)).units.map((u) => u.label);
  ok(labels.join("|") === "Pasal 1 angka 1|Pasal 1 angka 2|Pasal 1 angka 2 huruf a|Pasal 2", `label lengkap (${labels.join(" | ")})`);

  // 3. Teks PDF bertanda tangan tanpa "Pasal N": judul pasal di sistem dipakai sebagai penanda.
  const pdfParas = [
    "PT SEMESTA DIGITAL TERPADU", "Jakarta Selatan 031-5552-4067 PERJANJIAN KERJASAMA Perkerjaan Pertama NOMOR: 190/PKS",
    "Definisi & Penafsiran", "Kecuali ditentukan lain, seluruh istilah memiliki arti sesuai hukum.",
    "Nilai Kontrak & Pembayaran Nilai Kontrak yang disepakati adalah sebesar Rp 5.000.000.",
    "PIHAK PERTAMA PIHAK KEDUA",
  ];
  const anchored = anchorClauseTitles(pdfParas, ["Definisi & Penafsiran", "Nilai Kontrak & Pembayaran"])!;
  ok(!!anchored, "judul pasal ditemukan di teks PDF");
  const u3 = pasalOnlyUnits(unitsFromParagraphs(anchored));
  ok(u3.detected && u3.units.map((u) => u.label).join("|") === "Pasal 1|Pasal 2", "label Pasal 1/2 dari judul, blok tanda tangan dibuang");
  ok(u3.units.some((u) => u.label === "Pasal 2" && u.text.startsWith("Nilai Kontrak yang disepakati")), "judul yang tersambung ke isi dipisah lagi");
  ok(!u3.units.some((u) => /SEMESTA|NOMOR/.test(u.text)), "kop & nomor tidak masuk matriks");
  ok(anchorClauseTitles(["Paragraf lain."], ["Definisi", "Ruang Lingkup"]) === null, "tanpa judul yang cocok → null (tidak dipaksakan)");

  // 4. Hasil konversi PDF → Word: tanpa content control & tanpa "Pasal N", judul pakai gaya Heading 3, ada watermark
  //    di kotak teks dan keterangan rangkap/meterai di atas tanda tangan.
  const z4 = await JSZip.loadAsync(sys);
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/></w:style></w:styles>`;
  const H = (lvl: number, t: string, wm = false) => `<w:p><w:pPr><w:pStyle w:val="Heading${lvl}"/></w:pPr>${wm ? `<w:r><w:pict><w:txbxContent><w:p><w:r><w:t>CONTROLLED COPY</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>` : ""}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
  const body4 = [H(2, "COOPERATION AGREEMENT"), P("NUMBER: 194/PKS"), P("On this day we the undersigned:"),
    H(3, "Definitions &amp; Interpretation"), P("Unless specified otherwise, all terms have the meanings set forth in the Civil Code."),
    H(3, "Indemnification &amp; Breach Penalty", true), P("If the Second Party commits a breach, it shall compensate the loss."),
    P("Rangkap 1 dari 2 — dipegang Pihak Pertama (bermeterai)"), P("PIHAK PERTAMA"), P("( BP )")].join("");
  z4.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body4}</w:body></w:document>`);
  z4.file("word/styles.xml", styles);
  const r4 = await docxCompareParagraphs(await z4.generateAsync({ type: "nodebuffer" }));
  const u4 = pasalOnlyUnits(unitsFromParagraphs(r4.paragraphs));
  ok(u4.detected && u4.units.map((u) => `${u.label}:${u.heading}`).join("|") === "Pasal 1:Definitions & Interpretation|Pasal 2:Indemnification & Breach Penalty", `judul dari gaya Heading 3 → Pasal 1/2 (${u4.units.map((u) => u.label + ":" + u.heading).join(" | ")})`);
  ok(!r4.paragraphs.some((p) => /CONTROLLED/.test(p)), "watermark di kotak teks tidak terbaca");
  ok(!u4.units.some((u) => /Rangkap|PIHAK PERTAMA|BP/.test(u.text)), "keterangan rangkap & tanda tangan tidak masuk matriks");

  // 5. Deteksi bahasa.
  ok(detectLanguage(["Pihak Kedua sepakat untuk menyediakan jasa dan melakukan pekerjaan yang disepakati dalam perjanjian ini dengan pihak pertama atau pihak lain sebagai penyedia, dan pembayaran akan dilakukan oleh pihak pertama yang tidak dapat ditunda dari jadwal"]) === "id", "bahasa Indonesia terdeteksi");
  ok(detectLanguage(["The Second Party agrees to provide services and perform work in accordance with this Agreement and the terms of the party, or by any other party for the work"]) === "en", "bahasa Inggris terdeteksi");

  console.log(fail ? `\n${fail} gagal` : "\nSemua lulus");
  process.exit(fail ? 1 : 0);
})();
