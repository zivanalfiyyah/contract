// Uji baseline konten & validitas approval. Jalankan: npx tsx scripts/content-baseline-test.ts
import { docxSnapshot, docxSnapshotFromParagraphs, docxFinalParagraphs, templateSections, snapshotOf, sectionHashes, evaluateApprovalGate, approvalStillValid, planCarryOver } from "../content-baseline.js";
import { docx, p, r, ins, del, IN, IN2, makeChecker } from "./test-docx.js";

const { ok, done } = makeChecker();
(async () => {
  const body = (extra = "") =>
    p(r("Pasal 1 Pembayaran")) + p(r("Pihak A membayar Pihak B."), extra) +
    p(r("Pasal 2 Kerahasiaan")) + p(r("Pihak A memberikan cinta kepada Pihak B."));

  // Skenario 2: markup lama ada, konten tidak berubah sejak baseline → boleh Disetujui.
  const withOldMarkup = await docx(p(r("Pasal 1 Pembayaran")) + p(r("Pihak A membayar "), ins(1, IN, "lunas "), r("Pihak B.")) + p(r("Pasal 2 Kerahasiaan")) + p(r("Pihak A memberikan "), del(2, IN, "cinta"), ins(3, IN, "benci"), r(" kepada Pihak B.")));
  const base = await docxSnapshot(withOldMarkup);
  const same = await docxSnapshot(withOldMarkup);
  const g1 = evaluateApprovalGate({ hash: base.hash, sections: sectionHashes(base) }, same);
  ok(g1.canApprove && g1.reason === "unchanged", "markup tersedia, konten sama dengan baseline → Disetujui aktif");
  ok(base.text.includes("memberikan benci kepada") && !base.text.includes("cinta"), "konten = tampilan final (perubahan terlacak dianggap diterima)");

  // Skenario 3: tambah satu spasi / tanda baca → nonaktif.
  const plusSpace = await docx(p(r("Pasal 1 Pembayaran")) + p(r("Pihak A membayar "), ins(1, IN, "lunas "), r("Pihak B.")) + p(r("Pasal 2 Kerahasiaan")) + p(r("Pihak A memberikan "), del(2, IN, "cinta"), ins(3, IN, "benci"), r(" kepada Pihak B."), ins(4, IN2, " ")));
  const g2 = evaluateApprovalGate({ hash: base.hash, sections: sectionHashes(base) }, await docxSnapshot(plusSpace));
  ok(!g2.canApprove && g2.reason === "content_changed", "tambah satu spasi (Track Changes) → Disetujui nonaktif");
  ok(g2.changedSections.length === 1 && g2.changedSections[0].startsWith("h:kerahasiaan"), "bagian yang berubah teridentifikasi (Pasal Kerahasiaan)");
  const delComma = await docx(body().replace("Pihak B.", "Pihak B"));
  const commaBase = await docxSnapshot(await docx(body()));
  ok(!evaluateApprovalGate({ hash: commaBase.hash }, await docxSnapshot(delComma)).canApprove, "hapus satu tanda baca → Disetujui nonaktif");
  const doubleSpace = await docx(body().replace("membayar Pihak", "membayar  Pihak"));
  ok(!evaluateApprovalGate({ hash: commaBase.hash }, await docxSnapshot(doubleSpace)).canApprove, "spasi ganda (tanpa markup) → Disetujui nonaktif");

  // Reviewer membatalkan sendiri perubahannya → konten kembali sama → aktif lagi (markup tidak menentukan).
  ok(evaluateApprovalGate({ hash: base.hash }, await docxSnapshot(withOldMarkup)).canApprove, "perubahan dikembalikan persis → aktif lagi");

  // Editor belum menyimpan → nonaktif.
  ok(evaluateApprovalGate({ hash: base.hash }, same, { editorUnsaved: true }).reason === "editor_unsaved", "perubahan editor belum tersimpan → nonaktif");

  // Skenario 4: revisi selesai → baseline baru → aktif meski markup lama tersimpan.
  const afterRevision = plusSpace; // markup lama + baru masih ada di berkas
  const newBase = await docxSnapshot(afterRevision);
  ok(evaluateApprovalGate({ hash: newBase.hash }, await docxSnapshot(afterRevision)).canApprove, "baseline baru setelah revisi → aktif walau markup lama masih ada");

  // Template: komentar tidak berpengaruh, usulan coret/ganti = perubahan konten.
  const clauses = [{ id: "c1", title: "Pembayaran", content: "<p>Pihak A membayar {{Nilai}}.</p>", order: 1 }, { id: "c2", title: "Lain", content: "<p>Lain-lain.</p>", order: 2 }];
  const t0 = snapshotOf(templateSections({ preamble: "Pembukaan", clauses, variables: { Nilai: "Rp 10" } }));
  const t1 = snapshotOf(templateSections({ preamble: "Pembukaan", clauses, variables: { Nilai: "Rp 10" }, pending: [{ id: "s1", clauseId: "c1", kind: "replace", quote: "membayar", replacement: "melunasi" }] }));
  ok(t0.hash !== t1.hash, "template: usulan ganti baru mengubah konten");
  ok(t1.sections.find((x) => x.key === "c:c1")!.text.includes("melunasi") || t1.sections.find((x) => x.key === "c:c1")!.text.includes("␟replace"), "template: usulan tercatat di pasalnya");
  const t2 = snapshotOf(templateSections({ preamble: "Pembukaan", clauses: [{ ...clauses[0], content: "<p>Pihak A membayar {{Nilai}}. </p>" }, clauses[1]], variables: { Nilai: "Rp 10" } }));
  ok(t0.hash !== t2.hash, "template: tambahan spasi di pasal mengubah konten");

  // Skenario 1: A setuju, B minta revisi. Revisi B menyentuh Pasal 2; A bercakupan Pasal 1 → tetap berlaku.
  const v1 = await docxSnapshot(await docx(body()));
  const aSnap = { hash: v1.hash, sections: sectionHashes(v1) };
  const v2 = await docxSnapshot(await docx(body().replace("cinta", "benci")));
  const scopeA = ["h:pembayaran"];
  ok(approvalStillValid(aSnap, scopeA, v2).valid, "A (cakupan Pasal 1) tetap berlaku saat Pasal 2 direvisi");
  ok(!approvalStillValid(aSnap, undefined, v2).valid, "A (seluruh dokumen) tidak berlaku saat isi berubah");
  const plan = planCarryOver([
    { approverId: "A", decision: "approved", scope: scopeA, approvedSnapshot: aSnap },
    { approverId: "B", decision: "rejected" },
  ], ["A", "B"], v2);
  ok(plan.get("A")!.carry === true, "carry-over: approval A dibawa");
  ok(plan.get("B")!.carry === false, "carry-over: B (peminta revisi) wajib review ulang");
  // Revisi tidak mengubah konten yang disetujui A (seluruh dokumen) → A dibawa.
  const plan2 = planCarryOver([{ approverId: "A", decision: "approved", approvedSnapshot: aSnap }, { approverId: "B", decision: "rejected" }], ["A", "B"], v1);
  ok(plan2.get("A")!.carry === true, "carry-over: konten sama dengan yang disetujui A → A dibawa");
  // Approval MANDIRI: A (tanpa cakupan) sudah setuju, revisi untuk B mengubah isi → A TETAP dibawa, tapi ditandai ada perubahan.
  const plan3 = planCarryOver([{ approverId: "A", decision: "approved", approvedSnapshot: aSnap }, { approverId: "B", decision: "rejected" }, { approverId: "C", decision: "pending" }], ["A", "B", "C", "D"], v2);
  ok(plan3.get("A")!.carry === true && plan3.get("A")!.changed.length > 0, "mandiri: A dibawa walau isi berubah (changed diisi untuk notifikasi)");
  ok(!plan3.get("B")!.carry && !plan3.get("C")!.carry && !plan3.get("D")!.carry, "mandiri: peminta revisi / belum memutuskan / reviewer baru tetap review");
  ok(planCarryOver([{ approverId: "A", decision: "approved", approvedSnapshot: aSnap }], ["A"], null).get("A")!.carry, "mandiri: konten tak terbaca → approval tetap dibawa");
  // Nomor pasal berubah, isi sama → kunci bagian tetap (tidak memakai nomor).
  const renum = await docxSnapshot(await docx(p(r("Pasal 1 Definisi")) + p(r("Definisi.")) + body().replace("Pasal 1 Pembayaran", "Pasal 2 Pembayaran").replace("Pasal 2 Kerahasiaan", "Pasal 3 Kerahasiaan")));
  ok(approvalStillValid(aSnap, scopeA, renum).valid, "pasal berganti nomor (1→2) dengan isi sama tetap dikenali di cakupan");

  // AUDIT #1 — reviewer seluruh dokumen: hanya nomor pasal yang berubah (isi sama) → approval tetap berlaku.
  const twoPasal = (n1: number, n2: number) => p(r(`Pasal ${n1} Pembayaran`)) + p(r("Pihak B membayar 30 hari.")) + p(r(`Pasal ${n2} Kerahasiaan`)) + p(r("Para pihak menjaga rahasia."));
  const w1 = await docxSnapshot(await docx(twoPasal(1, 2)));
  const wSnap = { hash: w1.hash, sections: sectionHashes(w1) };
  ok(approvalStillValid(wSnap, undefined, await docxSnapshot(await docx(twoPasal(3, 4)))).valid, "AUDIT1 seluruh dokumen: hanya nomor pasal berubah → tetap berlaku");
  ok(!approvalStillValid(wSnap, undefined, await docxSnapshot(await docx(twoPasal(1, 2).replace("30", "14")))).valid, "AUDIT1 seluruh dokumen: isi berubah → tidak berlaku");
  ok(!approvalStillValid(wSnap, undefined, await docxSnapshot(await docx(twoPasal(1, 2) + p(r("Pasal 3 Baru")) + p(r("Isi baru."))))).valid, "AUDIT1 seluruh dokumen: pasal baru → tidak berlaku");
  const tA = snapshotOf(templateSections({ clauses: [{ id: "x", title: "A", content: "Satu.", order: 1 }, { id: "y", title: "B", content: "Dua.", order: 2 }] }));
  const tB = snapshotOf(templateSections({ clauses: [{ id: "y", title: "B", content: "Dua.", order: 1 }, { id: "x", title: "A", content: "Satu.", order: 2 }] }));
  ok(approvalStillValid({ hash: tA.hash, sections: sectionHashes(tA) }, undefined, tB).valid, "AUDIT1 template seluruh dokumen: hanya posisi pasal berubah → tetap berlaku");
  ok(!evaluateApprovalGate({ hash: tA.hash }, tB).canApprove, "AUDIT1 tombol Disetujui tetap ketat: perubahan posisi = perubahan konten sesi");

  // AUDIT #2 — usulan coret/ganti berjangkar paragraf Word (docAnchor) dihitung di BAGIAN tempat teksnya.
  const paras = await docxFinalParagraphs(await docx(twoPasal(1, 2)));
  const d0 = docxSnapshotFromParagraphs(paras, []);
  const dSnap = { hash: d0.hash, sections: sectionHashes(d0) };
  const pay = d0.sections.find((x) => x.title.includes("Pembayaran"))!.key;
  const conf = d0.sections.find((x) => x.title.includes("Kerahasiaan"))!.key;
  const inPay = docxSnapshotFromParagraphs(paras, [{ id: "s1", clauseId: "__doc__:1", kind: "replace", quote: "30", replacement: "14" }]);
  ok(!approvalStillValid(dSnap, [pay], inPay).valid, "AUDIT2 usulan tertunda di paragraf dalam cakupan → approval TIDAK dibawa");
  ok(approvalStillValid(dSnap, [conf], inPay).valid, "AUDIT2 usulan tertunda di luar cakupan → approval tetap berlaku");
  const wrongIdx = docxSnapshotFromParagraphs(paras, [{ id: "s2", clauseId: "__doc__:3", kind: "strike", quote: "30" }]);
  ok(!approvalStillValid(dSnap, [pay], wrongIdx).valid, "AUDIT2 indeks paragraf meleset → dicari dari kutipannya");
  const unknown = docxSnapshotFromParagraphs(paras, [{ id: "s3", clauseId: "__doc__:9", kind: "strike", quote: "tidak ada" }]);
  ok(!approvalStillValid(dSnap, [conf], unknown).valid && !approvalStillValid(dSnap, [pay], unknown).valid, "AUDIT2 lokasi usulan tak bisa dipastikan → dianggap mengenai semua cakupan (aman)");
  done();
})().catch((e) => { console.error(e); process.exit(1); });
