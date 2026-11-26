import { createHash } from "crypto";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { acceptAllChanges } from "./review-changes.js";

// BASELINE KONTEN & VALIDITAS APPROVAL
//
// Aturan bisnis (menggantikan aturan lama "Setujui dikunci bila ada markup/komentar baru"):
//  1. Tombol "Disetujui" ditentukan oleh KONTEN dokumen, bukan oleh markup. Konten = tampilan FINAL dokumen:
//     semua Track Changes / usulan coret-ganti yang masih menunggu dianggap diterima. Komentar, keberadaan markup,
//     dan riwayat revisi TIDAK ikut dihitung.
//  2. Tiap reviewer punya BASELINE = sidik konten saat sesi review-nya dimulai (internal: saat gilirannya mulai;
//     eksternal: saat ronde dibuka). Konten sekarang == baseline (sama persis, termasuk spasi & tanda baca)
//     → boleh Disetujui. Berbeda satu karakter pun → tidak boleh.
//  3. Markup lama yang sudah ada saat baseline diambil sudah termasuk di dalam baseline, jadi tidak pernah
//     mengunci tombol. Setelah revisi diselesaikan & diajukan ulang, baseline baru diambil.
//  4. Approval reviewer yang sudah diberikan tetap BERLAKU di ronde berikutnya selama bagian dokumen dalam
//     cakupannya (scope) tidak berubah sejak ia menyetujui. Tanpa cakupan = seluruh dokumen.
//
// Modul ini murni (tanpa DB/berkas) supaya bisa diuji: scripts/content-baseline-test.ts.

export interface ContentSection { key: string; title: string; text: string }
export interface ContentSnapshot { text: string; hash: string; sections: ContentSection[] }

export const sha256 = (s: string) => createHash("sha256").update(s, "utf8").digest("hex");

const SECTION_SEP = "\n";

export function snapshotOf(sections: ContentSection[]): ContentSnapshot {
  const text = sections.map((s) => s.text).join(SECTION_SEP);
  return { text, hash: sha256(text), sections };
}

/**
 * Sidik per bagian untuk menilai CAKUPAN approval. Nomor pasal pada baris judul dibuang, supaya pasal yang hanya
 * berganti nomor (isi sama) tidak dianggap berubah. Sidik SELURUH dokumen (snapshot.hash) tetap memuat nomornya,
 * jadi untuk tombol Disetujui perubahan nomor pun tetap terhitung sebagai perubahan konten.
 */
export function sectionHashes(snap: ContentSnapshot): Record<string, string> {
  const out: Record<string, string> = {};
  for (const s of snap.sections) {
    const [first, ...rest] = s.text.split("\n");
    const head = first.replace(/^(\s*(?:pasal|article|bab|chapter|bagian)\s+)[0-9ivxlcdm]+\b/i, "$1#");
    out[s.key] = sha256([head, ...rest].join("\n"));
  }
  return out;
}

// ---------------------------------------------------------------------------------------------------------------
// Dokumen Word
// ---------------------------------------------------------------------------------------------------------------

/** Teks tiap paragraf tampilan FINAL (semua perubahan terlacak diterima). Spasi/tanda baca TIDAK dinormalkan. */
export async function docxFinalParagraphs(docx: Buffer): Promise<string[]> {
  const accepted = await acceptAllChanges(docx);
  const zip = await JSZip.loadAsync(accepted);
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml) return [];
  const doc = new DOMParser().parseFromString(xml, "text/xml");
  const out: string[] = [];
  for (const p of Array.from(doc.getElementsByTagName("w:p")) as Element[]) {
    // Paragraf di dalam paragraf lain (kotak teks) dibaca oleh paragraf induknya saja.
    let nested = false;
    for (let a = p.parentNode as Element | null; a; a = a.parentNode as Element | null) { if (a.nodeName === "w:p") { nested = true; break; } }
    if (nested) continue;
    let t = "";
    const walk = (n: Node) => {
      if (n.nodeType !== 1) return;
      const e = n as Element;
      if (e.nodeName === "w:t") t += e.textContent || "";
      else if (e.nodeName === "w:delText") return;
      else if (e.nodeName === "w:tab") t += "\t";
      else if (e.nodeName === "w:br" || e.nodeName === "w:cr") t += "\n";
      else for (const c of Array.from(e.childNodes)) walk(c);
    };
    walk(p);
    out.push(t);
  }
  return out;
}

const HEADING_RE = /^\s*(pasal|article|bab|chapter|bagian)\s+([0-9ivxlcdm]+)\b[\s.:\-–—]*(.*)$/i;
const normKey = (s: string) => s.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim().slice(0, 80);

/**
 * Kelompokkan paragraf menjadi bagian per judul Pasal/Bab. Kunci bagian sengaja TIDAK memakai nomor pasal
 * (judul pasal / kalimat pertamanya), supaya pasal yang berganti nomor tetap dikenali sebagai bagian yang sama.
 */
export function sectionsFromParagraphs(paras: string[]): ContentSection[] {
  return sectionsWithIndex(paras).sections;
}

/** Seperti sectionsFromParagraphs, plus indeks bagian untuk tiap paragraf (sectionOf[i] = indeks di sections). */
function sectionsWithIndex(paras: string[]): { sections: ContentSection[]; sectionOf: number[] } {
  const sections: ContentSection[] = [];
  const sectionOf: number[] = [];
  let cur: ContentSection = { key: "__pembukaan__", title: "Pembukaan", text: "" };
  let lines: string[] = [];
  const used = new Map<string, number>();
  const flush = () => { cur.text = lines.join("\n"); if (cur.key !== "__pembukaan__" || cur.text.length) sections.push(cur); };
  for (let i = 0; i < paras.length; i++) {
    const m = HEADING_RE.exec(paras[i]);
    if (m) {
      flush();
      const after = (m[3] || "").trim();
      const nextTitle = !after ? (paras.slice(i + 1).find((x) => x.trim()) || "").trim() : "";
      const base = normKey(after || nextTitle) || `${m[1].toLowerCase()} ${m[2].toLowerCase()}`;
      const n = (used.get(base) || 0) + 1; used.set(base, n);
      const key = "h:" + base + (n > 1 ? `#${n}` : "");
      cur = { key, title: paras[i].trim().slice(0, 120) + (nextTitle ? ` — ${nextTitle.slice(0, 80)}` : ""), text: "" };
      lines = [paras[i]];
    } else lines.push(paras[i]);
    // Bagian yang sedang dibangun akan berada di indeks sections.length (bila pembukaan kosong tidak didorong,
    // paragraf kosong sebelum judul pertama tidak punya teks untuk diubah, jadi aman dipetakan ke sana).
    sectionOf.push(sections.length);
  }
  flush();
  return { sections, sectionOf };
}

export async function docxSnapshot(docx: Buffer): Promise<ContentSnapshot> {
  return snapshotOf(sectionsFromParagraphs(await docxFinalParagraphs(docx)));
}

/** Bagian khusus untuk usulan yang lokasinya tidak bisa dipastikan — dianggap masuk SEMUA cakupan. */
export const UNPLACED_KEY = "__usulan__";
/** Kunci yang selalu termasuk cakupan reviewer mana pun (perubahannya tidak bisa dibatasi ke satu bagian). */
const ALWAYS_IN_SCOPE = [UNPLACED_KEY, "__file__"];
const pendingMarker = (p: PendingSuggestion) => `\n␟${p.kind}␟${p.quote}␟${p.kind === "replace" ? p.replacement || "" : ""}`;

/**
 * Snapshot dokumen Word + usulan coret/ganti berjangkar paragraf (docAnchor, clauseId "__doc__:<i>") yang masih
 * menunggu. Tiap usulan dicatat di BAGIAN tempat teksnya berada (paragraf ke-i bila memuat kutipannya; bila tidak,
 * satu-satunya paragraf yang memuat kutipan). Lokasi tak pasti → bagian UNPLACED_KEY (masuk semua cakupan).
 */
export function docxSnapshotFromParagraphs(paras: string[], pending: PendingSuggestion[]): ContentSnapshot {
  const { sections, sectionOf } = sectionsWithIndex(paras);
  const unplaced: string[] = [];
  for (const p of pending.slice().sort((a, b) => a.id.localeCompare(b.id))) {
    const idx = Number(String(p.clauseId).replace("__doc__:", ""));
    let pi = Number.isInteger(idx) && idx >= 0 && idx < paras.length && p.quote && paras[idx].includes(p.quote) ? idx : -1;
    if (pi < 0 && p.quote) {
      const hits = paras.map((x, i) => (x.includes(p.quote) ? i : -1)).filter((i) => i >= 0);
      if (hits.length === 1) pi = hits[0];
    }
    const si = pi >= 0 ? sectionOf[pi] : -1;
    if (si >= 0 && sections[si]) sections[si] = { ...sections[si], text: sections[si].text + pendingMarker(p) };
    else unplaced.push(`␟${p.clauseId}${pendingMarker(p)}`);
  }
  if (unplaced.length) sections.push({ key: UNPLACED_KEY, title: "Usulan coret/ganti (lokasi tidak pasti)", text: unplaced.join("\n") });
  return snapshotOf(sections);
}

// ---------------------------------------------------------------------------------------------------------------
// Dokumen template (pasal HTML di database)
// ---------------------------------------------------------------------------------------------------------------

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " " };
/** HTML pasal → teks. Hanya tag yang dibuang & entitas diurai; spasi TIDAK dinormalkan (perubahan spasi = perubahan konten). */
export function htmlToText(html: string): string {
  return String(html || "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|li|h[1-6]|tr)>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&(#x?[0-9a-f]+|\w+);/gi, (all, ent: string) => {
      if (ent[0] === "#") { const cp = ent[1].toLowerCase() === "x" ? parseInt(ent.slice(2), 16) : parseInt(ent.slice(1), 10); return Number.isFinite(cp) ? String.fromCodePoint(cp) : all; }
      return ENTITIES[ent.toLowerCase()] ?? all;
    });
}

export interface PendingSuggestion { id: string; clauseId: string; kind: "strike" | "replace"; quote: string; replacement?: string; start?: number; end?: number }

/**
 * Bagian dokumen template. Usulan coret/ganti yang MASIH MENUNGGU ikut membentuk tampilan final pasalnya
 * (setara Track Changes di Word): diterapkan pada posisinya bila kutipannya cocok, dan selalu dicatat secara
 * kanonik sehingga menambah/menghapus usulan pasti mengubah sidik konten.
 */
export function templateSections(input: {
  preamble?: string;
  clauses: { id: string; title?: string; content?: string; order?: number }[];
  variables?: Record<string, string | number | undefined>;
  pending?: PendingSuggestion[];
}): ContentSection[] {
  const vars = input.variables || {};
  const render = (s: string) => s.replace(/\{\{\s*([\w.]+)\s*\}\}/g, (all, k: string) => (vars[k] !== undefined && vars[k] !== null && String(vars[k]) !== "" ? String(vars[k]) : all));
  const pendingBy = new Map<string, PendingSuggestion[]>();
  for (const p of input.pending || []) { const l = pendingBy.get(p.clauseId) || []; l.push(p); pendingBy.set(p.clauseId, l); }
  const finalize = (key: string, text: string) => {
    const list = (pendingBy.get(key) || []).slice().sort((a, b) => a.id.localeCompare(b.id));
    let out = text;
    const applicable = list.filter((p) => typeof p.start === "number" && typeof p.end === "number" && p.end! > p.start! && out.slice(p.start, p.end) === p.quote)
      .sort((a, b) => (b.start! - a.start!));
    for (const p of applicable) out = out.slice(0, p.start) + (p.kind === "replace" ? (p.replacement || "") : "") + out.slice(p.end);
    // Penanda kanonik (urutan tetap): menjamin sidik berubah walau posisi usulan tak bisa diterapkan.
    for (const p of list) out += `\n␟${p.kind}␟${p.quote}␟${p.kind === "replace" ? p.replacement || "" : ""}`;
    return out;
  };
  const sections: ContentSection[] = [];
  if (input.preamble !== undefined) sections.push({ key: "__preamble__", title: "Narasi Pembuka & Para Pihak", text: finalize("__preamble__", render(htmlToText(input.preamble))) });
  const clauses = input.clauses.slice().sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  for (const c of clauses) {
    sections.push({ key: "c:" + c.id, title: c.title || "(tanpa judul)", text: finalize(c.id, (c.title || "") + "\n" + render(htmlToText(c.content || ""))) });
  }
  return sections;
}

// ---------------------------------------------------------------------------------------------------------------
// Keputusan
// ---------------------------------------------------------------------------------------------------------------

export type GateReason = "unchanged" | "content_changed" | "editor_unsaved" | "no_baseline";
export interface GateResult { canApprove: boolean; reason: GateReason; changedSections: string[] }

/** Boleh Disetujui? Hanya konten sekarang vs baseline sesi + perubahan editor yang belum tersimpan. */
export function evaluateApprovalGate(
  baseline: { hash: string; sections?: Record<string, string> } | undefined,
  current: ContentSnapshot,
  opts: { editorUnsaved?: boolean } = {},
): GateResult {
  if (opts.editorUnsaved) return { canApprove: false, reason: "editor_unsaved", changedSections: [] };
  if (!baseline) return { canApprove: true, reason: "no_baseline", changedSections: [] };
  if (baseline.hash === current.hash) return { canApprove: true, reason: "unchanged", changedSections: [] };
  return { canApprove: false, reason: "content_changed", changedSections: baseline.sections ? changedSectionKeys(baseline.sections, sectionHashes(current)) : [] };
}

export function changedSectionKeys(before: Record<string, string>, after: Record<string, string>): string[] {
  const keys = new Set([...Object.keys(before), ...Object.keys(after)]);
  return [...keys].filter((k) => before[k] !== after[k]);
}

export interface ApprovedSnapshot { hash: string; sections: Record<string, string> }

/**
 * Apakah approval lama masih berlaku untuk konten sekarang?
 *  - Tanpa cakupan: seluruh dokumen harus sama persis dengan yang disetujui.
 *  - Dengan cakupan: hanya bagian dalam cakupan yang harus sama (bagian lain boleh berubah).
 */
export function approvalStillValid(approved: ApprovedSnapshot | undefined, scope: string[] | undefined, current: ContentSnapshot): { valid: boolean; changed: string[] } {
  if (!approved) return { valid: false, changed: [] };
  const now = sectionHashes(current);
  // Dinilai per BAGIAN (sidik bagian tanpa nomor pasal & tanpa urutan): pasal yang hanya berganti nomor/posisi
  // dengan isi sama tidak membatalkan approval. Tambah/hapus bagian = berubah.
  if (!scope || scope.length === 0) {
    const changed = changedSectionKeys(approved.sections, now);
    return { valid: changed.length === 0, changed };
  }
  const keys = [...new Set([...scope, ...ALWAYS_IN_SCOPE])];
  const changed = keys.filter((k) => (approved.sections[k] || "") !== (now[k] || ""));
  return { valid: changed.length === 0, changed };
}

export interface PrevStep { approverId: string; decision: string; scope?: string[]; approvedSnapshot?: ApprovedSnapshot & { at?: string }; decidedAt?: string }

/**
 * Rencana ronde ulang setelah revisi internal (approval MANDIRI). Untuk tiap reviewer di rantai baru:
 *  - peminta revisi → wajib review ulang;
 *  - reviewer yang dulu menyetujui → approval TETAP berlaku, apa pun yang berubah (tidak ada cakupan pasal).
 *    `changed` hanya informasi untuk notifikasi "ada perubahan setelah Anda menyetujui"; reviewer
 *    bisa menarik approval-nya sendiri bila keberatan;
 *  - lainnya (baru / belum sempat memutuskan) → review.
 */
export function planCarryOver(prevSteps: PrevStep[], newApproverIds: string[], current: ContentSnapshot | null): Map<string, { carry: boolean; reason: string; changed: string[] }> {
  const out = new Map<string, { carry: boolean; reason: string; changed: string[] }>();
  for (const id of newApproverIds) {
    const prev = prevSteps.find((s) => s.approverId === id);
    if (!prev) { out.set(id, { carry: false, reason: "reviewer baru di rantai ini", changed: [] }); continue; }
    if (prev.decision === "rejected") { out.set(id, { carry: false, reason: "meminta revisi — wajib meninjau hasil revisinya", changed: [] }); continue; }
    if (prev.decision !== "approved") { out.set(id, { carry: false, reason: "belum pernah menyetujui di ronde sebelumnya", changed: [] }); continue; }
    const changed = prev.approvedSnapshot && current ? approvalStillValid(prev.approvedSnapshot, undefined, current).changed : [];
    out.set(id, { carry: true, reason: changed.length ? "sudah menyetujui; ada perubahan setelahnya (bisa ditarik sendiri bila keberatan)" : "sudah menyetujui; isi tidak berubah sejak disetujui", changed });
  }
  return out;
}
