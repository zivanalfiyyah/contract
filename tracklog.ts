import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { diffWordsWithSpace } from "diff";

// TRACKLOG — riwayat perubahan dokumen yang disimpan TERPISAH dari markup editor.
//
// Masalah: markup Track Changes tersimpan DI DALAM berkas .docx. Begitu dokumen diterjemahkan, perubahannya
// diterima, atau strukturnya berubah, posisi markup lama hilang/tidak cocok lagi. Tracklog menyalin setiap
// perubahan ke catatan sendiri (sebelum/sesudah, penulis, waktu, versi, lokasi + konteks) pada saat perubahan itu
// tersimpan, sehingga riwayatnya tidak ikut hilang. Lokasi dicari ulang (resolveLocation) setiap kali diminta:
// teks tepat → paragraf → tidak ditemukan.
//
// Modul ini murni (tanpa DB/berkas) supaya bisa diuji: scripts/tracklog-test.ts.

export interface ExtractedChange {
  kind: "insert" | "delete" | "replace" | "format";
  before: string;
  after: string;
  author: string;
  docDate: string;
  markupId: string;
  paragraphIndex: number;
  /** Teks paragraf tampilan FINAL (semua perubahan diterima). */
  paragraphText: string;
  section: string;
  prefix: string;
  suffix: string;
}

const CONTEXT = 40;
const HEADING_RE = /^\s*(pasal|article|bab|chapter|bagian)\s+[0-9ivxlcdm]+\b/i;

interface Seg { text: string; ins: boolean; del: boolean; author: string; date: string; id: string }

function attr(e: Element, n: string) { return e.getAttribute(`w:${n}`) || ""; }

function paragraphSegments(p: Element): Seg[] {
  const segs: Seg[] = [];
  const walk = (n: Node, ins: Element | null, del: Element | null) => {
    if (n.nodeType !== 1) return;
    const e = n as Element;
    if (e.nodeName === "w:pPr") return;
    if (e.nodeName === "w:p" && e !== p) return; // paragraf bersarang
    if (e.nodeName === "w:ins") { for (const c of Array.from(e.childNodes)) walk(c, e, del); return; }
    if (e.nodeName === "w:del") { for (const c of Array.from(e.childNodes)) walk(c, ins, e); return; }
    if (e.nodeName === "w:t" || e.nodeName === "w:delText" || e.nodeName === "w:tab") {
      const text = e.nodeName === "w:tab" ? "\t" : e.textContent || "";
      const mark = del || ins;
      const seg: Seg = { text, ins: !!ins, del: !!del, author: mark ? attr(mark, "author") : "", date: mark ? attr(mark, "date") : "", id: mark ? attr(mark, "id") : "" };
      const last = segs[segs.length - 1];
      if (last && last.ins === seg.ins && last.del === seg.del && last.author === seg.author && last.id === seg.id) last.text += seg.text;
      else segs.push(seg);
      return;
    }
    for (const c of Array.from(e.childNodes)) walk(c, ins, del);
  };
  walk(p, null, null);
  return segs;
}

/** Semua perubahan terlacak dalam berkas, dengan teks sebelum/sesudah + konteks tampilan final. */
export async function extractTrackedChanges(docx: Buffer): Promise<ExtractedChange[]> {
  const zip = await JSZip.loadAsync(docx);
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml) return [];
  const doc = new DOMParser().parseFromString(xml, "text/xml");
  const paras = (Array.from(doc.getElementsByTagName("w:p")) as Element[]).filter((p) => {
    for (let a = p.parentNode as Element | null; a; a = a.parentNode as Element | null) if (a.nodeName === "w:p") return false;
    return true;
  });
  const out: ExtractedChange[] = [];
  let section = "";
  paras.forEach((p, pi) => {
    const segs = paragraphSegments(p);
    const finalText = segs.filter((s) => !s.del).map((s) => s.text).join("");
    if (HEADING_RE.test(finalText)) section = finalText.trim().slice(0, 120);
    let pos = 0; // posisi dalam teks final
    for (let i = 0; i < segs.length; i++) {
      const s = segs[i];
      if (!s.ins && !s.del) { pos += s.text.length; continue; }
      if (!s.text.trim() && !s.text.length) continue;
      let before = "", after = "", kind: ExtractedChange["kind"];
      const author = s.author, date = s.date, id = s.id;
      const start = pos;
      if (s.del) {
        before = s.text;
        const nx = segs[i + 1];
        if (nx && nx.ins && nx.author === s.author) { after = nx.text; i++; kind = "replace"; }
        else kind = "delete";
      } else {
        after = s.text;
        const nx = segs[i + 1];
        if (nx && nx.del && nx.author === s.author) { before = nx.text; i++; kind = "replace"; }
        else kind = "insert";
      }
      pos += after.length;
      if (!before.trim() && !after.trim()) continue;
      out.push({
        kind, before, after, author: author || "(tanpa nama)", docDate: date, markupId: id,
        paragraphIndex: pi, paragraphText: finalText.slice(0, 2000), section,
        prefix: finalText.slice(Math.max(0, start - CONTEXT), start), suffix: finalText.slice(pos, pos + CONTEXT),
      });
    }
  });
  // Perubahan format (tanpa teks) dicatat ringkas per paragraf.
  for (const tag of ["w:rPrChange", "w:pPrChange"]) {
    for (const el of Array.from(doc.getElementsByTagName(tag)) as Element[]) {
      let p: Node | null = el; while (p && (p as Element).nodeName !== "w:p") p = p.parentNode;
      const pi = p ? paras.indexOf(p as Element) : -1;
      const segs = p ? paragraphSegments(p as Element) : [];
      const finalText = segs.filter((s) => !s.del).map((s) => s.text).join("");
      out.push({ kind: "format", before: "", after: "", author: attr(el, "author") || "(tanpa nama)", docDate: attr(el, "date"), markupId: attr(el, "id"), paragraphIndex: pi, paragraphText: finalText.slice(0, 2000), section: "", prefix: "", suffix: finalText.slice(0, CONTEXT) });
    }
  }
  return out;
}

/**
 * Identitas perubahan tanpa id/tanggal (keduanya tidak stabil antar-simpan di ONLYOFFICE) dan tanpa konteks
 * (konteks ikut berubah bila ada perubahan lain di sebelahnya). Dipakai sebagai multiset, jadi perubahan identik
 * yang muncul dua kali tetap dihitung dua.
 */
export const changeKey = (c: Pick<ExtractedChange, "kind" | "author" | "before" | "after">) =>
  [c.kind, c.author, c.before, c.after].join("␟");

/** Perubahan yang ADA di berkas baru tetapi belum ada di berkas lama (multiset). */
export function newChanges(prev: ExtractedChange[], next: ExtractedChange[]): ExtractedChange[] {
  const count = new Map<string, number>();
  for (const c of prev) count.set(changeKey(c), (count.get(changeKey(c)) || 0) + 1);
  const out: ExtractedChange[] = [];
  for (const c of next) {
    const k = changeKey(c); const n = count.get(k) || 0;
    if (n > 0) count.set(k, n - 1); else out.push(c);
  }
  return out;
}

// ---------------------------------------------------------------------------------------------------------------
// Perubahan pasal dokumen template (tanpa Track Changes di berkas): diff kata per pasal.
// ---------------------------------------------------------------------------------------------------------------
export interface ClauseChange { clauseId: string; clauseTitle: string; kind: "insert" | "delete" | "replace"; before: string; after: string; prefix: string; suffix: string; paragraphText: string }

export function clauseChanges(oldClauses: { id: string; title?: string; text: string }[], newClauses: { id: string; title?: string; text: string }[]): ClauseChange[] {
  const out: ClauseChange[] = [];
  const oldBy = new Map(oldClauses.map((c) => [c.id, c] as const));
  const newIds = new Set(newClauses.map((c) => c.id));
  for (const n of newClauses) {
    const o = oldBy.get(n.id);
    if (!o) { if (n.text.trim()) out.push({ clauseId: n.id, clauseTitle: n.title || "", kind: "insert", before: "", after: n.text.slice(0, 4000), prefix: "", suffix: "", paragraphText: n.text.slice(0, 2000) }); continue; }
    if (o.text === n.text) continue;
    const parts = diffWordsWithSpace(o.text, n.text);
    let finalPos = 0;
    for (let i = 0; i < parts.length; i++) {
      const p = parts[i];
      if (!p.added && !p.removed) { finalPos += p.value.length; continue; }
      let before = "", after = "";
      if (p.removed) { before = p.value; if (parts[i + 1]?.added) { after = parts[i + 1].value; i++; } }
      else { after = p.value; if (parts[i + 1]?.removed) { before = parts[i + 1].value; i++; } }
      const start = finalPos; finalPos += after.length;
      out.push({
        clauseId: n.id, clauseTitle: n.title || "", kind: before && after ? "replace" : after ? "insert" : "delete",
        before: before.slice(0, 2000), after: after.slice(0, 2000),
        prefix: n.text.slice(Math.max(0, start - CONTEXT), start), suffix: n.text.slice(finalPos, finalPos + CONTEXT),
        paragraphText: n.text.slice(0, 2000),
      });
    }
  }
  for (const o of oldClauses) if (!newIds.has(o.id) && o.text.trim()) out.push({ clauseId: o.id, clauseTitle: o.title || "", kind: "delete", before: o.text.slice(0, 4000), after: "", prefix: "", suffix: "", paragraphText: "" });
  return out;
}

// ---------------------------------------------------------------------------------------------------------------
// Mencari ulang lokasi perubahan di dokumen sekarang.
// ---------------------------------------------------------------------------------------------------------------
export type LocationStatus = "text" | "paragraph" | "not_found";
export interface ResolvedLocation {
  status: LocationStatus;
  paragraphIndex?: number;
  /** Teks yang dicari editor (kalimat tepat bila status=text; awal paragraf bila status=paragraph). */
  searchText?: string;
  start?: number; end?: number;
  note: string;
}

function bigrams(s: string): Map<string, number> {
  const w = s.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim();
  const m = new Map<string, number>();
  for (let i = 0; i < w.length - 1; i++) { const g = w.slice(i, i + 2); m.set(g, (m.get(g) || 0) + 1); }
  return m;
}
/** Kemiripan Dice (0..1) berbasis bigram karakter — tahan perbedaan kecil & urutan kata. */
export function similarity(a: string, b: string): number {
  if (!a.trim() && !b.trim()) return 1;
  const A = bigrams(a), B = bigrams(b);
  let inter = 0, na = 0, nb = 0;
  for (const v of A.values()) na += v;
  for (const v of B.values()) nb += v;
  for (const [g, v] of A) inter += Math.min(v, B.get(g) || 0);
  return na + nb === 0 ? 0 : (2 * inter) / (na + nb);
}

/**
 * Lokasi entri di paragraf dokumen sekarang (tampilan final).
 *  1. Teks tepat: teks sesudah (atau teks sebelum untuk hapusan yang belum diterima) beserta konteksnya.
 *  2. Paragraf: paragraf paling mirip dengan paragraf saat dicatat (≥ 0,55), atau nomor paragraf lama bila teksnya
 *     masih sangat mirip.
 *  3. Tidak ditemukan (mis. dokumen sudah diterjemahkan) — entri tetap tersedia di Tracklog.
 */
export function resolveLocation(entry: { kind: string; before: string; after: string; location: { paragraphIndex?: number; paragraphText?: string; prefix?: string; suffix?: string } }, paragraphs: string[]): ResolvedLocation {
  const loc = entry.location || {};
  const target = entry.after.trim() ? entry.after : entry.before;
  const t = target.trim();
  if (t.length >= 2) {
    const hits: { pi: number; at: number; score: number }[] = [];
    paragraphs.forEach((p, pi) => {
      let at = p.indexOf(target);
      while (at >= 0) {
        let score = 1;
        if (loc.prefix && p.slice(Math.max(0, at - loc.prefix.length), at) === loc.prefix) score += 2;
        if (loc.suffix && p.slice(at + target.length, at + target.length + loc.suffix.length) === loc.suffix) score += 2;
        if (loc.paragraphIndex === pi) score += 1;
        hits.push({ pi, at, score });
        at = p.indexOf(target, at + 1);
      }
    });
    hits.sort((a, b) => b.score - a.score);
    // Teks pendek yang muncul berkali-kali tanpa konteks cocok tidak dianggap lokasi tepat.
    if (hits.length && (hits[0].score > 1 || hits.length === 1 || t.length >= 25)) {
      const h = hits[0];
      return { status: "text", paragraphIndex: h.pi, searchText: target, start: h.at, end: h.at + target.length, note: entry.after.trim() ? "Teks hasil perubahan ditemukan." : "Teks yang dihapus masih ada di dokumen (perubahan belum diterima)." };
    }
  }
  if (loc.paragraphText && loc.paragraphText.trim()) {
    let best = -1, bestScore = 0;
    paragraphs.forEach((p, pi) => { const sc = similarity(p, loc.paragraphText!); if (sc > bestScore) { bestScore = sc; best = pi; } });
    if (best >= 0 && bestScore >= 0.55) {
      return { status: "paragraph", paragraphIndex: best, searchText: paragraphs[best].trim().slice(0, 80), note: `Teks tepat tidak ditemukan; ditunjukkan paragraf paling mirip (${Math.round(bestScore * 100)}%).` };
    }
  }
  return { status: "not_found", note: "Lokasi tidak ditemukan lagi di dokumen sekarang (mis. sudah diterjemahkan atau dihapus). Riwayat tetap tersimpan di Tracklog." };
}
