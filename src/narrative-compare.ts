import { diffWordsWithSpace } from "diff";

// PERBANDINGAN NARASI (bukan nomor pasal)
//
// Dua dokumen dipecah menjadi satuan NARASI (paragraf isi). Pencocokan memakai ISI teks:
//   1. narasi yang isinya sama (setelah normalisasi spasi/huruf/penomoran ayat) dipasangkan lebih dulu;
//   2. sisanya dipasangkan berdasarkan kemiripan isi (bigram karakter + kata) ≥ ambang;
//   3. sisa di dokumen lama = DIHAPUS, sisa di dokumen baru = BARU.
// Nomor/judul pasal hanya informasi pendukung: narasi yang sama tetapi nomor pasalnya berganti tetap "Sama"
// (diberi keterangan nomor berubah); narasi yang urutannya bergeser relatif terhadap narasi lain = "Pindah".
// Kolom Implikasi diisi analisis berbasis aturan (angka, tenggat, kewajiban/larangan, negasi, para pihak) yang
// bisa diperiksa; AI boleh menambah catatan, ditampilkan terpisah dan berlabel informatif.
//
// Modul ini murni dan dipakai di server (endpoint) maupun klien. Uji: scripts/narrative-compare-test.ts.

export interface NarrativeUnit { id: string; label: string; heading?: string; text: string; order: number }
export type NarrativeStatus = "tetap" | "pindah" | "diubah" | "baru" | "dihapus";
export interface DiffPart { value: string; added?: boolean; removed?: boolean }
export interface NarrativeRow {
  key: string;
  status: NarrativeStatus;
  old?: NarrativeUnit;
  new?: NarrativeUnit;
  similarity: number;
  /** Nomor/label pasal berbeda walau narasinya sama atau mirip. */
  renumbered: boolean;
  parts?: DiffPart[];
  implications: string[];
  /** Kategori status perubahan untuk matriks hasil (bisa lebih dari satu), mis. "Perubahan pembayaran". */
  categories: string[];
}
export interface NarrativeComparison { rows: NarrativeRow[]; summary: Record<NarrativeStatus, number> }

// ---------------------------------------------------------------------------------------------------------------
// Pemecahan dokumen menjadi narasi
// ---------------------------------------------------------------------------------------------------------------
const HEADING_RE = /^\s*(pasal|article|bab|chapter|bagian)\s+([0-9ivxlcdm]+)\b[\s.:\-–—]*(.*)$/i;

/** Paragraf dokumen (mis. hasil Word) → narasi; judul Pasal menjadi label pendukung, bukan narasi. */
export function unitsFromParagraphs(paragraphs: string[]): NarrativeUnit[] {
  const out: NarrativeUnit[] = [];
  let label = "Pembukaan", heading = "";
  let pendingTitle = false;
  paragraphs.forEach((raw) => {
    const p = raw.replace(/\s+$/g, "");
    if (!p.trim()) return;
    const m = HEADING_RE.exec(p);
    if (m) {
      label = `${m[1][0].toUpperCase()}${m[1].slice(1).toLowerCase()} ${m[2]}`;
      heading = (m[3] || "").trim();
      pendingTitle = !heading;
      return;
    }
    // Baris pendek tanpa titik tepat setelah "Pasal N" = judul pasal.
    if (pendingTitle && p.trim().length <= 80 && !/[.;:]$/.test(p.trim())) { heading = p.trim(); pendingTitle = false; return; }
    pendingTitle = false;
    out.push({ id: `u${out.length}`, label, heading: heading || undefined, text: p.trim(), order: out.length });
  });
  return out;
}

/** Pasal template (judul + isi teks) → narasi per paragraf, label "Pasal N". */
export function unitsFromClauses(clauses: { title: string; text: string }[], opts: { preamble?: string } = {}): NarrativeUnit[] {
  const out: NarrativeUnit[] = [];
  const push = (label: string, heading: string | undefined, text: string) => {
    for (const para of text.split(/\n+/)) { const t = para.trim(); if (t) out.push({ id: `u${out.length}`, label, heading, text: t, order: out.length }); }
  };
  if (opts.preamble) push("Pembukaan", undefined, opts.preamble);
  clauses.forEach((c, i) => push(`Pasal ${i + 1}`, c.title || undefined, c.text));
  return out;
}

// ---------------------------------------------------------------------------------------------------------------
// Kemiripan
// ---------------------------------------------------------------------------------------------------------------
/** Normalisasi untuk pencocokan: huruf kecil, spasi dirapikan, penomoran ayat/butir di awal dibuang. */
export function normalizeNarrative(s: string): string {
  return s.toLowerCase()
    .replace(/^\s*(\(\s*[0-9a-z]{1,3}\s*\)|[0-9a-z]{1,3}[.)])\s+/i, "")
    .replace(/\s+/g, " ")
    .replace(/\s*([,.;:])\s*/g, "$1 ")
    .trim();
}
function bigrams(s: string): Map<string, number> {
  const w = s.replace(/[^\p{L}\p{N}]+/gu, " ").trim();
  const m = new Map<string, number>();
  for (let i = 0; i < w.length - 1; i++) { const g = w.slice(i, i + 2); m.set(g, (m.get(g) || 0) + 1); }
  return m;
}
const words = (s: string) => new Set(s.split(/[^\p{L}\p{N}]+/u).filter((w) => w.length > 1));
export function narrativeSimilarity(a: string, b: string): number {
  const na = normalizeNarrative(a), nb = normalizeNarrative(b);
  if (na === nb) return 1;
  const A = bigrams(na), B = bigrams(nb);
  let inter = 0, sa = 0, sb = 0;
  for (const v of A.values()) sa += v;
  for (const v of B.values()) sb += v;
  for (const [g, v] of A) inter += Math.min(v, B.get(g) || 0);
  const dice = sa + sb ? (2 * inter) / (sa + sb) : 0;
  const WA = words(na), WB = words(nb);
  let wi = 0; for (const w of WA) if (WB.has(w)) wi++;
  const jac = WA.size + WB.size - wi ? wi / (WA.size + WB.size - wi) : 0;
  return 0.6 * dice + 0.4 * jac;
}

/** Indeks pasangan yang termasuk subbarisan naik terpanjang (urutan relatif terjaga). */
function lisMembers(seq: number[]): Set<number> {
  const n = seq.length; const tails: number[] = []; const prev = new Array(n).fill(-1); const tailIdx: number[] = [];
  for (let i = 0; i < n; i++) {
    let lo = 0, hi = tails.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (tails[mid] < seq[i]) lo = mid + 1; else hi = mid; }
    tails[lo] = seq[i]; tailIdx[lo] = i; prev[i] = lo > 0 ? tailIdx[lo - 1] : -1;
  }
  const keep = new Set<number>();
  let k = tailIdx[tails.length - 1];
  while (k !== undefined && k >= 0) { keep.add(k); k = prev[k]; }
  return keep;
}

// ---------------------------------------------------------------------------------------------------------------
// Implikasi berbasis aturan (bisa diperiksa; bukan nasihat hukum)
// ---------------------------------------------------------------------------------------------------------------
const OBLIGATION = /\b(wajib|harus|berkewajiban|diwajibkan|shall|must|is required to)\b/i;
const PERMISSION = /\b(dapat|berhak|boleh|diperbolehkan|may|is entitled to)\b/i;
const PROHIBITION = /\b(tidak boleh|dilarang|tidak diperkenankan|shall not|must not|may not)\b/i;
const NEGATION = /\b(tidak|bukan|tanpa|not|no)\b/gi;
const NUM_RE = /(?:rp\.?\s*)?\d[\d.,]*(?:\s*(?:%|persen|hari|minggu|bulan|tahun|jam|days?|months?|years?))?/gi;
const PARTY_RE = /pihak\s+(pertama|kedua|ketiga)|first party|second party/gi;
const DURATION_RE = /\b(jangka waktu|durasi|tenggat|jatuh tempo|berlaku selama|masa berlaku|term(ination)? period)\b/i;
const PAYMENT_RE = /\b(pembayaran|biaya|nilai kontrak|tarif|invoice|pembiayaan|payment|fee|price)\b/i;
const LIABILITY_RE = /\b(tanggung jawab|ganti rugi|liabilitas|pertanggungjawaban|liability|indemnif)\b/i;
const TERMINATION_RE = /\b(pengakhiran|mengakhiri|pemutusan|berakhirnya|terminasi|termination|terminate)\b/i;

function listOf(re: RegExp, s: string): string[] { return (s.match(re) || []).map((x) => x.trim().toLowerCase()); }

/**
 * Kategori status perubahan untuk kolom matriks (Status & Implikasi) — berbasis kata kunci yang bisa
 * diperiksa pada teks, BUKAN kesimpulan hukum. Hasil bisa lebih dari satu kategori sekaligus.
 */
export function categorizeChange(oldText: string | undefined, newText: string | undefined, status: NarrativeStatus): string[] {
  if (status === "baru") return ["Penambahan"];
  if (status === "dihapus") return ["Penghapusan"];
  if (status === "tetap" || status === "pindah") return [];
  const o = oldText || "", n = newText || "";
  const had = (re: RegExp, s: string) => re.test(s);
  const out: string[] = [];
  if (had(DURATION_RE, o) || had(DURATION_RE, n)) out.push("Perubahan jangka waktu");
  if (had(PAYMENT_RE, o) || had(PAYMENT_RE, n)) out.push("Perubahan pembayaran");
  if (had(LIABILITY_RE, o) || had(LIABILITY_RE, n)) out.push("Perubahan tanggung jawab");
  if (had(TERMINATION_RE, o) || had(TERMINATION_RE, n)) out.push("Perubahan ketentuan pengakhiran");
  if (had(OBLIGATION, o) !== had(OBLIGATION, n) || had(PROHIBITION, o) !== had(PROHIBITION, n) || had(PERMISSION, o) !== had(PERMISSION, n)) {
    out.push("Perubahan hak atau kewajiban");
  }
  if (!out.length) out.push("Perubahan redaksi");
  return out;
}

export function ruleImplications(oldText: string | undefined, newText: string | undefined, status: NarrativeStatus, renumbered: boolean): string[] {
  const out: string[] = [];
  if (status === "baru" && newText) {
    out.push("Narasi baru: menambah ketentuan yang sebelumnya tidak ada.");
    if (PROHIBITION.test(newText)) out.push("Menambah LARANGAN baru bagi pihak terkait.");
    else if (OBLIGATION.test(newText)) out.push("Menambah KEWAJIBAN baru bagi pihak terkait.");
    else if (PERMISSION.test(newText)) out.push("Menambah HAK/kewenangan baru.");
    return out;
  }
  if (status === "dihapus" && oldText) {
    out.push("Narasi dihapus: ketentuan ini tidak berlaku lagi di dokumen baru.");
    if (PROHIBITION.test(oldText)) out.push("Larangan yang sebelumnya ada menjadi hilang.");
    else if (OBLIGATION.test(oldText)) out.push("Kewajiban yang sebelumnya ada menjadi hilang.");
    else if (PERMISSION.test(oldText)) out.push("Hak/kewenangan yang sebelumnya ada menjadi hilang.");
    return out;
  }
  if (status === "tetap" || status === "pindah") {
    if (status === "pindah") out.push("Isi sama, hanya posisi/urutan yang berubah — tidak mengubah substansi; periksa rujukan silang antarpasal.");
    else if (renumbered) out.push("Isi sama, hanya nomor pasal yang berubah — periksa rujukan nomor pasal di bagian lain.");
    return out;
  }
  // diubah
  const o = oldText || "", n = newText || "";
  const oNum = listOf(NUM_RE, o), nNum = listOf(NUM_RE, n);
  const removedNum = oNum.filter((x) => !nNum.includes(x)), addedNum = nNum.filter((x) => !oNum.includes(x));
  if (removedNum.length || addedNum.length) out.push(`Angka/nilai/jangka waktu berubah: ${removedNum.join(", ") || "—"} → ${addedNum.join(", ") || "—"}. Dapat memengaruhi besaran kewajiban atau tenggat.`);
  const had = (re: RegExp, s: string) => re.test(s);
  if (had(PROHIBITION, o) !== had(PROHIBITION, n)) out.push(had(PROHIBITION, n) ? "Ketentuan berubah menjadi LARANGAN." : "Larangan dihapus/dilonggarkan.");
  else if (had(OBLIGATION, o) !== had(OBLIGATION, n)) out.push(had(OBLIGATION, n) ? "Ketentuan berubah menjadi KEWAJIBAN (lebih mengikat)." : "Kata kewajiban dihapus — ketentuan bisa menjadi tidak mengikat.");
  else if (had(PERMISSION, o) !== had(PERMISSION, n)) out.push(had(PERMISSION, n) ? "Muncul HAK/kewenangan baru." : "Hak/kewenangan dihapus.");
  if ((o.match(NEGATION) || []).length !== (n.match(NEGATION) || []).length) out.push("Jumlah kata negasi (tidak/bukan/tanpa) berubah — makna bisa terbalik; periksa teliti.");
  const oP = listOf(PARTY_RE, o).join("|"), nP = listOf(PARTY_RE, n).join("|");
  if (oP !== nP) out.push("Pihak yang disebut dalam narasi berubah — hak/kewajiban bisa berpindah ke pihak lain.");
  if (!out.length) out.push("Perubahan redaksional; tidak terdeteksi perubahan angka, kewajiban/larangan, negasi, atau pihak.");
  if (renumbered) out.push("Nomor pasal juga berubah.");
  return out;
}

// ---------------------------------------------------------------------------------------------------------------
// Perbandingan
// ---------------------------------------------------------------------------------------------------------------
export function compareNarratives(oldUnits: NarrativeUnit[], newUnits: NarrativeUnit[], opts: { threshold?: number } = {}): NarrativeComparison {
  const threshold = opts.threshold ?? 0.55;
  const pairOfNew = new Map<number, { oi: number; sim: number }>();
  const usedOld = new Set<number>();
  // 1. Narasi identik (setelah normalisasi). Bila ada beberapa kandidat, pilih yang posisinya paling dekat.
  const byNorm = new Map<string, number[]>();
  oldUnits.forEach((u, i) => { const k = normalizeNarrative(u.text); byNorm.set(k, [...(byNorm.get(k) || []), i]); });
  newUnits.forEach((u, ni) => {
    const cands = (byNorm.get(normalizeNarrative(u.text)) || []).filter((oi) => !usedOld.has(oi));
    if (!cands.length) return;
    const ratioN = ni / Math.max(1, newUnits.length);
    cands.sort((a, b) => Math.abs(a / Math.max(1, oldUnits.length) - ratioN) - Math.abs(b / Math.max(1, oldUnits.length) - ratioN));
    usedOld.add(cands[0]); pairOfNew.set(ni, { oi: cands[0], sim: 1 });
  });
  // 2. Narasi mirip (diubah) — pasangan terbaik lebih dulu (greedy global).
  const cand: { oi: number; ni: number; sim: number }[] = [];
  newUnits.forEach((u, ni) => {
    if (pairOfNew.has(ni)) return;
    oldUnits.forEach((o, oi) => {
      if (usedOld.has(oi)) return;
      const sim = narrativeSimilarity(o.text, u.text);
      if (sim >= threshold) cand.push({ oi, ni, sim });
    });
  });
  cand.sort((a, b) => b.sim - a.sim || Math.abs(a.oi - a.ni) - Math.abs(b.oi - b.ni));
  for (const c of cand) {
    if (usedOld.has(c.oi) || pairOfNew.has(c.ni)) continue;
    usedOld.add(c.oi); pairOfNew.set(c.ni, { oi: c.oi, sim: c.sim });
  }
  // 3. Pindah = pasangan di luar subbarisan naik terpanjang (urutan relatif berubah).
  const pairedNew = [...pairOfNew.keys()].sort((a, b) => a - b);
  const keep = lisMembers(pairedNew.map((ni) => pairOfNew.get(ni)!.oi));
  const moved = new Set(pairedNew.filter((_, idx) => !keep.has(idx)));

  const rows: NarrativeRow[] = [];
  const mkRow = (status: NarrativeStatus, o: NarrativeUnit | undefined, n: NarrativeUnit | undefined, sim: number): NarrativeRow => {
    const renumbered = !!(o && n && o.label !== n.label);
    const parts = status === "diubah" && o && n ? (diffWordsWithSpace(o.text, n.text) as DiffPart[]).map((p) => ({ value: p.value, added: p.added || undefined, removed: p.removed || undefined })) : undefined;
    return { key: `${o?.id || "-"}:${n?.id || "-"}`, status, old: o, new: n, similarity: Math.round(sim * 100) / 100, renumbered, parts, implications: ruleImplications(o?.text, n?.text, status, renumbered), categories: categorizeChange(o?.text, n?.text, status) };
  };
  // Baris dihapus disisipkan setelah baris yang memuat narasi lama sebelumnya (supaya tetap dekat konteksnya).
  const deletedAfter = new Map<number, number[]>(); // oi pasangan sebelumnya → daftar oi dihapus
  const oldToNew = new Map<number, number>(); for (const [ni, p] of pairOfNew) oldToNew.set(p.oi, ni);
  const leadingDeleted: number[] = [];
  oldUnits.forEach((_, oi) => {
    if (usedOld.has(oi)) return;
    let anchor = -1; for (let k = oi - 1; k >= 0; k--) if (oldToNew.has(k)) { anchor = k; break; }
    if (anchor < 0) leadingDeleted.push(oi); else deletedAfter.set(anchor, [...(deletedAfter.get(anchor) || []), oi]);
  });
  for (const oi of leadingDeleted) rows.push(mkRow("dihapus", oldUnits[oi], undefined, 0));
  newUnits.forEach((n, ni) => {
    const p = pairOfNew.get(ni);
    if (!p) { rows.push(mkRow("baru", undefined, n, 0)); return; }
    const o = oldUnits[p.oi];
    const same = normalizeNarrative(o.text) === normalizeNarrative(n.text);
    rows.push(mkRow(moved.has(ni) ? (same ? "pindah" : "diubah") : same ? "tetap" : "diubah", o, n, p.sim));
    if (moved.has(ni) && !same) rows[rows.length - 1].implications.unshift("Narasi juga berpindah posisi.");
    for (const di of deletedAfter.get(p.oi) || []) rows.push(mkRow("dihapus", oldUnits[di], undefined, 0));
  });
  const summary: Record<NarrativeStatus, number> = { tetap: 0, pindah: 0, diubah: 0, baru: 0, dihapus: 0 };
  for (const r of rows) summary[r.status]++;
  return { rows, summary };
}
