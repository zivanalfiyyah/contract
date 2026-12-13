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
// Tambahan (matriks gaya JDIH): (a) paragraf Pembukaan (judul, nama pihak, alamat, telepon) digabung menjadi SATU baris\n// "Identitas Dokumen"; (b) narasi yang tersisa di "celah" yang sama antara dua pasangan yang urutannya terjaga\n// dipasangkan dengan ambang lebih longgar, sehingga ketentuan yang ditulis ulang tampil sebagai satu baris "Diubah",\n// bukan "Dihapus + Baru"; (c) implikasi berisi kalimat spesifik (nominal, tanggal, jangka waktu, nama pihak).\n//\n// Modul ini murni dan dipakai di server (endpoint) maupun klien. Uji: scripts/narrative-compare-test.ts.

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

export const PREAMBLE_LABEL = "Pembukaan";
export const IDENTITY_HEADING = "Identitas Dokumen";
/**
 * Paragraf Pembukaan (sebelum Pasal pertama: judul, nomor, nama pihak, alamat, telepon) digabung menjadi SATU narasi
 * berjudul "Identitas Dokumen", supaya tidak muncul puluhan baris pendek yang dipasangkan sendiri-sendiri.
 * Dokumen yang seluruhnya berlabel Pembukaan (tanpa Pasal) tidak digabung agar tidak menjadi satu baris raksasa.
 */
export function mergePreamble(units: NarrativeUnit[]): NarrativeUnit[] {
  // Blok identitas = deretan awal yang berlabel Pembukaan.
  let n = 0;
  while (n < units.length && units[n].label === PREAMBLE_LABEL && units[n].heading !== IDENTITY_HEADING) n++;
  // Tidak ada Pasal yang terdeteksi (semua berlabel Pembukaan): hanya baris-baris pendek di awal (judul, nomor, nama
  // pihak, alamat, telepon) yang digabung; paragraf isi pertama menghentikan penggabungan.
  if (n === units.length) {
    n = 0;
    while (n < units.length && units[n].text.length <= 120 && !/[.;:]\s*$/.test(units[n].text)) n++;
  }
  if (n < 2) return units;
  const pre = units.slice(0, n);
  const merged: NarrativeUnit = { id: pre[0].id, label: PREAMBLE_LABEL, heading: IDENTITY_HEADING, text: pre.map((u) => u.text).join("\n"), order: pre[0].order };
  return [merged, ...units.slice(n)];
}

const ID_WORDS = new Set(["yang", "dan", "dengan", "ini", "adalah", "untuk", "dalam", "pihak", "atau", "dari", "tidak", "akan", "oleh", "sebagai", "pada", "perjanjian"]);
const EN_WORDS = new Set(["the", "and", "of", "to", "shall", "this", "in", "agreement", "party", "or", "by", "be", "with", "is", "any", "for"]);
/** Bahasa teks narasi: "id" (Indonesia), "en" (Inggris), atau "unknown" bila terlalu sedikit/bercampur. */
export function detectLanguage(texts: string[]): "id" | "en" | "unknown" {
  let id = 0, en = 0;
  for (const w of texts.join(" ").toLowerCase().split(/[^a-z]+/)) { if (ID_WORDS.has(w)) id++; else if (EN_WORDS.has(w)) en++; }
  if (id + en < 15) return "unknown";
  if (id >= en * 2) return "id";
  if (en >= id * 2) return "en";
  return "unknown";
}

/** Ada judul "Pasal N" / "Article N" tertulis di teks? */
export function hasPasalHeadings(paragraphs: string[]): boolean {
  return paragraphs.some((p) => /^\s*(pasal|article)\s+[0-9ivxlcdm]+\b/i.test(p));
}

/**
 * Dokumen buatan sistem mencetak JUDUL pasal saja (mis. "Nilai Kontrak & Pembayaran") tanpa tulisan "Pasal N".
 * Untuk teks berkas bertanda tangan kontrak itu, judul pasal di sistem (`titles`, urut) dipakai sebagai penanda:
 * paragraf yang sama dengan — atau diawali — judul pasal ke-i diberi judul "Pasal i" di depannya. Teks hasil PDF
 * kadang menyambung judul dengan kalimat sesudahnya; bagian itu dipisah lagi. Pencarian maju berurutan (boleh
 * melompati beberapa judul yang tidak ditemukan). Mengembalikan null bila hampir tidak ada judul yang cocok.
 */
export function anchorClauseTitles(paragraphs: string[], titles: string[], contents: string[] = []): string[] | null {
  const norm = (x: string) => x.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim();
  const keys = titles.map((t) => norm(t || ""));
  const wanted = keys.filter((k) => k.length >= 3).length;
  if (!wanted) return null;
  const out: string[] = [];
  let next = 0, hits = 0;
  for (const p of paragraphs) {
    const np = norm(p);
    let found = -1;
    for (let j = next; j < Math.min(keys.length, next + 4); j++) {
      const k = keys[j];
      if (k.length >= 3 && (np === k || np.startsWith(`${k} `))) { found = j; break; }
    }
    if (found < 0) { out.push(p); continue; }
    const words = titles[found].split(/[^\p{L}\p{N}]+/u).filter(Boolean).map((w) => w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"));
    const m = new RegExp(`^\\s*${words.join("[^\\p{L}\\p{N}]+")}`, "iu").exec(p);
    const titlePart = m ? m[0].trim() : p.trim();
    const rest = m ? p.slice(m[0].length).replace(/^[\s.:\-–—]+/, "").trim() : "";
    out.push(`Pasal ${found + 1}`, titlePart);
    if (rest) out.push(rest);
    hits++; next = found + 1;
  }
  if (hits < Math.min(2, wanted)) return null;
  // Sesudah pasal TERAKHIR yang ditemukan: buang paragraf yang bukan isi pasal itu (kolom tanda tangan, lampiran
  // nama, dsb.) — yaitu paragraf yang hampir tidak berbagi kata dengan isi pasal terakhir di sistem dan tidak
  // berbentuk kalimat. Pemeriksaan berhenti di paragraf pertama yang seperti itu.
  const lastContent = contents[next - 1];
  if (lastContent) {
    const vocab = words(normalizeNarrative(lastContent));
    const lastHead = out.lastIndexOf(`Pasal ${next}`);
    for (let i = lastHead + 2; i < out.length; i++) {
      const w = Array.from(words(normalizeNarrative(out[i])));
      const overlap = w.length ? w.filter((x) => vocab.has(x)).length / w.length : 0;
      if (overlap < 0.35 && !/[.;]\s*$/.test(out[i].trim())) { out.length = i; break; }
    }
  }
  return out;
}

/**
 * MATRIKS HANYA PASAL (gaya JDIH): buang narasi di luar Pasal (Pembukaan/identitas, komparisi para pihak, judul Bab,
 * blok tanda tangan setelah kalimat "Demikian …") dan beri label sampai ayat/angka/huruf, mis. "Pasal 3 ayat (2)",
 * "Pasal 1 angka 4", "Pasal 7 angka 2 huruf b". Penanda ayat/angka/huruf dipindah dari teks ke label, sehingga
 * pergeseran penomoran tampil sebagai "nomor berubah", bukan perubahan isi.
 * Dokumen tanpa satu pun judul Pasal dikembalikan apa adanya (detected=false) supaya matriks tidak kosong.
 */
const PASAL_LABEL_RE = /^(pasal|article)\s+\S+$/i;
const AYAT_RE = /^\s*\((\d{1,3})\)\s*/;
const ANGKA_RE = /^\s*(\d{1,3})[.)]\s+/;
const HURUF_RE = /^\s*([a-z])[.)]\s+/i;
const CLOSING_RE = /^\s*demikian\b/i;
// Judul kolom tanda tangan ("PIHAK PERTAMA", "PIHAK PERTAMA PIHAK KEDUA") → awal blok tanda tangan.
const SIGN_HEAD_RE = /^\s*((pihak\s+(pertama|kedua|ketiga)|first\s+party|second\s+party)[\s,:]*)+$/i;
// Keterangan rangkap / meterai di atas kolom tanda tangan ("Rangkap 1 dari 2 — dipegang Pihak Pertama", "METERAI Rp10.000").
const SIGN_NOTE_RE = /^\s*(meterai|materai)\b|\brangkap\s+\d+\s+dari\s+\d+\b|\bcopy\s+\d+\s+of\s+\d+\b/i;
// Penanda blok tanda tangan yang bisa MENEMPEL di ujung paragraf pasal terakhir (teks PDF menyambung baris tanpa
// tanda baca): "Rangkap tunggal — bermeterai …", "METERAI Rp10.000", "PIHAK PERTAMA PIHAK KEDUA", "( Budi ) ( Sasa )".
// Sengaja ketat (huruf kapital / pola khusus) supaya kalimat pasal biasa ("bea meterai", "dibuat dalam rangkap dua",
// "Pihak Pertama wajib …") tidak terpotong.
const SIGN_BLOCK_RES: RegExp[] = [
  /\b[Rr]angkap\s+(tunggal|\d+\s+dari\s+\d+|ke-?\s*\d+)\s*[—–-]/,
  /\b(METERAI|MATERAI)\s+Rp/,
  /\bPIHAK\s+PERTAMA\s+PIHAK\s+KEDUA\b/,
  /\bFIRST\s+PARTY\s+SECOND\s+PARTY\b/,
  /\(\s*[^()\n]{1,40}\)\s*\(\s*[^()\n]{1,40}\)\s*$/,
];
/** Posisi awal blok tanda tangan di teks (-1 = tidak ada). */
export function signatureBlockStart(text: string): number {
  let at = -1;
  for (const re of SIGN_BLOCK_RES) { const m = re.exec(text); if (m && (at < 0 || m.index < at)) at = m.index; }
  return at;
}
export function pasalOnlyUnits(units: NarrativeUnit[]): { units: NarrativeUnit[]; detected: boolean } {
  if (!units.some((u) => PASAL_LABEL_RE.test(u.label))) return { units, detected: false };
  const out: NarrativeUnit[] = [];
  let pasal = "", ayat = "", angka = "", closed = false;
  for (const u of units) {
    if (!PASAL_LABEL_RE.test(u.label)) continue;
    if (u.label !== pasal) { pasal = u.label; ayat = ""; angka = ""; closed = false; }
    let text = u.text.trim();
    // Setelah "Demikian …": baris pendek tanpa akhir kalimat = blok tanda tangan (nama pihak, nama, jabatan).
    if (closed && text.length <= 100 && !/[.;]$/.test(text)) continue;
    if (SIGN_HEAD_RE.test(text) || (SIGN_NOTE_RE.test(text) && text.length <= 120)) { closed = true; continue; }
    // Blok tanda tangan yang tersambung ke paragraf pasal: potong di situ, sisanya dibuang.
    const sig = signatureBlockStart(text);
    if (sig >= 0) { closed = true; text = text.slice(0, sig).trim(); if (!text) continue; }
    let sub = "", m: RegExpExecArray | null;
    if ((m = AYAT_RE.exec(text))) { ayat = `ayat (${m[1]})`; angka = ""; sub = ayat; text = text.slice(m[0].length); }
    else if ((m = ANGKA_RE.exec(text))) { angka = `angka ${m[1]}`; sub = [ayat, angka].filter(Boolean).join(" "); text = text.slice(m[0].length); }
    else if ((m = HURUF_RE.exec(text))) { sub = [ayat, angka, `huruf ${m[1].toLowerCase()}`].filter(Boolean).join(" "); text = text.slice(m[0].length); }
    if (CLOSING_RE.test(text)) closed = true;
    out.push({ ...u, label: sub ? `${pasal} ${sub}` : pasal, text: text.trim() || u.text.trim() });
  }
  return { units: out.map((u, i) => ({ ...u, id: `u${i}`, order: i })), detected: true };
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

const MONEY_RE = /\b(?:rp\.?|idr|usd|us\$)\s*[\d.,]+(?:\s*(?:juta|miliar|milyar|ribu|triliun))?/gi;
const DATE_RE = /\b\d{1,2}\s+(?:januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|january|february|march|may|june|july|august|october|december)\s+\d{4}\b|\b\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4}\b/gi;
const SPAN_RE = /\b\d+(?:\s*\([^)]{1,40}\))?\s*(?:hari kerja|hari kalender|hari|minggu|bulan|tahun|jam|working days?|business days?|days?|weeks?|months?|years?)\b/gi;
const ENTITY_RE = /\b(?:PT|CV|UD|PD|Yayasan|Koperasi|Perum|Persero)\.?\s+[A-Z][\p{L}\p{N}&.\-]*(?:\s+[A-Z][\p{L}\p{N}&.\-]*){0,4}/gu;

const VERSION_RE = /\bv(?:ersi)?\.?\s*\d+(?:\.\d+)*\b/gi;
const DOCNO_RE = /\b\d{1,5}\/[A-Za-z0-9][A-Za-z0-9\/.\-]*/g;
const isDateLike = (x: string) => /^\d{1,2}[\/.-]\d{1,2}[\/.-]\d{2,4}$/.test(x);
const clean = (x: string) => x.replace(/\s+/g, " ").replace(/[.,;:]+$/, "").trim().toLowerCase();
/** Nilai yang hanya ada di lama (removed) dan hanya ada di baru (added) menurut pola `re`. */
function tokenDiff(o: string, n: string, re: RegExp): { removed: string[]; added: string[] } {
  const grab = (t: string) => (t.match(re) || []).map(clean).filter(Boolean);
  const a = grab(o), b = grab(n);
  const left = [...b];
  const removed: string[] = [];
  for (const x of a) { const i = left.indexOf(x); if (i >= 0) left.splice(i, 1); else removed.push(x); }
  const rem = [...a];
  const added: string[] = [];
  for (const x of b) { const i = rem.indexOf(x); if (i >= 0) rem.splice(i, 1); else added.push(x); }
  return { removed, added };
}
const showList = (a: string[]) => (a.length ? a.join(", ") : "—");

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

export function ruleImplications(oldText: string | undefined, newText: string | undefined, status: NarrativeStatus, renumbered: boolean, identity = false): string[] {
  const out: string[] = [];
  if (status === "baru" && newText) {
    out.push(identity ? "Identitas dokumen hanya ada di dokumen ini." : "Klausul baru: menambah ketentuan yang tidak ada di dokumen pembanding.");
    if (PROHIBITION.test(newText)) out.push("Menambah LARANGAN baru bagi pihak terkait.");
    else if (OBLIGATION.test(newText)) out.push("Menambah KEWAJIBAN baru bagi pihak terkait.");
    else if (PERMISSION.test(newText)) out.push("Menambah HAK/kewenangan baru.");
    return out;
  }
  if (status === "dihapus" && oldText) {
    out.push(identity ? "Identitas dokumen hanya ada di dokumen pembanding." : "Klausul dihapus: ketentuan di dokumen pembanding ini tidak ada lagi di dokumen ini.");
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
  // Perubahan spesifik yang bisa diperiksa: nominal, tanggal, jangka waktu/tenggat, nama pihak.
  const money = tokenDiff(o, n, MONEY_RE), dates = tokenDiff(o, n, DATE_RE), spans = tokenDiff(o, n, SPAN_RE), ents = tokenDiff(o, n, ENTITY_RE);
  const any = (d: { removed: string[]; added: string[] }) => d.removed.length > 0 || d.added.length > 0;
  if (any(money)) out.push(`Nominal berubah: ${showList(money.removed)} → ${showList(money.added)}. Memengaruhi besaran kewajiban pembayaran.`);
  if (any(dates)) out.push(`Tanggal berubah: ${showList(dates.removed)} → ${showList(dates.added)}. Periksa dampaknya pada tenggat dan masa berlaku.`);
  if (any(spans)) out.push(`Jangka waktu/tenggat berubah: ${showList(spans.removed)} → ${showList(spans.added)}.`);
  const docno = tokenDiff(o, n, DOCNO_RE);
  docno.removed = docno.removed.filter((x) => !isDateLike(x)); docno.added = docno.added.filter((x) => !isDateLike(x));
  if (any(docno)) out.push(`Nomor dokumen berubah: ${showList(docno.removed)} → ${showList(docno.added)}.`);
  const ver = tokenDiff(o, n, VERSION_RE);
  if (any(ver)) out.push(`Versi berubah: ${showList(ver.removed)} → ${showList(ver.added)}.`);
  if (any(ents)) out.push(`Nama pihak berubah: ${showList(ents.removed)} → ${showList(ents.added)}. Pastikan pihak yang terikat sudah benar.`);
  if (!out.length) {
    const oNum = listOf(NUM_RE, o), nNum = listOf(NUM_RE, n);
    const removedNum = oNum.filter((x) => !nNum.includes(x)), addedNum = nNum.filter((x) => !oNum.includes(x));
    if (removedNum.length || addedNum.length) out.push(`Angka/nilai berubah: ${removedNum.join(", ") || "—"} → ${addedNum.join(", ") || "—"}.`);
  }
  const had = (re: RegExp, s: string) => re.test(s);
  if (had(PROHIBITION, o) !== had(PROHIBITION, n)) out.push(had(PROHIBITION, n) ? "Ketentuan berubah menjadi LARANGAN." : "Larangan dihapus/dilonggarkan.");
  else if (had(OBLIGATION, o) !== had(OBLIGATION, n)) out.push(had(OBLIGATION, n) ? "Ketentuan berubah menjadi KEWAJIBAN (lebih mengikat)." : "Kata kewajiban dihapus — ketentuan bisa menjadi tidak mengikat.");
  else if (had(PERMISSION, o) !== had(PERMISSION, n)) out.push(had(PERMISSION, n) ? "Muncul HAK/kewenangan baru." : "Hak/kewenangan dihapus.");
  if ((o.match(NEGATION) || []).length !== (n.match(NEGATION) || []).length) out.push("Jumlah kata negasi (tidak/bukan/tanpa) berubah — makna bisa terbalik; periksa teliti.");
  const oP = listOf(PARTY_RE, o).join("|"), nP = listOf(PARTY_RE, n).join("|");
  if (oP !== nP) out.push("Pihak yang disebut dalam narasi berubah — hak/kewajiban bisa berpindah ke pihak lain.");
  if (!out.length) out.push(identity ? "Identitas dokumen berubah (judul, nama pihak, alamat, atau kontak) — pastikan data para pihak sudah benar." : "Perubahan redaksional; tidak terdeteksi perubahan angka, kewajiban/larangan, negasi, atau pihak.");
  if (renumbered) out.push("Nomor pasal juga berubah.");
  return out;
}

// ---------------------------------------------------------------------------------------------------------------
// Perbandingan
// ---------------------------------------------------------------------------------------------------------------
export function compareNarratives(oldInput: NarrativeUnit[], newInput: NarrativeUnit[], opts: { threshold?: number; gapThreshold?: number } = {}): NarrativeComparison {
  const oldUnits = mergePreamble(oldInput), newUnits = mergePreamble(newInput);
  const threshold = opts.threshold ?? 0.55;
  const gapThreshold = opts.gapThreshold ?? 0.25;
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
  // 2b. Identitas Dokumen: dua blok identitas yang belum berpasangan selalu dipasangkan (satu baris, bukan hapus + baru).
  {
    const oi = oldUnits.findIndex((u, i) => u.heading === IDENTITY_HEADING && !usedOld.has(i));
    const ni = newUnits.findIndex((u, i) => u.heading === IDENTITY_HEADING && !pairOfNew.has(i));
    if (oi >= 0 && ni >= 0) { usedOld.add(oi); pairOfNew.set(ni, { oi, sim: narrativeSimilarity(oldUnits[oi].text, newUnits[ni].text) }); }
  }
  // 2c. Narasi yang tersisa di "celah" yang sama (di antara dua pasangan yang urutannya terjaga) dipasangkan dengan
  //     ambang lebih longgar: ketentuan yang ditulis ulang tampil sebagai SATU baris "Diubah", bukan "Dihapus + Baru".
  //     Pasangan satu celah dijaga tidak bersilangan, jadi tidak pernah menciptakan status "pindah". Judul pasal yang sama
  //     (atau nomor pasal yang sama) memperlonggar ambang. Celah yang terlalu besar dilewati agar waktu hitung tetap terkendali.
  {
    const sorted = [...pairOfNew.keys()].sort((a, b) => a - b);
    const kept = lisMembers(sorted.map((ni) => pairOfNew.get(ni)!.oi));
    const anchors = [{ ni: -1, oi: -1 }, ...sorted.filter((_, i) => kept.has(i)).map((ni) => ({ ni, oi: pairOfNew.get(ni)!.oi })), { ni: newUnits.length, oi: oldUnits.length }];
    const normHead = (h?: string) => (h ? normalizeNarrative(h) : "");
    for (let g = 0; g < anchors.length - 1; g++) {
      const a = anchors[g], b = anchors[g + 1];
      const freeNew: number[] = [], freeOld: number[] = [];
      for (let ni = a.ni + 1; ni < b.ni; ni++) if (!pairOfNew.has(ni)) freeNew.push(ni);
      for (let oi = a.oi + 1; oi < b.oi; oi++) if (!usedOld.has(oi)) freeOld.push(oi);
      if (!freeNew.length || !freeOld.length || freeNew.length * freeOld.length > 40000) continue;
      const gc: { oi: number; ni: number; sim: number; score: number }[] = [];
      for (const ni of freeNew) for (const oi of freeOld) {
        const o = oldUnits[oi], n = newUnits[ni];
        const sim = narrativeSimilarity(o.text, n.text);
        const sameLabel = o.label === n.label, sameHead = !!normHead(o.heading) && normHead(o.heading) === normHead(n.heading);
        if (sim >= gapThreshold || (sameHead && sim >= 0.12) || (sameLabel && sim >= 0.22)) gc.push({ oi, ni, sim, score: sim + (sameLabel ? 0.1 : 0) + (sameHead ? 0.15 : 0) });
      }
      gc.sort((x, y) => y.score - x.score);
      const chosen: { oi: number; ni: number }[] = [];
      for (const c of gc) {
        if (usedOld.has(c.oi) || pairOfNew.has(c.ni)) continue;
        if (chosen.some((k) => (k.ni - c.ni) * (k.oi - c.oi) < 0)) continue; // bersilangan → akan terbaca "pindah"
        chosen.push({ oi: c.oi, ni: c.ni });
        usedOld.add(c.oi); pairOfNew.set(c.ni, { oi: c.oi, sim: c.sim });
      }
    }
  }
  // 3. Pindah = pasangan di luar subbarisan naik terpanjang (urutan relatif berubah).
  const pairedNew = [...pairOfNew.keys()].sort((a, b) => a - b);
  const keep = lisMembers(pairedNew.map((ni) => pairOfNew.get(ni)!.oi));
  const moved = new Set(pairedNew.filter((_, idx) => !keep.has(idx)));

  const rows: NarrativeRow[] = [];
  const mkRow = (status: NarrativeStatus, o: NarrativeUnit | undefined, n: NarrativeUnit | undefined, sim: number): NarrativeRow => {
    const renumbered = !!(o && n && o.label !== n.label);
    const parts = status === "diubah" && o && n ? (diffWordsWithSpace(o.text, n.text) as DiffPart[]).map((p) => ({ value: p.value, added: p.added || undefined, removed: p.removed || undefined })) : undefined;
    return { key: `${o?.id || "-"}:${n?.id || "-"}`, status, old: o, new: n, similarity: Math.round(sim * 100) / 100, renumbered, parts, implications: ruleImplications(o?.text, n?.text, status, renumbered, o?.heading === IDENTITY_HEADING || n?.heading === IDENTITY_HEADING), categories: categorizeChange(o?.text, n?.text, status) };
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
