import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { acceptAllChanges } from "./review-changes.js";

// TEKS .DOCX UNTUK MATRIKS SANDINGAN ("Bandingkan dengan Dokumen").
//
// docxFinalParagraphs (content-baseline.ts) hanya mengambil teks yang TERTULIS. Di dokumen nyata nomor "Pasal 1",
// "1.", "a." sering dibuat oleh PENOMORAN OTOMATIS Word, dan dokumen buatan sistem menaruh tiap pasal di content
// control `clause:<id>` dengan judul saja (tanpa tulisan "Pasal N"). Akibatnya pasal tidak terdeteksi dan semua
// masuk "Pembukaan". Modul ini membaca dokumen seperti TAMPILANNYA:
//  - penomoran otomatis dirender menjadi teks ("Pasal 1", "1.", "a.", "(1)") di awal paragraf;
//  - dokumen buatan sistem (ada content control pasal): tiap pasal diberi judul "Pasal N" sesuai urutannya, dan
//    paragraf DI LUAR pasal (kop, pembukaan, blok tanda tangan) tidak diambil;
//  - dokumen tanpa keduanya (mis. hasil konversi PDF → Word): judul pasal dikenali dari GAYA JUDUL Word
//    (Heading 1–9) — tingkat judul yang paling sering dipakai (≥ 2 kali) dianggap judul pasal → "Pasal N";
//  - teks di kotak teks/gambar (mis. watermark "CONTROLLED COPY") tidak ikut terbaca.
// Dipakai KHUSUS perbandingan; fungsi lain (baseline approval, dll.) tetap memakai docxFinalParagraphs.

const CLAUSE_PREFIX = "clause:";
const W = "w:";

interface Level { start: number; fmt: string; text: string }

const attr = (e: Element | null | undefined, name: string) => (e ? e.getAttribute(`${W}${name}`) ?? e.getAttribute(name) : null);
const child = (e: Element | null | undefined, name: string): Element | null => {
  if (!e) return null;
  for (const c of Array.from(e.childNodes)) if (c.nodeType === 1 && (c as Element).nodeName === name) return c as Element;
  return null;
};
const children = (e: Element, name: string): Element[] =>
  Array.from(e.childNodes).filter((c) => c.nodeType === 1 && (c as Element).nodeName === name) as Element[];

function roman(n: number): string {
  const t: [number, string][] = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
  let s = "";
  for (const [v, r] of t) while (n >= v) { s += r; n -= v; }
  return s;
}
function letter(n: number): string {
  let s = "";
  while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}
function formatNum(n: number, fmt: string): string {
  switch (fmt) {
    case "lowerLetter": return letter(n);
    case "upperLetter": return letter(n).toUpperCase();
    case "lowerRoman": return roman(n);
    case "upperRoman": return roman(n).toUpperCase();
    case "bullet": case "none": return "";
    default: return String(n);
  }
}

/** numId → level definitions. */
function parseNumbering(xml: string | undefined): Map<string, Map<number, Level>> {
  const out = new Map<string, Map<number, Level>>();
  if (!xml) return out;
  const doc = new DOMParser().parseFromString(xml, "text/xml");
  const abstract = new Map<string, Map<number, Level>>();
  for (const a of Array.from(doc.getElementsByTagName(`${W}abstractNum`)) as Element[]) {
    const levels = new Map<number, Level>();
    for (const l of children(a, `${W}lvl`)) {
      levels.set(Number(attr(l, "ilvl") || 0), {
        start: Number(attr(child(l, `${W}start`), "val") || 1),
        fmt: attr(child(l, `${W}numFmt`), "val") || "decimal",
        text: attr(child(l, `${W}lvlText`), "val") ?? "",
      });
    }
    abstract.set(attr(a, "abstractNumId") || "", levels);
  }
  for (const n of Array.from(doc.getElementsByTagName(`${W}num`)) as Element[]) {
    const base = abstract.get(attr(child(n, `${W}abstractNumId`), "val") || "");
    if (!base) continue;
    const levels = new Map<number, Level>(Array.from(base.entries()).map(([k, v]) => [k, { ...v }]));
    for (const o of children(n, `${W}lvlOverride`)) {
      const lv = levels.get(Number(attr(o, "ilvl") || 0));
      const so = attr(child(o, `${W}startOverride`), "val");
      if (lv && so) lv.start = Number(so);
    }
    out.set(attr(n, "numId") || "", levels);
  }
  return out;
}

/** styleId → numPr bawaan gaya paragraf (mengikuti basedOn). */
function parseStyleNumbering(xml: string | undefined): Map<string, { numId: string; ilvl: number }> {
  const out = new Map<string, { numId: string; ilvl: number }>();
  if (!xml) return out;
  const doc = new DOMParser().parseFromString(xml, "text/xml");
  const raw = new Map<string, { numId?: string; ilvl?: number; basedOn?: string }>();
  for (const s of Array.from(doc.getElementsByTagName(`${W}style`)) as Element[]) {
    const numPr = child(child(s, `${W}pPr`), `${W}numPr`);
    raw.set(attr(s, "styleId") || "", {
      numId: attr(child(numPr, `${W}numId`), "val") ?? undefined,
      ilvl: numPr ? Number(attr(child(numPr, `${W}ilvl`), "val") || 0) : undefined,
      basedOn: attr(child(s, `${W}basedOn`), "val") ?? undefined,
    });
  }
  for (const id of raw.keys()) {
    let cur = raw.get(id), guard = 0;
    while (cur && !cur.numId && cur.basedOn && guard++ < 10) cur = raw.get(cur.basedOn);
    if (cur?.numId) out.set(id, { numId: cur.numId, ilvl: cur.ilvl ?? 0 });
  }
  return out;
}

/** styleId → tingkat judul (1–9) dari nama gaya "heading N"/"judul N" atau outlineLvl. */
function parseHeadingStyles(xml: string | undefined): Map<string, number> {
  const out = new Map<string, number>();
  if (!xml) return out;
  const doc = new DOMParser().parseFromString(xml, "text/xml");
  for (const s of Array.from(doc.getElementsByTagName(`${W}style`)) as Element[]) {
    const id = attr(s, "styleId") || "";
    const name = attr(child(s, `${W}name`), "val") || "";
    const m = /^(heading|judul)\s*(\d)$/i.exec(name) || /^(heading|judul)(\d)$/i.exec(id);
    const ol = attr(child(child(s, `${W}pPr`), `${W}outlineLvl`), "val");
    if (m) out.set(id, Number(m[2]));
    else if (ol !== null && /^\d$/.test(ol)) out.set(id, Number(ol) + 1);
  }
  return out;
}

function paragraphText(p: Element): string {
  let t = "";
  const walk = (n: Node) => {
    if (n.nodeType !== 1) return;
    const e = n as Element;
    if (e.nodeName === "w:t") t += e.textContent || "";
    else if (e.nodeName === "w:delText") return;
    // Kotak teks / gambar / watermark bukan bagian kalimat paragraf.
    else if (e.nodeName === "w:txbxContent" || e.nodeName === "w:drawing" || e.nodeName === "w:pict" || e.nodeName === "mc:AlternateContent") return;
    else if (e.nodeName === "w:tab") t += "\t";
    else if (e.nodeName === "w:br" || e.nodeName === "w:cr") t += "\n";
    else for (const c of Array.from(e.childNodes)) walk(c);
  };
  walk(p);
  return t;
}

/** id content control pasal terdekat yang membungkus elemen ini (atau null). */
function clauseIdOf(p: Element): string | null {
  for (let a = p.parentNode as Element | null; a; a = a.parentNode as Element | null) {
    if (a.nodeName !== "w:sdt") continue;
    const tag = attr(child(child(a, `${W}sdtPr`), `${W}tag`), "val") || "";
    if (tag.startsWith(CLAUSE_PREFIX)) return tag.slice(CLAUSE_PREFIX.length);
  }
  return null;
}

export async function docxCompareParagraphs(docx: Buffer): Promise<{ paragraphs: string[]; clauseMode: boolean }> {
  const accepted = await acceptAllChanges(docx);
  const zip = await JSZip.loadAsync(accepted);
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml) return { paragraphs: [], clauseMode: false };
  const numbering = parseNumbering(await zip.file("word/numbering.xml")?.async("string"));
  const stylesXml = await zip.file("word/styles.xml")?.async("string");
  const styleNum = parseStyleNumbering(stylesXml);
  const headingStyle = parseHeadingStyles(stylesXml);
  const doc = new DOMParser().parseFromString(xml, "text/xml");

  const counters = new Map<string, number[]>();
  const paras = (Array.from(doc.getElementsByTagName("w:p")) as Element[]).filter((p) => {
    for (let a = p.parentNode as Element | null; a; a = a.parentNode as Element | null) if (a.nodeName === "w:p") return false;
    return true;
  });
  const clauseMode = paras.some((p) => clauseIdOf(p) !== null);

  const out: string[] = [];
  const headLevels: (number | null)[] = []; // tingkat gaya judul tiap paragraf di `out` (null = bukan judul)
  let lastClause: string | null = null, clauseNo = 0;
  for (const p of paras) {
    let text = paragraphText(p);
    const level = headingStyle.get(attr(child(child(p, `${W}pPr`), `${W}pStyle`), "val") || "") ?? null;
    // Penomoran otomatis → teks.
    const pPr = child(p, `${W}pPr`);
    const numPr = child(pPr, `${W}numPr`);
    let numId = attr(child(numPr, `${W}numId`), "val");
    let ilvl = numPr ? Number(attr(child(numPr, `${W}ilvl`), "val") || 0) : 0;
    if (!numId) {
      const st = styleNum.get(attr(child(pPr, `${W}pStyle`), "val") || "");
      if (st) { numId = st.numId; ilvl = st.ilvl; }
    }
    const levels = numId && numId !== "0" ? numbering.get(numId) : undefined;
    if (levels && text.trim()) {
      const c = counters.get(numId!) || [];
      for (let k = 0; k <= ilvl; k++) if (c[k] === undefined) c[k] = (levels.get(k)?.start ?? 1) - (k === ilvl ? 1 : 0);
      c[ilvl] = (c[ilvl] ?? (levels.get(ilvl)?.start ?? 1) - 1) + 1;
      c.length = ilvl + 1;
      counters.set(numId!, c);
      const lv = levels.get(ilvl);
      if (lv && lv.fmt !== "bullet" && lv.fmt !== "none") {
        const prefix = lv.text.replace(/%(\d)/g, (_m, d: string) => {
          const k = Number(d) - 1;
          return formatNum(c[k] ?? levels.get(k)?.start ?? 1, levels.get(k)?.fmt || "decimal");
        }).trim();
        if (prefix) text = `${prefix} ${text.trimStart()}`;
      }
    }
    if (clauseMode) {
      const id = clauseIdOf(p);
      if (id === null) continue; // kop, pembukaan, tanda tangan
      if (id !== lastClause) {
        lastClause = id; clauseNo++;
        if (!/^\s*(pasal|article)\s+[0-9ivxlcdm]+\b/i.test(text)) { out.push(`Pasal ${clauseNo}`); headLevels.push(null); }
      }
    }
    out.push(text); headLevels.push(text.trim() ? level : null);
  }
  if (clauseMode || out.some((t) => /^\s*(pasal|article)\s+[0-9ivxlcdm]+\b/i.test(t))) return { paragraphs: out, clauseMode };

  // Tanpa content control pasal & tanpa tulisan "Pasal N": pakai gaya judul Word.
  const freq = new Map<number, number>();
  headLevels.forEach((l) => { if (l !== null) freq.set(l, (freq.get(l) || 0) + 1); });
  const best = Array.from(freq.entries()).filter(([, n]) => n >= 2).sort((a, b) => b[1] - a[1] || b[0] - a[0])[0];
  if (!best) return { paragraphs: out, clauseMode };
  const withPasal: string[] = [];
  let n = 0;
  out.forEach((t, i) => {
    if (headLevels[i] === best[0] && t.trim().length <= 120) withPasal.push(`Pasal ${++n}`);
    withPasal.push(t);
  });
  return { paragraphs: withPasal, clauseMode };
}
