// Pembuat berkas .docx minimal untuk skrip uji (tanpa ONLYOFFICE).
import JSZip from "jszip";
export const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
export const IN = 'w:author="Budi (Internal)" w:date="2026-11-01T08:00:00Z"';
export const IN2 = 'w:author="Ani (Internal)" w:date="2026-11-02T08:00:00Z"';
export const EX = 'w:author="Sari (Pihak Eksternal)" w:date="2026-11-10T08:00:00Z"';
export const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
export const dr = (t: string) => `<w:r><w:delText xml:space="preserve">${t}</w:delText></w:r>`;
export const p = (...inner: string[]) => `<w:p>${inner.join("")}</w:p>`;
export const ins = (id: number, who: string, t: string) => `<w:ins w:id="${id}" ${who}>${r(t)}</w:ins>`;
export const del = (id: number, who: string, t: string) => `<w:del w:id="${id}" ${who}>${dr(t)}</w:del>`;
export async function docx(body: string, comments?: string): Promise<Buffer> {
  const z = new JSZip();
  z.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${comments ? '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' : ""}</Types>`);
  z.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${comments ? '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' : ""}</Relationships>`);
  z.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`);
  if (comments) z.file("word/comments.xml", `<?xml version="1.0" encoding="UTF-8"?><w:comments ${NS}>${comments}</w:comments>`);
  return z.generateAsync({ type: "nodebuffer" });
}
export function makeChecker() {
  let failed = 0;
  const ok = (cond: boolean, msg: string) => { if (!cond) { failed++; console.error("GAGAL:", msg); } else console.log("ok   :", msg); };
  return { ok, done: () => { if (failed) { console.error(`\n${failed} uji GAGAL`); process.exit(1); } console.log("\nSemua uji lulus."); } };
}
