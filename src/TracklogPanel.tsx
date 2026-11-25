// Panel Tracklog (khusus internal): riwayat perubahan yang disimpan TERPISAH dari markup editor — tetap ada walau
// markup diterima/ditolak, dokumen diterjemahkan, atau versi berganti. Klik entri → menuju teksnya:
//  - dokumen Word (ONLYOFFICE): perintah dikirim ke plugin "Navigasi Tracklog" di dalam editor, yang MEMILIH teks itu
//    (editor menggulir ke sana). Editor berada di iframe lintas asal, jadi garis penunjuk hanya bisa mengarah ke
//    area editor, bukan tepat ke kata di dalamnya.
//  - dokumen template (pasal di aplikasi): pasal digulir ke tengah dan teksnya disorot langsung; garis penunjuk
//    putus-putus mengarah tepat ke teks tersebut.
import React, { useCallback, useEffect, useRef, useState } from "react";
import { X, History, RefreshCw, MapPin } from "lucide-react";

interface Resolved {
  status: "text" | "paragraph" | "not_found";
  paragraphIndex?: number; searchText?: string; start?: number; end?: number; note?: string;
  occurrence?: number; paragraphText?: string; clauseId?: string;
}
interface Entry {
  id: string; kind: "insert" | "delete" | "replace" | "format" | "event";
  before: string; after: string; author: string; authorSide: "internal" | "external" | "system";
  at: string; documentVersion?: number; language?: string; source: string; note?: string;
  location: { section?: string; paragraphIndex?: number; clauseId?: string };
  resolved: Resolved;
}
interface Props { contractId: string; open: boolean; onClose: () => void }

const KIND: Record<Entry["kind"], string> = { insert: "Tambah", delete: "Hapus", replace: "Ganti", format: "Format", event: "Peristiwa" };
const SOURCE: Record<string, string> = {
  editor: "Editor Word", "external-merge": "Revisi pihak eksternal", "clause-edit": "Edit pasal", suggestion: "Usulan diterima/ditolak",
  translate: "Terjemahan", "word-language": "Bahasa dokumen",
};
const SIDE: Record<Entry["authorSide"], string> = { internal: "Internal", external: "Eksternal", system: "Sistem" };

interface Pointer { x1: number; y1: number; x2: number; y2: number; label: string }

function highlightInElement(el: HTMLElement, text: string, occurrence: number): DOMRect | null {
  if (!text) return null;
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = []; let full = "";
  for (let n = walker.nextNode(); n; n = walker.nextNode()) { nodes.push(n as Text); full += (n as Text).data; }
  let at = -1, from = 0;
  for (let i = 0; i <= occurrence; i++) { at = full.indexOf(text, from); if (at < 0) break; from = at + 1; }
  if (at < 0) at = full.indexOf(text);
  if (at < 0) return null;
  const range = document.createRange(); let pos = 0, started = false;
  for (const n of nodes) {
    const len = n.data.length;
    if (!started && at < pos + len) { range.setStart(n, at - pos); started = true; }
    if (started && at + text.length <= pos + len) { range.setEnd(n, at + text.length - pos); break; }
    pos += len;
  }
  const w = window as unknown as { CSS?: { highlights?: Map<string, unknown> }; Highlight?: new (r: Range) => unknown };
  try { if (w.CSS?.highlights && w.Highlight) { w.CSS.highlights.set("clm-tracklog", new w.Highlight(range)); setTimeout(() => w.CSS!.highlights!.delete("clm-tracklog"), 4000); } } catch { /* tidak didukung */ }
  return range.getBoundingClientRect();
}

export default function TracklogPanel({ contractId, open, onClose }: Props) {
  const [entries, setEntries] = useState<Entry[]>([]);
  const [source, setSource] = useState<"upload" | "template">("upload");
  const [loading, setLoading] = useState(false);
  const [err, setErr] = useState("");
  const [activeId, setActiveId] = useState<string | null>(null);
  const [status, setStatus] = useState<Record<string, string>>({});
  const [pointer, setPointer] = useState<Pointer | null>(null);
  const itemRefs = useRef<Record<string, HTMLButtonElement | null>>({});
  const pending = useRef<Map<string, { entryId: string; timer: number }>>(new Map());

  const load = useCallback(async () => {
    setLoading(true); setErr("");
    try {
      const r = await fetch(`/api/contracts/${contractId}/tracklog`);
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "Gagal memuat Tracklog.");
      setEntries(j.entries || []); setSource(j.documentSource === "template" ? "template" : "upload");
    } catch (e: any) { setErr(e?.message || "Gagal memuat Tracklog."); }
    finally { setLoading(false); }
  }, [contractId]);
  useEffect(() => { if (open) load(); }, [open, load]);

  const showPointer = (entryId: string, target: DOMRect | null, label: string) => {
    const item = itemRefs.current[entryId]?.getBoundingClientRect();
    if (!item) return;
    let x2: number, y2: number;
    if (target && target.width + target.height > 0) { x2 = target.right + 4; y2 = target.top + target.height / 2; }
    else {
      const ed = document.querySelector<HTMLElement>(`[data-oo-editor="${CSS.escape(contractId)}"]`)?.getBoundingClientRect();
      if (!ed) return;
      x2 = Math.min(ed.right - 24, item.left - 40); y2 = Math.max(ed.top + 40, Math.min(ed.bottom - 40, item.top + item.height / 2));
    }
    setPointer({ x1: item.left, y1: item.top + item.height / 2, x2, y2, label });
    window.setTimeout(() => setPointer((p) => (p && p.x1 === item.left ? null : p)), 4500);
  };

  // Hasil dari plugin di dalam editor Word.
  useEffect(() => {
    const onLocated = (e: Event) => {
      const d = (e as CustomEvent).detail as { requestId: string; status: string; detail?: string };
      const p = pending.current.get(d.requestId); if (!p) return;
      window.clearTimeout(p.timer); pending.current.delete(d.requestId);
      const msg = d.status === "text" ? "Teks dipilih di editor." : d.status === "paragraph" ? "Teks tepat tidak ditemukan — paragrafnya dipilih." : (d.detail || "Tidak ditemukan di editor.");
      setStatus((s) => ({ ...s, [p.entryId]: msg }));
      if (d.status !== "not_found") showPointer(p.entryId, null, d.status === "text" ? "teks dipilih di editor" : "paragraf dipilih di editor");
    };
    window.addEventListener("clm-tracklog-located", onLocated);
    return () => window.removeEventListener("clm-tracklog-located", onLocated);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [contractId]);

  const go = (e: Entry) => {
    setActiveId(e.id); setPointer(null);
    const r = e.resolved;
    if (e.kind === "event" || r.status === "not_found") { setStatus((s) => ({ ...s, [e.id]: r.note || "Tidak ada lokasi di dokumen sekarang." })); return; }
    if (source === "template") {
      const sel = r.clauseId ? `[data-clause-anchor="${CSS.escape(r.clauseId)}"], [data-clause-id="${CSS.escape(r.clauseId)}"]` : "";
      const el = sel ? document.querySelector<HTMLElement>(sel) : null;
      if (!el) { setStatus((s) => ({ ...s, [e.id]: "Buka tampilan dokumen/Mode Tinjau agar pasalnya terlihat, lalu klik lagi." })); return; }
      el.scrollIntoView({ behavior: "smooth", block: "center" });
      el.classList.add("cfg-flash"); window.setTimeout(() => el.classList.remove("cfg-flash"), 1800);
      window.setTimeout(() => {
        const rect = r.status === "text" ? highlightInElement(el, r.searchText || "", r.occurrence || 0) : null;
        showPointer(e.id, rect || el.getBoundingClientRect(), rect ? "teks perubahan" : "pasal terkait");
        setStatus((s) => ({ ...s, [e.id]: rect ? "Teks disorot." : "Pasal ditunjukkan (teks tepat tidak ditemukan)." }));
      }, 450);
      return;
    }
    if (!document.querySelector(`[data-oo-editor="${CSS.escape(contractId)}"]`)) {
      setStatus((s) => ({ ...s, [e.id]: "Buka dokumen di editor Word (tampilan dokumen / Mode Tinjau) lalu klik lagi." })); return;
    }
    const requestId = `${e.id}-${Date.now()}`;
    const timer = window.setTimeout(() => {
      pending.current.delete(requestId);
      setStatus((s) => ({ ...s, [e.id]: "Editor tidak merespons (plugin navigasi belum termuat — muat ulang editor, atau versi Document Server tidak mendukung)." }));
    }, 6000);
    pending.current.set(requestId, { entryId: e.id, timer });
    setStatus((s) => ({ ...s, [e.id]: "Menuju teks…" }));
    window.dispatchEvent(new CustomEvent("clm-tracklog-goto", { detail: {
      contractId, requestId, searchText: r.searchText || "", paragraphIndex: r.paragraphIndex, paragraphText: r.paragraphText || "", occurrence: r.occurrence || 0, status: r.status,
    } }));
  };

  if (!open) return null;
  return (
    <>
      <style>{`::highlight(clm-tracklog){background-color:rgba(250,204,21,.55);color:inherit}`}</style>
      {pointer && (
        <svg className="fixed inset-0 pointer-events-none z-[95]" width="100%" height="100%" data-testid="tracklog-pointer">
          <defs><marker id="tl-arrow" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto"><path d="M0,0 L10,5 L0,10 z" fill="#f59e0b" /></marker></defs>
          <line x1={pointer.x1} y1={pointer.y1} x2={pointer.x2} y2={pointer.y2} stroke="#f59e0b" strokeWidth="2" strokeDasharray="6 5" markerEnd="url(#tl-arrow)" />
          <text x={(pointer.x1 + pointer.x2) / 2} y={(pointer.y1 + pointer.y2) / 2 - 6} fill="#f59e0b" fontSize="11" textAnchor="middle">{pointer.label}</text>
        </svg>
      )}
      <aside className="fixed top-0 right-0 h-full w-full sm:w-[400px] z-[90] bg-slate-950 border-l border-slate-800 shadow-2xl flex flex-col" data-testid="tracklog-panel">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center gap-2">
          <History className="w-4 h-4 text-indigo-400" />
          <h3 className="flex-1 text-sm font-bold text-slate-100">Tracklog</h3>
          <button onClick={load} title="Muat ulang" className="p-1.5 text-slate-400 hover:text-slate-100 cursor-pointer"><RefreshCw className={`w-3.5 h-3.5 ${loading ? "animate-spin" : ""}`} /></button>
          <button onClick={onClose} title="Tutup" className="p-1.5 text-slate-400 hover:text-slate-100 cursor-pointer"><X className="w-4 h-4" /></button>
        </div>
        <p className="px-4 py-2 text-[10px] text-slate-500 border-b border-slate-800">
          Riwayat perubahan tersimpan terpisah dari markup editor — tidak hilang saat markup diterima/ditolak, dokumen diterjemahkan, atau versi berganti. Hanya terlihat oleh pihak internal.
        </p>
        <div className="flex-1 overflow-y-auto p-3 space-y-2">
          {err && <p className="text-[11px] text-rose-400">{err}</p>}
          {!loading && !err && entries.length === 0 && <p className="text-[11px] text-slate-500 italic">Belum ada perubahan tercatat.</p>}
          {entries.map((e) => (
            <button key={e.id} ref={(el) => { itemRefs.current[e.id] = el; }} onClick={() => go(e)}
              className={`w-full text-left rounded-lg border px-3 py-2 text-[11px] cursor-pointer transition ${activeId === e.id ? "border-amber-500/60 bg-amber-500/5" : "border-slate-800 bg-slate-900/60 hover:border-slate-700"}`}>
              <div className="flex items-center gap-1.5 flex-wrap">
                <span className="font-bold text-slate-200">{KIND[e.kind]}</span>
                <span className={`text-[9px] px-1.5 rounded-full ${e.authorSide === "external" ? "bg-sky-500/15 text-sky-400" : e.authorSide === "system" ? "bg-slate-800 text-slate-400" : "bg-indigo-500/15 text-indigo-300"}`}>{SIDE[e.authorSide]}</span>
                <span className="text-slate-400 truncate">{e.author}</span>
                <span className="ml-auto text-[9px] text-slate-500 whitespace-nowrap">{new Date(e.at).toLocaleString("id-ID", { dateStyle: "short", timeStyle: "short" })}</span>
              </div>
              {e.kind === "event" ? (
                <p className="mt-1 text-slate-300">{e.note}</p>
              ) : (
                <p className="mt-1 leading-relaxed break-words">
                  {e.before && <span className="line-through text-rose-400/90 bg-rose-500/5">{e.before.slice(0, 300)}</span>}
                  {e.before && e.after && <span className="text-slate-500"> → </span>}
                  {e.after && <span className="text-emerald-400 bg-emerald-500/5">{e.after.slice(0, 300)}</span>}
                </p>
              )}
              <div className="mt-1 text-[9px] text-slate-500 flex flex-wrap gap-x-2">
                {e.documentVersion !== undefined && <span>Versi {e.documentVersion}</span>}
                {e.location.section && <span>Bagian: {e.location.section.slice(0, 60)}</span>}
                {e.location.paragraphIndex !== undefined && <span>Paragraf {e.location.paragraphIndex + 1}</span>}
                <span>{SOURCE[e.source] || e.source}</span>
                {e.language && <span>Bahasa: {e.language}</span>}
              </div>
              {e.kind !== "event" && (
                <div className="mt-1 text-[9px] flex items-center gap-1 text-slate-500">
                  <MapPin className="w-3 h-3" />
                  {status[e.id] || (e.resolved.status === "text" ? "Lokasi tepat tersedia" : e.resolved.status === "paragraph" ? "Hanya paragraf terdekat" : "Lokasi tidak ditemukan di dokumen sekarang")}
                </div>
              )}
            </button>
          ))}
        </div>
      </aside>
    </>
  );
}
