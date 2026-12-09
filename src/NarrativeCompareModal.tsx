// Matriks Sandingan berbasis NARASI (rujukan tampilan: halaman perbandingan JDIH Kemnaker).
// Narasi dipasangkan menurut kemiripan isi — nomor pasal hanya informasi pendukung — sehingga Pasal 3 yang menjadi
// Pasal 4 dengan isi sama tetap dikenali "tetap" (nomor berubah), bukan "dihapus + baru". Perhitungan di server
// (POST /api/compare/narrative). Kolom Implikasi: catatan aturan otomatis + catatan AI opsional — INFORMATIF,
// bukan nasihat hukum.
import React, { useEffect, useMemo, useState } from "react";
import { ArrowLeftRight, Upload } from "lucide-react";

type Status = "tetap" | "pindah" | "diubah" | "baru" | "dihapus";
interface Unit { id: string; label: string; heading?: string; text: string; order: number }
interface Row { key: string; status: Status; old?: Unit; new?: Unit; similarity: number; renumbered: boolean; parts?: { value: string; added?: boolean; removed?: boolean }[]; implications: string[] }
interface Result { oldLabel: string; newLabel: string; rows: Row[]; summary: Record<Status, number> }
export interface CompareSide { contractId?: string; label?: string }
interface Props { oldSide: CompareSide; newSide: CompareSide; onClose: () => void }

const LABEL: Record<Status, string> = { tetap: "Tetap", pindah: "Pindah Urutan", diubah: "Diubah", baru: "Narasi Baru", dihapus: "Dihapus" };
const TONE: Record<Status, string> = { tetap: "text-slate-500", pindah: "text-indigo-700", diubah: "text-amber-700", baru: "text-emerald-700", dihapus: "text-rose-700" };

const fileToBase64 = (f: File) => new Promise<string>((ok, fail) => {
  const r = new FileReader();
  r.onload = () => ok(String(r.result).split(",")[1] || "");
  r.onerror = () => fail(new Error("Gagal membaca berkas."));
  r.readAsDataURL(f);
});

export default function NarrativeCompareModal({ oldSide, newSide, onClose }: Props) {
  const [oldFile, setOldFile] = useState<File | null>(null);
  const [res, setRes] = useState<Result | null>(null);
  const [loading, setLoading] = useState(false);
  const [err, setErr] = useState("");
  const [onlyChanged, setOnlyChanged] = useState(false);
  const [notes, setNotes] = useState<Record<string, string>>({});
  const [busy, setBusy] = useState(false);
  const [noteErr, setNoteErr] = useState("");

  useEffect(() => {
    let alive = true;
    (async () => {
      setLoading(true); setErr(""); setNotes({});
      try {
        const body: Record<string, unknown> = { newContractId: newSide.contractId };
        if (oldFile) { body.oldDocx = await fileToBase64(oldFile); body.oldDocxName = oldFile.name; }
        else body.oldContractId = oldSide.contractId;
        const r = await fetch("/api/compare/narrative", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
        const j = await r.json();
        if (!r.ok) throw new Error(j.error || "Gagal membandingkan dokumen.");
        if (alive) setRes(j);
      } catch (e: any) { if (alive) { setErr(e?.message || "Gagal membandingkan dokumen."); setRes(null); } }
      finally { if (alive) setLoading(false); }
    })();
    return () => { alive = false; };
  }, [oldSide.contractId, newSide.contractId, oldFile]);

  const rows = useMemo(() => (res?.rows || []).filter((r) => !onlyChanged || r.status !== "tetap"), [res, onlyChanged]);
  const changed = (res?.rows || []).filter((r) => r.status === "diubah" || r.status === "baru" || r.status === "dihapus");

  const loadNotes = async () => {
    setBusy(true); setNoteErr("");
    try {
      const body = changed.slice(0, 40).map((r) => ({ key: r.key, status: r.status, oldText: r.old?.text || "", newText: r.new?.text || "" }));
      const r = await fetch("/api/ai/compare-matrix-notes", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ rows: body }) });
      const d = await r.json();
      setNotes(d.notes || {});
      if (!r.ok) setNoteErr(d.error || "Gagal membuat catatan AI.");
    } catch { setNoteErr("Gagal membuat catatan AI."); }
    finally { setBusy(false); }
  };

  const unitCell = (u?: Unit) => u ? <><b>{u.label}</b>{u.heading ? <div className="text-slate-500">{u.heading}</div> : null}</> : "-";

  return (
    <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/60 p-4" onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} className="bg-white text-slate-800 rounded-2xl w-full max-w-7xl h-[90vh] flex flex-col overflow-hidden shadow-2xl" data-testid="narrative-compare">
        <div className="bg-amber-500 text-white px-6 py-4 flex items-center justify-between gap-3 flex-wrap">
          <h3 className="font-bold text-lg flex items-center gap-2"><ArrowLeftRight className="w-5 h-5" /> Matriks Sandingan (berbasis narasi)</h3>
          <div className="flex items-center gap-2 text-xs flex-wrap">
            <label className="px-3 py-1.5 bg-white/20 hover:bg-white/30 rounded-lg cursor-pointer flex items-center gap-1" title="Bandingkan dengan berkas .docx lain sebagai dokumen pembanding (tidak disimpan).">
              <Upload className="w-3.5 h-3.5" /> {oldFile ? oldFile.name.slice(0, 28) : "Unggah .docx pembanding"}
              <input type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" className="hidden"
                onChange={(e) => { const f = e.target.files?.[0]; if (f) setOldFile(f); e.target.value = ""; }} />
            </label>
            {oldFile && <button onClick={() => setOldFile(null)} className="px-2 py-1.5 bg-white/20 rounded-lg cursor-pointer">Kembali ke {oldSide.label ? "kontrak pembanding" : "semula"}</button>}
            <label className="flex items-center gap-1.5 cursor-pointer"><input type="checkbox" checked={onlyChanged} onChange={(e) => setOnlyChanged(e.target.checked)} /> Sembunyikan yang tetap</label>
            <button onClick={loadNotes} disabled={busy || changed.length === 0} className="px-3 py-1.5 bg-white text-amber-700 font-bold rounded-lg disabled:opacity-60 cursor-pointer">{busy ? "Menganalisis…" : "Tambah catatan AI"}</button>
            <button onClick={onClose} className="w-8 h-8 rounded-full bg-white/25 hover:bg-white/40 text-lg leading-none cursor-pointer" aria-label="Tutup">×</button>
          </div>
        </div>
        {res && (
          <div className="px-6 py-2 bg-amber-50 text-[11px] text-slate-600 flex flex-wrap gap-x-4">
            {(Object.keys(LABEL) as Status[]).map((k) => <span key={k}><b className={TONE[k]}>{LABEL[k]}</b>: {res.summary[k] || 0}</span>)}
          </div>
        )}
        <div className="flex-1 overflow-auto p-4">
          {loading && <p className="p-8 text-center text-slate-500 text-sm">Membandingkan narasi…</p>}
          {err && <p className="p-8 text-center text-rose-600 text-sm">{err}</p>}
          {res && !loading && (
            <table className="w-full text-xs border-collapse">
              <thead className="sticky top-0">
                <tr className="bg-[#003580] text-white text-left">
                  <th className="p-3 w-[8%]">Pasal Pembanding</th>
                  <th className="p-3 w-[27%]">Narasi Pembanding<div className="font-normal opacity-80 truncate">{res.oldLabel}</div></th>
                  <th className="p-3 w-[8%]">Pasal Dokumen Ini</th>
                  <th className="p-3 w-[27%]">Narasi Dokumen Ini<div className="font-normal opacity-80 truncate">{res.newLabel}</div></th>
                  <th className="p-3 w-[8%]">Status</th>
                  <th className="p-3">Implikasi</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((r) => (
                  <tr key={r.key} className="border-b border-slate-200 align-top" data-status={r.status}>
                    <td className="p-3">{unitCell(r.old)}</td>
                    <td className="p-3 leading-relaxed whitespace-pre-wrap">
                      {r.old ? (r.parts ? r.parts.filter((p) => !p.added).map((p, i) => p.removed ? <mark key={i} className="bg-rose-100 text-rose-800 line-through rounded px-0.5">{p.value}</mark> : <span key={i}>{p.value}</span>)
                        : r.status === "dihapus" ? <mark className="bg-rose-100 text-rose-800 line-through rounded px-0.5">{r.old.text}</mark> : r.old.text) : "-"}
                    </td>
                    <td className="p-3">{unitCell(r.new)}</td>
                    <td className="p-3 leading-relaxed whitespace-pre-wrap">
                      {r.new ? (r.parts ? r.parts.filter((p) => !p.removed).map((p, i) => p.added ? <mark key={i} className="bg-emerald-100 text-emerald-800 font-semibold rounded px-0.5">{p.value}</mark> : <span key={i}>{p.value}</span>)
                        : r.status === "baru" ? <mark className="bg-emerald-100 text-emerald-800 font-semibold rounded px-0.5">{r.new.text}</mark> : r.new.text) : "-"}
                    </td>
                    <td className="p-3">
                      <b className={TONE[r.status]}>{LABEL[r.status]}</b>
                      {r.categories?.filter((c) => c !== "Perubahan redaksi" && c !== "Perubahan lainnya").map((c) => (
                        <div key={c} className="text-[10px] text-indigo-700 bg-indigo-50 rounded px-1 mt-0.5 inline-block mr-0.5">{c}</div>
                      ))}
                      {r.renumbered && <div className="text-[10px] text-slate-500 mt-0.5">nomor pasal berubah</div>}
                      {r.old && r.new && r.status !== "tetap" && <div className="text-[10px] text-slate-400 mt-0.5">kemiripan {Math.round(r.similarity * 100)}%</div>}
                    </td>
                    <td className="p-3 text-slate-600 space-y-1">
                      {r.implications.map((t, i) => <div key={i}>• {t}</div>)}
                      {notes[r.key] && <div className="text-indigo-700"><span className="text-[9px] font-bold uppercase mr-1">AI · informatif</span>{notes[r.key]}</div>}
                    </td>
                  </tr>
                ))}
                {rows.length === 0 && <tr><td colSpan={6} className="p-8 text-center text-slate-500">Tidak ada narasi untuk dibandingkan.</td></tr>}
              </tbody>
            </table>
          )}
        </div>
        <div className="px-6 py-2.5 bg-slate-100 text-[11px] italic text-slate-500">
          {noteErr ? <b className="text-rose-600 not-italic mr-2">{noteErr}</b> : null}
          Kolom Implikasi bersifat informatif untuk membantu membaca perubahan — bukan nasihat hukum. Catatan AI dapat keliru; selalu verifikasi dengan dokumen asli.
        </div>
      </div>
    </div>
  );
}
