// Matriks Sandingan berbasis NARASI (rujukan tampilan: halaman perbandingan JDIH Kemnaker).
// Narasi dipasangkan menurut kemiripan isi — nomor pasal hanya informasi pendukung — sehingga Pasal 3 yang menjadi
// Pasal 4 dengan isi sama tetap dikenali "tetap" (nomor berubah), bukan "dihapus + baru". Perhitungan di server
// (POST /api/compare/narrative). Kolom Implikasi: catatan aturan otomatis + catatan AI opsional — INFORMATIF,
// bukan nasihat hukum.
import React, { useEffect, useMemo, useState } from "react";
import { ArrowLeftRight, Upload } from "lucide-react";

type Status = "tetap" | "pindah" | "diubah" | "baru" | "dihapus";
interface Unit { id: string; label: string; heading?: string; text: string; order: number }
interface Row { key: string; status: Status; old?: Unit; new?: Unit; similarity: number; renumbered: boolean; parts?: { value: string; added?: boolean; removed?: boolean }[]; implications: string[]; categories?: string[] }
interface Result { oldLabel: string; newLabel: string; rows: Row[]; summary: Record<Status, number> }
export interface CompareSide { contractId?: string; label?: string }
interface Props { oldSide: CompareSide; newSide: CompareSide; onClose: () => void }

const LABEL: Record<Status, string> = { tetap: "Tetap", pindah: "Pindah", diubah: "Diubah", baru: "Klausul Baru", dihapus: "Dihapus" };
// Kategori yang hanya mengulang status tidak ditampilkan lagi di sel Status & Implikasi.
const GENERIC_CATEGORIES = new Set(["Penambahan", "Penghapusan", "Perubahan redaksi", "Perubahan lainnya"]);
const TONE: Record<Status, string> = { tetap: "text-rs-500", pindah: "text-indigo-700", diubah: "text-amber-700", baru: "text-emerald-700", dihapus: "text-rose-700" };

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
  const [onlyChanged, setOnlyChanged] = useState(true);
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

  const unitCell = (u?: Unit) => u ? <><div className="font-semibold text-rs-900">{u.label}</div>{u.heading ? <div className="text-rs-500 mt-0.5">{u.heading}</div> : null}</> : <span className="text-rs-400">-</span>;
  const TH = "sticky top-0 z-10 bg-[#003580] text-white text-left text-[13px] font-semibold normal-case tracking-normal p-3 border-r border-white/20 last:border-r-0";
  const TD = "p-3 border-b border-r border-rs-200 last:border-r-0 align-top text-rs-800 bg-white";

  return (
    <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/60 p-4" onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} className="bg-white text-rs-800 rounded-2xl w-full max-w-7xl h-[90vh] flex flex-col overflow-hidden shadow-2xl" data-testid="narrative-compare">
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
          <div className="px-6 py-2 bg-amber-50 text-xs text-rs-600 flex flex-wrap gap-x-4">
            {(Object.keys(LABEL) as Status[]).map((k) => <span key={k}><b className={TONE[k]}>{LABEL[k]}</b>: {res.summary[k] || 0}</span>)}
          </div>
        )}
        <div className="flex-1 overflow-auto bg-white">
          {loading && <p className="p-8 text-center text-rs-500 text-sm">Membandingkan narasi…</p>}
          {err && <p className="p-8 text-center text-rose-600 text-sm">{err}</p>}
          {res && !loading && (
            <table className="plain-table w-full table-fixed text-[13px] border-separate border-spacing-0 bg-white text-rs-800">
              <thead>
                <tr>
                  <th className={`${TH} w-[9%]`}>Pasal / Ayat Pembanding</th>
                  <th className={`${TH} w-[29%]`}>Teks Pembanding<div className="font-normal text-[11px] opacity-80 truncate">{res.oldLabel}</div></th>
                  <th className={`${TH} w-[9%]`}>Pasal / Ayat Dokumen Ini</th>
                  <th className={`${TH} w-[29%]`}>Teks Dokumen Ini<div className="font-normal text-[11px] opacity-80 truncate">{res.newLabel}</div></th>
                  <th className={`${TH} w-[24%]`}>Status &amp; Implikasi</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((r) => {
                  const cat = (r.categories || []).filter((c) => !GENERIC_CATEGORIES.has(c)).join(", ");
                  return (
                    <tr key={r.key} data-status={r.status}>
                      <td className={TD}>{unitCell(r.old)}</td>
                      <td className={`${TD} leading-relaxed whitespace-pre-wrap`}>
                        {r.old ? (r.parts ? r.parts.filter((p) => !p.added).map((p, i) => p.removed ? <mark key={i} className="bg-rose-100 text-rose-800 line-through rounded px-0.5">{p.value}</mark> : <span key={i}>{p.value}</span>)
                          : r.status === "dihapus" ? <mark className="bg-rose-100 text-rose-800 line-through rounded px-0.5">{r.old.text}</mark> : r.old.text) : <span className="text-rs-400">-</span>}
                      </td>
                      <td className={TD}>{unitCell(r.new)}</td>
                      <td className={`${TD} leading-relaxed whitespace-pre-wrap`}>
                        {r.new ? (r.parts ? r.parts.filter((p) => !p.removed).map((p, i) => p.added ? <mark key={i} className="bg-emerald-100 text-emerald-800 font-semibold rounded px-0.5">{p.value}</mark> : <span key={i}>{p.value}</span>)
                          : r.status === "baru" ? <mark className="bg-emerald-100 text-emerald-800 font-semibold rounded px-0.5">{r.new.text}</mark> : r.new.text) : <span className="text-rs-400">-</span>}
                      </td>
                      <td className={`${TD} leading-relaxed`}>
                        <div><b className={TONE[r.status]}>{LABEL[r.status]}</b>{cat ? <span className="text-rs-500">{" · "}{cat}</span> : null}</div>
                        <div className="mt-1 space-y-1.5 text-rs-700">
                          {r.implications.map((t, i) => <p key={i}>{t}</p>)}
                          {notes[r.key] && <p className="text-indigo-700"><span className="text-[9px] font-bold uppercase mr-1">AI · informatif</span>{notes[r.key]}</p>}
                        </div>
                      </td>
                    </tr>
                  );
                })}
                {rows.length === 0 && <tr><td colSpan={5} className="p-8 text-center text-rs-500">{(res.rows.length > 0 && onlyChanged) ? "Tidak ada perbedaan: semua narasi sama. Hilangkan centang \"Sembunyikan yang tetap\" untuk melihat semuanya." : "Tidak ada narasi untuk dibandingkan."}</td></tr>}
              </tbody>
            </table>
          )}
        </div>
        <div className="px-6 py-2.5 bg-rs-100 border-t border-rs-200 text-[11px] italic text-rs-500">
          {noteErr ? <b className="text-rose-600 not-italic mr-2">{noteErr}</b> : null}
          Kolom Implikasi bersifat informatif untuk membantu membaca perubahan — bukan nasihat hukum. Catatan AI dapat keliru; selalu verifikasi dengan dokumen asli.
        </div>
      </div>
    </div>
  );
}
