// Overlay HANYA-BACA untuk melihat VERSI ARSIP dokumen (mis. V.1 setelah Translate membuat V.2 aktif) —
// lihat endpoint backend GET /api/contracts/:id/document-versions/:version/view-config (server.ts).
// Dua mode tampilan: "final" (hasil akhir, Track Changes dianggap diterima HANYA utk tampilan ini) dan
// "marked"/Show Changes (markup Track Changes ASLI docx apa adanya). File versi arsip itu sendiri tidak
// PERNAH ditulis ulang oleh viewer ini — permissions.edit selalu false, callback-nya no-op di backend.
import React, { useState } from "react";
import { X, Eye, PenLine } from "lucide-react";
import OnlyOfficeEditor from "./OnlyOfficeEditor";

interface Props {
  contractId: string;
  version: number;
  onClose: () => void;
}

export default function ArchivedVersionModal({ contractId, version, onClose }: Props) {
  const [mode, setMode] = useState<"final" | "marked">("final");
  return (
    <div className="fixed inset-0 z-[90] bg-black/70 flex items-center justify-center p-4">
      <div className="bg-slate-950 border border-slate-800 rounded-2xl w-full max-w-5xl h-[85vh] flex flex-col overflow-hidden">
        <div className="shrink-0 px-5 py-3 flex items-center justify-between border-b border-slate-800 bg-slate-900/60">
          <div className="text-sm font-bold text-slate-200">Versi {version} (Arsip — Hanya Lihat)</div>
          <div className="flex items-center gap-2">
            <button type="button" onClick={() => setMode("final")}
              className={`px-2.5 py-1 rounded-lg text-[11px] font-bold flex items-center gap-1 cursor-pointer border ${mode === "final" ? "bg-indigo-600/20 border-indigo-500/50 text-indigo-300" : "border-slate-700 text-slate-400 hover:border-slate-600"}`}>
              <Eye className="w-3 h-3" /> Final View
            </button>
            <button type="button" onClick={() => setMode("marked")}
              className={`px-2.5 py-1 rounded-lg text-[11px] font-bold flex items-center gap-1 cursor-pointer border ${mode === "marked" ? "bg-indigo-600/20 border-indigo-500/50 text-indigo-300" : "border-slate-700 text-slate-400 hover:border-slate-600"}`}>
              <PenLine className="w-3 h-3" /> Show Changes
            </button>
            <button type="button" onClick={onClose} className="p-1.5 rounded-lg hover:bg-slate-800 text-slate-400 cursor-pointer"><X className="w-4 h-4" /></button>
          </div>
        </div>
        <div className="px-5 py-2 text-[11px] text-slate-500 border-b border-slate-800/60 bg-slate-900/30">
          {mode === "final"
            ? "Final View: hasil akhir versi ini tanpa coretan (Track Changes dianggap diterima HANYA utk tampilan ini — berkas asli versi ini tidak berubah)."
            : "Show Changes: markup Track Changes ASLI dari berkas versi ini, apa adanya."}
          {" "}Ini versi arsip — tidak bisa diedit, dan perubahan apa pun di sini tidak pernah disimpan.
        </div>
        <div className="flex-1 min-h-0">
          <OnlyOfficeEditor
            key={`arch-${contractId}-${version}-${mode}`}
            contractId={contractId}
            version="current"
            canEdit={false}
            configUrl={`/api/contracts/${contractId}/document-versions/${version}/view-config?mode=${mode}`}
            height="100%"
          />
        </div>
      </div>
    </div>
  );
}
