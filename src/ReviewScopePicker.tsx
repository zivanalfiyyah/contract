// Cakupan review per reviewer (opsional) + pratinjau approval yang tetap berlaku saat pengajuan ulang.
// Cakupan kosong = reviewer bertanggung jawab atas SELURUH dokumen. Server memvalidasi ulang semuanya.
import React, { useEffect, useState } from "react";

interface Props {
  contractId: string;
  approvers: { id: string; name: string }[];
  scopes: Record<string, string[]>;
  onChange: (next: Record<string, string[]>) => void;
}
interface Info {
  sections: { key: string; title: string }[];
  previousScopes: Record<string, string[]>;
  carryOver: Record<string, { carry: boolean; reason: string; changed: string[] }>;
}

export default function ReviewScopePicker({ contractId, approvers, scopes, onChange }: Props) {
  const [info, setInfo] = useState<Info | null>(null);
  const [open, setOpen] = useState<string | null>(null);
  const ids = approvers.map((a) => a.id).join(",");
  useEffect(() => {
    let alive = true;
    fetch(`/api/contracts/${contractId}/review-sections?approverIds=${encodeURIComponent(ids)}`)
      .then((r) => (r.ok ? r.json() : null))
      .then((j) => {
        if (!alive || !j) return;
        setInfo(j);
        // Bawa cakupan ronde sebelumnya bila belum diatur di modal ini.
        const prev = j.previousScopes || {};
        const missing = approvers.filter((a) => !scopes[a.id] && prev[a.id]?.length);
        if (missing.length) onChange({ ...scopes, ...Object.fromEntries(missing.map((a) => [a.id, prev[a.id]])) });
      })
      .catch(() => { /* fitur opsional */ });
    return () => { alive = false; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [contractId, ids]);
  if (!info || approvers.length === 0) return null;
  const sections = info.sections;
  return (
    <div className="space-y-1.5" data-testid="review-scope-picker">
      <p className="text-[10px] text-slate-400">
        Cakupan review (opsional): batasi bagian yang menjadi tanggung jawab tiap reviewer. Saat revisi diajukan ulang, approval
        reviewer yang bagian cakupannya <b>tidak berubah</b> tetap berlaku dan tidak perlu diulang.
      </p>
      {approvers.map((a) => {
        const sel = scopes[a.id] || [];
        const co = info.carryOver[a.id];
        return (
          <div key={a.id} className="bg-slate-900 border border-slate-800 rounded-lg px-2.5 py-1.5">
            <div className="flex items-center gap-2 text-[11px]">
              <span className="flex-1 text-slate-200 font-semibold">{a.name}</span>
              {co && (
                <span className={`text-[9px] px-1.5 py-0.5 rounded-full ${co.carry ? "bg-emerald-500/15 text-emerald-400" : "bg-amber-500/15 text-amber-400"}`} title={co.reason + (co.changed.length ? ` — berubah: ${co.changed.join(", ")}` : "")}>
                  {co.carry ? "Approval tetap berlaku" : "Perlu review ulang"}
                </span>
              )}
              <button type="button" onClick={() => setOpen(open === a.id ? null : a.id)} disabled={sections.length === 0}
                className="text-[10px] text-indigo-300 hover:underline cursor-pointer disabled:opacity-50 disabled:no-underline">
                {sel.length ? `${sel.length} bagian` : "Seluruh dokumen"} ▾
              </button>
            </div>
            {open === a.id && (
              <div className="mt-1.5 max-h-40 overflow-y-auto space-y-0.5 border-t border-slate-800 pt-1.5">
                {sections.map((s) => (
                  <label key={s.key} className="flex items-center gap-1.5 text-[10px] text-slate-300 cursor-pointer">
                    <input type="checkbox" checked={sel.includes(s.key)}
                      onChange={(e) => onChange({ ...scopes, [a.id]: e.target.checked ? [...sel, s.key] : sel.filter((k) => k !== s.key) })} />
                    <span className="truncate">{s.title}</span>
                  </label>
                ))}
                {sel.length > 0 && (
                  <button type="button" onClick={() => onChange({ ...scopes, [a.id]: [] })} className="text-[10px] text-slate-400 hover:text-slate-200 cursor-pointer">Kembali ke seluruh dokumen</button>
                )}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}
