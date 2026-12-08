import { useCallback, useEffect, useRef, useState } from "react";

// Keadaan tombol "Disetujui" berbasis KONTEN (lihat content-baseline.ts di server). Server selalu memvalidasi
// ulang saat tombol ditekan (409 CONTENT_CHANGED / EDITOR_UNSAVED), jadi hook ini hanya kemudahan tampilan.
// Gagal mengambil data TIDAK mengunci tombol — tampilan mengikuti status terakhir yang diketahui.

export interface OtherReviewerStep {
  stepId: string;
  approverId: string;
  approverName: string;
  decision: "pending" | "approved" | "rejected";
  decidedAt?: string;
}
export interface ReviewGate {
  active: boolean;
  canApprove: boolean;
  reason: "unchanged" | "content_changed" | "editor_unsaved" | "no_baseline" | null;
  message: string | null;
  changedSections: { key: string; title: string }[];
  baselineAt: string | null;
  /** PARALLEL REVIEW: reviewer lain di ronde yang sama (BP & AE dsb), masing-masing dengan keputusannya sendiri. */
  others: OtherReviewerStep[];
}
const EMPTY: ReviewGate = { active: false, canApprove: true, reason: null, message: null, changedSections: [], baselineAt: null, others: [] };

export function useReviewGate(url: string | null, refreshKey?: unknown): ReviewGate & { refresh: () => Promise<void> } {
  const [state, setState] = useState<ReviewGate>(EMPTY);
  const alive = useRef(true);
  useEffect(() => { alive.current = true; return () => { alive.current = false; }; }, []);
  const refresh = useCallback(async () => {
    if (!url) { setState(EMPTY); return; }
    try {
      const r = await fetch(url);
      if (!r.ok) return;
      const j = await r.json();
      if (!alive.current) return;
      setState({
        active: !!j.active, canApprove: j.active ? !!j.canApprove : true, reason: j.reason || null, message: j.message || null,
        changedSections: Array.isArray(j.changedSections) ? j.changedSections : [], baselineAt: j.baseline?.capturedAt || null,
        others: Array.isArray(j.others) ? j.others : [],
      });
    } catch { /* pertahankan status terakhir */ }
  }, [url]);
  useEffect(() => {
    refresh();
    if (!url) return;
    const t = setInterval(refresh, 10000);
    return () => clearInterval(t);
  }, [refresh, url, refreshKey]);
  return { ...state, refresh };
}

/** Ringkasan singkat di dekat tombol. */
export function describeGate(g: ReviewGate): string {
  if (!g.active || g.canApprove) return "";
  if (g.reason === "editor_unsaved") return "Ada perubahan di editor Word yang belum tersimpan.";
  const where = g.changedSections.slice(0, 3).map((s) => s.title).join(", ");
  return `Isi dokumen berubah sejak sesi review Anda dimulai${where ? ` (${where}${g.changedSections.length > 3 ? ", …" : ""})` : ""}.`;
}

/** Laporkan ke server bahwa editor punya/tidak punya perubahan yang belum tersimpan. */
export function reportEditorDirty(url: string, dirty: boolean, extra?: Record<string, unknown>) {
  fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ dirty, ...(extra || {}) }) }).catch(() => { /* abaikan */ });
}
