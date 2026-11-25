// Editor Word sungguhan (ONLYOFFICE Document Server) untuk dokumen .docx.
// Tampilan, tabel, kotak teks, kolom, header/footer, daftar, dan copy-paste memakai
// mesin editor ONLYOFFICE — bukan lagi render HTML buatan sendiri. Server menyimpan
// hasil edit sebagai versi baru lewat callback (lihat onlyoffice.ts / server.ts).
import React, { useEffect, useRef, useState } from "react";
import { AlertTriangle, Loader2 } from "lucide-react";

declare global {
  interface Window { DocsAPI?: any }
}

const scriptLoads = new Map<string, Promise<void>>();
function loadDocsApi(serverUrl: string): Promise<void> {
  const src = `${serverUrl}/web-apps/apps/api/documents/api.js`;
  const known = scriptLoads.get(src);
  if (known) return known;
  const p = new Promise<void>((resolve, reject) => {
    if (window.DocsAPI) return resolve();
    const s = document.createElement("script");
    s.src = src;
    s.async = true;
    s.onload = () => (window.DocsAPI ? resolve() : reject(new Error("api.js termuat tetapi DocsAPI tidak ada")));
    s.onerror = () => reject(new Error("Document Server tidak bisa dijangkau"));
    document.head.appendChild(s);
  });
  p.catch(() => scriptLoads.delete(src)); // boleh dicoba lagi setelah gagal
  scriptLoads.set(src, p);
  return p;
}

interface Props {
  key?: React.Key;
  contractId: string;
  /** "current" atau nomor versi. */
  version: number | "current";
  /** false => mode lihat saja. Server tetap memutuskan hak edit sebenarnya. */
  canEdit: boolean;
  /** Alamat endpoint konfigurasi khusus (mis. mode tinjau). Bila diisi, version/canEdit diabaikan untuk URL. */
  configUrl?: string;
  /** Tinggi editor (CSS), bawaan 88vh. */
  height?: string;
  /** Dipanggil (sekali per perubahan) setelah editor melaporkan dokumen sudah tersimpan. */
  onSaved?: () => void;
  /** true = editor punya perubahan yang BELUM tersimpan ke server; false = sudah tersimpan. */
  onDirtyChange?: (dirty: boolean) => void;
  /** Plugin Panel CLM mengubah data pihak di database (tanpa memuat ulang editor). */
  onPartyUpdated?: () => void;
  /** Plugin Navigasi Tracklog melaporkan hasil pencarian lokasi (lihat src/tracklog-nav.ts). */
  onLocate?: (result: { requestId: string; status: "text" | "paragraph" | "not_found"; detail?: string }) => void;
  /** Dipanggil bila editor tidak bisa dimuat — pemanggil beralih ke editor cadangan. */
  onUnavailable?: (reason: string) => void;
}

export default function OnlyOfficeEditor({ contractId, version, canEdit, configUrl, height, onSaved, onDirtyChange, onUnavailable, onPartyUpdated, onLocate }: Props) {
  const holderId = useRef(`oo-${Math.random().toString(36).slice(2, 10)}`).current;
  const editorRef = useRef<any>(null);
  // Tempat editor dibuat manual (di luar kendali React): ONLYOFFICE mengganti elemen ini dengan iframe-nya,
  // sehingga bila React ikut mengurusnya, render ulang (mis. tampil pesan error) bisa membuat halaman crash.
  const hostRef = useRef<HTMLDivElement>(null);
  const [state, setState] = useState<"loading" | "ready" | "error">("loading");
  const [error, setError] = useState("");
  const onSavedRef = useRef(onSaved);
  const onUnavailableRef = useRef(onUnavailable);
  onSavedRef.current = onSaved;
  onUnavailableRef.current = onUnavailable;
  const onDirtyRef = useRef(onDirtyChange);
  onDirtyRef.current = onDirtyChange;
  const onPartyUpdatedRef = useRef(onPartyUpdated);
  onPartyUpdatedRef.current = onPartyUpdated;
  const onLocateRef = useRef(onLocate);
  onLocateRef.current = onLocate;
  // Plugin "Panel CLM" (di dalam editor) meminta muat ulang setelah mengubah tata letak/bahasa di server.
  const [reloadTick, setReloadTick] = useState(0);
  useEffect(() => {
    const onMsg = (e: MessageEvent) => {
      const m = e.data && (e.data as any).clm;
      if (m === "reload") setReloadTick((n) => n + 1);
      else if (m === "party-updated") onPartyUpdatedRef.current?.();
      else if (m === "tracklog-located") {
        const d = e.data as any;
        const status = d.status === "text" || d.status === "text_other" ? "text" : d.status === "paragraph" ? "paragraph" : "not_found";
        const result = { requestId: String(d.requestId || ""), status, detail: d.detail } as const;
        onLocateRef.current?.(result);
        // Panel Tracklog (komponen terpisah) menunggu hasil lewat event jendela.
        window.dispatchEvent(new CustomEvent("clm-tracklog-located", { detail: result }));
      }
    };
    window.addEventListener("message", onMsg);
    return () => window.removeEventListener("message", onMsg);
  }, []);

  useEffect(() => {
    let cancelled = false;
    let modified = false;
    setState("loading");
    const holder = document.createElement("div");
    holder.id = holderId;
    holder.style.cssText = "width:100%;height:100%";
    hostRef.current?.appendChild(holder);
    (async () => {
      try {
        const r = await fetch(configUrl || `/api/contracts/${contractId}/onlyoffice/config?version=${version}${canEdit ? "" : "&mode=view"}`);
        const data = await r.json().catch(() => ({}));
        if (!r.ok) { const err: any = new Error(data.error || `Gagal menyiapkan editor (HTTP ${r.status})`); err.fileMissing = data.code === "FILE_MISSING"; throw err; }
        if (!data.enabled) throw new Error("Editor Word belum diaktifkan di server");
        await loadDocsApi(data.documentServerUrl);
        if (cancelled) return;
        const config = {
          ...data.config,
          events: {
            onAppReady: () => { if (!cancelled) setState("ready"); },
            onDocumentStateChange: (e: { data: boolean }) => {
              // true = ada perubahan belum tersimpan, false = sudah tersimpan di server.
              if (e.data) { if (!modified) onDirtyRef.current?.(true); modified = true; return; }
              if (modified) { modified = false; onDirtyRef.current?.(false); setTimeout(() => { if (!cancelled) onSavedRef.current?.(); }, 1500); }
            },
            onError: (e: any) => {
              if (cancelled) return;
              const desc = String(e?.data?.errorDescription || e?.data || "");
              setError(/download|unduh|file/i.test(desc) ? "File dokumen tidak ada di server Anda." : `Editor melaporkan kesalahan: ${desc || "tidak diketahui"}`);
              setState("error");
            },
          },
        };
        editorRef.current = new window.DocsAPI.DocEditor(holderId, config);
      } catch (e: any) {
        if (cancelled) return;
        setError(e?.message || "Editor Word tidak bisa dimuat");
        setState("error");
        if (!e?.fileMissing) onUnavailableRef.current?.(e?.message || "");
      }
    })();
    return () => {
      cancelled = true;
      try { editorRef.current?.destroyEditor?.(); } catch { /* noop */ }
      editorRef.current = null;
      try { holder.remove(); } catch { /* noop */ }
    };
  }, [contractId, version, canEdit, configUrl, holderId, reloadTick]);

  // Navigasi Tracklog: host mengirim permintaan ke plugin "Navigasi Tracklog" yang berjalan di dalam iframe editor
  // (berbeda asal). postMessage ke frame bersarang diizinkan lintas asal, jadi pesan disiarkan ke semua frame.
  useEffect(() => {
    const onGoto = (e: Event) => {
      const detail = (e as CustomEvent).detail;
      if (!detail || detail.contractId !== contractId) return;
      const root = hostRef.current?.querySelector("iframe")?.contentWindow;
      if (!root) {
        const result = { requestId: detail.requestId, status: "not_found" as const, detail: "Editor belum siap." };
        onLocateRef.current?.(result);
        window.dispatchEvent(new CustomEvent("clm-tracklog-located", { detail: result }));
        return;
      }
      const msg = { clm: "tracklog-goto", ...detail };
      const visit = (w: Window, depth: number) => {
        try { w.postMessage(msg, "*"); } catch { /* abaikan */ }
        if (depth > 3) return;
        let n = 0; try { n = w.frames.length; } catch { n = 0; }
        for (let i = 0; i < n; i++) { try { visit(w.frames[i] as Window, depth + 1); } catch { /* abaikan */ } }
      };
      visit(root, 0);
    };
    window.addEventListener("clm-tracklog-goto", onGoto as EventListener);
    return () => window.removeEventListener("clm-tracklog-goto", onGoto as EventListener);
  }, [contractId]);

  return (
    <div className="relative bg-white" style={{ height: height || "88vh", minHeight: 560 }} data-testid="onlyoffice-editor">
      <div ref={hostRef} data-oo-editor={contractId} style={{ width: "100%", height: "100%" }} />
      {state === "loading" && (
        <div className="absolute inset-0 z-10 flex items-center justify-center text-slate-500 text-xs gap-2 bg-white/80 pointer-events-none">
          <Loader2 className="w-4 h-4 animate-spin" /> Memuat editor Word…
        </div>
      )}
      {state === "error" && (
        <div className="absolute inset-0 z-10 p-6 text-xs text-rose-600 flex items-start gap-2 bg-white">
          <AlertTriangle className="w-4 h-4 shrink-0" /> {error}
        </div>
      )}
    </div>
  );
}
