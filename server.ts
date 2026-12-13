import express from "express";
import path from "path";
import fs from "fs";
import { randomBytes, randomUUID, createHash, createHmac, randomInt, timingSafeEqual } from "crypto";
import dotenv from "dotenv";
import {
  Clause, Variable, Template, Contract, ContractVersion, ContractStatus,
  ContractApprovalStep, AuditTrail, SystemNotification, EmployeeData, VendorData, User, UserRole,
  ClauseComment, PushSubscription as PushSub, SubFolder, ContractSharingFeeItem, ContractVendorSnapshot,
  ContractPaymentTerm, ContractObligation, StoredDocumentRef, ContractVendorEvaluation, BudgetEntry,
  LegalJob, LegalJobStatus, LegalJobPriority, LegalJobDocument, LegalJobNote,
  LegalJobTimelineEntry, LegalFormLink, LEGAL_JOB_WORKFLOW_STATUSES,
  SignatureFormat, SIGNATURE_FORMATS, DigitalSignatureInfo,
  DigitalSigner, ExternalReviewCopy, ReviewBaseline, TracklogEntry,
} from "./src/types";
import { isFullAccessRole, isPermAllowed, sanitizeActionPermissions, canViewContract, canReviewContract, canBeApprover, isDivisionRole, DIVISION_ROLES, roleLabelOf } from "./src/roles";
import { contractStage, jobStage, isInForce, wasEverInForce, unifiedStatusLabel, UnifiedStatus, LEGAL_STAGES } from "./src/workflow";
import { loadDB, saveDB, initDB, flushForShutdown, DEFAULT_TENANT_ID, makeDefaultUsers } from "./db.js";
import { startReminderScheduler, runReminderCheck } from "./reminders.js";
import { startBackupScheduler, runBackup, listBackups } from "./backup.js";
import { isEmailConfigured, sendEmail, testEmailConnection, emailTemplate, escapeEmailHtml } from "./email.js";
import { isPushConfigured, sendPushToUser, sendPushToTenant } from "./push.js";
import { storeFile, fetchFile, isStorageCloudBacked } from "./storage.js";
import { sha256 } from "./dcs/pdf-io.js";
import {
  resolveDocumentSource, sniffFormat, extForFormat, cleanFileName, buildDocumentRef,
  legacyDocumentRef, documentVersionsOf, readStoredDocument, contentDisposition, DOCX_MIME,
} from "./contract-documents.js";
import {
  onlyOfficeSettings, signLink, verifyLink, verifyDsRequest, signDsPayload, isAllowedDsDownloadUrl, rewriteDsUrlToInternal, buildEditorConfig,
} from "./onlyoffice.js";
import { clauseToPluginBlocks, extractImageSrcs } from "./clause-html.js";
import { applyLocks, checkTemplateEdit, buildTemplateDocx, CLAUSE_OVERRIDE_ROLES, type PolicyMap, type LetterheadInput, type SignatureInput, type SignatureOptions, type DigitalSignatureInput, readLayout, patchLayout, type LayoutPatch, listVariables, setVariables, listTranslatable, applyTranslations, setLanguageMode, readLanguage, refreshEnglishVars, refreshRangkapTail, signaturePageText, hasTwoCopies, type DocLanguage, type BilingualLayoutMode, type LangStash, unhideLegacyLanguage } from "./template-docx.js";
import { readChangeHistory, acceptAllChanges, hasTrackedChanges, originalTextOf } from "./review-changes.js";
import { buildExternalCopy, mergeExternalMarkup } from "./review-isolation.js";
import {
  docxSnapshot, docxSnapshotFromParagraphs, sectionsFromParagraphs, UNPLACED_KEY, templateSections, snapshotOf, sectionHashes, evaluateApprovalGate, planCarryOver,
  type ContentSnapshot, type PendingSuggestion, type GateResult,
} from "./content-baseline.js";
import { extractTrackedChanges, newChanges, changeKey, clauseChanges, resolveLocation, type ExtractedChange } from "./tracklog.js";
import { docxFinalParagraphs, htmlToText } from "./content-baseline.js";
import { compareNarratives, unitsFromClauses, unitsFromParagraphs, pasalOnlyUnits, hasPasalHeadings, anchorClauseTitles, detectLanguage, type NarrativeUnit } from "./src/narrative-compare.js";
import { docxCompareParagraphs } from "./docx-compare-text.js";
import { signedSourceKeyOf, isSignedTextReady, reflowPdfText, hasUsableTextLayer, type SignedTextRef } from "./src/signed-text";
import { convertDocToDocx, convertDocxToPdf, isOfficeConverterAvailable } from "./office-convert.js";
import { extractPdfLayout, applyPdfEdits } from "./pdf-text-edit.js";
import { convertPdfToDocx } from "./pdf-to-docx.js";
import { pool as dcsPool } from "./db.js";
import { createDcsRouter, initDcs } from "./dcs/routes.js";
import { runDcsReminderCheck, startDcsReminderScheduler } from "./dcs/reminders.js";
import { listDocTypes as listDcsDocTypes } from "./dcs/repo.js";
import {
  enableDcsExternalReview, disableDcsExternalReview, resolveDcsExternalReview,
  setDcsExternalReviewLock, addDcsExternalApproval, hasDcsExternalReviewToken,
  addReviewComment as addDcsReviewComment, listReviewComments as listDcsReviewComments,
  getComposeMetadata as getDcsComposeMetadata, getVersionReviewRound as getDcsVersionReviewRound,
  type ReviewCommentAnchor as DcsReviewCommentAnchor,
} from "./dcs/repo.js";
import { ai, isGeminiConfigured, parseAiJson, aiErrorResponse } from "./ai-client.js";
import { reserveTranslateSlot, releaseTranslateSlot, confirmTranslateSlot, effectiveTranslateUsage, TRANSLATE_MAX_USES } from "./translate-quota.js";
import { translateGate, isTranslateReviewStatus, type TranslateGateResult } from "./translate-gate.js";
import { renderMask, validateMask, suggestDocTypeCode } from "./numbering-utils.js";
import { DEFAULT_OPERATOR_GROUPS, sanitizeOperatorGroups } from "./operatorDefaults.js";
import {
  requireAuth, requireRole, requirePerm, hasPerm, actionOverridesFor, tenantOf, AuthedRequest,
  hashPassword, verifyPassword, signToken, AUTH_COOKIE, setAuthCookie, clearAuthCookie, stripUser,
  generateResetToken, hashResetToken, signTotpChallenge, verifyTotpChallenge,
} from "./auth.js";
import { generateTotpSecret, verifyTotp, totpAuthUrl, generateBackupCodes, hashBackupCode } from "./totp.js";
import QRCode from "qrcode";
import cookieParser from "cookie-parser";
import helmet from "helmet";
import rateLimit from "express-rate-limit";
import pinoHttp from "pino-http";
import { logger } from "./logger.js";

import multer from "multer";
import { PDFDocument, StandardFonts, rgb, degrees } from "pdf-lib";
import mammoth from "mammoth";
// pdf-parse: CommonJS, tapi kalau di-import langsung di top-level ia mencoba
// membaca file test/data/05-versions-space.pdf bawaannya sendiri di beberapa
// versi (bug lama paket ini) — import dinamis di dalam handler (lihat
// extractTextFromUpload) menghindari itu tanpa mengubah cara paket dipakai.

dotenv.config();

export const app = express();
// Render (and most PaaS hosts) assign the port dynamically via $PORT and
// route external traffic to whatever the app actually binds to — hardcoding
// 3000 would make the health check fail on those platforms. Local dev keeps
// using 3000 since nothing sets PORT there.
const PORT = Number(process.env.PORT) || 3000;

// Structured request logging — one JSON (or pretty-printed, in dev) line per
// request with method/path/status/duration and a request id, so a
// production issue can be traced from logs alone. Auth/session cookies and
// passwords are redacted so they never end up in log output.
app.use(
  pinoHttp({
    logger,
    redact: {
      // req.headers.cookie: the caller's session token on every subsequent
      // request. res.headers["set-cookie"]: the freshly issued session
      // token on login — a full valid JWT (usable to impersonate that user
      // for up to 12h) written in plaintext until this was added.
      paths: [
        "req.headers.cookie",
        "req.headers.authorization",
        'res.headers["set-cookie"]',
        "req.body.password",
        "req.body.adminPassword",
        "req.body.newPassword",
      ],
      remove: true,
    },
    customLogLevel: (req, res, err) => {
      if (err || res.statusCode >= 500) return "error";
      if (res.statusCode >= 400) return "warn";
      return "info";
    },
    autoLogging: {
      ignore: (req) => req.url?.startsWith("/@") || req.url?.startsWith("/uploads/") || false, // skip Vite HMR/static asset noise
    },
  }),
);

// Security headers. CSP is left disabled: Vite's dev-mode React-refresh
// preamble relies on inline <script>/<style>, which a default CSP would block
// outright. Locking that down properly needs a nonce-based CSP refactor —
// tracked as a follow-up, not silently "solved" by a permissive policy here.
app.use(helmet({ contentSecurityPolicy: false }));

app.use(express.json({ limit: "8mb" })); // besar untuk payload kontrak berisi banyak pasal / OCR text
app.use(cookieParser());

// ---------------------------------------------------------------------------
// Jaring pengaman handler async.
//
// Express 4 TIDAK menangkap Promise yang reject dari handler `async` — errornya
// lolos jadi unhandledRejection, dan di bawah (baris ~4400) unhandledRejection
// memanggil process.exit(1). Akibatnya SATU request cacat bisa mematikan
// seluruh server untuk semua pengguna. Ini bukan skenario karangan: request
// ke /api/ai/compare-versions tanpa field oldVersion membuat `oldVersion.map`
// melempar di luar try, dan servernya benar-benar mati saat diuji.
//
// Dibungkus di sini secara terpusat, bukan menambal satu per satu ~150 rute:
// setiap handler async yang melempar diarahkan ke error middleware di akhir
// berkas (JSON 500), bukan membunuh proses. Harus dipasang SEBELUM rute mana
// pun didaftarkan.
// ---------------------------------------------------------------------------
const wrapAsyncHandler = (h: any) =>
  typeof h === "function" && h.length <= 3
    ? function wrapped(req: any, res: any, next: any) {
        try {
          const out = h(req, res, next);
          if (out && typeof out.then === "function") out.catch(next);
          return out;
        } catch (err) {
          next(err);
        }
      }
    : h;
for (const method of ["get", "post", "put", "patch", "delete", "all"] as const) {
  const original = (app as any)[method].bind(app);
  (app as any)[method] = (path: any, ...handlers: any[]) =>
    original(path, ...handlers.map(wrapAsyncHandler));
}

// Anti brute-force: login is the one endpoint an attacker can hammer without
// already having a valid session.
const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 10,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Terlalu banyak percobaan login. Coba lagi dalam beberapa menit." },
});

// Pendaftaran & kirim ulang email verifikasi: lebih ketat dari login.
// Orang sungguhan cukup mendaftar sekali; batas ini mencegah halaman Register
// dipakai untuk membanjiri kotak masuk orang lain atau menebak kode perusahaan.
// Tidak dibuat terlalu kecil karena satu kantor biasanya keluar lewat SATU IP
// publik (NAT) — onboarding beberapa karyawan sekaligus tidak boleh terblokir.
const registerLimiter = rateLimit({
  windowMs: 60 * 60 * 1000,
  limit: 20,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Terlalu banyak percobaan pendaftaran dari jaringan ini. Coba lagi dalam satu jam." },
});

// General safety net across the whole API — generous enough for normal use
// (the dashboard alone fires ~9 parallel requests on load) while still
// capping abuse from a single client.
const apiLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 300,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Terlalu banyak permintaan. Coba lagi dalam beberapa menit." },
});
app.use("/api/", apiLimiter);

// AI calls cost real money per request — cap them tighter than the general
// API limit so one compromised/misbehaving account can't run up the bill.
const aiLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 60,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Terlalu banyak permintaan AI. Coba lagi dalam beberapa menit." },
});
app.use("/api/ai/", aiLimiter);

// Plugin editor Word (ONLYOFFICE) "Sisipkan Pasal": berkas statis, dimuat browser dari halaman Document Server (lintas asal) -> perlu CORS.
const ooPluginDir = path.join(process.cwd(), "onlyoffice-plugin");
// Plugin dimuat dalam iframe di halaman Document Server (asal berbeda): helmet tidak boleh melarang framing/lintas asal untuk jalur ini.
const ooPluginBase = (req: express.Request) => (process.env.ONLYOFFICE_PLUGIN_BASE_URL || `${req.protocol}://${req.get("host")}`).replace(/\/+$/, "");
app.use("/onlyoffice-plugins", (_req, res, next) => {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Cross-Origin-Resource-Policy", "cross-origin");
  res.removeHeader("X-Frame-Options");
  next();
});
// index.html plugin: alamat Document Server disisipkan agar skrip editor diambil dari sana (tanpa bergantung internet luar).
app.get("/onlyoffice-plugins/:name(sisipkan-pasal|panel-clm|asisten-hukum|tracklog-nav)/index.html", (req, res, next) => {
  try {
    const html = fs.readFileSync(path.join(ooPluginDir, String(req.params.name), "index.html"), "utf8");
    res.setHeader("Cache-Control", "no-store");
    res.type("html").send(html.replace("__DS_URL__", onlyOfficeSettings().publicUrl.replace(/"/g, "")));
  } catch { next(); }
});
app.use("/onlyoffice-plugins", express.static(ooPluginDir, { index: false }));
// Berkas plugin tidak ada: jangan jatuh ke halaman utama aplikasi (SPA), tampilkan pesan yang jelas.
app.use("/onlyoffice-plugins", (req, res) => {
  res.status(404).type("html").send(`<p style="font-family:Arial;font-size:12px;padding:8px;color:#991b1b">Berkas plugin tidak ditemukan: ${String(req.path).replace(/[<>&"]/g, "")}<br>Periksa folder <b>onlyoffice-plugin/sisipkan-pasal/</b> di server (harus berisi index.html, plugin.js, config.json).</p>`);
});

// Serve public/ folder untuk service worker dan assets statis lainnya
// (harus sebelum Vite middleware agar sw.js diakses di path root /)
const publicPath = path.join(process.cwd(), "public");
if (fs.existsSync(publicPath)) {
  app.use(express.static(publicPath, { index: false }));
}

// Helpers multi-tenant: kategori & pengaturan disimpan per tenant.
function catsFor(db: any, tid: string): string[] {
  return db.categoriesByTenant?.[tid] || ["General", "Vendor", "Employment", "NDA", "MOU", "Rental"];
}
function setCatsFor(db: any, tid: string, list: string[]) {
  db.categoriesByTenant = { ...(db.categoriesByTenant || {}), [tid]: list };
}
function rawSettingsFor(db: any, tid: string): any {
  return db.settingsByTenant?.[tid] || {};
}
function setSettingsFor(db: any, tid: string, obj: any) {
  db.settingsByTenant = { ...(db.settingsByTenant || {}), [tid]: obj };
}
// ----- Pekerjaan Legal: helper murni (dipakai lintas scope — beberapa route
// legal ada di dalam startServer(), sedangkan POST /api/contracts ada di
// scope top-level module ini, jadi helper ini SENGAJA ditaruh top-level
// supaya kedua sisi bisa memanggilnya). -----
function legalJobTenantList(db: any, tid: string): LegalJob[] {
  if (!db.legalJobs) db.legalJobs = [];
  return (db.legalJobs as LegalJob[]).filter((j) => j.tenantId === tid);
}
function findLegalJob(db: any, tid: string, id: string): LegalJob | undefined {
  if (!db.legalJobs) db.legalJobs = [];
  return (db.legalJobs as LegalJob[]).find((j) => j.id === id && j.tenantId === tid);
}
// Pilihan baku "PIC Pemberi Pekerjaan". "Lainnya" boleh diikuti nama divisi
// ("Lainnya – Procurement") untuk requester dari divisi di luar daftar.
const LEGAL_PIC_OPTIONS = ["Marketing", "Business Partnership", "Account Executive", "Operasional", "Finance", "Management", "HR/GA", "IT/System", "Lainnya"];
function normalizeLegalPic(raw: unknown): string | null {
  const v = String(raw || "").trim();
  if (LEGAL_PIC_OPTIONS.includes(v)) return v;
  const m = v.match(/^Lainnya\s*[–-]\s*(.{1,80})$/);
  return m ? `Lainnya – ${m[1].trim()}` : null;
}
function pushLegalTimeline(job: LegalJob, entry: Omit<LegalJobTimelineEntry, "id" | "at">, at?: string) {
  job.timeline.push({ id: "ljt-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6), at: at || new Date().toISOString(), ...entry });
}
// Format TTD (lihat SignatureFormat di src/types.ts) — nilai di luar daftar diabaikan.
function parseSignatureFormat(v: unknown): SignatureFormat | undefined {
  return typeof v === "string" && (SIGNATURE_FORMATS as string[]).includes(v) ? (v as SignatureFormat) : undefined;
}
// ----- Alur status gabungan Pekerjaan Legal <-> Monitoring Kontrak -----
// Satu fungsi murni (src/workflow.ts → contractStage), dipakai server-side
// untuk linkedContract di legal-jobs API, unifiedStatus di /api/contracts,
// hitungan Dashboard Legal, dan pencarian — supaya nilainya identik di semua
// tabel. Alur 12 tahap & pemetaannya dijelaskan di src/workflow.ts.
type UnifiedLegalStatus = UnifiedStatus;
function computeUnifiedLegalStatus(c: Contract): UnifiedLegalStatus {
  return contractStage(c);
}
// dibaca (bukan disalin sekali ke LegalJob) — satu-satunya sumber kebenaran
// status untuk pekerjaan yang sudah bertaut adalah Contract.status itu sendiri.
// Ini yang membuat status di tabel Pekerjaan Legal & Monitoring Kontrak WAJIB
// selalu sama: keduanya baca field yang persis sama, tidak pernah disinkronkan
// manual (yang rawan lupa/telat).
// Dua tahap yang dijalankan lewat matriks approval internal: Review Internal
// biasa (OnReview) dan Review Final Internal setelah pihak eksternal setuju.
function isInternalApprovalStage(status: ContractStatus): boolean {
  return status === "OnReview" || status === "FinalReview";
}
// Komentar yang boleh terlihat pihak eksternal (lihat ClauseComment.visibility).
function isExternallyVisibleComment(c: ClauseComment): boolean {
  return !!c.external || c.visibility === "eksternal";
}
// Komentar/usulan TERBUKA (belum selesai / usulan belum diputuskan) — dipakai
// sebagai "isi" sebuah permintaan revisi.
function openReviewCommentIds(db: any, contractId: string, filter: (c: ClauseComment) => boolean): string[] {
  return ((db.clauseComments as ClauseComment[]) || [])
    .filter((c) => c.contractId === contractId && !c.parentId && !c.resolved && filter(c))
    .map((c) => c.id);
}
// PARALLEL REVIEW — deteksi konflik: usulan coret/ganti (kind strike/replace) LAIN pada klausul yang SAMA,
// oleh REVIEWER BERBEDA, yang rentang anchor-nya tumpang tindih dan belum diputuskan (bukan ditolak). Dua
// reviewer yang mengusulkan perubahan di bagian yang sama tidak saling menghapus usulan satu sama lain —
// keduanya tetap tersimpan — tapi sistem menandai & mencegah "Terima" salah satunya diam-diam sampai konflik
// diselesaikan (lihat PUT /comments/:cid).
function overlappingMarkupConflicts(
  db: any, contractId: string, clauseId: string, anchor: { start: number; end: number } | undefined,
  excludeUserId: string, excludeCommentId?: string,
): ClauseComment[] {
  if (!anchor) return [];
  return ((db.clauseComments as ClauseComment[]) || []).filter((c) =>
    c.contractId === contractId && c.id !== excludeCommentId && c.clauseId === clauseId
    && c.userId !== excludeUserId && (c.kind === "strike" || c.kind === "replace")
    && c.status !== "rejected" && !!c.anchor
    && c.anchor!.start < anchor.end && anchor.start < c.anchor!.end,
  );
}
// Mulai Review Final Internal setelah pihak eksternal menyetujui. Approver
// otomatis = approver ronde acc internal TERAKHIR (yang masih aktif), supaya
// pihak internal yang sama mengonfirmasi versi yang disetujui eksternal.
// Tidak ada approver tersisa → langkah kosong; pengguna memilih approver
// sendiri lewat "Ajukan Review Final" (submit-review mengizinkan FinalReview).
function startFinalInternalReview(db: any, contract: Contract): ContractApprovalStep[] {
  const tid = contract.tenantId;
  const lastApproved = (contract.approvalHistory || []).slice().reverse().find((r) => r.outcome === "approved");
  const approvers = (lastApproved?.steps || [])
    .slice().sort((a, b) => a.order - b.order)
    .map((st) => (db.users as User[]).find((u) => u.id === st.approverId && u.tenantId === tid && u.active))
    .filter((u): u is User => !!u && canBeApprover(u.role));
  const now = new Date().toISOString();
  const steps: ContractApprovalStep[] = approvers.map((u, i) => ({
    id: "aps-" + Date.now() + "-f" + i,
    order: i + 1,
    approverId: u.id, approverName: u.name, approverRole: u.role,
    decision: "pending",
    startedAt: i === 0 ? now : undefined,
  }));
  contract.status = "FinalReview";
  contract.approvalSteps = steps;
  if (steps.length > 0) contract.approvalRound = (contract.approvalRound || 0) + 1;
  contract.updatedAt = now;
  pushNotif(db, tid, {
    title: "Review Final Internal",
    message: steps.length > 0
      ? `Pihak eksternal menyetujui kontrak ${contract.contractNumber}. Menunggu konfirmasi akhir internal dari ${steps[0].approverName} sebelum Proses TTD.`
      : `Pihak eksternal menyetujui kontrak ${contract.contractNumber}. Pilih approver untuk Review Final Internal sebelum Proses TTD.`,
    type: "info", contractId: contract.id,
  });
  if (steps[0]) {
    sendPushToUser(steps[0].approverId, {
      title: "Review Final Menunggu Anda",
      body: `Pihak eksternal sudah setuju "${contract.title}". Konfirmasi akhir internal sebelum TTD.`,
      url: `/?contract=${contract.id}`,
      tag: `approval-${contract.id}`,
    }).catch((err) => logger.warn({ err }, "Push for final review failed"));
  }
  return steps;
}
function legalJobLinkedContractInfo(db: any, job: LegalJob): { id: string; title: string; contractNumber: string; status: UnifiedLegalStatus; rawStatus: ContractStatus; signingDispatch?: Contract["signingDispatch"]; signingReceipt?: Contract["signingReceipt"]; digitalSigning?: any } | null {
  if (!job.linkedContractId) return null;
  const c = (db.contracts as Contract[]).find((x) => x.id === job.linkedContractId);
  if (!c) return null;
  return { id: c.id, title: c.title, contractNumber: c.contractNumber, status: computeUnifiedLegalStatus(c), rawStatus: c.status, signingDispatch: c.signingDispatch, signingReceipt: c.signingReceipt, digitalSigning: c.digitalSigning ? { ...c.digitalSigning, signers: c.digitalSigning.signers.map(({ token: _t, code: _c, ...rest }) => rest) } : undefined };
}
// Link Dokumen (mis. Google Drive) di formulir Pekerjaan Legal — opsional,
// boleh bersama/tanpa unggah berkas. Hanya http(s); nilai lain = error.
function parseLegalDocLink(raw: unknown): { link?: string; error?: string } {
  const v = String(raw || "").trim();
  if (!v) return {};
  if (v.length > 2000) return { error: "Link dokumen terlalu panjang." };
  try {
    const u = new URL(v);
    if (u.protocol !== "http:" && u.protocol !== "https:") throw new Error("bad");
    return { link: u.toString() };
  } catch {
    return { error: "Link dokumen tidak valid — gunakan alamat lengkap yang diawali https://" };
  }
}
function legalDocFromLink(link: string, uploadedBy: string, at: string): LegalJobDocument {
  let host = "";
  try { host = new URL(link).hostname.replace(/^www\./, ""); } catch { /* sudah divalidasi */ }
  return {
    id: "ljd-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    name: `Link dokumen${host ? ` (${host})` : ""}`, url: link, linkUrl: link,
    uploadedAt: at, uploadedBy,
  };
}
function withLinkedContract(db: any, job: LegalJob) {
  const linked = job.linkedContractId ? (db.contracts as Contract[]).find((x) => x.id === job.linkedContractId) : null;
  // `stage` = tahap alur 12 langkah (src/workflow.ts) — satu nilai yang sama
  // dipakai Dashboard Legal, tabel Pekerjaan Legal, dan pencarian.
  const reqUser = job.requesterId ? (db.users as User[]).find((u) => u.id === job.requesterId) : null;
  return { ...job, requesterEmail: reqUser?.email || (job as any).requesterEmail || undefined, linkedContract: legalJobLinkedContractInfo(db, job), stage: jobStage(job, linked) };
}
// Filter koleksi ke tenant tertentu.
function scoped<T extends { tenantId?: string }>(arr: T[], tid: string): T[] {
  return (arr || []).filter((x) => x.tenantId === tid);
}
// ---------------------------------------------------------------------------
// DELEGASI PERSETUJUAN
//
// Tanpa ini satu approver yang cuti membuat dokumen mandek total — tidak ada
// jalur lain selain override admin, yang bukan jawaban untuk perusahaan yang
// tidak ingin admin ikut campur tiap kali orang berhalangan.
//
// Tiga aturan yang disengaja:
//  1. Delegasi SELALU punya rentang tanggal. Delegasi tanpa akhir sama dengan
//     memindahkan wewenang permanen tanpa disadari siapa pun.
//  2. Delegasi TIDAK berantai. Kalau si pengganti juga sedang mendelegasikan,
//     wewenangnya berhenti di dia — rantai delegasi membuat siapa yang
//     sebenarnya berwenang jadi mustahil ditelusuri saat diaudit.
//  3. Keputusan tetap dicatat atas nama approver ASLI, dengan penanda jelas
//     siapa yang menjalankannya sebagai pengganti.
// ---------------------------------------------------------------------------
/** Delegasi seorang user aktif hari ini? Kembalikan userId penggantinya. */
function activeDelegateIdOf(user: User | undefined, onDate?: string): string | null {
  if (!user || !user.delegateToId) return null;
  const hari = (onDate || new Date().toISOString()).slice(0, 10);
  const dari = (user.delegateFrom || "").slice(0, 10);
  const sampai = (user.delegateUntil || "").slice(0, 10);
  if (!dari || !sampai) return null; // rentang wajib — lihat aturan 1
  if (hari < dari || hari > sampai) return null;
  return user.delegateToId;
}
/** Boleh-kah `actorId` memutuskan atas nama `approverId` karena delegasi? */
function canActAsDelegate(db: any, tid: string, approverId: string, actorId: string): boolean {
  const approver = (db.users as User[]).find((u) => u.id === approverId && u.tenantId === tid);
  const delegateId = activeDelegateIdOf(approver);
  if (!delegateId || delegateId !== actorId) return false;
  const pengganti = (db.users as User[]).find((u) => u.id === actorId && u.tenantId === tid);
  return !!pengganti?.active; // pengganti nonaktif tidak mewarisi apa pun
}

// Catat audit trail memakai identitas & tenant pengguna yang sedang login.
function pushAudit(db: any, req: AuthedRequest, entry: any) {
  const u = req.user!;
  db.audits.unshift({
    id: "aud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: tenantOf(req),
    userId: u.id, userName: u.name, userRole: u.role,
    timestamp: new Date().toISOString(),
    ipAddress: req.ip || "127.0.0.1",
    ...entry,
  });
}
// Notifikasi ter-scope tenant.
function pushNotif(db: any, tid: string, notif: any) {
  db.notifications.unshift({
    id: "not-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: tid, createdAt: new Date().toISOString(), read: false, ...notif,
  });
}

// ===== REAL-TIME REVIEW EVENTS (SSE) =====
// PARALLEL REVIEW — poin 4 spesifikasi: perubahan (komentar, keputusan approval, status usulan) terlihat oleh
// reviewer lain TANPA refresh manual. Disinkronkan PER SIMPANAN (tiap aksi backend yang mengubah data),
// bukan per-ketikan — co-editing dokumen Word sendiri sudah ditangani ONLYOFFICE. Event disiarkan lewat
// Server-Sent Events: ringan, satu arah (cukup untuk "ada sesuatu yang berubah, tarik ulang"), dan jalan di
// atas HTTP biasa (tidak perlu dependensi WebSocket baru). Di memori proses saja (tidak lintas instance) —
// cukup untuk satu server Node seperti yang dipakai proyek ini; restart server memutus koneksi SSE yang
// sedang terbuka, klien otomatis menyambung ulang (lihat EventSource bawaan browser).
type ReviewEventListener = (payload: any) => void;
const reviewEventListeners = new Map<string, Set<ReviewEventListener>>();
function subscribeReviewEvents(contractId: string, fn: ReviewEventListener): () => void {
  let set = reviewEventListeners.get(contractId);
  if (!set) { set = new Set(); reviewEventListeners.set(contractId, set); }
  set.add(fn);
  return () => {
    set!.delete(fn);
    if (!set!.size) reviewEventListeners.delete(contractId);
  };
}
/** Siarkan satu peristiwa ke semua klien yang sedang membuka /review-events untuk kontrak ini. */
function emitReviewEvent(contractId: string, kind: string, extra?: Record<string, unknown>) {
  const set = reviewEventListeners.get(contractId);
  if (!set || !set.size) return;
  const payload = { kind, contractId, at: new Date().toISOString(), ...extra };
  for (const fn of set) { try { fn(payload); } catch { /* satu listener gagal tidak boleh ganggu yang lain */ } }
}

// Penerima pengumuman rilis kontrak dipilih PER NAMA (user id), bukan per
// role/departemen. Hanya user aktif di tenant kontrak yang dianggap sah — id
// asing/nonaktif dibuang diam-diam supaya payload manipulasi tidak bisa
// menembus batas tenant.
function sanitizeReleaseRecipients(db: any, tid: string, raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const valid = new Set(
    (db.users as User[]).filter((u) => u.active && u.tenantId === tid).map((u) => u.id),
  );
  return Array.from(new Set(raw.map(String))).filter((id) => valid.has(id));
}

// ===== AUTHENTICATION =====
app.post("/api/auth/login", loginLimiter, (req, res) => {
  const db = loadDB();
  const { password, remember } = req.body;
  // trim: spasi tak sengaja (salin-tempel, autofill HP) jangan sampai membuat
  // akun yang benar terbaca "tidak ditemukan".
  const email = String(req.body?.email || "").trim().toLowerCase();
  const user = (db.users as User[]).find((u) => u.email.toLowerCase().trim() === email);
  if (!user || !verifyPassword(password || "", user.passwordHash)) {
    // Ke pengguna tetap satu pesan generik (tidak membocorkan email mana yang
    // terdaftar), tapi log server mencatat alasan sebenarnya supaya admin/dev
    // bisa melacak "sudah daftar kok tidak bisa masuk" tanpa menebak-nebak.
    logger.info({ email, reason: user ? "wrong_password" : "email_not_found", registrationStatus: user?.registrationStatus }, "Login gagal");
    return res.status(401).json({ error: "Email atau kata sandi salah." });
  }
  // Akun hasil pendaftaran mandiri yang belum tuntas. Status ini baru
  // diungkap SETELAH kata sandi terbukti benar, jadi tidak membocorkan
  // keberadaan akun ke orang yang sekadar menebak email.
  if (user.registrationStatus === "pending_email") {
    return res.status(403).json({
      code: "EMAIL_UNVERIFIED",
      error: "Email Anda belum diverifikasi. Masukkan kode verifikasi 6 angka yang kami kirim ke email Anda.",
    });
  }
  if (!user.active) {
    return res.status(401).json({ error: "Email atau kata sandi salah." });
  }
  // super_admin operates across tenants, so it isn't gated by any single
  // tenant's active flag; every other role belongs to exactly one company.
  if (user.role !== "super_admin") {
    const tenant = (db.tenants as any[]).find((t) => t.id === user.tenantId);
    if (!tenant || !tenant.active) {
      return res.status(401).json({ error: "Akun perusahaan Anda sedang tidak aktif. Hubungi administrator sistem." });
    }
  }
  // 2FA aktif: JANGAN langsung buka sesi. Balas token tantangan berumur
  // pendek yang hanya berguna untuk langkah verifikasi kode — sesi penuh
  // (cookie) baru terbit setelah /api/auth/2fa/login-verify berhasil.
  if (user.totpEnabled && user.totpSecret) {
    return res.json({ success: true, requiresTotp: true, challengeToken: signTotpChallenge(user) });
  }
  user.lastLoginAt = new Date().toISOString();
  saveDB(db);
  setAuthCookie(res, signToken(user, !!remember), !!remember);
  res.json({ success: true, user: stripUser(user) });
});

// Langkah kedua login saat 2FA aktif: challengeToken (dari /login) + kode
// 6-digit ATAU salah satu kode cadangan. Dipisah dari loginLimiter endpoint
// /login karena percobaan brute-force di sini menebak KODE, bukan PASSWORD —
// tapi tetap perlu limiter sendiri (10 percobaan/15 menit, sama seperti
// login) supaya kode 6-digit tidak bisa ditebak paksa dalam waktu wajar.
app.post("/api/auth/2fa/login-verify", loginLimiter, (req, res) => {
  const db = loadDB();
  const { challengeToken, code, backupCode } = req.body;
  const uid = verifyTotpChallenge(String(challengeToken || ""));
  if (!uid) return res.status(401).json({ error: "Sesi verifikasi kadaluarsa. Silakan login ulang." });
  const user = (db.users as User[]).find((u) => u.id === uid);
  if (!user || !user.active || !user.totpEnabled || !user.totpSecret) {
    return res.status(401).json({ error: "Sesi verifikasi tidak valid. Silakan login ulang." });
  }

  let lolos = false;
  let backupTerpakai: string | null = null;
  if (backupCode) {
    const h = hashBackupCode(String(backupCode));
    if ((user.totpBackupCodeHashes || []).includes(h)) { lolos = true; backupTerpakai = h; }
  } else if (code) {
    lolos = verifyTotp(user.totpSecret, String(code));
  }
  if (!lolos) return res.status(401).json({ error: "Kode tidak valid atau sudah kedaluwarsa." });

  // Kode cadangan sekali pakai — dibuang begitu terpakai, kalau tidak
  // namanya bukan lagi "sekali pakai".
  if (backupTerpakai) {
    user.totpBackupCodeHashes = (user.totpBackupCodeHashes || []).filter((h) => h !== backupTerpakai);
  }
  user.lastLoginAt = new Date().toISOString();
  // pushAudit() butuh req.user asli (lewat requireAuth) — di titik ini sesi
  // belum terbentuk sama sekali, jadi dicatat manual dengan identitas user
  // yang baru saja terbukti sah lewat kode 2FA.
  db.audits.unshift({
    id: "aud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: user.tenantId, userId: user.id, userName: user.name, userRole: user.role,
    timestamp: new Date().toISOString(), ipAddress: req.ip || "127.0.0.1",
    action: "Login dengan 2FA", details: backupTerpakai ? "Menggunakan kode cadangan (backup code)" : "Menggunakan kode aplikasi authenticator",
  });
  saveDB(db);
  // Baru DI SINI, setelah kode 2FA terbukti benar, sesi penuh benar-benar
  // terbit. Ini titik yang paling gampang lupa di seluruh alur 2FA — tanpa
  // baris ini kode terlihat benar (HTTP 200, success:true) tapi user tidak
  // pernah benar-benar bisa masuk, karena tidak ada cookie sesi yang terbit.
  setAuthCookie(res, signToken(user, false), false);
  res.json({ success: true, user: stripUser(user), backupCodeUsed: !!backupTerpakai, backupCodesRemaining: (user.totpBackupCodeHashes || []).length });
});

app.post("/api/auth/logout", (req, res) => {
  clearAuthCookie(res);
  res.json({ success: true });
});

// --- Pengaturan 2FA (dikelola user sendiri saat sudah login) --------------
// Setup dua langkah, sama seperti login: generate dulu (belum aktif), baru
// AKTIF setelah user membuktikan authenticator app-nya benar-benar
// tersinkron dengan memasukkan satu kode yang valid. Tanpa langkah konfirmasi
// ini, orang yang salah scan QR akan terkunci dari akunnya sendiri begitu
// totpEnabled otomatis true.
app.post("/api/auth/2fa/setup", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const user = (db.users as User[]).find((u) => u.id === req.user!.id);
  if (!user) return res.status(404).json({ error: "User tidak ditemukan" });
  if (user.totpEnabled) return res.status(400).json({ error: "2FA sudah aktif. Matikan dulu sebelum mengatur ulang." });
  const secret = generateTotpSecret();
  // Disimpan tapi BELUM totpEnabled — hidup di sini sampai /confirm atau
  // sampai ditimpa oleh /setup berikutnya (mis. user mengulang scan QR).
  user.totpSecret = secret;
  saveDB(db);
  const otpauthUrl = totpAuthUrl(secret, user.email);
  // QR digenerate SEPENUHNYA lokal di server (library `qrcode`, tanpa
  // panggilan jaringan ke mana pun) — secret 2FA tidak pernah dikirim ke
  // layanan pihak ketiga mana pun untuk dijadikan gambar.
  const qrDataUrl = await QRCode.toDataURL(otpauthUrl, { width: 240, margin: 1 });
  res.json({ success: true, secret, otpauthUrl, qrDataUrl });
});

app.post("/api/auth/2fa/confirm", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const user = (db.users as User[]).find((u) => u.id === req.user!.id);
  if (!user) return res.status(404).json({ error: "User tidak ditemukan" });
  if (!user.totpSecret) return res.status(400).json({ error: "Belum ada setup 2FA yang berjalan. Mulai dari awal." });
  if (!verifyTotp(user.totpSecret, String(req.body.code || ""))) {
    return res.status(400).json({ error: "Kode tidak cocok. Pastikan jam di HP Anda akurat, lalu coba kode berikutnya." });
  }
  user.totpEnabled = true;
  const rawCodes = generateBackupCodes(8);
  user.totpBackupCodeHashes = rawCodes.map(hashBackupCode);
  pushAudit(db, req, { action: "Aktifkan 2FA", details: `${user.name} mengaktifkan verifikasi dua langkah (TOTP) pada akunnya.` });
  saveDB(db);
  // Kode cadangan MENTAH dikirim SEKALI di respons ini saja — tidak pernah
  // lagi bisa diambil ulang dari server sesudahnya (server hanya menyimpan
  // hash-nya, pola sama seperti password).
  res.json({ success: true, backupCodes: rawCodes });
});

app.post("/api/auth/2fa/disable", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const user = (db.users as User[]).find((u) => u.id === req.user!.id);
  if (!user) return res.status(404).json({ error: "User tidak ditemukan" });
  if (!user.totpEnabled) return res.status(400).json({ error: "2FA memang belum aktif." });
  // Mematikan 2FA WAJIB kode TOTP yang masih valid saat ini — bukan cuma
  // sesi login yang sedang jalan. Kalau tidak, sesi yang dibajak (mis. lupa
  // logout di komputer bersama) bisa mematikan 2FA korban tanpa tahu apa-apa
  // lagi tentang akun itu.
  if (!verifyTotp(user.totpSecret || "", String(req.body.code || ""))) {
    return res.status(400).json({ error: "Kode 2FA saat ini wajib dimasukkan untuk mematikan proteksi ini." });
  }
  user.totpEnabled = false;
  user.totpSecret = undefined;
  user.totpBackupCodeHashes = undefined;
  pushAudit(db, req, { action: "Matikan 2FA", details: `${user.name} menonaktifkan verifikasi dua langkah (TOTP) pada akunnya.` });
  saveDB(db);
  res.json({ success: true });
});

// Lupa password: minta tautan reset via email. Balasan SENGAJA sama persis
// baik email terdaftar maupun tidak (cegah enumerasi akun) — kecuali kalau
// SMTP memang belum dikonfigurasi sama sekali, di mana kita jujur bilang
// fitur ini belum aktif (honest degradation, bukan pura-pura terkirim),
// dan itu diperiksa SEBELUM mencari user jadi tidak bocorkan keberadaan akun.
app.post("/api/auth/forgot-password", loginLimiter, async (req, res) => {
  if (!isEmailConfigured()) {
    return res.status(503).json({
      error: "Reset password via email belum tersedia (SMTP belum dikonfigurasi di server ini). Hubungi admin perusahaan Anda untuk reset manual.",
    });
  }
  const genericMessage = "Jika email tersebut terdaftar, tautan reset password telah dikirim. Silakan cek kotak masuk (dan folder spam).";
  const db = loadDB();
  const email = String(req.body?.email || "").toLowerCase().trim();
  const user = (db.users as User[]).find((u) => u.email.toLowerCase() === email && u.active);
  if (user) {
    const { rawToken, tokenHash, expiresAt } = generateResetToken();
    user.resetTokenHash = tokenHash;
    user.resetTokenExpiresAt = expiresAt;
    saveDB(db);
    const resetUrl = `${shareBaseUrl(req)}/?resetToken=${rawToken}`;
    const html = emailTemplate({
      title: "Reset Password Smart CLM Enterprise",
      bodyHtml: `Halo ${user.name},<br><br>Kami menerima permintaan reset password untuk akun Anda. Klik tombol di bawah untuk membuat password baru. Tautan ini berlaku selama 1 jam dan hanya bisa dipakai sekali.<br><br>Jika Anda tidak meminta ini, abaikan email ini — password Anda tidak akan berubah.`,
      ctaLabel: "Reset Password",
      ctaUrl: resetUrl,
    });
    const result = await sendEmail({ to: user.email, subject: "Reset Password — Smart CLM Enterprise", html });
    if (!result.sent) {
      logger.error({ error: result.error, userId: user.id }, "Failed to send password reset email");
    }
  }
  res.json({ success: true, message: genericMessage });
});

// Selesaikan reset password memakai token dari email.
app.post("/api/auth/reset-password", loginLimiter, (req, res) => {
  const { token, newPassword } = req.body || {};
  if (!token || !newPassword || String(newPassword).length < 8) {
    return res.status(400).json({ error: "Token dan password baru (minimal 8 karakter) wajib diisi." });
  }
  const db = loadDB();
  const tokenHash = hashResetToken(String(token));
  const user = (db.users as User[]).find((u) => u.resetTokenHash === tokenHash);
  if (!user || !user.resetTokenExpiresAt || new Date(user.resetTokenExpiresAt).getTime() < Date.now()) {
    return res.status(400).json({ error: "Tautan reset tidak valid atau sudah kadaluarsa. Minta tautan baru." });
  }
  user.passwordHash = hashPassword(String(newPassword));
  user.resetTokenHash = undefined;
  user.resetTokenExpiresAt = undefined;
  // Endpoint ini sengaja tidak lewat requireAuth (user belum bisa login saat
  // reset password), jadi tulis audit langsung — pushAudit() mengasumsikan
  // req.user sudah ada dari middleware auth.
  db.audits.unshift({
    id: "aud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: user.tenantId,
    userId: user.id, userName: user.name, userRole: user.role,
    timestamp: new Date().toISOString(),
    ipAddress: req.ip || "127.0.0.1",
    action: "Reset Password",
    details: `${user.name} berhasil reset password via tautan email.`,
  });
  saveDB(db);
  res.json({ success: true, message: "Password berhasil diubah. Silakan login dengan password baru." });
});

// ===== PENDAFTARAN MANDIRI (Register) =====
//
// Alur: daftar (kode pendaftaran + nama + email + kata sandi + PERAN pilihan)
//   → email berisi KODE OTP 6 angka (berlaku 10 menit, maks. 5 kali salah)
//   → kode benar: akun LANGSUNG AKTIF & pendaftar langsung masuk (tanpa
//     persetujuan admin); admin perusahaan hanya diberi tahu.
//
// Pengaman pengganti persetujuan admin:
//  - Kode pendaftaran = "kunci masuk" perusahaan. Terpisah dari kode
//    perusahaan di nomor dokumen, dan bisa diganti admin kapan saja
//    (Konfigurasi › Kelola Pengguna) bila sudah tersebar ke orang luar.
//  - Peran yang boleh dipilih sendiri hanya Viewer/Staff/Legal/Manager.
//    Admin tetap hanya bisa diberikan oleh admin lain.
//  - Email wajib terbukti milik pendaftar (OTP) sebelum akun aktif.
//
// Kenapa kode, bukan dropdown perusahaan: halaman ini publik — dropdown
// berarti siapa pun bisa melihat daftar semua PT di grup.

// Peran yang boleh dipilih sendiri saat mendaftar.
const SELF_REGISTER_ROLES: UserRole[] = ["viewer", "legal", "manajemen", ...DIVISION_ROLES, "hr_ga"];
// Peran yang bisa diberikan lewat Kelola Pengguna (super_admin tidak).
const ASSIGNABLE_ROLES: UserRole[] = ["it_system", "admin", "legal", "manajemen", ...DIVISION_ROLES, "hr_ga", "direktur", "finance", "tax", "viewer"];
const OTP_TTL_MS = 10 * 60 * 1000;     // kode berlaku 10 menit
const OTP_MAX_ATTEMPTS = 5;            // lebih dari ini → kode hangus, minta baru
const OTP_RESEND_COOLDOWN_MS = 60 * 1000;
// Pendaftaran yang tidak pernah diverifikasi dibuang setelah 24 jam supaya
// tidak menumpuk & email-nya bisa dipakai mendaftar lagi.
const UNVERIFIED_REGISTRATION_TTL_MS = 24 * 60 * 60 * 1000;

// Kode pendaftaran: huruf besar, angka, tanda hubung; 3–20 karakter.
function sanitizeRegistrationCode(raw: unknown): string {
  return String(raw ?? "").trim().toUpperCase().replace(/\s+/g, "-").replace(/[^A-Z0-9-]/g, "").slice(0, 20);
}
// Kode yang berlaku untuk perusahaan ini: kode pendaftaran yang diatur admin,
// atau (belum diatur) kode perusahaan yang lama — supaya karyawan yang sudah
// tahu kodenya tidak bingung setelah fitur ini dipisah.
function registrationCodeOf(tenant: any): string {
  return sanitizeRegistrationCode(tenant?.registrationCode) || companyCodeOf(tenant);
}

// Di lokal/dev tanpa SMTP, kode OTP dikembalikan di respons & ditulis ke log
// supaya alur tetap bisa diuji. Di produksi TIDAK PERNAH — tanpa SMTP,
// pendaftaran ditolak dengan jujur (pola sama dengan lupa password).
function canExposeDevOtp(): boolean {
  return process.env.NODE_ENV !== "production" && !isEmailConfigured();
}

function pruneStaleRegistrations(db: any): boolean {
  const now = Date.now();
  const before = (db.users as User[]).length;
  db.users = (db.users as User[]).filter((u) =>
    !(u.registrationStatus === "pending_email" && u.registeredAt && now - new Date(u.registeredAt).getTime() > UNVERIFIED_REGISTRATION_TTL_MS),
  );
  return (db.users as User[]).length !== before;
}

function tenantAdminsOf(db: any, tid: string): User[] {
  return (db.users as User[]).filter((u) => u.tenantId === tid && u.active && u.role === "admin");
}

// Endpoint pendaftaran tidak lewat requireAuth, jadi audit ditulis manual
// (pushAudit() butuh req.user).
function pushRegistrationAudit(db: any, req: express.Request, user: User, action: string, details: string) {
  db.audits.unshift({
    id: "aud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: user.tenantId,
    userId: user.id, userName: user.name, userRole: user.role,
    timestamp: new Date().toISOString(),
    ipAddress: req.ip || "127.0.0.1",
    action, details,
  });
}

// Hash OTP diikat ke id user: kode 6 angka hanya punya 1 juta kemungkinan,
// jadi hash tanpa "garam" bisa dibalik dengan tabel. Pembatas percobaan
// (OTP_MAX_ATTEMPTS) yang menutup tebak-tebakan lewat endpoint.
function hashOtp(userId: string, code: string): string {
  return createHash("sha256").update(`${userId}:${code}`).digest("hex");
}

// Buat kode baru untuk user, simpan hash-nya, lalu kirim lewat email.
// Mengembalikan kode mentah HANYA untuk mode dev tanpa SMTP.
async function issueRegistrationOtp(user: User, companyName: string): Promise<string> {
  const code = String(randomInt(0, 1_000_000)).padStart(6, "0");
  user.emailOtpHash = hashOtp(user.id, code);
  user.emailOtpExpiresAt = new Date(Date.now() + OTP_TTL_MS).toISOString();
  user.emailOtpAttempts = 0;
  user.emailOtpSentAt = new Date().toISOString();
  if (!isEmailConfigured()) {
    logger.warn({ email: user.email, code }, "SMTP belum dikonfigurasi — kode OTP pendaftaran (hanya untuk dev)");
    return code;
  }
  const html = emailTemplate({
    title: "Kode verifikasi pendaftaran Anda",
    bodyHtml: `Halo ${escapeEmailHtml(user.name)},<br><br>Masukkan kode berikut di halaman pendaftaran Smart CLM Enterprise untuk <b>${escapeEmailHtml(companyName)}</b>:<br><br><div style="font-size:32px;font-weight:800;letter-spacing:10px;color:#1c2433;background:#f1f6fc;border-radius:14px;padding:16px 0;text-align:center;">${code}</div><br>Kode berlaku <b>10 menit</b>. Jangan berikan kode ini kepada siapa pun, termasuk yang mengaku dari tim IT.<br><br>Jika Anda tidak merasa mendaftar, abaikan email ini — akun tidak akan aktif.`,
  });
  const result = await sendEmail({ to: user.email, subject: `${code} adalah kode verifikasi Smart CLM Anda`, html });
  if (!result.sent) logger.error({ error: result.error, userId: user.id }, "Failed to send registration OTP email");
  return code;
}

const REGISTER_GENERIC_MESSAGE =
  "Kami mengirim kode verifikasi 6 angka ke email Anda. Masukkan kodenya di bawah (cek juga folder spam).";

app.post("/api/auth/register", registerLimiter, async (req, res) => {
  if (!isEmailConfigured() && process.env.NODE_ENV === "production") {
    return res.status(503).json({
      error: "Pendaftaran mandiri belum tersedia (pengiriman email belum dikonfigurasi di server ini). Hubungi admin perusahaan Anda untuk dibuatkan akun.",
    });
  }
  const name = String(req.body?.name || "").trim().replace(/\s+/g, " ");
  const email = String(req.body?.email || "").trim().toLowerCase();
  const password = String(req.body?.password || "");
  const code = sanitizeRegistrationCode(req.body?.registrationCode ?? req.body?.companyCode);
  const role = String(req.body?.role || "viewer") as UserRole;

  if (!code) return res.status(400).json({ error: "Kode pendaftaran wajib diisi." });
  if (name.length < 2 || name.length > 100) return res.status(400).json({ error: "Nama lengkap wajib diisi (2–100 karakter)." });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 200) return res.status(400).json({ error: "Format email tidak valid." });
  if (password.length < 8) return res.status(400).json({ error: "Kata sandi minimal 8 karakter." });
  if (password.length > 200) return res.status(400).json({ error: "Kata sandi terlalu panjang." });
  if (!SELF_REGISTER_ROLES.includes(role)) {
    return res.status(400).json({ error: "Peran tidak valid. Pilih Viewer, Staff, Legal, atau Manager. Peran Admin hanya bisa diberikan oleh admin perusahaan." });
  }

  const db = loadDB();
  const matches = ((db.tenants || []) as any[]).filter((t) => t.active !== false && registrationCodeOf(t) === code);
  if (matches.length === 0) {
    return res.status(400).json({ error: "Kode pendaftaran tidak dikenali. Minta kode yang benar ke admin perusahaan Anda." });
  }
  if (matches.length > 1) {
    // Kode turunan otomatis bisa bentrok (mis. dua PT berinisial sama).
    return res.status(400).json({ error: "Kode ini dipakai lebih dari satu perusahaan. Minta admin mengatur kode pendaftaran yang unik di Kelola Pengguna." });
  }
  const tenant = matches[0];
  const pruned = pruneStaleRegistrations(db);

  const existing = (db.users as User[]).find((u) => u.email.toLowerCase() === email);
  if (existing) {
    // Respons SENGAJA sama dengan pendaftaran baru supaya halaman publik ini
    // tidak bisa dipakai mengecek email siapa saja yang punya akun.
    if (existing.registrationStatus === "pending_email") {
      // Belum diverifikasi: kirim kode baru, TANPA menimpa nama/kata sandi/
      // peran (kalau ditimpa, orang lain bisa "membajak" pendaftaran yang
      // belum diverifikasi pemilik email aslinya).
      const t = (db.tenants as any[]).find((x) => x.id === existing.tenantId);
      const otp = await issueRegistrationOtp(existing, t?.name || tenant.name);
      saveDB(db);
      return res.json({ success: true, email, message: REGISTER_GENERIC_MESSAGE, ...(canExposeDevOtp() ? { devOtp: otp } : {}) });
    }
    if (pruned) saveDB(db);
    if (isEmailConfigured()) {
      const html = emailTemplate({
        title: "Email Anda sudah terdaftar",
        bodyHtml: `Halo,<br><br>Seseorang (mungkin Anda) mencoba mendaftar akun Smart CLM Enterprise memakai email ini, padahal email ini sudah memiliki akun.<br><br>Silakan masuk seperti biasa. Lupa kata sandi? Gunakan "Lupa kata sandi?" di halaman login.<br><br>Jika bukan Anda yang mencoba mendaftar, abaikan email ini.`,
        ctaLabel: "Buka Halaman Login",
        ctaUrl: shareBaseUrl(req),
      });
      sendEmail({ to: existing.email, subject: "Percobaan pendaftaran — Smart CLM Enterprise", html })
        .catch((err) => logger.warn({ err }, "Failed to send already-registered notice"));
    }
    return res.json({ success: true, email, message: REGISTER_GENERIC_MESSAGE });
  }

  const now = new Date().toISOString();
  const newUser: User = {
    id: "usr-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: tenant.id, name, email,
    passwordHash: hashPassword(password),
    role, active: false, createdAt: now,
    registrationStatus: "pending_email", registeredAt: now,
  };
  db.users.push(newUser);
  const otp = await issueRegistrationOtp(newUser, tenant.name);
  pushRegistrationAudit(db, req, newUser, "Pendaftaran Akun", `${name} (${email}) mendaftar mandiri dengan kode pendaftaran ${code} sebagai ${role}; menunggu verifikasi email (OTP).`);
  saveDB(db);
  res.json({ success: true, email, message: REGISTER_GENERIC_MESSAGE, ...(canExposeDevOtp() ? { devOtp: otp } : {}) });
});

// Kirim ulang kode OTP (dari layar verifikasi atau saat login ditolak karena
// email belum diverifikasi). Respons selalu sama, ada jeda 60 detik.
app.post("/api/auth/resend-verification", registerLimiter, async (req, res) => {
  const generic = "Jika email tersebut punya pendaftaran yang belum diverifikasi, kode baru telah dikirim.";
  const db = loadDB();
  const email = String(req.body?.email || "").trim().toLowerCase();
  const pruned = pruneStaleRegistrations(db);
  const user = (db.users as User[]).find((u) => u.email.toLowerCase() === email && u.registrationStatus === "pending_email");
  if (!user) { if (pruned) saveDB(db); return res.json({ success: true, message: generic }); }
  const lastSent = user.emailOtpSentAt ? new Date(user.emailOtpSentAt).getTime() : 0;
  const wait = Math.ceil((lastSent + OTP_RESEND_COOLDOWN_MS - Date.now()) / 1000);
  if (wait > 0) return res.status(429).json({ error: `Tunggu ${wait} detik sebelum meminta kode baru.`, retryAfter: wait });
  const tenant = (db.tenants as any[]).find((t) => t.id === user.tenantId);
  const otp = await issueRegistrationOtp(user, tenant?.name || "");
  saveDB(db);
  res.json({ success: true, message: generic, ...(canExposeDevOtp() ? { devOtp: otp } : {}) });
});

// Masukkan kode OTP → akun langsung aktif & pendaftar langsung masuk.
// loginLimiter (bukan registerLimiter) supaya memasukkan kode tidak ikut
// menghabiskan kuota pendaftaran rekan sekantor.
app.post("/api/auth/verify-otp", loginLimiter, async (req, res) => {
  const email = String(req.body?.email || "").trim().toLowerCase();
  const code = String(req.body?.code || "").replace(/\D/g, "");
  const invalid = "Kode salah atau sudah kedaluwarsa.";
  if (!email || code.length !== 6) return res.status(400).json({ error: "Masukkan 6 angka kode verifikasi." });
  const db = loadDB();
  const user = (db.users as User[]).find((u) => u.email.toLowerCase() === email && u.registrationStatus === "pending_email");
  if (!user || !user.emailOtpHash || !user.emailOtpExpiresAt) return res.status(400).json({ error: invalid });
  if (new Date(user.emailOtpExpiresAt).getTime() < Date.now()) {
    return res.status(400).json({ error: "Kode sudah kedaluwarsa (berlaku 10 menit). Klik \"Kirim ulang kode\"." });
  }
  if ((user.emailOtpAttempts || 0) >= OTP_MAX_ATTEMPTS) {
    return res.status(400).json({ error: "Terlalu banyak percobaan salah. Klik \"Kirim ulang kode\" untuk mendapat kode baru." });
  }
  const expected = Buffer.from(user.emailOtpHash, "hex");
  const given = Buffer.from(hashOtp(user.id, code), "hex");
  if (expected.length !== given.length || !timingSafeEqual(expected, given)) {
    user.emailOtpAttempts = (user.emailOtpAttempts || 0) + 1;
    saveDB(db);
    const left = OTP_MAX_ATTEMPTS - user.emailOtpAttempts;
    return res.status(400).json({ error: left > 0 ? `Kode salah. Sisa ${left} percobaan.` : "Terlalu banyak percobaan salah. Klik \"Kirim ulang kode\" untuk mendapat kode baru." });
  }
  const tenant = (db.tenants as any[]).find((t) => t.id === user.tenantId);
  if (!tenant || tenant.active === false) {
    return res.status(403).json({ error: "Akun perusahaan Anda sedang tidak aktif. Hubungi administrator sistem." });
  }

  user.active = true;
  user.registrationStatus = undefined;
  user.emailVerifiedAt = new Date().toISOString();
  user.emailOtpHash = undefined;
  user.emailOtpExpiresAt = undefined;
  user.emailOtpAttempts = undefined;
  user.emailOtpSentAt = undefined;
  user.lastLoginAt = new Date().toISOString();

  // Admin hanya DIBERI TAHU (tidak perlu menyetujui) — supaya tetap tahu
  // siapa saja yang masuk lewat kode pendaftaran, dan bisa mengganti kode
  // atau menonaktifkan akun bila ada yang tidak dikenal.
  const admins = tenantAdminsOf(db, user.tenantId);
  if (admins.length > 0) {
    pushNotif(db, user.tenantId, {
      title: "Pengguna Baru Bergabung",
      message: `${user.name} (${user.email}) mendaftar sebagai ${user.role} lewat kode pendaftaran. Tidak kenal? Nonaktifkan di Konfigurasi › Kelola Pengguna dan ganti kode pendaftarannya.`,
      type: "info",
      targetUserIds: admins.map((a) => a.id),
    });
  }
  pushRegistrationAudit(db, req, user, "Verifikasi Email Pendaftaran", `${user.name} memverifikasi email ${user.email} dengan kode OTP; akun aktif sebagai ${user.role}.`);
  saveDB(db);
  for (const a of admins) {
    sendPushToUser(a.id, {
      title: "Pengguna baru bergabung",
      body: `${user.name} mendaftar sebagai ${user.role}.`,
      url: "/?config=pengguna",
      tag: `registration-${user.id}`,
    }).catch((err) => logger.warn({ err }, "Push for registration failed"));
  }

  // Langsung masuk — tidak perlu mengetik email & kata sandi lagi.
  setAuthCookie(res, signToken(user, false), false);
  res.json({ success: true, user: stripUser(user) });
});

app.get("/api/auth/me", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tenantRaw = (db.tenants as any[]).find((t) => t.id === req.user!.tenantId) || null;
  // registrationCodeEffective = kode yang diketik karyawan baru di halaman
  // Daftar (terpisah dari kode perusahaan di nomor dokumen).
  const tenant = tenantRaw ? { ...tenantRaw, codeEffective: companyCodeOf(tenantRaw), registrationCodeEffective: registrationCodeOf(tenantRaw) } : null;
  const tid = req.user!.tenantId;
  const me = (db.users as User[]).find((u) => u.id === req.user!.id && u.tenantId === tid);
  // Dua arah delegasi dikirim sekali di sini supaya frontend tidak perlu
  // menarik seluruh daftar pengguna (yang hanya boleh diakses admin) hanya
  // untuk tahu dokumen siapa yang boleh saya putuskan sebagai pengganti.
  const delegatedToMe = (db.users as User[])
    .filter((u) => u.tenantId === tid && activeDelegateIdOf(u) === req.user!.id)
    .map((u) => ({ id: u.id, name: u.name, from: u.delegateFrom, until: u.delegateUntil, reason: u.delegateReason }));
  const myDelegation = me?.delegateToId
    ? { toId: me.delegateToId, toName: me.delegateToName, from: me.delegateFrom, until: me.delegateUntil, reason: me.delegateReason, active: !!activeDelegateIdOf(me) }
    : null;
  res.json({ user: req.user, tenant, delegatedToMe, myDelegation });
});

// Ganti kata sandi sendiri
app.post("/api/auth/change-password", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const { oldPassword, newPassword } = req.body;
  const user = (db.users as User[]).find((u) => u.id === req.user!.id);
  if (!user || !verifyPassword(oldPassword || "", user.passwordHash)) {
    return res.status(400).json({ error: "Kata sandi lama salah." });
  }
  if (!newPassword || String(newPassword).length < 8) {
    return res.status(400).json({ error: "Kata sandi baru minimal 8 karakter." });
  }
  user.passwordHash = hashPassword(newPassword);
  pushAudit(db, req, { action: "Change Password", details: "Mengganti kata sandi sendiri" });
  saveDB(db);
  res.json({ success: true });
});

// ===== USER MANAGEMENT (admin dalam tenant; super_admin lintas tenant) =====
app.get("/api/users", requireAuth, requirePerm("settings.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  if (pruneStaleRegistrations(db)) saveDB(db);
  // Pendaftar (belum verifikasi email maupun sudah) ikut dikirim dan
  // ditampilkan terpisah di "Menunggu Persetujuan" dengan label statusnya —
  // supaya admin tetap bisa menindaklanjuti kalau email verifikasi tidak
  // sampai (SMTP bermasalah, masuk spam, salah ketik tidak terdeteksi).
  res.json(scoped(db.users as User[], tid).map(stripUser));
});

// Minimal colleague directory (id/name/role only) for the @mention picker in
// comments — any authenticated tenant member needs this, not just admins,
// so it's intentionally not behind requireRole("admin") like /api/users.
app.get("/api/users/mentionable", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  res.json(
    scoped(db.users as User[], tid)
      .filter((u) => u.active)
      .map((u) => ({ id: u.id, name: u.name, role: u.role })),
  );
});

app.post("/api/users", requireAuth, requirePerm("settings.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const { name, email, password, role } = req.body;
  if (!name || !email || !password) return res.status(400).json({ error: "Nama, email, dan kata sandi wajib diisi" });
  if (String(password).length < 8) return res.status(400).json({ error: "Kata sandi minimal 8 karakter" });
  if ((db.users as User[]).some((u) => u.email.toLowerCase() === String(email).toLowerCase())) {
    return res.status(400).json({ error: "Email sudah terpakai" });
  }
  const finalRole: UserRole = ASSIGNABLE_ROLES.includes(role) ? role : "viewer";
  const newUser: User = {
    id: "usr-" + Date.now(), tenantId: tid, name, email,
    passwordHash: hashPassword(password), role: finalRole, active: true,
    createdAt: new Date().toISOString(),
  };
  db.users.push(newUser);
  pushAudit(db, req, { action: "Create User", details: `Menambahkan pengguna "${name}" (${email}) sebagai ${finalRole}` });
  saveDB(db);
  res.json({ success: true, user: stripUser(newUser) });
});

// Aktifkan manual pendaftar yang belum memasukkan kode OTP — jalan keluar
// bila email verifikasi tidak sampai (SMTP bermasalah, salah ketik). Admin
// yang mengenal orangnya menjadi penjaminnya; dicatat jelas di audit.
app.post("/api/users/:id/approve-registration", requireAuth, requirePerm("settings.manage"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const user = (db.users as User[]).find((u) => u.id === req.params.id && u.tenantId === tid);
  if (!user || !user.registrationStatus) {
    return res.status(404).json({ error: "Pendaftaran tidak ditemukan atau sudah aktif." });
  }
  if (ASSIGNABLE_ROLES.includes(req.body?.role)) user.role = req.body.role;
  user.active = true;
  user.registrationStatus = undefined;
  user.emailOtpHash = undefined;
  user.emailOtpExpiresAt = undefined;
  user.emailOtpAttempts = undefined;
  user.emailOtpSentAt = undefined;
  user.approvedById = req.user!.id;
  user.approvedByName = req.user!.name;
  user.approvedAt = new Date().toISOString();
  pushAudit(db, req, { action: "Aktifkan Pendaftar Manual", details: `Mengaktifkan "${user.name}" (${user.email}) sebagai ${user.role} tanpa verifikasi email (dijamin admin)` });
  saveDB(db);
  if (isEmailConfigured()) {
    const tenant = (db.tenants as any[]).find((t) => t.id === tid);
    const html = emailTemplate({
      title: "Akun Anda sudah aktif",
      bodyHtml: `Halo ${escapeEmailHtml(user.name)},<br><br>Akun Anda untuk <b>${escapeEmailHtml(tenant?.name || "perusahaan Anda")}</b> sudah diaktifkan oleh ${escapeEmailHtml(req.user!.name)}. Sekarang Anda bisa masuk memakai email dan kata sandi yang Anda buat saat mendaftar.`,
      ctaLabel: "Masuk Sekarang",
      ctaUrl: shareBaseUrl(req),
    });
    sendEmail({ to: user.email, subject: "Akun aktif — Smart CLM Enterprise", html })
      .catch((err) => logger.warn({ err }, "Failed to send activation email"));
  }
  res.json({ success: true, user: stripUser(user) });
});

// Hapus pendaftaran yang belum diverifikasi (mis. orang tak dikenal). Akun
// DIHAPUS supaya email itu bisa mendaftar ulang; jejaknya di Audit Trail.
app.post("/api/users/:id/reject-registration", requireAuth, requirePerm("settings.manage"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const user = (db.users as User[]).find((u) => u.id === req.params.id && u.tenantId === tid);
  if (!user || !user.registrationStatus) {
    return res.status(404).json({ error: "Pendaftaran tidak ditemukan atau sudah aktif." });
  }
  db.users = (db.users as User[]).filter((u) => u.id !== user.id);
  pushAudit(db, req, { action: "Hapus Pendaftaran", details: `Menghapus pendaftaran yang belum diverifikasi: "${user.name}" (${user.email})` });
  saveDB(db);
  res.json({ success: true });
});

// Ganti kode pendaftaran perusahaan (admin perusahaan; super_admin boleh untuk
// perusahaan lain lewat tenantId). Terpisah dari kode perusahaan di nomor
// dokumen — mengubahnya TIDAK mengubah penomoran apa pun.
app.put("/api/registration-code", requireAuth, requirePerm("settings.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const tenant = (db.tenants as any[]).find((t) => t.id === tid);
  if (!tenant) return res.status(404).json({ error: "Perusahaan tidak ditemukan." });
  const code = sanitizeRegistrationCode(req.body?.code);
  if (code.length < 3) return res.status(400).json({ error: "Kode pendaftaran minimal 3 karakter (huruf, angka, atau tanda hubung)." });
  const clash = (db.tenants as any[]).find((t) => t.id !== tid && registrationCodeOf(t) === code);
  if (clash) return res.status(400).json({ error: "Kode ini sudah dipakai perusahaan lain. Pilih kode lain." });
  const old = registrationCodeOf(tenant);
  tenant.registrationCode = code;
  pushAudit(db, req, { action: "Ganti Kode Pendaftaran", details: `Kode pendaftaran ${tenant.name} diganti dari ${old} menjadi ${code}` });
  saveDB(db);
  res.json({ success: true, code });
});

app.put("/api/users/:id", requireAuth, requirePerm("settings.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const user = (db.users as User[]).find((u) => u.id === req.params.id && u.tenantId === tid);
  if (!user) return res.status(404).json({ error: "User tidak ditemukan" });
  // Pendaftar yang belum verifikasi hanya bisa diaktifkan lewat Aktifkan/Hapus —
  // supaya jejak "siapa yang mengaktifkan" selalu tercatat.
  if (user.registrationStatus) {
    return res.status(400).json({ error: "Akun ini belum memverifikasi email. Gunakan tombol Aktifkan atau Hapus." });
  }

  // A tenant with zero active admins can no longer manage its own users —
  // that's a support-ticket-only dead end, not just an inconvenience.
  const wouldLoseAdminStatus =
    (typeof req.body.active === "boolean" && !req.body.active && user.role === "admin") ||
    (req.body.role && req.body.role !== "admin" && user.role === "admin");
  if (wouldLoseAdminStatus) {
    const otherActiveAdmins = (db.users as User[]).some(
      (u) => u.tenantId === tid && u.id !== user.id && u.role === "admin" && u.active,
    );
    if (!otherActiveAdmins) {
      return res.status(400).json({ error: "Tidak bisa menonaktifkan/mengubah peran admin terakhir di perusahaan ini." });
    }
  }
  if (req.params.id === req.user!.id && typeof req.body.active === "boolean" && !req.body.active) {
    return res.status(400).json({ error: "Tidak bisa menonaktifkan akun sendiri." });
  }

  if (req.body.name) user.name = req.body.name;
  if (req.body.role && ASSIGNABLE_ROLES.includes(req.body.role)) user.role = req.body.role;
  if (typeof req.body.active === "boolean") user.active = req.body.active;
  if (req.body.newPassword) {
    if (String(req.body.newPassword).length < 8) return res.status(400).json({ error: "Kata sandi minimal 8 karakter" });
    user.passwordHash = hashPassword(req.body.newPassword);
  }
  pushAudit(db, req, { action: "Update User", details: `Memperbarui pengguna "${user.name}"` });
  saveDB(db);
  res.json({ success: true, user: stripUser(user) });
});

// Atur / cabut delegasi persetujuan. Sengaja TIDAK dibatasi role admin: orang
// yang cuti harus bisa menunjuk penggantinya sendiri tanpa menunggu admin.
// Admin tetap boleh mengatur milik orang lain (mis. yang mendadak berhalangan).
app.put("/api/users/:id/delegation", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const user = (db.users as User[]).find((u) => u.id === req.params.id && u.tenantId === tid);
  if (!user) return res.status(404).json({ error: "User tidak ditemukan" });
  const isSelf = req.params.id === req.user!.id;
  const isAdmin = req.user!.role === "admin" || req.user!.role === "super_admin";
  if (!isSelf && !isAdmin) {
    return res.status(403).json({ error: "Hanya bisa mengatur delegasi milik sendiri." });
  }

  // Kirim delegateToId kosong = mencabut delegasi.
  const targetId = String(req.body.delegateToId || "").trim();
  if (!targetId) {
    user.delegateToId = undefined; user.delegateToName = undefined;
    user.delegateFrom = undefined; user.delegateUntil = undefined; user.delegateReason = undefined;
    pushAudit(db, req, { action: "Cabut Delegasi Persetujuan", details: `Mencabut delegasi persetujuan milik "${user.name}"` });
    saveDB(db);
    return res.json({ success: true, user: stripUser(user) });
  }

  if (targetId === user.id) return res.status(400).json({ error: "Tidak bisa mendelegasikan kepada diri sendiri." });
  const target = (db.users as User[]).find((u) => u.id === targetId && u.tenantId === tid);
  if (!target || !target.active) return res.status(400).json({ error: "Pengganti tidak ditemukan atau sedang nonaktif." });
  if (!canBeApprover(target.role)) return res.status(400).json({ error: `${roleLabelOf(target.role)} tidak bisa dijadikan pengganti — perannya tidak berwenang menyetujui.` });

  const from = String(req.body.delegateFrom || "").slice(0, 10);
  const until = String(req.body.delegateUntil || "").slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(until)) {
    return res.status(400).json({ error: "Tanggal mulai dan selesai delegasi wajib diisi." });
  }
  if (until < from) return res.status(400).json({ error: "Tanggal selesai tidak boleh sebelum tanggal mulai." });

  // Delegasi timbal-balik (A→B sementara B→A) membuat keduanya bisa memutuskan
  // atas nama satu sama lain di rentang yang sama — ditolak, bukan diam-diam
  // dibiarkan (aturan "tidak berantai" ada di activeDelegateIdOf).
  if (activeDelegateIdOf(target) === user.id) {
    return res.status(400).json({ error: `${target.name} sedang mendelegasikan persetujuan kepada Anda — delegasi bolak-balik tidak diizinkan.` });
  }

  user.delegateToId = target.id;
  user.delegateToName = target.name;
  user.delegateFrom = from;
  user.delegateUntil = until;
  user.delegateReason = String(req.body.delegateReason || "").slice(0, 200) || undefined;
  pushAudit(db, req, {
    action: "Atur Delegasi Persetujuan",
    details: `Persetujuan milik "${user.name}" didelegasikan ke "${target.name}" pada ${from} s/d ${until}${user.delegateReason ? ` — ${user.delegateReason}` : ""}`,
  });
  pushNotif(db, tid, {
    title: "Anda Ditunjuk Sebagai Pengganti",
    message: `${user.name} menunjuk Anda menyetujui dokumen atas namanya pada ${from} s/d ${until}.`,
    type: "info",
  });
  saveDB(db);
  res.json({ success: true, user: stripUser(user) });
});

app.delete("/api/users/:id", requireAuth, requirePerm("settings.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  if (req.params.id === req.user!.id) return res.status(400).json({ error: "Tidak bisa menghapus akun sendiri" });
  const target = (db.users as User[]).find((u) => u.id === req.params.id && u.tenantId === tid);
  if (!target) return res.status(404).json({ error: "User tidak ditemukan" });
  if (target.role === "admin") {
    const otherActiveAdmins = (db.users as User[]).some(
      (u) => u.tenantId === tid && u.id !== target.id && u.role === "admin" && u.active,
    );
    if (!otherActiveAdmins) {
      return res.status(400).json({ error: "Tidak bisa menghapus admin terakhir di perusahaan ini." });
    }
  }
  db.users = (db.users as User[]).filter((u) => u.id !== req.params.id);
  pushAudit(db, req, { action: "Delete User", details: `Menghapus pengguna "${target.name}"` });
  saveDB(db);
  res.json({ success: true });
});

// ===== TENANT MANAGEMENT (super_admin only) =====
app.get("/api/tenants", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  const db = loadDB();
  // Sertakan platform efektif (termasuk fallback perusahaan bawaan) supaya
  // form Edit Perusahaan menampilkan isi yang sama dengan yang dipakai wizard.
  res.json((db.tenants as any[]).map((t) => ({ ...t, platforms: platformsForTenant(db, t.id), codeEffective: companyCodeOf(t), registrationCodeEffective: registrationCodeOf(t), ttdDigitalConfigured: !!rawSettingsFor(db, t.id).ttdDigital?.dataUrl })));
});

// Daftar perusahaan (Konfigurasi > Kelola Perusahaan) untuk dropdown
// "Perusahaan" di wizard kontrak & token {Company} di nomor dokumen. Semua
// peran boleh baca, tapi HANYA id/nama/kode perusahaan aktif yang dikirim.
app.get("/api/number-companies", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const list = ((db.tenants || []) as any[])
    .filter((t) => t.active !== false)
    // platforms: platform kerja sama MILIK perusahaan ini — dropdown Platform
    // di form mengikuti PT yang dipilih (bukan perusahaan pengguna login).
    .map((t) => ({ id: t.id, name: t.name, code: companyCodeOf(t), platforms: platformsForTenant(db, t.id) }));
  res.json({ companies: list, defaultCompanyId: tenantOf(req) });
});

// Platform kerja sama milik perusahaan pengguna yang sedang login — dipakai
// dropdown "Kerjasama Platform" di wizard kontrak (semua peran boleh baca).
app.get("/api/tenant-platforms", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  res.json({ platforms: platformsForTenant(db, tenantOf(req)) });
});

app.post("/api/tenants", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const { name, branch, adminName, adminEmail, adminPassword } = req.body;
  if (!name || !adminEmail || !adminPassword) {
    return res.status(400).json({ error: "Nama perusahaan, email admin, dan kata sandi admin wajib diisi" });
  }
  if (String(adminPassword).length < 8) return res.status(400).json({ error: "Kata sandi admin minimal 8 karakter" });
  if ((db.users as User[]).some((u) => u.email.toLowerCase() === String(adminEmail).toLowerCase())) {
    return res.status(400).json({ error: "Email admin sudah terpakai" });
  }
  const tid = "t-" + Date.now();
  db.tenants.push({ id: tid, name, branch: branch || "", code: sanitizeCompanyCode(req.body.code) || undefined, active: true, platforms: normalizePlatformList(req.body.platforms), createdAt: new Date().toISOString() });
  const adminUser: User = {
    id: "usr-" + Date.now(), tenantId: tid, name: adminName || "Admin " + name,
    email: adminEmail, passwordHash: hashPassword(adminPassword), role: "admin", active: true,
    createdAt: new Date().toISOString(),
  };
  db.users.push(adminUser);
  // Seed folder kategori & settings default untuk tenant baru
  setCatsFor(db, tid, ["General", "Vendor", "Employment", "Customer", "Legalitas Perusahaan", "NDA", "MOU", "Rental"]);
  setSettingsFor(db, tid, withSettingsDefaults({ companyName: name }));
  pushAudit(db, req, { action: "Create Tenant", details: `Membuat perusahaan baru "${name}" dengan admin ${adminEmail}` });
  saveDB(db);
  // Struktur arsip eksternal standar (kategori, jenis, platform PT) untuk
  // perusahaan baru — idempoten, hanya menambah yang belum ada.
  seedExternalTaxonomy();
  seedEmployeeTaxonomy();
  res.json({ success: true, tenant: db.tenants[db.tenants.length - 1], admin: stripUser(adminUser) });
});

app.put("/api/tenants/:id", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tenant = (db.tenants as any[]).find((t) => t.id === req.params.id);
  if (!tenant) return res.status(404).json({ error: "Tenant tidak ditemukan" });
  if (req.body.name) tenant.name = req.body.name;
  if (req.body.branch !== undefined) tenant.branch = req.body.branch;
  if (typeof req.body.active === "boolean") tenant.active = req.body.active;
  if (Array.isArray(req.body.platforms)) tenant.platforms = normalizePlatformList(req.body.platforms);
  if (req.body.code !== undefined) tenant.code = sanitizeCompanyCode(req.body.code) || undefined;
  pushAudit(db, req, { action: "Update Tenant", details: `Memperbarui perusahaan "${tenant.name}"` });
  saveDB(db);
  res.json({ success: true, tenant });
});

// Set up multer for file uploads — buffered in memory, then handed to
// storage.ts which persists to cloud object storage (if STORAGE_* env vars
// are configured) or local disk (uploads/) otherwise. See storage.ts for the
// honest-degradation rationale.
// Vercel's function filesystem is read-only outside /tmp — creating this
// eagerly at module load would crash the whole app on import there. It's
// only actually needed when a file falls back to local disk (see
// storage.ts), so failing here is non-fatal: just log and move on.
const uploadDir = path.join(process.cwd(), 'uploads');
try {
  if (!fs.existsSync(uploadDir)) {
    fs.mkdirSync(uploadDir, { recursive: true });
  }
} catch (err) {
  logger.warn({ err }, "Could not create local uploads/ directory (read-only filesystem, e.g. Vercel) — local file fallback will be unavailable");
}
// Contract documents are scans/PDFs, not arbitrary files — restrict type and
// size so upload can't be used to plant executables or exhaust disk space.
const ALLOWED_UPLOAD_MIME = new Set(["application/pdf", "image/jpeg", "image/png"]);
const MAX_UPLOAD_BYTES = 10 * 1024 * 1024; // 10MB
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_UPLOAD_BYTES }, // 10MB — cukup untuk scan kontrak, cegah abuse
  fileFilter: (req, file, cb) => {
    if (ALLOWED_UPLOAD_MIME.has(file.mimetype)) cb(null, true);
    else cb(new Error("Tipe berkas tidak didukung. Hanya PDF, JPG, atau PNG."));
  },
})
// Instance TERPISAH & lebih longgar khusus lampiran DCS (Word/PDF) — TIDAK
// melebarkan `ALLOWED_UPLOAD_MIME` global (yang dipakai upload dokumen utama
// PDF/JPG/PNG), supaya blast radius menerima .docx tetap sesempit mungkin.
const ALLOWED_LAMPIRAN_MIME = new Set([
  "application/pdf",
  "application/msword",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
]);
const uploadLampiran = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_UPLOAD_BYTES },
  fileFilter: (req, file, cb) => {
    if (ALLOWED_LAMPIRAN_MIME.has(file.mimetype)) cb(null, true);
    else cb(new Error("Tipe berkas tidak didukung. Hanya PDF atau Word (.doc/.docx)."));
  },
});
// Lampiran Pekerjaan Legal (form eksternal & upload internal) — sesuai brief:
// PDF, DOC, DOCX, XLS/XLSX, JPG, PNG, maksimal 10MB. Instance terpisah dari
// upload/uploadLampiran di atas supaya daftar mime masing-masing fitur tetap
// sesempit kebutuhannya sendiri.
const ALLOWED_LEGAL_JOB_MIME = new Set([
  "application/pdf",
  "application/msword",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  "application/vnd.ms-excel",
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  "image/jpeg",
  "image/png",
]);
const uploadLegalDoc = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_UPLOAD_BYTES },
  fileFilter: (req, file, cb) => {
    if (ALLOWED_LEGAL_JOB_MIME.has(file.mimetype)) cb(null, true);
    else cb(new Error("Tipe berkas tidak didukung. Hanya PDF, DOC, DOCX, XLS, XLSX, JPG, atau PNG."));
  },
});
// Dokumen kontrak UTAMA hasil "Upload Dokumen" — dokumen kerja sama nyata
// datang sebagai PDF atau Word (.docx/.doc), bukan cuma PDF/scan. Instance
// terpisah (seperti uploadLampiran) supaya `upload` global tetap sempit.
// Browser kadang mengirim .docx sbg application/octet-stream, jadi ekstensi
// ikut diterima di sini; isi berkasnya tetap diverifikasi via magic bytes
// (sniffFormat) di handler — nama/mime dari klien tidak dipercaya buta.
const ALLOWED_CONTRACT_DOC_MIME = new Set([
  "application/pdf",
  "application/msword",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  "image/jpeg",
  "image/png",
]);
const uploadContractDoc = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_UPLOAD_BYTES },
  fileFilter: (req, file, cb) => {
    const okExt = /\.(pdf|docx?|jpe?g|png)$/i.test(file.originalname || "");
    if (ALLOWED_CONTRACT_DOC_MIME.has(file.mimetype) || (file.mimetype === "application/octet-stream" && okExt)) cb(null, true);
    else cb(new Error("Tipe berkas tidak didukung. Hanya PDF, Word (.docx/.doc), JPG, atau PNG."));
  },
});
function uploadFileKey(originalname: string): string {
  const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
  return `file-${uniqueSuffix}${path.extname(originalname)}`;
}

// Serve locally-stored uploads statically (no-op for files actually persisted
// to cloud storage — those are fetched straight from the bucket/CDN URL).
app.use('/uploads', express.static(uploadDir));
// Berkas yang TIDAK ada di disk (mis. disk platform bersifat sementara) jangan
// jatuh ke fallback SPA (app.get("*all") -> index.html), karena itu membuat
// link berkas malah membuka aplikasi (halaman default Monitoring Kontrak).
app.use('/uploads', (_req, res) => {
  res.status(404).json({ error: "Berkas tidak ditemukan di server." });
});

// ai, isGeminiConfigured, parseAiJson, aiErrorResponse now live in
// ai-client.ts (extracted so dcs/routes.ts can use the same Gemini client
// without a circular import — server.ts already imports dcs/routes.ts).
// Applied ahead of every /api/ai/* route: fails fast with a clear message
// instead of each of the 10+ handlers below needing its own pre-flight check.
app.use("/api/ai/", (req, res, next) => {
  // Asisten Hukum boleh jalan lewat model lokal tanpa Gemini; endpoint status selalu boleh.
  if (req.path.startsWith("/lawyer-assistant") && (req.path.endsWith("/status") || process.env.LEGAL_LLM_URL)) return next();
  if (!isGeminiConfigured()) {
    return res.status(503).json({ error: "Fitur AI belum tersedia — GEMINI_API_KEY belum dikonfigurasi di server. Hubungi admin." });
  }
  next();
});


// Initial Seed Data for Clause Library
const defaultClauses: Clause[] = [
  {
    id: "cls-1",
    title: "Definisi & Penafsiran",
    content: "Kecuali ditentukan lain dalam Perjanjian ini, seluruh istilah yang didefinisikan dalam Perjanjian ini memiliki arti sebagaimana tercantum dalam UU Hukum Perdata Indonesia dan peraturan terkait lainnya yang berlaku di Republik Indonesia.",
    category: "General",
    tags: ["Definisi", "Umum"],
    isMandatory: true,
    isProtected: true,
    version: 1
  },
  {
    id: "cls-2",
    title: "Ruang Lingkup Pekerjaan",
    content: "Pihak Kedua sepakat untuk menyediakan jasa dan melakukan pekerjaan sesuai spesifikasi teknis, standar kualitas, dan jangka waktu yang disepakati sebagaimana tercantum dalam Lampiran A Perjanjian ini.",
    category: "Vendor",
    tags: ["Pekerjaan", "SLA"],
    isMandatory: true,
    isProtected: false,
    version: 1
  },
  {
    id: "cls-3",
    title: "Nilai Kontrak & Pembayaran",
    content: "Nilai Kontrak yang disepakati adalah sebesar {{ContractValue}} {{Currency}} belum termasuk PPN yang berlaku. Pembayaran dilakukan secara bertahap dalam jangka waktu {{PaymentTerm}} hari kalender setelah invoice resmi dan berita acara serah terima (BAST) diterima dengan lengkap oleh Pihak Kesatu.",
    category: "Vendor",
    tags: ["Keuangan", "Pembayaran"],
    isMandatory: true,
    isProtected: false,
    version: 1
  },
  {
    id: "cls-4",
    title: "Force Majeure (Keadaan Memaksa)",
    content: "Keadaan Memaksa adalah peristiwa di luar kendali wajar para pihak, termasuk namun tidak terbatas pada bencana alam (gempa bumi, banjir, topan), perang, pemberontakan, huru-hara, epidemi, tindakan pemerintah di bidang moneter, atau pemogokan umum yang secara langsung menghalangi pelaksanaan Perjanjian ini. Pihak yang mengalami Force Majeure wajib memberitahukan secara tertulis dalam waktu 3 (tiga) hari kerja sejak terjadinya peristiwa.",
    category: "General",
    tags: ["Force Majeure", "Kepatuhan"],
    isMandatory: true,
    isProtected: true,
    version: 1
  },
  {
    id: "cls-5",
    title: "Kerahasiaan Informasi (Non-Disclosure)",
    content: "Masing-masing pihak sepakat untuk menjaga kerahasiaan seluruh data, informasi bisnis, teknologi, formula, rahasia dagang, atau data karyawan yang diperoleh dari pihak lainnya selama pelaksanaan Perjanjian ini. Kewajiban kerahasiaan ini tetap berlaku selama 5 (lima) tahun setelah Perjanjian ini berakhir.",
    category: "NDA",
    tags: ["Confidentiality", "NDA"],
    isMandatory: false,
    isProtected: false,
    version: 1
  },
  {
    id: "cls-6",
    title: "Penyelesaian Sengketa & Domisili Hukum",
    content: "Setiap perselisihan yang timbul dari Perjanjian ini akan diselesaikan secara musyawarah untuk mufakat. Apabila perselisihan tidak dapat diselesaikan dalam waktu 30 (tiga puluh) hari kalender, maka para pihak sepakat untuk menyelesaikan sengketa melalui Badan Arbitrase Nasional Indonesia (BANI) atau Pengadilan Negeri Jakarta Pusat.",
    category: "General",
    tags: ["Hukum", "Sengketa"],
    isMandatory: true,
    isProtected: true,
    version: 1
  },
  {
    id: "cls-7",
    title: "Masa Percobaan (Probation Period)",
    content: "Karyawan wajib menjalani masa percobaan selama 3 (tiga) bulan terhitung sejak tanggal mulai bekerja. Selama masa percobaan, masing-masing pihak berhak memutuskan hubungan kerja dengan pemberitahuan tertulis 7 (tujuh) hari kerja sebelumnya tanpa kewajiban pemberian pesangon.",
    category: "Employment",
    tags: ["HR", "Employment"],
    isMandatory: false,
    isProtected: false,
    version: 1
  },
  {
    id: "cls-8",
    title: "Ganti Rugi & Penalti Pelanggaran",
    content: "Apabila Pihak Kedua melakukan kelalaian atau pelanggaran terhadap ketentuan Perjanjian ini yang menyebabkan kerugian material pada Pihak Kesatu, Pihak Kedua wajib mengganti kerugian tersebut sebesar maksimal nilai kontrak ini atau denda keterlambatan sebesar 0.1% per hari dari nilai sisa pekerjaan.",
    category: "Vendor",
    tags: ["Penalti", "Ganti Rugi"],
    isMandatory: false,
    isProtected: false,
    version: 1
  }
];

// Initial Seed Data for Variables
const defaultVariables: Variable[] = [
  { key: "CompanyName", label: "Nama Perusahaan (Pihak 1)", type: "string", description: "Nama entitas perusahaan kita" },
  { key: "VendorName", label: "Nama Vendor / Pihak 2", type: "string", description: "Nama pihak rekanan atau vendor" },
  { key: "EmployeeName", label: "Nama Karyawan", type: "string", description: "Nama lengkap karyawan yang dikontrak" },
  { key: "Position", label: "Jabatan", type: "string", description: "Posisi jabatan kerja" },
  { key: "Salary", label: "Gaji Bulanan", type: "number", description: "Nilai nominal gaji bulanan karyawan" },
  { key: "StartDate", label: "Tanggal Mulai Kontrak", type: "date", description: "Tanggal mulai berlakunya kontrak" },
  { key: "EndDate", label: "Tanggal Berakhir Kontrak", type: "date", description: "Tanggal berakhirnya kontrak" },
  { key: "ContractValue", label: "Nilai Kontrak", type: "number", description: "Total nilai kontrak kerja sama" },
  { key: "Currency", label: "Mata Uang", type: "string", description: "Mata uang pembayaran (IDR, USD, dll)", defaultValue: "IDR" },
  { key: "PaymentTerm", label: "Termin Pembayaran (Hari)", type: "number", description: "Batas waktu pelunasan invoice setelah BAST", defaultValue: "30" },
  { key: "Address", label: "Alamat Lengkap Pihak 2", type: "string", description: "Alamat tempat tinggal / domisili hukum pihak kedua" }
];

// Initial Seed Data for Templates
const defaultTemplates: Template[] = [
  {
    id: "tmp-1",
    name: "Kontrak Kerja PKWT Karyawan",
    description: "Template standar Perjanjian Kerja Waktu Tertentu (PKWT) untuk karyawan kontrak sesuai UU Cipta Kerja.",
    category: "Employment",
    clauseIds: ["cls-1", "cls-2", "cls-7", "cls-6"],
    requiredVariables: ["CompanyName", "EmployeeName", "Position", "Salary", "StartDate", "EndDate", "Address"],
    parties: ["Pihak Pertama (Perusahaan)", "Pihak Kedua (Karyawan)"]
  },
  {
    id: "tmp-2",
    name: "Perjanjian Kerjasama Vendor & Jasa (SLA)",
    description: "Template komprehensif untuk pengadaan barang/jasa vendor IT, logistik, atau maintenance GA.",
    category: "Vendor",
    clauseIds: ["cls-1", "cls-2", "cls-3", "cls-4", "cls-5", "cls-8", "cls-6"],
    requiredVariables: ["CompanyName", "VendorName", "ContractValue", "Currency", "PaymentTerm", "StartDate", "EndDate", "Address"],
    parties: ["Pihak Pertama (Perusahaan)", "Pihak Kedua (Vendor/Mitra)"]
  },
  {
    id: "tmp-3",
    name: "Non-Disclosure Agreement (NDA)",
    description: "Template perjanjian kerahasiaan informasi bisnis untuk mitra strategis, calon karyawan, atau investor.",
    category: "NDA",
    clauseIds: ["cls-1", "cls-5", "cls-6"],
    requiredVariables: ["CompanyName", "VendorName", "StartDate", "EndDate", "Address"],
    parties: ["Pihak Pertama (Disclosing Party)", "Pihak Kedua (Receiving Party)"]
  }
];

// Initial Integrated Module Data for Sync Simulation
const initialEmployees: EmployeeData[] = [
  { id: "EMP001", name: "Budi Santoso", position: "GA Supervisor", department: "General Affair", salary: 8500000, startDate: "2026-07-01" },
  { id: "EMP002", name: "Siti Rahma", position: "Legal Counsel", department: "Corporate Legal", salary: 12000000, startDate: "2026-08-15" },
  { id: "EMP003", name: "Dewi Lestari", position: "Finance Analyst", department: "Finance & Accounting", salary: 7500000, startDate: "2026-09-01" }
];

const initialVendors: VendorData[] = [
  { id: "VND001", name: "CV Solusi Bersama Abadi", picName: "Joko Susilo", email: "joko@solusibersama.com", npwp: "01.234.567.8-901.000", address: "Jl. Sudirman No. 45, Jakarta Selatan" },
  { id: "VND002", name: "PT Wahana Logistik Indonesia", picName: "Rian Hidayat", email: "rian@wahanalogistics.co.id", npwp: "02.456.789.0-123.000", address: "Kawasan Industri MM2100, Bekasi" },
  { id: "VND003", name: "PT Global Cleaning Service", picName: "Megawati", email: "mega@globalcleaning.co.id", npwp: "03.789.123.4-567.000", address: "Ruko Gading Serpong, Tangerang" }
];

// Format nomor kontrak:
//  - REFERENCE_DEFAULT_MASK: default baru gaya penomoran surat Indonesia
//    (urut/kode-jenis/kode-tambahan/bulan-romawi/tahun).
//  - LEGACY_DEFAULT_MASK: default LAMA — diperlakukan sebagai "belum dikustom",
//    jadi otomatis di-upgrade ke default baru (lihat withSettingsDefaults).
//    Mask yang benar-benar dikustom tenant TIDAK diubah.
//  - PREVIOUS_REFERENCE_MASK: default sebelum segmen {Platform} ditambahkan —
//    juga dianggap "belum dikustom" dan di-upgrade otomatis.
const REFERENCE_DEFAULT_MASK = "{Sequence:3}/{DocTypeCode}/{Platform}/{Codes}/{MonthRoman}/{Year}";
const PREVIOUS_REFERENCE_MASK = "{Sequence:3}/{DocTypeCode}/{Codes}/{MonthRoman}/{Year}";
const LEGACY_DEFAULT_MASK = "{Prefix}-{Year}-{Sequence:4}";
// Format bawaan jenis Addendum — versi lama (tanpa {Platform}) di-upgrade
// otomatis, sama seperti default mask di atas.
const ADDENDUM_DEFAULT_MASK = "ADD-{Sequence:3}/{Platform}/{Year}";
const PREVIOUS_ADDENDUM_MASK = "ADD-{Sequence:3}/{Year}";

// Platform kerja sama (Asmat, Tiketux, dst) → segmen {Platform} pada nomor.
// Ditulis lengkap huruf besar; spasi & "/" diganti "-" supaya tidak memecah
// pemisah segmen nomor. Kosong = kontrak tidak terkait platform → segmen
// dibuang otomatis oleh renderMask.
function platformCode(name: string | undefined): string {
  // Keterangan dalam kurung tidak ikut nomor: "PP (Program Promosi)" → PP.
  const base = String(name || "").replace(/\s*\(.*\)\s*$/, "").trim() || String(name || "");
  return base.trim().toUpperCase().replace(/[\s\/]+/g, "-").replace(/[^A-Z0-9\-]/g, "");
}

// Daftar platform dari request (Kelola Perusahaan) → array nama unik, rapi.
function normalizePlatformList(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const out: string[] = [];
  for (const v of raw) {
    const name = String(v ?? "").trim().slice(0, 50);
    if (name && platformCode(name) && !out.some((x) => x.toLowerCase() === name.toLowerCase())) out.push(name);
  }
  return out.slice(0, 30);
}

// Platform kerja sama milik sebuah perusahaan (tenant.platforms). Perusahaan
// bawaan (DEFAULT_TENANT_ID) yang tersimpan sebelum field ini ada otomatis
// dapat Asmat & Tiketux; perusahaan lain mulai kosong sampai diisi di
// Konfigurasi > Kelola Perusahaan.
function platformsForTenant(db: any, tid: string): string[] {
  const tenant = ((db.tenants || []) as any[]).find((t) => t.id === tid);
  if (tenant && Array.isArray(tenant.platforms)) return normalizePlatformList(tenant.platforms);
  return tid === DEFAULT_TENANT_ID ? ["Asmat", "Tiketux"] : [];
}

// Kode perusahaan untuk token {Company} di nomor dokumen, mis. "PT TBK" → TBK.
// Pakai tenant.code (diisi di Kelola Perusahaan) bila ada; kalau kosong,
// turunkan dari nama: buang bentuk badan usaha (PT/CV/Tbk/...), lalu satu kata
// → kata itu sendiri, beberapa kata → huruf awal (PT Semesta Digital → SD).
// Bentuk badan usaha dibuang bertahap (awalan PT/CV/..., lalu akhiran Tbk/
// Persero) — tapi tidak pernah sampai nama habis, jadi "PT TBK" → TBK.
const COMPANY_PREFIX_FORMS = new Set(["PT", "CV", "UD", "PERUM", "KOPERASI", "FIRMA", "FA", "YAYASAN"]);
const COMPANY_SUFFIX_FORMS = new Set(["TBK", "PERSERO"]);
function sanitizeCompanyCode(raw: unknown): string {
  return String(raw ?? "").trim().toUpperCase().replace(/[\s\/]+/g, "-").replace(/[^A-Z0-9\-]/g, "").slice(0, 12);
}
function deriveCompanyCode(name: string): string {
  let words = String(name || "").split(/[^A-Za-z0-9]+/).filter(Boolean);
  const strip = (forms: Set<string>) => {
    const rest = words.filter((w) => !forms.has(w.toUpperCase()));
    if (rest.length) words = rest;
  };
  strip(COMPANY_PREFIX_FORMS);
  strip(COMPANY_SUFFIX_FORMS);
  if (words.length === 0) return "";
  if (words.length === 1) return sanitizeCompanyCode(words[0]).slice(0, 10);
  return sanitizeCompanyCode(words.slice(0, 5).map((w) => w[0]).join(""));
}
function companyCodeOf(tenant: any): string {
  return sanitizeCompanyCode(tenant?.code) || deriveCompanyCode(tenant?.name || "");
}
// Perusahaan pilihan form kontrak (dropdown "Perusahaan") → { id, name, code }.
// Hanya perusahaan AKTIF yang sah; id kosong/tak dikenal → null.
function resolveNumberCompany(db: any, companyId: unknown): { id: string; name: string; code: string } | null {
  const id = String(companyId ?? "").trim();
  if (!id) return null;
  const t = ((db.tenants || []) as any[]).find((x) => x.id === id && x.active !== false);
  return t ? { id: t.id, name: t.name, code: companyCodeOf(t) } : null;
}

// Validasi platform kontrak: harus terdaftar pada PT terpilih (atau PT
// pengguna bila PT tidak dipilih), kecuali diisi manual via "Lainnya".
function validateContractPlatform(db: any, tid: string, companyId: string | undefined, platform: string, custom: boolean): string | null {
  if (!platform || custom) return null;
  const allowed = platformsForTenant(db, companyId || tid);
  if (allowed.some((p) => p.toLowerCase() === platform.toLowerCase())) return null;
  return `Platform "${platform}" tidak terdaftar untuk perusahaan ini (Konfigurasi > Kelola Perusahaan). Pilih "Lainnya" untuk mengisi manual.`;
}

// Platform berlaku untuk SEMUA jenis dokumen, termasuk yang format nomornya
// sudah dikustom tenant tanpa token {Platform}. Kalau mask belum memuatnya,
// sisipkan segmen {Platform} tepat setelah kode jenis ({DocTypeCode} /
// {Prefix}); kalau tak ada, sebelum bulan/tahun; paling akhir di ujung.
// Token kosong (platform tidak dipilih) tetap dibuang renderMask, jadi mask
// tanpa platform menghasilkan nomor yang sama persis seperti sebelumnya.
function ensurePlatformToken(mask: string): string {
  if (/\{Platform\}/.test(mask)) return mask;
  for (const anchor of ["{DocTypeCode}", "{Prefix}"]) {
    const i = mask.indexOf(anchor);
    if (i >= 0) return mask.slice(0, i + anchor.length) + "/{Platform}" + mask.slice(i + anchor.length);
  }
  for (const anchor of ["{MonthRoman}", "{Month}", "{Year}"]) {
    const i = mask.indexOf(anchor);
    if (i >= 0) return mask.slice(0, i) + "{Platform}/" + mask.slice(i);
  }
  return mask + "/{Platform}";
}

function createDefaultDB() {
  return {
    clauses: defaultClauses,
    variables: defaultVariables,
    templates: defaultTemplates,
    clauseCategories: ["General", "Vendor", "Employment", "Customer", "Legalitas Perusahaan", "NDA", "MOU", "Rental"],
    contracts: [
      {
        id: "ctr-0",
        tenantId: "t-01",
        templateId: "tmp-2",
        contractNumber: "GA-VND-2025-0014",
        title: "Perjanjian Sewa AC & Perawatan Gedung (Tahun Lalu)",
        category: "Vendor",
        party1Name: "PT Semesta Digital Terpadu",
        party2Name: "CV Solusi Bersama Abadi",
        party2Type: "Vendor",
        parties: [
          { role: "Pihak Pertama (Perusahaan)", name: "PT Semesta Digital Terpadu", type: "Company" },
          { role: "Pihak Kedua (Vendor/Mitra)", name: "CV Solusi Bersama Abadi", type: "Vendor" }
        ],
        startDate: "2025-07-01",
        endDate: "2025-12-31",
        contractValue: 40000000,
        currency: "IDR",
        status: "Archived",
        reminderDaysBefore: 30,
        isAutoRenew: false,
        variables: {
          CompanyName: "PT Semesta Digital Terpadu",
          VendorName: "CV Solusi Bersama Abadi",
          ContractValue: "40000000",
          Currency: "IDR",
          PaymentTerm: "30",
          StartDate: "2025-07-01",
          EndDate: "2025-12-31",
          Address: "Jl. Sudirman No. 45, Jakarta Selatan"
        },
        clauses: [
          { id: "cls-1", title: "Definisi & Penafsiran", content: "Kecuali ditentukan lain dalam Perjanjian ini, seluruh istilah yang didefinisikan dalam Perjanjian ini memiliki arti sebagaimana tercantum dalam UU Hukum Perdata Indonesia.", order: 1 },
          { id: "cls-2", title: "Ruang Lingkup Pekerjaan", content: "Pihak Kedua sepakat untuk menyediakan jasa perawatan AC berkala sebanyak 1 kali sebulan untuk Gedung Lantai 1-4 PT Semesta Digital Terpadu.", order: 2 },
          { id: "cls-3", title: "Nilai Kontrak & Pembayaran", content: "Nilai Kontrak yang disepakati adalah sebesar 40000000 IDR belum termasuk PPN. Pembayaran dilakukan secara bertahap dalam jangka waktu 30 hari kalender setelah invoice diterima.", order: 3 },
          { id: "cls-4", title: "Force Majeure (Keadaan Memaksa)", content: "Keadaan Memaksa adalah peristiwa di luar kendali wajar para pihak, termasuk bencana alam dan huru-hara.", order: 4 },
        ],
        createdAt: "2025-06-24T08:30:00Z",
        updatedAt: "2025-12-31T23:59:00Z"
      },
      {
        id: "ctr-1",
        tenantId: "t-01",
        templateId: "tmp-2",
        contractNumber: "GA-VND-2026-0001",
        title: "Perjanjian Sewa AC & Perawatan Gedung",
        category: "Vendor",
        party1Name: "PT Semesta Digital Terpadu",
        party2Name: "CV Solusi Bersama Abadi",
        party2Type: "Vendor",
        parties: [
          { role: "Pihak Pertama (Perusahaan)", name: "PT Semesta Digital Terpadu", type: "Company" },
          { role: "Pihak Kedua (Vendor/Mitra)", name: "CV Solusi Bersama Abadi", type: "Vendor" }
        ],
        startDate: "2026-07-01",
        endDate: "2026-12-31",
        contractValue: 45000000,
        currency: "IDR",
        status: "Aktif",
        reminderDaysBefore: 30,
        isAutoRenew: true,
        variables: {
          CompanyName: "PT Semesta Digital Terpadu",
          VendorName: "CV Solusi Bersama Abadi",
          ContractValue: "45000000",
          Currency: "IDR",
          PaymentTerm: "14",
          StartDate: "2026-07-01",
          EndDate: "2026-12-31",
          Address: "Jl. Sudirman No. 45, Jakarta Selatan"
        },
        clauses: [
          { id: "cls-1", title: "Definisi & Penafsiran", content: "Kecuali ditentukan lain dalam Perjanjian ini, seluruh istilah yang didefinisikan dalam Perjanjian ini memiliki arti sebagaimana tercantum dalam UU Hukum Perdata Indonesia.", order: 1 },
          { id: "cls-2", title: "Ruang Lingkup Pekerjaan", content: "Pihak Kedua sepakat untuk menyediakan jasa perawatan AC berkala sebanyak 2 kali sebulan untuk Gedung Lantai 1-4 PT Semesta Digital Terpadu.", order: 2 },
          { id: "cls-3", title: "Nilai Kontrak & Pembayaran", content: "Nilai Kontrak yang disepakati adalah sebesar 45000000 IDR belum termasuk PPN. Pembayaran dilakukan secara bertahap dalam jangka waktu 14 hari kalender setelah invoice diterima.", order: 3 },
          { id: "cls-4", title: "Force Majeure (Keadaan Memaksa)", content: "Keadaan Memaksa adalah peristiwa di luar kendali wajar para pihak, termasuk bencana alam, perang, pandemi nasional.", order: 4 },
          { id: "cls-5", title: "Kerahasiaan Informasi (Non-Disclosure)", content: "Masing-masing pihak sepakat untuk menjaga kerahasiaan seluruh data perusahaan yang diperoleh selama pelaksanaan perawatan.", order: 5 }
        ],
        createdAt: "2026-06-24T08:30:00Z",
        updatedAt: "2026-06-25T11:30:00Z"
      },
      {
        id: "ctr-2",
        tenantId: "t-01",
        templateId: "tmp-1",
        contractNumber: "HR-PKWT-2026-0002",
        title: "Kontrak Kerja PKWT - Roni Ardiansyah",
        category: "Employment",
        party1Name: "PT Semesta Digital Terpadu",
        party2Name: "Roni Ardiansyah",
        party2Type: "Employee",
        parties: [
          { role: "Pihak Pertama (Perusahaan)", name: "PT Semesta Digital Terpadu", type: "Company" },
          { role: "Pihak Kedua (Karyawan)", name: "Roni Ardiansyah", type: "Employee" }
        ],
        startDate: "2026-07-01",
        endDate: "2026-09-30", // Expiry dalam 3 bulan
        contractValue: 24000000,
        currency: "IDR",
        status: "Draft",
        reminderDaysBefore: 14,
        isAutoRenew: false,
        variables: {
          CompanyName: "PT Semesta Digital Terpadu",
          EmployeeName: "Roni Ardiansyah",
          Position: "GA Staff Support",
          Salary: "8000000",
          StartDate: "2026-07-01",
          EndDate: "2026-09-30",
          Address: "Jl. Tebet Timur Dalam No. 12, Jakarta Selatan"
        },
        clauses: [
          { id: "cls-1", title: "Definisi & Penafsiran", content: "Kecuali ditentukan lain dalam Perjanjian ini, seluruh istilah memiliki arti sesuai UU Ketenagakerjaan.", order: 1 },
          { id: "cls-2", title: "Ruang Lingkup Pekerjaan", content: "Pihak Kedua bertugas sebagai GA Staff Support yang bertanggung jawab atas inventarisasi aset kantor.", order: 2 },
          { id: "cls-7", title: "Masa Percobaan (Probation Period)", content: "Karyawan wajib menjalani masa percobaan selama 3 bulan.", order: 3 },
          { id: "cls-6", title: "Penyelesaian Sengketa", content: "Sengketa diselesaikan melalui Pengadilan Hubungan Industrial.", order: 4 }
        ],
        createdAt: "2026-06-29T09:00:00Z",
        updatedAt: "2026-06-29T10:00:00Z"
      }
    ],
    versions: [],
    audits: [
      { id: "aud-1", contractId: "ctr-1", contractNumber: "GA-VND-2026-0001", userId: "u-1", userName: "Ahmad GA", userRole: "Staff GA", action: "Create Contract", details: "Membuat draft kontrak sewa AC", timestamp: "2026-06-24T08:30:00Z", ipAddress: "192.168.1.10" },
      { id: "aud-2", contractId: "ctr-1", contractNumber: "GA-VND-2026-0001", userId: "u-2", userName: "Budi Santoso", userRole: "GA Supervisor", action: "Activate Contract", details: "Mengaktifkan kontrak sewa AC", timestamp: "2026-06-24T14:30:00Z", ipAddress: "192.168.1.12" }
    ],
    notifications: [
      { id: "not-1", title: "Draft Kontrak", message: "Kontrak HR-PKWT-2026-0002 masih draft — aktifkan setelah final.", type: "warning", createdAt: "2026-06-29T10:00:00Z", read: false, contractId: "ctr-2" }
    ],
    employees: initialEmployees,
    vendors: initialVendors,
    budgets: [],
    settings: defaultSettings()
  };
}

// Global app configuration (dynamic, editable via Konfigurasi page)
function defaultSettings() {
  return {
    // Hak akses menu sidebar per role (RBAC) — dikonfigurasi lewat UI
    // (Konfigurasi > Hak Akses), BUKAN hardcode di kode, supaya admin bisa
    // ubah kapan saja tanpa deploy ulang. Key = UserRole, value = daftar id
    // menu yang BOLEH diakses (lihat MENU_ITEMS di src/App.tsx untuk daftar
    // id-nya). Role yang TIDAK ADA sebagai key di sini = akses PENUH ke semua
    // menu (kondisi "belum pernah diatur" — floor default aman untuk tenant
    // lama yang upgrade, tidak ada yang mendadak terkunci keluar dari
    // fiturnya sendiri). super_admin SELALU penuh, tidak pernah dibatasi
    // config ini (lihat canAccessMenu di src/App.tsx).
    rolePermissions: {} as Record<string, string[]>,
    // Matriks hak akses AKSI per role (hapus/pindah dokumen, upload TTD, dll) —
    // key = id izin (PERMISSIONS di src/roles.ts), value = role yang BOLEH.
    // Izin yang tidak ada di sini memakai default dari registry.
    actionPermissions: {} as Record<string, string[]>,
    // Akses per FOLDER (kategori) di halaman "Arsip Dokumen Kontrak" — beda
    // level dgn rolePermissions di atas (itu per MENU/halaman; ini per
    // folder DI DALAM satu halaman itu). Konvensi sama: role tidak ada di
    // sini/array kosong = akses penuh ke semua folder (default aman).
    folderPermissions: {} as Record<string, string[]>,
    // Sengaja kosong (bukan nama perusahaan contoh) — ini floor default yang
    // dipakai withSettingsDefaults() untuk SETIAP tenant yang belum pernah
    // menyimpan pengaturannya sendiri, jadi tenant baru tidak pernah mewarisi
    // identitas tenant demo secara diam-diam. Tenant demo (t-01) punya
    // companyName tersimpan eksplisit di data-nya sendiri, tidak bergantung
    // pada default ini.
    // Batas wajar sebuah langkah approval menggantung, dalam hari kerja
    // kalender. Dipakai untuk menandai keterlambatan di UI dan memicu
    // notifikasi eskalasi. 0 = fitur SLA dimatikan.
    approvalSlaDays: 3,
    companyName: "",
    companyRepresentative: "",
    companyRepresentativeTitle: "",
    companyAddress: "",
    // Kop surat (letterhead) untuk dokumen DCS bergaya "memo"/"kebijakan" —
    // companyLogoKey adalah storage key (bukan URL publik), dipakai
    // dcs/routes.ts untuk fetchFile() saat compose; URL saja tidak cukup
    // kalau cloud storage memakai signed/CDN URL yang tak bisa di-fetch balik.
    companyLogoUrl: "",
    companyLogoKey: "",
    companyLogoMimeType: "",
    // Margin halaman PDF dokumen DCS (mm). Kiri sengaja lebih besar untuk
    // ruang penjilidan, praktik umum SOP. Dipakai dcs/pdf-compose.ts (dikonversi
    // ke points). Bisa diubah per perusahaan di Konfigurasi > DCS.
    dcsPageMargins: { top: 20, right: 18, bottom: 18, left: 25 },
    // Margin halaman PDF KONTRAK (mm) — dipakai sebagai padding pada preview
    // yang di-screenshot (html2canvas) oleh generateContractPdf di App.tsx.
    // Terpisah dari dcsPageMargins karena beda mesin render (kontrak = screenshot
    // preview, DCS = digambar langsung lewat pdf-lib). Default 40/30/30/40mm
    // = gaya margin dokumen resmi Indonesia umum (atas 4cm, kiri 4cm, kanan &
    // bawah 3cm). Bisa diubah per perusahaan di Konfigurasi > Master Data.
    contractPageMargins: { top: 30, right: 30, bottom: 30, left: 30 },
    // Watermark (CONTROLLED/UNCONTROLLED) pada PDF KONTRAK — OPSIONAL, default
    // MATI (tidak mandatory utk kontrak & karyawan). DCS TETAP wajib watermark
    // by sistem (reactive watermark modul DCS, tidak dipengaruhi setelan ini).
    contractWatermark: false,
    reminderDefaults: [7, 14, 30, 60, 90],
    // Master data dropdown yang sebelumnya hardcoded di frontend — sekarang
    // dikonfigurasi per tenant lewat Konfigurasi > Master Data. Bentuknya
    // sengaja sederhana (array string / record) supaya gampang diedit di UI.
    masterData: {
      // Master Mitra/Operator (pilihan di form klasifikasi dokumen eksternal; BUKAN
      // level folder arsip). Seed dari operatorDefaults.ts.
      operatorGroups: DEFAULT_OPERATOR_GROUPS,
      // Jenis kontrak/dokumen. `categories` membatasi jenis ini muncul hanya
      // saat kategori tsb dipilih di form (kosong = berlaku semua kategori).
      // `id` stabil dipakai sebagai kunci defaultTemplateId/numberMask (lihat
      // withSettingsDefaults) — tidak berubah walau `name` diedit tenant.
      // `defaultTemplateId`: template yang otomatis diterapkan saat jenis ini
      // dipilih di wizard buat-kontrak. `numberMask`: override format nomor
      // token (lihat generateContractNumber) khusus jenis ini; kosong =
      // pakai masterData.defaultNumberMask.
      // `code`: kode singkat jenis (token {DocTypeCode} di nomor). `extraCodes`:
      // segmen kode tambahan dinamis per jenis (Divisi/Entitas/dll → {Codes}).
      docTypes: [
        { id: "dt-perjanjian-kerjasama", name: "Perjanjian Kerjasama", code: "PKS", extraCodes: [] as { label: string; value: string }[], categories: [] as string[], defaultTemplateId: "", numberMask: "" },
        { id: "dt-pkwt-pkwtt", name: "Perjanjian Kerja (PKWT/PKWTT)", code: "PK", extraCodes: [] as { label: string; value: string }[], categories: ["Employment"], defaultTemplateId: "", numberMask: "" },
        { id: "dt-nda", name: "NDA / Kerahasiaan", code: "NDA", extraCodes: [] as { label: string; value: string }[], categories: [] as string[], defaultTemplateId: "", numberMask: "" },
        { id: "dt-mou", name: "MOU / Nota Kesepahaman", code: "MOU", extraCodes: [] as { label: string; value: string }[], categories: [] as string[], defaultTemplateId: "", numberMask: "" },
        { id: "dt-sewa-menyewa", name: "Sewa Menyewa", code: "SWM", extraCodes: [] as { label: string; value: string }[], categories: [] as string[], defaultTemplateId: "", numberMask: "" },
        // numberMask sengaja terisi (beda dari jenis dokumen lain di sini) —
        // addendum lazimnya punya seri nomor sendiri di praktik hukum Indonesia.
        { id: "dt-addendum", name: "Addendum / Amandemen", code: "ADD", extraCodes: [] as { label: string; value: string }[], categories: [] as string[], defaultTemplateId: "", numberMask: ADDENDUM_DEFAULT_MASK },
        { id: "dt-legalitas", name: "Legalitas / Izin Perusahaan", code: "LGL", extraCodes: [] as { label: string; value: string }[], categories: ["Legalitas Perusahaan"], defaultTemplateId: "", numberMask: "" },
        { id: "dt-lainnya", name: "Lainnya", code: "LL", extraCodes: [] as { label: string; value: string }[], categories: [] as string[], defaultTemplateId: "", numberMask: "" },
      ],
      partyTypes: ["Vendor", "Karyawan", "Customer / Klien", "Mitra / Partner"],
      currencies: ["IDR", "USD", "SGD", "EUR"],
      // Prefix nomor kontrak per kategori (menggantikan mapping hardcoded).
      // Kategori tanpa entri memakai fallback GA-AGR.
      categoryPrefixes: {
        Employment: "HR-PKWT",
        Vendor: "GA-VND",
        Customer: "CUST-AGR",
        "Legalitas Perusahaan": "CORP-LEG",
        MOU: "GA-MOU",
      } as Record<string, string>,
      defaultNumberPrefix: "GA-AGR",
      // Format nomor default (gaya penomoran surat Indonesia): urut / kode jenis
      // / kode tambahan / bulan romawi / tahun. Segmen kosong otomatis dirapikan.
      defaultNumberMask: REFERENCE_DEFAULT_MASK,
      // Status fisik rangkap kontrak (Disimpan/Dikirim/Di-assign/dll)
      copyStatuses: ["Disimpan", "Dikirim", "Di-assign", "Diarsipkan"],
      // Departemen — dipakai sebagai daftar pilihan pada form Document
      // Control (DCS) dan di manapun sebuah dokumen perlu ditandai per-unit
      // kerja.
      departments: ["HRD", "GA", "HSE", "Finance", "Legal"],
      // Kategori Kontrak KARYAWAN (status hubungan kerja) — daftar terpisah
      // dari kategori kontrak eksternal (clauseCategories).
      employmentTypes: ["PKWT", "PKWTT", "Magang / Internship", "Harian Lepas", "Freelance / Tenaga Ahli Lepas"],
      // Narasi pembuka dokumen (kalimat awal + paragraf identifikasi Pihak
      // Pertama/Kedua), bisa dikustom PER KATEGORI di Library Klausul & Template.
      // Kosong/tak ada entri kategori = pakai DEFAULT_PREAMBLE_TEMPLATE bawaan
      // (lihat App.tsx). Template.openingParagraph (kalau diisi admin di
      // template tertentu) tetap jadi override tertinggi di atas ini.
      categoryOpeningParagraphs: {} as Record<string, string>,
      // Tipografi dokumen (item 7 fase 1) — gaya teks SELURUH dokumen kontrak
      // (narasi + pasal) di preview & PDF (PDF = html2canvas dari preview, jadi
      // gaya ini otomatis ikut tercetak). Per-tenant "house style". WYSIWYG
      // per-kata menyusul terpisah.
      documentTypography: {
        fontFamily: "serif" as "serif" | "sans" | "mono",
        fontSizePt: 11,
        lineHeight: 1.6,
        align: "justify" as "left" | "justify" | "center",
      },
    },
  };
}

export async function initFirebaseDB() {
  await initDB(createDefaultDB);
  // Migrasi sekali jalan: alur pendaftaran tidak lagi butuh persetujuan admin.
  // Pendaftar lama yang emailnya sudah terverifikasi & masih "menunggu
  // persetujuan" diaktifkan dengan peran yang sudah tercatat (Viewer).
  {
    const db = loadDB();
    let changed = 0;
    for (const u of db.users as User[]) {
      if ((u.registrationStatus as string) === "pending_approval") {
        u.active = true;
        u.registrationStatus = undefined;
        changed++;
      }
    }
    if (changed) { saveDB(db); logger.info({ changed }, "Pendaftar lama (menunggu persetujuan) diaktifkan otomatis"); }
  }
  // Migrasi peran: "manager" lama → "manajemen" (peran baru). "staff" lama
  // dibiarkan — hanya bisa melihat sampai admin mengatur ulang perannya.
  {
    const db = loadDB();
    let changed = 0;
    for (const u of db.users as User[]) {
      if ((u.role as string) === "manager") { u.role = "manajemen"; changed++; }
    }
    if (changed) { saveDB(db); logger.info({ changed }, "Peran manager dimigrasikan ke manajemen"); }
  }
}

// REST APIs

// 1. CLAUSE LIBRARY
app.get("/api/clauses", requireAuth, (req: AuthedRequest, res) => {
  if (!isFullAccessRole(req.user!.role) && req.user!.role !== "hr_ga") return res.json([]); // Library Klausul: Legal/Admin/Super Admin (+ HR untuk kontrak karyawan)
  const db = loadDB();
  res.json(scoped(db.clauses as Clause[], tenantOf(req)));
});

app.get("/api/clause-categories", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  res.json(catsFor(db, tenantOf(req)));
});

app.post("/api/clause-categories", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const { category } = req.body;
  const cats = catsFor(db, tid);
  if (category && !cats.includes(category)) {
    setCatsFor(db, tid, [...cats, category]);
    pushAudit(db, req, { action: "Create Folder", details: `Menambahkan folder/kategori baru: "${category}"` });
    saveDB(db);
  }
  res.json({ success: true, categories: catsFor(db, tid) });
});

// Rename a folder/category everywhere it is referenced (cascade, within tenant)
app.put("/api/clause-categories", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const { oldName, newName } = req.body;
  if (!oldName || !newName) return res.status(400).json({ error: "oldName & newName required" });
  const cats = catsFor(db, tid);
  if (cats.includes(newName)) return res.status(400).json({ error: "Nama folder sudah dipakai" });

  setCatsFor(db, tid, cats.map((c) => (c === oldName ? newName : c)));
  scoped(db.clauses as Clause[], tid).forEach((c) => { if (c.category === oldName) c.category = newName; });
  scoped(db.templates as Template[], tid).forEach((t) => { if (t.category === oldName) (t as any).category = newName; });
  scoped(db.contracts as Contract[], tid).forEach((c) => { if (c.category === oldName) c.category = newName; });
  pushAudit(db, req, { action: "Rename Folder", details: `Mengubah nama folder "${oldName}" menjadi "${newName}" (kontrak & klausul terkait ikut diperbarui)` });
  saveDB(db);
  res.json({ success: true, categories: catsFor(db, tid) });
});

// Delete a folder/category (blocked if still used by any contract in tenant)
app.delete("/api/clause-categories/:name", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const name = decodeURIComponent(req.params.name);
  if (scoped(db.contracts as Contract[], tid).some((c) => c.category === name)) {
    return res.status(400).json({ error: "Folder masih dipakai kontrak. Pindahkan/hapus kontraknya dulu." });
  }
  setCatsFor(db, tid, catsFor(db, tid).filter((c) => c !== name));
  pushAudit(db, req, { action: "Delete Folder", details: `Menghapus folder/kategori: "${name}"` });
  saveDB(db);
  res.json({ success: true, categories: catsFor(db, tid) });
});

// Slug stabil untuk entri masterData.docTypes lama yang belum punya `id` —
// dipakai sebagai kunci defaultTemplateId/numberMask supaya tidak putus saat
// `name` diubah user. Fallback index-based kalau nama kosong/duplikat semua non-alnum.
function slugifyDocTypeId(name: string, index: number): string {
  const slug = (name || "").toLowerCase().trim().replace(/[^a-z0-9]+/g, "-").replace(/(^-|-$)/g, "");
  return slug ? `dt-${slug}` : `dt-${index}`;
}

// APP SETTINGS / KONFIGURASI (per tenant)
// Merge in fields added after a database was first created (e.g. `privy`),
// so older installs don't crash on missing keys.
function withSettingsDefaults(settings: any) {
  const defaults = defaultSettings();
  // Tenants that saved settings before certain keys were retired may still
  // carry them in their stored JSON — strip them here so they self-heal out
  // on every read/write instead of needing a one-off migration script.
  // internalDocKinds: replaced by Smart DCS's own dcs_document_types.
  // privy/eMaterai*/allowedSignMethods: retired with the digital-signature
  // feature (contract lifecycle is now Draft → Aktif without signing).
  const savedMasterData = { ...(settings?.masterData || {}) };
  delete savedMasterData.internalDocKinds;
  // platforms: dipindah dari masterData ke data perusahaan (tenant.platforms,
  // Kelola Perusahaan) — bersihkan sisa lama bila pernah tersimpan.
  delete savedMasterData.platforms;
  // docTypes adalah array, jadi merge dangkal di bawah akan MENGGANTI array
  // default sepenuhnya kalau tenant sudah punya list sendiri — backfill field
  // baru (id/defaultTemplateId/numberMask) di sini supaya tenant lama tetap
  // dapat identitas stabil tanpa migrasi terpisah.
  if (Array.isArray(savedMasterData.docTypes)) {
    savedMasterData.docTypes = savedMasterData.docTypes.map((d: any, i: number) => ({
      id: d.id || slugifyDocTypeId(d.name, i),
      name: d.name,
      categories: Array.isArray(d.categories) ? d.categories : [],
      defaultTemplateId: d.defaultTemplateId || "",
      numberMask: d.numberMask === PREVIOUS_ADDENDUM_MASK ? ADDENDUM_DEFAULT_MASK : (d.numberMask || ""),
      // Modul tujuan jenis kontrak: "external" | "employee" | "both".
      // Data lama tanpa field ini = "both" (muncul di kontrak eksternal & karyawan).
      appliesTo: d.appliesTo === "external" || d.appliesTo === "employee" ? d.appliesTo : "both",
      // Kode singkat jenis (token {DocTypeCode}) & kode tambahan dinamis
      // ({Codes}). WAJIB dipertahankan di remap ini, kalau tidak akan ter-strip.
      code: typeof d.code === "string" ? d.code.trim().toUpperCase() : "",
      extraCodes: Array.isArray(d.extraCodes)
        ? d.extraCodes.map((c: any) => ({ label: String(c?.label || ""), value: String(c?.value || "") }))
        : [],
      // Kebijakan retensi arsip (tahun, dihitung sejak dokumen jadi non-aktif).
      // WAJIB dipertahankan di remap ini, kalau tidak akan ter-strip.
      // undefined/0 = retensi belum diatur untuk jenis ini — dokumen jenis
      // ini TIDAK PERNAH dianggap "boleh dimusnahkan" sampai diisi eksplisit,
      // supaya kebijakan retensi tidak diam-diam berlaku sebelum administrator
      // benar-benar memutuskan angkanya.
      retentionYears: Number.isFinite(Number(d.retentionYears)) && Number(d.retentionYears) > 0 ? Number(d.retentionYears) : undefined,
    }));
  }
  // Upgrade default: mask LAMA (atau kosong) dianggap belum dikustom → pakai
  // default baru gaya referensi. Mask yang benar-benar dikustom tak diubah.
  if (
    !savedMasterData.defaultNumberMask ||
    savedMasterData.defaultNumberMask === LEGACY_DEFAULT_MASK ||
    savedMasterData.defaultNumberMask === PREVIOUS_REFERENCE_MASK
  ) {
    savedMasterData.defaultNumberMask = REFERENCE_DEFAULT_MASK;
  }
  const merged: any = {
    ...defaults,
    ...settings,
    // Per-key merge (bukan replace utuh): tenant lama yang settings-nya
    // tersimpan sebelum sebuah list masterData baru ditambahkan tetap dapat
    // default untuk list tsb, tanpa menimpa list yang sudah mereka kustom.
    masterData: { ...defaults.masterData, ...savedMasterData },
  };
  delete merged.privy;
  delete merged.eMateraiEnabled;
  delete merged.eMateraiThreshold;
  delete merged.allowedSignMethods;
  return merged;
}

// TTD Digital Pihak Pertama disimpan di settingsByTenant[tid].ttdDigital
// ({ dataUrl, source, updatedAt, updatedById, updatedByName }). Gambarnya
// TIDAK ikut keluar lewat /api/settings (yang dibaca semua peran) — di sini
// hanya info ringkas "sudah diatur atau belum"; gambar diambil lewat endpoint
// khusus di bawah. Dipanggil di setiap respons yang membawa pengaturan penuh.
function settingsForClient(settings: any) {
  const { ttdDigital, ...rest } = settings || {};
  const info: DigitalSignatureInfo = ttdDigital?.dataUrl
    ? { configured: true, source: ttdDigital.source, updatedAt: ttdDigital.updatedAt, updatedByName: ttdDigital.updatedByName }
    : { configured: false };
  return { ...rest, ttdDigital: info };
}

app.get("/api/settings", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  res.json(settingsForClient(withSettingsDefaults(rawSettingsFor(db, tenantOf(req)))));
});

app.put("/api/settings", requireAuth, requirePerm("settings.manage", "settings.employment_types"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  let { tenantId, ...patch } = req.body; // tenantId handled by tenantOf, not stored in settings
  // TTD Digital hanya boleh diubah lewat endpoint khusus Super Admin
  // (/api/settings/digital-signature). Halaman Konfigurasi mengirim balik
  // seluruh pengaturan tiap kali menyimpan — kunci ini dibuang supaya tidak
  // pernah menimpa gambar yang tersimpan.
  delete patch.ttdDigital;
  // HR/GA hanya boleh mengubah Kategori Dokumen Karyawan (employmentTypes);
  // bagian lain dari kiriman diabaikan.
  // Pemanggil yang hanya punya izin "settings.employment_types" (bukan
  // "settings.manage") dibatasi ke employmentTypes.
  if (!hasPerm(req, "settings.manage")) {
    const types = patch?.masterData?.employmentTypes;
    if (!Array.isArray(types)) return res.status(403).json({ error: "Anda hanya dapat mengubah Kategori Dokumen Karyawan." });
    const cur = rawSettingsFor(db, tid) || {};
    const curFull = withSettingsDefaults(cur);
    const same = (x: unknown, y: unknown) => JSON.stringify(x ?? null) === JSON.stringify(y ?? null);
    const otherTop = Object.keys(patch).filter((k) => k !== "masterData" && !same(patch[k], (curFull as any)[k]));
    const otherMd = Object.keys(patch.masterData || {}).filter((k) => k !== "employmentTypes" && !same(patch.masterData[k], (curFull as any).masterData?.[k]));
    if (otherTop.length || otherMd.length) return res.status(403).json({ error: "Anda hanya dapat mengubah Kategori Dokumen Karyawan. Pengaturan lain diubah oleh Admin." });
    patch = { masterData: { ...(cur.masterData || {}), employmentTypes: types.map((x: unknown) => String(x).trim()).filter(Boolean) } };
  }
  // Validasi format nomor kontrak sebelum disimpan — mask tak valid baru
  // ketahuan saat generateContractNumber() dipanggil (throw) kalau tidak
  // dicegat di sini.
  const mdPatch = patch?.masterData;
  if (mdPatch?.defaultNumberMask) {
    const err = validateMask(mdPatch.defaultNumberMask, CONTRACT_MASK_TOKENS);
    if (err) return res.status(400).json({ error: `Format Nomor Default: ${err}` });
  }
  if (Array.isArray(mdPatch?.docTypes)) {
    for (const dt of mdPatch.docTypes) {
      if (dt.numberMask) {
        const err = validateMask(dt.numberMask, CONTRACT_MASK_TOKENS);
        if (err) return res.status(400).json({ error: `Format Nomor untuk "${dt.name}": ${err}` });
      }
    }
  }
  // Matriks hak akses aksi: hanya Admin/Super Admin yang boleh MENGUBAH (kalau
  // tidak, IT/System atau role lain bisa memberi dirinya izin sendiri). Kiriman
  // yang isinya sama dengan yang tersimpan dibiarkan lewat — halaman Konfigurasi
  // mengirim seluruh pengaturan tiap kali menyimpan.
  if (patch && "actionPermissions" in patch) {
    const before = JSON.stringify(rawSettingsFor(db, tid)?.actionPermissions || {});
    const cleaned = sanitizeActionPermissions(patch.actionPermissions);
    if (JSON.stringify(cleaned) !== before) {
      if (req.user!.role !== "admin" && req.user!.role !== "super_admin") {
        return res.status(403).json({ error: "Hanya Admin atau Super Admin yang dapat mengubah matriks hak akses." });
      }
      pushAudit(db, req, { action: "Update Hak Akses Aksi", details: "Memperbarui matriks hak akses aksi per role" });
    }
    patch.actionPermissions = cleaned;
  }
  if (patch?.masterData && "operatorGroups" in patch.masterData) patch.masterData.operatorGroups = sanitizeOperatorGroups(patch.masterData.operatorGroups);
  if (patch?.masterData && "operatorProfiles" in patch.masterData) {
    const cleaned: Record<string, any> = {};
    const raw = patch.masterData.operatorProfiles && typeof patch.masterData.operatorProfiles === "object" ? patch.masterData.operatorProfiles : {};
    const txt = (v: unknown, n: number) => String(v ?? "").trim().slice(0, n);
    for (const [k, v] of Object.entries(raw as Record<string, any>)) {
      const key = String(k).trim().toLowerCase().slice(0, 120);
      if (!key || !v || typeof v !== "object") continue;
      const mask = txt(v.numberMask, 200);
      if (mask) {
        const err = validateMask(mask, CONTRACT_MASK_TOKENS);
        if (err) return res.status(400).json({ error: `Format nomor mitra "${txt(v.name, 120) || key}": ${err}` });
      }
      const pph = v.pphRatePercent === "" || v.pphRatePercent == null ? undefined : Math.min(100, Math.max(0, Number(v.pphRatePercent) || 0));
      cleaned[key] = {
        name: txt(v.name, 120),
        picName: txt(v.picName, 120), picPhone: txt(v.picPhone, 40), email: txt(v.email, 160),
        npwp: txt(v.npwp, 40), address: txt(v.address, 400),
        bankAccountNumber: txt(v.bankAccountNumber, 60), bankAccountName: txt(v.bankAccountName, 120),
        bankName: txt(v.bankName, 80), bankBranch: txt(v.bankBranch, 80),
        ...(pph !== undefined ? { pphRatePercent: pph } : {}),
        separateNumbering: v.separateNumbering === true,
        numberCode: sanitizeCompanyCode(v.numberCode),
        numberMask: mask,
      };
    }
    patch.masterData.operatorProfiles = cleaned;
  }
  const merged = withSettingsDefaults({ ...rawSettingsFor(db, tid), ...patch });
  setSettingsFor(db, tid, merged);
  pushAudit(db, req, { action: "Update Settings", details: "Memperbarui konfigurasi (perusahaan / master data)" });
  saveDB(db);
  res.json({ success: true, settings: settingsForClient(merged) });
});

// ===== TTD DIGITAL PIHAK PERTAMA (super_admin only) =====
// Tanda tangan perusahaan (Pihak Pertama) yang otomatis diletakkan di kolom TTD
// dokumen bila tombol "TTD Digital" dinyalakan pada dokumen itu. Disimpan per
// perusahaan; Super Admin memilih perusahaannya lewat ?tenantId= (sama seperti
// endpoint super_admin lain). Klien SELALU mengirim PNG transparan yang sudah
// dirapikan (foto dibersihkan latarnya / hasil goresan kanvas) — server cuma
// memastikan benar-benar PNG dan ukurannya wajar.
const TTD_DIGITAL_MAX_BYTES = 400 * 1024;
const TTD_DIGITAL_MAX_SIDE = 2000;
const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
function readPngSize(buf: Buffer): { width: number; height: number } | null {
  if (buf.length < 33 || !buf.subarray(0, 8).equals(PNG_SIGNATURE)) return null;
  if (buf.toString("ascii", 12, 16) !== "IHDR") return null;
  return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) };
}

app.get("/api/settings/digital-signature", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const sig = rawSettingsFor(db, tenantOf(req)).ttdDigital;
  if (!sig?.dataUrl) return res.json({ configured: false });
  res.json({ configured: true, dataUrl: sig.dataUrl, source: sig.source, updatedAt: sig.updatedAt, updatedByName: sig.updatedByName });
});

app.put("/api/settings/digital-signature", requireAuth, requireRole("super_admin"), upload.single("file"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  if (!(db.tenants as any[]).some((t) => t.id === tid)) return res.status(404).json({ error: "Perusahaan tidak ditemukan" });
  if (!req.file) return res.status(400).json({ error: "Tidak ada berkas tanda tangan" });
  if (req.file.mimetype !== "image/png") return res.status(400).json({ error: "Tanda tangan harus berformat PNG" });
  if (req.file.size > TTD_DIGITAL_MAX_BYTES) {
    return res.status(400).json({ error: `Gambar tanda tangan terlalu besar (maks ${Math.round(TTD_DIGITAL_MAX_BYTES / 1024)} KB)` });
  }
  const size = readPngSize(req.file.buffer);
  if (!size || size.width < 8 || size.height < 8 || size.width > TTD_DIGITAL_MAX_SIDE || size.height > TTD_DIGITAL_MAX_SIDE) {
    return res.status(400).json({ error: "Berkas bukan gambar PNG tanda tangan yang valid" });
  }
  const source = req.body?.source === "draw" ? "draw" : "upload";
  const ttdDigital = {
    dataUrl: `data:image/png;base64,${req.file.buffer.toString("base64")}`,
    source,
    width: size.width,
    height: size.height,
    updatedAt: new Date().toISOString(),
    updatedById: req.user!.id,
    updatedByName: req.user!.name,
  };
  setSettingsFor(db, tid, { ...rawSettingsFor(db, tid), ttdDigital });
  pushAudit(db, req, {
    action: "Update TTD Digital",
    details: `Menyimpan tanda tangan digital Pihak Pertama (${source === "draw" ? "digambar langsung" : "dari foto"})`,
  });
  saveDB(db);
  res.json({ success: true, info: settingsForClient({ ttdDigital }).ttdDigital });
});

app.delete("/api/settings/digital-signature", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const raw = rawSettingsFor(db, tid);
  if (raw.ttdDigital) {
    const { ttdDigital: _removed, ...rest } = raw;
    setSettingsFor(db, tid, rest);
    pushAudit(db, req, { action: "Hapus TTD Digital", details: "Menghapus tanda tangan digital Pihak Pertama" });
    saveDB(db);
  }
  res.json({ success: true });
});

// Gambar TTD Digital untuk dipasang di preview/export sebuah kontrak. Bukan
// khusus Super Admin: siapa pun yang boleh MELIHAT kontrak ini (aturan sama
// dengan semua endpoint /api/contracts/:id) melihat pratinjau dokumennya, dan
// gambar ini bagian dari pratinjau itu bila tombol TTD Digital dinyalakan.
app.get("/api/contracts/:id/digital-signature", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const sig = rawSettingsFor(db, contract.tenantId).ttdDigital;
  if (!sig?.dataUrl) return res.json({ configured: false });
  res.json({ configured: true, dataUrl: sig.dataUrl, width: sig.width, height: sig.height });
});

app.post("/api/clauses", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const newClause: Clause = {
    id: "cls-" + Date.now(),
    tenantId: tid,
    title: req.body.title,
    content: req.body.content,
    category: req.body.category || "General",
    tags: req.body.tags || [],
    isMandatory: !!req.body.isMandatory,
    isProtected: !!req.body.isProtected,
    version: 1
  };
  db.clauses.push(newClause);
  pushAudit(db, req, { action: "Create Clause", details: `Menambahkan klausul baru: "${newClause.title}"` });
  saveDB(db);
  res.json({ success: true, clause: newClause });
});

app.put("/api/clauses/:id", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const idx = db.clauses.findIndex((c: Clause) => c.id === req.params.id && c.tenantId === tid);
  if (idx !== -1) {
    // Klausul terproteksi hanya boleh diubah oleh legal/admin.
    if (db.clauses[idx].isProtected && !["admin", "legal", "super_admin"].includes(req.user!.role)) {
      return res.status(403).json({ error: "Klausul ini terproteksi — hanya Legal/Admin yang boleh mengubah." });
    }
    db.clauses[idx] = {
      ...db.clauses[idx],
      title: req.body.title,
      content: req.body.content,
      category: req.body.category || db.clauses[idx].category,
      tags: req.body.tags || db.clauses[idx].tags,
      isMandatory: req.body.isMandatory !== undefined ? !!req.body.isMandatory : db.clauses[idx].isMandatory,
      isProtected: req.body.isProtected !== undefined ? !!req.body.isProtected : db.clauses[idx].isProtected,
      version: db.clauses[idx].version + 1
    };
    saveDB(db);
    res.json({ success: true, clause: db.clauses[idx] });
  } else {
    res.status(404).json({ error: "Clause not found" });
  }
});

app.delete("/api/clauses/:id", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  db.clauses = db.clauses.filter((c: Clause) => !(c.id === req.params.id && c.tenantId === tid));
  saveDB(db);
  res.json({ success: true });
});


// 2. TEMPLATES
app.get("/api/templates", requireAuth, (req: AuthedRequest, res) => {
  if (!isFullAccessRole(req.user!.role) && req.user!.role !== "hr_ga") return res.json([]);
  const db = loadDB();
  res.json(scoped(db.templates as Template[], tenantOf(req)));
});

app.post("/api/templates", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const newTemplate: Template = {
    id: "tmp-" + Date.now(),
    tenantId: tenantOf(req),
    name: req.body.name,
    description: req.body.description,
    category: req.body.category,
    clauseIds: req.body.clauseIds || [],
    requiredVariables: req.body.requiredVariables || [],
    parties: req.body.parties || ["Pihak Pertama", "Pihak Kedua"],
    openingParagraph: req.body.openingParagraph || undefined,
    closingParagraph: req.body.closingParagraph || undefined,
    addendumRecitalParagraph: req.body.addendumRecitalParagraph || undefined,
  };
  db.templates.push(newTemplate);
  pushAudit(db, req, { action: "Create Template", details: `Membuat master template baru: "${newTemplate.name}" (${newTemplate.clauseIds.length} pasal)` });
  saveDB(db);
  res.json({ success: true, template: newTemplate });
});

app.delete("/api/templates/:id", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const target = db.templates.find((t: Template) => t.id === req.params.id && t.tenantId === tid);
  db.templates = db.templates.filter((t: Template) => !(t.id === req.params.id && t.tenantId === tid));
  if (target) pushAudit(db, req, { action: "Delete Template", details: `Menghapus master template: "${target.name}"` });
  saveDB(db);
  res.json({ success: true });
});

app.put("/api/templates/:id", requireAuth, requirePerm("templates.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const idx = db.templates.findIndex((t: Template) => t.id === req.params.id && t.tenantId === tid);
  if (idx !== -1) {
    const lama = db.templates[idx];
    const baru = {
      ...lama,
      name: req.body.name || lama.name,
      description: req.body.description || lama.description,
      category: req.body.category || lama.category,
      clauseIds: req.body.clauseIds || lama.clauseIds,
      requiredVariables: req.body.requiredVariables || lama.requiredVariables,
      parties: req.body.parties || lama.parties,
      openingParagraph: req.body.openingParagraph !== undefined ? (req.body.openingParagraph || undefined) : lama.openingParagraph,
      closingParagraph: req.body.closingParagraph !== undefined ? (req.body.closingParagraph || undefined) : lama.closingParagraph,
      addendumRecitalParagraph: req.body.addendumRecitalParagraph !== undefined ? (req.body.addendumRecitalParagraph || undefined) : lama.addendumRecitalParagraph,
    };
    // Versi naik HANYA bila yang berubah benar-benar memengaruhi isi dokumen.
    // Mengganti nama atau deskripsi template bukan perubahan redaksi, jadi
    // tidak boleh membuat semua kontrak lama terlihat "memakai versi usang".
    const FIELD_REDAKSI = ["clauseIds", "parties", "openingParagraph", "closingParagraph", "addendumRecitalParagraph"] as const;
    const redaksiBerubah = FIELD_REDAKSI.some((k) => JSON.stringify((lama as any)[k] ?? null) !== JSON.stringify((baru as any)[k] ?? null));
    if (redaksiBerubah) {
      baru.version = (Number(lama.version) || 1) + 1;
      baru.updatedAt = new Date().toISOString();
      baru.updatedByName = req.user!.name;
      pushAudit(db, req, {
        action: "Ubah Redaksi Template",
        details: `Template "${baru.name}" naik ke versi ${baru.version} — kontrak yang sudah dibuat tetap memakai redaksi versi sebelumnya`,
      });
    }
    db.templates[idx] = baru;
    saveDB(db);
    res.json({ success: true, template: db.templates[idx], versionBumped: redaksiBerubah });
  } else {
    res.status(404).json({ error: "Template not found" });
  }
});


// 3. INTEGRATED MODULES (HR & VENDORS)
app.get("/api/modules/employees", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  res.json(scoped(db.employees as EmployeeData[], tenantOf(req)));
});

app.post("/api/modules/employees", requireAuth, requirePerm("employees.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const emp: EmployeeData = {
    id: "EMP" + Date.now(),
    tenantId: tenantOf(req),
    name: req.body.name,
    position: req.body.position || "",
    department: req.body.department || "",
    salary: Number(req.body.salary) || 0,
    startDate: req.body.startDate || "",
  };
  db.employees.push(emp);
  saveDB(db);
  res.json({ success: true, employee: emp });
});

app.put("/api/modules/employees/:id", requireAuth, requirePerm("employees.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const idx = db.employees.findIndex((e: EmployeeData) => e.id === req.params.id && e.tenantId === tid);
  if (idx === -1) return res.status(404).json({ error: "Employee not found" });
  db.employees[idx] = { ...db.employees[idx], ...req.body, id: db.employees[idx].id, tenantId: tid };
  saveDB(db);
  res.json({ success: true, employee: db.employees[idx] });
});

app.delete("/api/modules/employees/:id", requireAuth, requirePerm("employees.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  db.employees = db.employees.filter((e: EmployeeData) => !(e.id === req.params.id && e.tenantId === tid));
  saveDB(db);
  res.json({ success: true });
});

app.get("/api/modules/vendors", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  res.json(scoped(db.vendors as VendorData[], tenantOf(req)));
});

app.post("/api/modules/vendors", requireAuth, requirePerm("vendors.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const vendor: VendorData = {
    id: "VND" + Date.now(),
    tenantId: tenantOf(req),
    name: req.body.name,
    picName: req.body.picName || "",
    picPhone: req.body.picPhone || "",
    email: req.body.email || "",
    npwp: req.body.npwp || "",
    address: req.body.address || "",
    bankAccountNumber: req.body.bankAccountNumber || "",
    bankAccountName: req.body.bankAccountName || "",
    bankName: req.body.bankName || "",
    bankBranch: req.body.bankBranch || "",
    pphRatePercent: req.body.pphRatePercent !== undefined ? Number(req.body.pphRatePercent) : undefined,
  };
  db.vendors.push(vendor);
  pushAudit(db, req, { action: "Create Vendor", details: `Menambahkan rekanan/vendor: "${vendor.name}"` });
  saveDB(db);
  res.json({ success: true, vendor });
});

app.put("/api/modules/vendors/:id", requireAuth, requirePerm("vendors.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const idx = db.vendors.findIndex((v: VendorData) => v.id === req.params.id && v.tenantId === tid);
  if (idx === -1) return res.status(404).json({ error: "Vendor not found" });
  db.vendors[idx] = { ...db.vendors[idx], ...req.body, id: db.vendors[idx].id, tenantId: tid };
  saveDB(db);
  res.json({ success: true, vendor: db.vendors[idx] });
});

app.delete("/api/modules/vendors/:id", requireAuth, requirePerm("vendors.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  db.vendors = db.vendors.filter((v: VendorData) => !(v.id === req.params.id && v.tenantId === tid));
  saveDB(db);
  res.json({ success: true });
});

// SUB-FOLDERS (arsip 3-layer: kategori/folder utama > sub folder > sub-sub folder)
app.get("/api/subfolders", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  let list = scoped(db.subFolders as SubFolder[], tid);
  if (req.query.category) list = list.filter((f) => f.category === req.query.category);
  res.json(list);
});

app.post("/api/subfolders", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const { category, parentId, name } = req.body;
  if (!category || !name || !String(name).trim()) {
    return res.status(400).json({ error: "category dan name wajib diisi" });
  }
  if (parentId) {
    const parent = (db.subFolders as SubFolder[]).find((f) => f.id === parentId && f.tenantId === tid);
    if (!parent) return res.status(400).json({ error: "Parent folder tidak ditemukan" });
    // Dulu ada batas keras "maksimal 2 level" di sini (ditolak kalau parent-
    // nya sendiri sudah punya parent). Dihapus atas permintaan user — sub
    // folder sekarang boleh bersarang berapa level pun, tidak ada langit-
    // langit lagi. Padanan di frontend (canAddDeeper, src/App.tsx) dihapus
    // di request yang sama.
    if (parent.category !== category) {
      return res.status(400).json({ error: "Parent folder harus berada di kategori yang sama" });
    }
  }
  const folder: SubFolder = {
    id: `sf-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    tenantId: tid,
    category,
    parentId: parentId || null,
    name: String(name).trim(),
    createdAt: new Date().toISOString(),
  };
  db.subFolders.push(folder);
  saveDB(db);
  res.json(folder);
});

app.put("/api/subfolders/:id", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const folder = (db.subFolders as SubFolder[]).find((f) => f.id === req.params.id && f.tenantId === tid);
  if (!folder) return res.status(404).json({ error: "Folder tidak ditemukan" });
  if (req.body.name !== undefined && String(req.body.name).trim()) {
    folder.name = String(req.body.name).trim();
  }
  saveDB(db);
  res.json(folder);
});

app.delete("/api/subfolders/:id", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const folder = (db.subFolders as SubFolder[]).find((f) => f.id === req.params.id && f.tenantId === tid);
  if (!folder) return res.status(404).json({ error: "Folder tidak ditemukan" });
  const hasChildren = (db.subFolders as SubFolder[]).some((f) => f.parentId === folder.id && f.tenantId === tid);
  if (hasChildren) {
    return res.status(400).json({ error: "Folder ini masih punya sub folder di dalamnya. Hapus sub folder tersebut dulu." });
  }
  const usedByContract = (db.contracts as Contract[]).some((c) => c.subFolderId === folder.id && c.tenantId === tid);
  if (usedByContract) {
    return res.status(400).json({ error: "Folder masih dipakai kontrak. Pindahkan/hapus kontraknya dulu." });
  }
  db.subFolders = db.subFolders.filter((f: SubFolder) => f.id !== folder.id);
  saveDB(db);
  res.json({ success: true });
});

// NOTE: The legacy internal_docs (SOP/Memo) REST module was removed and
// replaced by Smart DCS (/api/dcs, see dcs/routes.ts) — a normalized,
// ISO-9001 document-control module with proper versioning, an approval state
// machine, atomic auto-obsolete, and reactive watermarking. The old JSONB
// `internalDocs` collection is left untouched in the datastore for historical
// data but is no longer served or written.


// 4. CONTRACTS
// Nama perusahaan (Pihak Pertama) diambil dari settings/tenant, bukan hardcode.
function companyNameFor(db: any, tid: string): string {
  return rawSettingsFor(db, tid).companyName
    || (db.tenants as any[]).find((t) => t.id === tid)?.name
    || "Perusahaan";
}
// Temukan kontrak yang benar-benar milik tenant si pemanggil.
// Pengguna yang SAAT INI didelegasikan wewenang approve ke `userId` — supaya
// pengganti bisa membuka dokumen yang harus ia setujui.
function actingForIdsOf(db: any, userId: string): string[] {
  const today = new Date().toISOString().slice(0, 10);
  return ((db.users as User[]) || [])
    .filter((u) => u.delegateToId === userId && (!u.delegateFrom || u.delegateFrom <= today) && (!u.delegateUntil || u.delegateUntil >= today))
    .map((u) => u.id);
}
function viewerOf(db: any, req: AuthedRequest) {
  return { id: req.user!.id, role: req.user!.role as string, actingForIds: actingForIdsOf(db, req.user!.id) };
}
// Kontrak yang boleh DILIHAT pengguna ini (batas per divisi / kontrak
// karyawan — lihat canViewContract di src/roles.ts).
function visibleContracts(db: any, req: AuthedRequest): Contract[] {
  const viewer = viewerOf(db, req);
  return scoped(db.contracts as Contract[], tenantOf(req)).filter((c) => canViewContract(viewer, c));
}
// Dipakai hampir semua endpoint /api/contracts/:id — kontrak di luar
// jangkauan pengguna dianggap "tidak ditemukan" (404), sama seperti kontrak
// perusahaan lain, supaya keberadaannya pun tidak bocor.
function findOwnedContract(db: any, req: AuthedRequest, id: string): Contract | undefined {
  const tid = tenantOf(req);
  const c = (db.contracts as Contract[]).find((x) => x.id === id && x.tenantId === tid);
  if (!c) return undefined;
  return canViewContract(viewerOf(db, req), c) ? c : undefined;
}

app.get("/api/contracts", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  // unifiedStatus TIDAK menggantikan `status` (banyak logic lain di app masih
  // pakai `status` asli) — cuma field tambahan utk badge tabel Monitoring
  // Kontrak, dihitung dari fungsi yang SAMA dipakai linkedContract di
  // legal-jobs, supaya keduanya dijamin identik.
  const list = visibleContracts(db, req).map((c) => ({ ...c, unifiedStatus: computeUnifiedLegalStatus(c) }));
  res.json(list);
});

app.get("/api/contracts/generate-number", requireAuth, (req: AuthedRequest, res) => {
  const category = (req.query.category as string) || "General";
  const docType = (req.query.docType as string) || undefined;
  const platform = (req.query.platform as string) || undefined;
  const db = loadDB();
  const tid = tenantOf(req);
  const currentYear = new Date().getFullYear().toString();
  const company = resolveNumberCompany(db, req.query.companyId)?.code;
  const operator = (req.query.operator as string) || undefined;
  // Pratinjau: JANGAN konsumsi nomor (consume:false) — cuma tampilkan calon nomor.
  const { number } = generateContractNumber(db, tid, category, docType, currentYear, { consume: false, platform, company, operator });
  res.json({ contractNumber: number });
});

app.get("/api/contracts/:id", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  // Sertakan unifiedStatus di sini juga (sebelumnya cuma dihitung di list
  // GET /api/contracts) — tanpa ini, badge status di halaman detail kontrak
  // (yang baca selectedContract.status mentah) bisa tampil beda dari badge
  // di tabel Monitoring Kontrak/Pekerjaan Legal (yang baca unifiedStatus),
  // contoh: detail bilang "Disetujui Penuh" (Contract.status="FullyApproved")
  // padahal tabel sudah bilang "Proses TTD" (unifiedStatus hasil mapping
  // yang sama). computeUnifiedLegalStatus adalah satu-satunya sumber
  // kebenaran, jadi dipakai lagi di sini, bukan dihitung ulang terpisah.
  if (contract) res.json({ ...contract, unifiedStatus: computeUnifiedLegalStatus(contract) });
  else res.status(404).json({ error: "Contract not found" });
});

// Token yang boleh dipakai di masterData.defaultNumberMask / docTypes[].numberMask
// — {Sequence} selalu diizinkan (divalidasi terpisah oleh validateMask).
//
// {Day} disamakan dengan daftar token mesin penomoran DCS (dcs/routes.ts,
// DCS_MASK_TOKENS) — sebelumnya hanya ada di sisi DCS tanpa alasan bisnis,
// murni kesenjangan implementasi antara dua mesin yang sebenarnya berbagi
// renderMask() yang sama (numbering-utils.ts).
const CONTRACT_MASK_TOKENS = ["Prefix", "Category", "DocType", "DocTypeCode", "Platform", "Company", "Mitra", "Codes", "MonthRoman", "Year", "Month", "Day"];

const CONTRACT_CODE_SEP = "/"; // pemisah antar kode tambahan (extraCodes) di {Codes}

// Urutan nomor dipisah per: tenant, Jenis Dokumen, tahun, PLATFORM (selalu ada di nomor) dan PT/{Company}
// (hanya bila format nomor memuat token {Company}; kalau tidak, dua PT akan menghasilkan nomor kembar).
// Tanpa platform/PT, kuncinya sama dengan kunci lama, jadi counter yang sudah berjalan tetap dipakai.
function contractScopeKey(tid: string, category: string, docType: string | undefined, year: string, platform?: string, company?: string, mitraCode?: string): string {
  const dtKey = (docType || "").trim() || (category || "default").trim();
  const pc = platformCode(platform);
  const cc = sanitizeCompanyCode(company);
  const mc = sanitizeCompanyCode(mitraCode);
  return `${tid}|${dtKey}|${year}${pc ? `|p:${pc}` : ""}${cc ? `|c:${cc}` : ""}${mc ? `|o:${mc}` : ""}`;
}

// Profil Mitra/Operator (Konfigurasi > Mitra / Operator). Bila "Penomoran
// terpisah" aktif, mitra itu punya URUTAN nomor sendiri (+ format nomor sendiri
// bila diisi) dan token {Mitra} di format nomor berisi kodenya.
function operatorScope(db: any, tid: string, operator?: string): { code: string; mask?: string } | null {
  const key = String(operator || "").trim().toLowerCase();
  if (!key) return null;
  const prof = (withSettingsDefaults(rawSettingsFor(db, tid)).masterData as any)?.operatorProfiles?.[key];
  if (!prof || !prof.separateNumbering) return null;
  const code = sanitizeCompanyCode(prof.numberCode || operator);
  if (!code) return null;
  return { code, mask: String(prof.numberMask || "").trim() || undefined };
}

// Format nomor yang berlaku untuk sebuah jenis dokumen (dipakai generate, release & klaim nomor manual).
function contractMaskFor(db: any, tid: string, docType: string | undefined, operator?: string): { mask: string; dtObj: any; prefix: string; dtCode: string } {
  const md = withSettingsDefaults(rawSettingsFor(db, tid)).masterData;
  const dtObj = docType ? (md.docTypes || []).find((d: any) => d.name === docType) : undefined;
  const explicitCode = String(dtObj?.code || "").trim().toUpperCase();
  const dtCode = explicitCode || (docType ? suggestDocTypeCode(docType) : "");
  const prefix = dtCode || md.defaultNumberPrefix || "GA-AGR";
  let mask = dtObj?.numberMask || md.defaultNumberMask || REFERENCE_DEFAULT_MASK;
  if (mask === LEGACY_DEFAULT_MASK || mask === PREVIOUS_REFERENCE_MASK) mask = REFERENCE_DEFAULT_MASK;
  const mitra = operatorScope(db, tid, operator);
  if (mitra?.mask) return { mask: mitra.mask, dtObj, prefix, dtCode };
  return { mask: ensurePlatformToken(mask), dtObj, prefix, dtCode };
}
// PT SELALU ikut memecah urutan (TBK, GKM, dst masing-masing punya nomor urut sendiri),
// terlepas dari ada/tidaknya token {Company} di format nomor.
const scopeCompany = (_mask: string, company?: string) => sanitizeCompanyCode(company);

// Baseline saat sebuah scope PERTAMA kali dipakai counter persisten: hitung per
// Jenis Dokumen (docType) + tahun (atau kategori jika docType tidak ada) [+ platform / PT bila memecah urutan].
function contractScopeBaseline(db: any, tid: string, category: string, docType: string | undefined, year: string, platform?: string, company?: string, mitraCode?: string): number {
  const dtKey = (docType || "").trim();
  const pc = platformCode(platform);
  const cc = sanitizeCompanyCode(company);
  const mc = sanitizeCompanyCode(mitraCode);
  const inScope = scoped(db.contracts as Contract[], tid).filter((c) => {
    const cYear = (c.createdAt || "").slice(0, 4);
    if (cYear !== year) return false;
    if (mc && operatorScope(db, tid, (c as any).operator)?.code !== mc) return false;
    if (pc && platformCode((c as any).platform) !== pc) return false;
    if (cc && sanitizeCompanyCode((c as any).companyCode) !== cc) return false;
    if (dtKey) return (c.docType || "").trim() === dtKey;
    return (c.category || "").trim() === (category || "").trim();
  });
  let maxSeq = 0;
  for (const c of inScope) {
    const s = (c as any).numberSeq;
    if (typeof s === "number" && s > maxSeq) maxSeq = s;
  }
  return Math.max(maxSeq, inScope.filter((c) => typeof (c as any).numberSeq === "number").length);
}

/**
 * Potret redaksi template untuk disimpan di kontrak. Tanpa ini, mengedit
 * paragraf pembuka sebuah template diam-diam mengubah pembuka SEMUA kontrak
 * lama yang memakai template itu — termasuk yang sudah aktif & ditandatangani.
 * Pola yang sama sudah dipakai vendorSnapshot.
 */
function captureTemplateSnapshot(db: any, tid: string, templateId: string | undefined) {
  if (!templateId) return undefined;
  const t = (db.templates as Template[]).find((x) => x.id === templateId && x.tenantId === tid);
  if (!t) return undefined;
  return {
    templateId: t.id,
    templateName: t.name,
    version: Number(t.version) || 1,
    capturedAt: new Date().toISOString(),
    openingParagraph: t.openingParagraph,
    closingParagraph: t.closingParagraph,
    addendumRecitalParagraph: t.addendumRecitalParagraph,
  };
}

// ---- Nomor MANUAL (dokumen upload) ikut tercatat di urutan otomatis ----
// Mengambil angka urut dari nomor yang diketik manual, memakai format nomor jenis dokumennya
// (mis. "023/PKS/TBK/XI/2026" -> 23). Cadangan: hanya angka ("23"), atau angka di depan sebelum pemisah ("23/…").
function parseManualSeq(db: any, tid: string, docType: string | undefined, manual: string, opts?: { platform?: string; company?: string; year?: string; operator?: string }): number | null {
  const text = String(manual || "").trim();
  if (!text) return null;
  try {
    const { mask, prefix, dtCode, dtObj } = contractMaskFor(db, tid, docType, opts?.operator);
    const SENT = 987654321;
    const codes = Array.isArray(dtObj?.extraCodes)
      ? dtObj.extraCodes.map((c: any) => String(c?.value || "").trim().toUpperCase()).filter(Boolean).join(CONTRACT_CODE_SEP) : "";
    const now = new Date();
    const yr = Number(opts?.year) || now.getFullYear();
    const sample = renderMask(mask, {
      Prefix: prefix, Category: "", DocType: docType || "", DocTypeCode: dtCode || prefix, Platform: platformCode(opts?.platform),
      Company: sanitizeCompanyCode(opts?.company), Mitra: operatorScope(db, tid, opts?.operator)?.code || "", Codes: codes, Year: yr, Month: now.getMonth() + 1, Day: now.getDate(),
    }, SENT);
    const esc = (t: string) => t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const [pre, post] = sample.split(String(SENT)).length === 2 ? sample.split(String(SENT)) : [null, null];
    if (pre !== null) {
      const re = new RegExp("^" + esc(pre) + "0*(\\d{1,9})" + esc(post as string) + "$", "i");
      const m = text.match(re);
      if (m) return Number(m[1]) || null;
    }
  } catch { /* format tak cocok / token kurang -> pakai cadangan */ }
  let m = text.match(/^0*(\d{1,9})$/);
  if (m) return Number(m[1]) || null;
  m = text.match(/^0*(\d{1,6})\s*[\/\-.]/);
  return m ? Number(m[1]) || null : null;
}


// Apakah angka urut ini sudah dipakai di scope (jenis + tahun + platform + PT)?
// Dipakai menolak nomor MANUAL yang bentrok dengan nomor otomatis/manual lain.
function seqTakenInScope(db: any, tid: string, category: string, docType: string | undefined, year: string, seq: number, opts?: { platform?: string; company?: string; operator?: string }): boolean {
  const { mask } = contractMaskFor(db, tid, docType, opts?.operator);
  const company = scopeCompany(mask, opts?.company);
  const mc = operatorScope(db, tid, opts?.operator)?.code || "";
  const key = contractScopeKey(tid, category, docType, year, opts?.platform, company, mc);
  const rec = (db.numberCounters as any[] | undefined)?.find((r) => r.id === key);
  if (rec && Array.isArray(rec.used) && rec.used.includes(seq)) return true;
  const pc = platformCode(opts?.platform);
  const cc = sanitizeCompanyCode(company);
  const dtKey = (docType || "").trim();
  return scoped(db.contracts as Contract[], tid).some((c) => {
    if ((c.createdAt || "").slice(0, 4) !== year) return false;
    if (pc && platformCode((c as any).platform) !== pc) return false;
    if (cc && sanitizeCompanyCode((c as any).companyCode) !== cc) return false;
    if (mc && operatorScope(db, tid, (c as any).operator)?.code !== mc) return false;
    if (dtKey ? (c.docType || "").trim() !== dtKey : (c.category || "").trim() !== (category || "").trim()) return false;
    return (c as any).numberSeq === seq || (c as any).manualSeq === seq;
  });
}

// Catat angka urut nomor manual sebagai "terpakai" di scope urutan otomatisnya. Mengembalikan angkanya (atau null).
function claimManualNumber(db: any, tid: string, category: string, docType: string | undefined, year: string, manual: string, opts?: { platform?: string; company?: string; operator?: string }): number | null {
  const seq = parseManualSeq(db, tid, docType, manual, { ...opts, year });
  if (!seq) return null;
  const { mask } = contractMaskFor(db, tid, docType, opts?.operator);
  const company = scopeCompany(mask, opts?.company);
  const mc = operatorScope(db, tid, opts?.operator)?.code || "";
  const key = contractScopeKey(tid, category, docType, year, opts?.platform, company, mc);
  if (!Array.isArray(db.numberCounters)) db.numberCounters = [];
  let rec = (db.numberCounters as any[]).find((r) => r.id === key);
  if (!rec) {
    rec = { id: key, tenantId: tid, seq: contractScopeBaseline(db, tid, category, docType, year, opts?.platform, company, mc) };
    db.numberCounters.push(rec);
  }
  const used: number[] = Array.isArray(rec.used) ? rec.used : [];
  if (!used.includes(seq)) rec.used = [...used, seq].sort((a, b) => a - b);
  if (Array.isArray(rec.released)) rec.released = rec.released.filter((n: number) => n !== seq);
  return seq;
}

// Dokumen bernomor manual dihapus -> angkanya bebas lagi di urutan otomatis.
function unclaimManualNumber(db: any, tid: string, c: Contract): void {
  const seq = (c as any).manualSeq;
  if (typeof seq !== "number") return;
  const year = (c.createdAt || new Date().toISOString()).slice(0, 4);
  const key = contractScopeKey(tid, c.category, c.docType, year, c.platform, scopeCompany(contractMaskFor(db, tid, c.docType, (c as any).operator).mask, c.companyCode), operatorScope(db, tid, (c as any).operator)?.code || "");
  const rec = (db.numberCounters as any[] | undefined)?.find((r) => r.id === key);
  if (rec && Array.isArray(rec.used)) rec.used = rec.used.filter((n: number) => n !== seq);
}

// Auto agreement number, format token dinamis (lihat numbering-utils.ts).
// Penomoran berpatokan tunggal pada Jenis Dokumen (docType) jika dipilih.
// Nomor urut memakai COUNTER PERSISTEN per (tenant|jenis|tahun) di db.numberCounters.
// Urutan dipisah per jenis dokumen + tahun + platform (+ PT bila format nomor memuat {Company}).
// Nomor manual (dokumen upload) yang sudah dipakai dilewati saat urutan sampai ke angka itu.
function generateContractNumber(
  db: any, tid: string, category: string, docType: string | undefined, year: string,
  opts?: { consume?: boolean; platform?: string; company?: string; operator?: string },
): { number: string; seq: number } {
  const consume = opts?.consume !== false;
  const { mask, dtObj, prefix, dtCode } = contractMaskFor(db, tid, docType, opts?.operator);
  const mitraCode = operatorScope(db, tid, opts?.operator)?.code || "";

  if (!Array.isArray(db.numberCounters)) db.numberCounters = [];
  const key = contractScopeKey(tid, category, docType, year, opts?.platform, scopeCompany(mask, opts?.company), mitraCode);
  let rec = (db.numberCounters as any[]).find((r) => r.id === key);
  if (!rec) {
    rec = { id: key, tenantId: tid, seq: contractScopeBaseline(db, tid, category, docType, year, opts?.platform, scopeCompany(mask, opts?.company), mitraCode) };
    db.numberCounters.push(rec);
  }
  // `used` = nomor yang sudah dipakai dokumen dengan nomor MANUAL (upload). Urutan otomatis tidak
  // melompat saat nomor itu dimasukkan; ia baru dilewati ketika urutan sampai ke angka tersebut.
  const used = new Set<number>(Array.isArray(rec.used) ? rec.used : []);
  // Nomor yang DILEPAS (dokumen batal terbit) dipakai ulang lebih dulu, dari
  // yang terkecil — supaya tidak ada lubang di urutan. Baru kalau kolamnya
  // kosong, counter naik seperti biasa. Pelepasan sendiri dijaga ketat di
  // endpoint release-number (hanya dokumen yang belum pernah beredar).
  const released: number[] = (Array.isArray(rec.released) ? rec.released : []).filter((n: number) => !used.has(n));
  const recycled = released.length > 0 ? Math.min(...released) : null;
  let seq = recycled !== null ? recycled : rec.seq + 1;
  if (recycled === null) while (used.has(seq)) seq++;
  if (consume) {
    if (recycled !== null) rec.released = released.filter((n) => n !== recycled);
    else rec.seq = seq;
  }

  const codes = Array.isArray(dtObj?.extraCodes)
    ? dtObj.extraCodes.map((c: any) => String(c?.value || "").trim().toUpperCase()).filter(Boolean).join(CONTRACT_CODE_SEP)
    : "";
  const now = new Date();
  const number = renderMask(mask, {
    Prefix: prefix, Category: category, DocType: docType || "",
    DocTypeCode: dtCode || prefix, Platform: platformCode(opts?.platform),
    // {Company} = kode perusahaan pilihan form (tidak disisipkan otomatis —
    // hanya muncul bila admin menaruh token ini di format nomor).
    Company: sanitizeCompanyCode(opts?.company), Mitra: mitraCode, Codes: codes,
    Year: Number(year), Month: now.getMonth() + 1, Day: now.getDate(),
  }, seq);
  return { number, seq };
}

// Validasi & normalisasi baris sharing fee dari request body — dipakai oleh
// POST /contracts dan POST /contracts/:id/addendum supaya aturannya konsisten
// di kedua alur (bukan cuma dicegat di frontend, sama seperti mask di atas).
// undefined/bukan array = tidak ada sharing fee (kontrak biasa) → array kosong,
// bukan error, karena field ini opsional ("jika ada sharing fee").
// Bentuk return SATU shape (bukan discriminated union true/false) dengan
// `error` opsional — proyek ini tidak mengaktifkan strict/strictNullChecks
// di tsconfig, jadi narrowing union lewat `if (!result.ok)` tidak selalu
// konsisten diakui compiler; shape tunggal ini menghindarinya sepenuhnya.
function normalizeSharingFeeItems(raw: unknown): { ok: boolean; items: ContractSharingFeeItem[]; error?: string } {
  if (raw === undefined || raw === null) return { ok: true, items: [] };
  if (!Array.isArray(raw)) return { ok: false, items: [], error: "Format sharing fee tidak valid." };
  const items: ContractSharingFeeItem[] = [];
  for (const [i, it] of raw.entries()) {
    const productType = String((it as any)?.productType || "").trim();
    if (!productType) return { ok: false, items: [], error: `Jenis produk pada baris sharing fee ke-${i + 1} wajib diisi.` };
    const rawFeeType = (it as any)?.feeType;
    const feeType: "percentage" | "nominal" | null = rawFeeType === "nominal" ? "nominal" : rawFeeType === "percentage" ? "percentage" : null;
    if (!feeType) return { ok: false, items: [], error: `Tipe fee untuk "${productType}" harus persentase atau nominal.` };
    const value = Number((it as any)?.value);
    if (!Number.isFinite(value) || value < 0) return { ok: false, items: [], error: `Nilai fee untuk "${productType}" harus berupa angka >= 0.` };
    if (feeType === "percentage" && value > 100) return { ok: false, items: [], error: `Persentase fee untuk "${productType}" tidak boleh lebih dari 100%.` };
    const id = typeof (it as any)?.id === "string" && (it as any).id ? (it as any).id : `sf-${Date.now()}-${i}`;
    items.push({ id, productType, feeType, value });
  }
  return { ok: true, items };
}

/**
 * Validasi & normalisasi jadwal termin pembayaran. Mengikuti bentuk yang sama
 * dengan normalizeSharingFeeItems: satu shape return, `error` opsional.
 *
 * `undefined` = field tidak dikirim sama sekali (jangan diubah). Array kosong
 * = memang dikosongkan. Dua hal itu HARUS dibedakan, kalau tidak setiap PUT
 * yang tidak menyertakan paymentTerms akan menghapus seluruh jadwalnya.
 */
function normalizePaymentTerms(raw: unknown): { ok: boolean; items?: ContractPaymentTerm[]; error?: string } {
  if (raw === undefined) return { ok: true, items: undefined };
  if (raw === null) return { ok: true, items: [] };
  if (!Array.isArray(raw)) return { ok: false, error: "Format termin pembayaran tidak valid." };
  if (raw.length > 60) return { ok: false, error: "Maksimal 60 termin pembayaran dalam satu kontrak." };
  const items: ContractPaymentTerm[] = [];
  for (const [i, it] of raw.entries()) {
    const t = it as any;
    const label = String(t?.label || "").trim();
    if (!label) return { ok: false, error: `Nama termin ke-${i + 1} wajib diisi.` };
    const dueDate = String(t?.dueDate || "").slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dueDate)) return { ok: false, error: `Tanggal jatuh tempo "${label}" wajib diisi.` };
    const amountType: "nominal" | "percentage" = t?.amountType === "percentage" ? "percentage" : "nominal";
    const amount = Number(t?.amount);
    if (!Number.isFinite(amount) || amount < 0) return { ok: false, error: `Nilai "${label}" harus berupa angka >= 0.` };
    if (amountType === "percentage" && amount > 100) return { ok: false, error: `Persentase "${label}" tidak boleh lebih dari 100%.` };
    const status = ["belum", "ditagih", "lunas", "batal"].includes(t?.status) ? t.status : "belum";
    const paidAmount = Number(t?.paidAmount);
    const paidDate = String(t?.paidDate || "").slice(0, 10);
    if (paidDate && !/^\d{4}-\d{2}-\d{2}$/.test(paidDate)) return { ok: false, error: `Tanggal bayar "${label}" tidak valid.` };
    // Ditandai lunas tapi tanpa nilai yang diterima = data yang tidak bisa
    // direkonsiliasi. Ditolak di server, bukan cuma diingatkan di UI.
    if (status === "lunas" && (!Number.isFinite(paidAmount) || paidAmount <= 0)) {
      return { ok: false, error: `"${label}" ditandai lunas — isi juga nilai yang diterima.` };
    }
    items.push({
      id: typeof t?.id === "string" && t.id ? t.id : `pt-${Date.now()}-${i}`,
      label, dueDate, amountType, amount, status,
      invoiceNumber: String(t?.invoiceNumber || "").trim() || undefined,
      paidDate: paidDate || undefined,
      paidAmount: Number.isFinite(paidAmount) && paidAmount > 0 ? paidAmount : undefined,
      notes: String(t?.notes || "").slice(0, 300) || undefined,
      lastDueNudgeDate: typeof t?.lastDueNudgeDate === "string" ? t.lastDueNudgeDate : undefined,
    });
  }
  return { ok: true, items };
}

/** Validasi kewajiban kontrak. Bentuk return sama seperti normalizePaymentTerms. */
/** Validasi evaluasi kinerja vendor. undefined = tidak diubah; null = dihapus (dievaluasi ulang dari kosong). */
function normalizeVendorEvaluation(raw: unknown, evaluatorName: string): { ok: boolean; value?: ContractVendorEvaluation | null; error?: string } {
  if (raw === undefined) return { ok: true, value: undefined };
  if (raw === null) return { ok: true, value: null };
  const t = raw as any;
  const rating = Number(t?.rating);
  if (!Number.isFinite(rating) || rating < 1 || rating > 5 || !Number.isInteger(rating)) {
    return { ok: false, error: "Rating evaluasi vendor harus bilangan bulat 1-5." };
  }
  const disputeCount = Number(t?.disputeCount);
  if (!Number.isFinite(disputeCount) || disputeCount < 0) {
    return { ok: false, error: "Jumlah sengketa harus angka >= 0." };
  }
  return {
    ok: true,
    value: {
      rating, disputeCount: Math.round(disputeCount),
      onTimeDelivery: typeof t?.onTimeDelivery === "boolean" ? t.onTimeDelivery : undefined,
      notes: String(t?.notes || "").slice(0, 300) || undefined,
      evaluatedByName: evaluatorName,
      evaluatedAt: new Date().toISOString(),
    },
  };
}

function normalizeObligations(db: any, tid: string, raw: unknown): { ok: boolean; items?: ContractObligation[]; error?: string } {
  if (raw === undefined) return { ok: true, items: undefined };
  if (raw === null) return { ok: true, items: [] };
  if (!Array.isArray(raw)) return { ok: false, error: "Format kewajiban tidak valid." };
  if (raw.length > 100) return { ok: false, error: "Maksimal 100 kewajiban dalam satu kontrak." };
  const items: ContractObligation[] = [];
  for (const [i, it] of raw.entries()) {
    const t = it as any;
    const title = String(t?.title || "").trim();
    if (!title) return { ok: false, error: `Nama kewajiban ke-${i + 1} wajib diisi.` };
    const dueDate = String(t?.dueDate || "").slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dueDate)) return { ok: false, error: `Tanggal jatuh tempo "${title}" wajib diisi.` };
    const recurrence = ["none", "monthly", "quarterly", "yearly"].includes(t?.recurrence) ? t.recurrence : "none";
    const status = ["open", "done", "waived"].includes(t?.status) ? t.status : "open";
    // Penanggung jawab diverifikasi ke daftar user tenant ini — nama yang
    // diketik bebas dari client tidak bisa dipercaya untuk menargetkan
    // notifikasi. Nama ikut disimpan (denormalisasi) supaya riwayat tetap
    // terbaca walau user-nya dihapus kemudian.
    let ownerId: string | undefined;
    let ownerName: string | undefined;
    if (t?.ownerId) {
      const u = (db.users as User[]).find((x) => x.id === t.ownerId && x.tenantId === tid);
      if (!u) return { ok: false, error: `Penanggung jawab "${title}" tidak ditemukan di perusahaan ini.` };
      ownerId = u.id; ownerName = u.name;
    }
    items.push({
      id: typeof t?.id === "string" && t.id ? t.id : `ob-${Date.now()}-${i}`,
      title, dueDate, recurrence, status, ownerId, ownerName,
      clauseId: String(t?.clauseId || "") || undefined,
      clauseTitle: String(t?.clauseTitle || "") || undefined,
      completedAt: typeof t?.completedAt === "string" ? t.completedAt : undefined,
      completedByName: typeof t?.completedByName === "string" ? t.completedByName : undefined,
      notes: String(t?.notes || "").slice(0, 300) || undefined,
      lastDueNudgeDate: typeof t?.lastDueNudgeDate === "string" ? t.lastDueNudgeDate : undefined,
    });
  }
  return { ok: true, items };
}

// Snapshot data master vendor PADA SAAT kontrak dibuat (lihat komentar
// ContractVendorSnapshot di types.ts) — sengaja dibangun ULANG dari db.vendors
// di server, TIDAK dari field snapshot yang mungkin dikirim client, supaya
// data finansial (PPh, rekening bank) tidak bisa dipalsukan lewat request body.
function buildVendorSnapshot(db: any, tid: string, vendorId: unknown): ContractVendorSnapshot | undefined {
  if (typeof vendorId !== "string" || !vendorId) return undefined;
  const v = (db.vendors as VendorData[]).find((x) => x.id === vendorId && x.tenantId === tid);
  if (!v) return undefined;
  return {
    vendorId: v.id, name: v.name, npwp: v.npwp, picName: v.picName, picPhone: v.picPhone,
    email: v.email, address: v.address, bankAccountNumber: v.bankAccountNumber,
    bankAccountName: v.bankAccountName, bankName: v.bankName, bankBranch: v.bankBranch,
    pphRatePercent: v.pphRatePercent,
  };
}

app.post("/api/master-contracts/upload", requireAuth, uploadContractDoc.single('file'), async (req: AuthedRequest, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded" });
  const fileName = cleanFileName(req.file.originalname);
  const format = sniffFormat(req.file.buffer, fileName);
  if (!format) {
    return res.status(400).json({ error: "Isi berkas tidak dikenali sebagai PDF, Word, JPG, atau PNG yang valid." });
  }
  // Nama key mengikuti format hasil deteksi (bukan ekstensi dari klien).
  const key = uploadFileKey("x" + extForFormat(format, fileName));
  const ref = buildDocumentRef(req.file.buffer, await storeFile(req.file.buffer, key, req.file.mimetype), fileName, format, req.user?.name);
  // `url` tetap dikembalikan di top-level: dipakai alur lama (Perpanjang,
  // Daftarkan Dokumen Arsip). `document` = metadata lengkap utk alur Upload
  // Dokumen (disimpan sbg originalDocument, lihat POST /api/contracts).
  res.json({ url: ref.url, document: ref });
});

// Pecah teks mentah hasil ekstraksi PDF/DOCX jadi array clauses[] siap-edit
// (satu blok utuh) — dipakai fitur "Upload Dokumen (mode Template Sendiri)":
// user upload file kontrak sendiri, ISI FILE-NYA (apa adanya, TANPA dipecah
// per pasal/preamble/closing) jadi bisa diedit penuh di editor yang sama dgn
// mode "Buat dari Template" (sisip token, dst), BUKAN cuma viewer statis.
//
// SENGAJA TIDAK mencoba mendeteksi struktur (heading "PASAL N", numbering
// polos "1.2.3", "LAMPIRAN A/B", dst) — format kontrak upload user bisa
// macam-macam & regex apapun cuma cocok utk SEBAGIAN kasus, sementara pas
// gagal cocok, taruhannya adalah narasi pembuka/isi asli malah HILANG atau
// ketuker sama placeholder sistem (lihat histori bug sebelumnya). Jadi
// pendekatannya dibalik: TIDAK ADA pemisah sama sekali, seluruh teks file
// ditaruh utuh (urut, apa adanya) jadi SATU pasal tanpa judul yang bisa
// diedit bebas dari atas sampai bawah — lebih jujur & lebih aman drpd
// auto-split yang gampang salah tebak.
// Coba deteksi struktur "PASAL N" (dan potong blok tanda tangan di ujung)
// dari teks hasil ekstraksi, supaya dokumen upload yang formatnya rapi
// tampil TERPISAH per pasal + narasi pembuka di preview — sama seperti mode
// "Buat dari Template" — bukan cuma satu blok teks raksasa (lihat komentar
// extractedTextToSingleClause di atas soal alasan awal kenapa dulu SENGAJA
// tidak mencoba memisah struktur sama sekali).
//
// TETAP KONSERVATIF sesuai alasan di atas: hanya dipakai kalau ditemukan
// MINIMAL 2 baris "PASAL N" berurutan (heading pasal jelas, bukan kebetulan
// kata "pasal" nongol sekali di tengah kalimat naratif) — kalau tidak
// cukup yakin, fungsi ini return null dan caller jatuh balik ke
// extractedTextToSingleClause (satu blok utuh, perilaku lama, tetap aman
// utk format dokumen apa pun yang tidak/belum dikenali di sini).
function extractedTextToStructuredClauses(
  rawText: string,
): { preamble: string; closing: string; clauses: { title: string; content: string }[] } | null {
  const escapeHtml = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const toHtmlParagraphs = (block: string): string => {
    const trimmed = block.replace(/[ \t]+/g, " ").replace(/\n{3,}/g, "\n\n").trim();
    if (!trimmed) return "<p></p>";
    const withBreaks = escapeHtml(trimmed).replace(/\n[ \t]*\n/g, "<br><br>").replace(/\n/g, "<br>");
    return `<p>${withBreaks}</p>`;
  };
  const lines = rawText.replace(/\r\n/g, "\n").split("\n");
  // "PASAL 1", "Pasal 1:", "PASAL I -", dst — heading pasal, opsional teks
  // judul menyusul di baris yang sama.
  const pasalRe = /^\s*PASAL\s+([0-9]+|[IVXLCDM]+)\b\s*[:.\-–]?\s*(.*)$/i;
  const matches: { idx: number; inline: string }[] = [];
  lines.forEach((line, idx) => {
    const m = line.match(pasalRe);
    if (m) matches.push({ idx, inline: (m[2] || "").trim() });
  });
  if (matches.length < 2) return null;

  // Heading judul pasal beda-beda gayanya antar dokumen — kadang HURUF
  // BESAR SEMUA (mis. "RUANG LINGKUP KERJASAMA"), kadang Title Case biasa
  // (mis. "Definisi & Penafsiran", "Kerahasiaan Informasi (Non-disclosure)")
  // — beda dari isi ayat yang berupa kalimat panjang huruf kecil biasa
  // (mis. "1.1 Pihak Kedua setuju untuk menyediakan..."). Diterima sbg
  // heading kalau salah satu dari dua pola ini terpenuhi, DAN barisnya
  // pendek & tidak diakhiri tanda baca kalimat (titik/titik dua/titik
  // koma — ciri paragraf, bukan judul) & tidak diawali nomor ayat ("1.1 ").
  const looksLikeHeading = (line: string): boolean => {
    const t = line.trim();
    if (!t || t.length > 90) return false;
    if (/[.:;]$/.test(t)) return false;
    if (/^\d+[.)]/.test(t)) return false;
    const letters = t.replace(/[^A-Za-zÀ-ÿ]/g, "");
    if (letters.length < 3) return false;
    const upper = letters.replace(/[^A-Z]/g, "");
    if (upper.length / letters.length > 0.7) return true; // HURUF BESAR SEMUA
    // Title Case: mayoritas kata (yang punya huruf) diawali huruf besar.
    const letterWords = t.split(/\s+/).filter((w) => /[A-Za-zÀ-ÿ]/.test(w));
    if (letterWords.length === 0 || letterWords.length > 8) return false;
    const titleCaseWords = letterWords.filter((w) => /^[^a-zà-ÿ]*[A-ZÀ-Ý]/.test(w));
    return titleCaseWords.length / letterWords.length >= 0.6;
  };
  // "RUANG LINGKUP KERJASAMA" -> "Ruang Lingkup Kerjasama", supaya konsisten
  // dgn gaya judul pasal mode Template (numbering "Pasal N" sendiri sudah
  // ditambah otomatis oleh preview, lihat numLabelId di App.tsx — TIDAK
  // ikut ditaruh di title di sini, cukup teks judulnya saja).
  const prettyHeading = (raw: string): string => {
    const t = raw.trim();
    if (!t) return t;
    const isAllCaps = t === t.toUpperCase() && /[A-Z]/.test(t);
    if (!isAllCaps) return t;
    return t.toLowerCase().replace(/(^|[\s(])([a-zà-ÿ])/g, (_m, sp, c) => sp + c.toUpperCase());
  };
  // Blok tanda tangan ("PIHAK PERTAMA" / "PIHAK KEDUA" + placeholder ttd di
  // bawahnya) sudah punya bagian tampilan sendiri di preview sistem (lihat
  // blok TTD sebaris di App.tsx) — kalau ikut kebawa jadi isi pasal
  // terakhir, jadinya dobel. Potong di titik ini kalau ketemu; sisanya
  // dibuang dari isi pasal (berkas ASLINYA tetap utuh tersimpan, cuma versi
  // teks-yang-diedit ini yang tidak mengulang blok ttd).
  //
  // Dua gaya baris judul TTD yang ditemukan di dokumen nyata:
  //  - vertikal: "PIHAK PERTAMA" sendirian di satu baris, "PIHAK KEDUA" di
  //    baris lain (dipakai contoh sebelumnya);
  //  - sebaris/kolom: "PIHAK PERTAMA        PIHAK KEDUA" jadi SATU baris
  //    (kolom kiri-kanan yang di-flatten oleh pdf-parse). Regex kedua HANYA
  //    cocok kalau baris itu literally DIMULAI dgn satu label & DIAKHIRI
  //    persis dgn label satunya (boleh ada spasi/pemisah di tengah) — jadi
  //    kalimat narasi biasa yang kebetulan menyebut kedua label ("...
  //    disepakati oleh Pihak Pertama dan Pihak Kedua berhak menuntut...")
  //    TIDAK ikut kepotong, karena ada kata lain sebelum/sesudah label itu.
  //  Dicari mulai dari heading PASAL TERAKHIR (bukan dari pasal pertama)
  //  supaya tidak salah kepotong kalau ada pasal di tengah yang kebetulan
  //  (jarang, tapi tetap dijaga) menyebut label ini di baris tersendiri.
  const sigLineRe = /^\s*PIHAK\s+(PERTAMA|KEDUA)\s*[:.]?\s*$/i;
  const sigRowRe =
    /^\s*PIHAK\s+PERTAMA\b[\s\S]*\bPIHAK\s+KEDUA\s*[:.]?\s*$|^\s*PIHAK\s+KEDUA\b[\s\S]*\bPIHAK\s+PERTAMA\s*[:.]?\s*$/i;
  let sigIdx = -1;
  for (let i = matches[matches.length - 1].idx; i < lines.length; i++) {
    if (sigLineRe.test(lines[i]) || sigRowRe.test(lines[i])) { sigIdx = i; break; }
  }
  const bodyEnd = sigIdx !== -1 ? sigIdx : lines.length;

  // Baris-baris PENDEK di paling atas dokumen (sebelum PASAL pertama)
  // biasanya kop surat asli file-nya sendiri (nama perusahaan, alamat,
  // telepon, judul dokumen, nomor) — semua ini SUDAH ditampilkan sendiri
  // oleh kop & judul kontrak versi SISTEM di atas area preview, jadi kalau
  // ikut masuk ke narasi pembuka di sini, isinya dobel persis. Heuristik:
  // baris pendek (< 70 karakter — kop/nomor/judul biasanya begitu) di awal
  // dibuang duluan, SAMPAI ketemu baris yang cukup panjang (kalimat narasi
  // sungguhan, mis. "Pada hari ini, ... kami yang bertandatangan..."), atau
  // sampai maksimal 8 baris. Kalau SEMUA baris sebelum PASAL pertama pendek
  // (dokumennya memang singkat, tidak ada kop terpisah) atau pemotongan ini
  // akan menghabiskan preamble sampai kosong, TIDAK ADA yang dibuang sama
  // sekali — lebih aman membiarkan dobel drpd salah buang isi asli.
  const MAX_HEADER_LINES = 8;
  const NARRATIVE_MIN_LEN = 70;
  const rawPreambleLines = lines.slice(0, matches[0].idx);
  let headerCut = 0;
  while (
    headerCut < rawPreambleLines.length &&
    headerCut < MAX_HEADER_LINES &&
    rawPreambleLines[headerCut].trim().length < NARRATIVE_MIN_LEN
  ) {
    headerCut++;
  }
  const trimmedHasContent = rawPreambleLines.slice(headerCut).some((l) => l.trim().length > 0);
  const preambleLines = trimmedHasContent ? rawPreambleLines.slice(headerCut) : rawPreambleLines;

  // Mode Template punya kotak TERPISAH untuk "Narasi Pembuka" vs "Kalimat
  // Penutup Pembuka" (baku, mis. "Masing-masing pihak sepakat ... sebagai
  // berikut:") — lihat closingStatement di App.tsx. Supaya strukturnya
  // SAMA utk dokumen upload, kalimat transisi baku ini dipisah dari narasi
  // pembuka di sini, bukan ikut jadi satu paragraf. Cirinya: kalimat
  // TERAKHIR sebelum PASAL pertama, diakhiri titik dua (":"). Awal
  // kalimatnya dicari mundur maks 4 baris sampai ketemu baris sebelumnya
  // yang diakhiri tanda baca kalimat (. / ." / dst) — itu tandanya kalimat
  // BARU dimulai setelahnya. Kalau tidak ketemu batas yang jelas dalam
  // jangkauan itu, TIDAK dipisah sama sekali (tetap satu narasi pembuka
  // utuh seperti sebelumnya) — lebih aman drpd salah potong di tengah
  // kalimat.
  let closing = "";
  let openingLines = preambleLines;
  let lastNonEmptyIdx = -1;
  for (let i = preambleLines.length - 1; i >= 0; i--) {
    if (preambleLines[i].trim()) { lastNonEmptyIdx = i; break; }
  }
  if (lastNonEmptyIdx !== -1 && preambleLines[lastNonEmptyIdx].trim().endsWith(":")) {
    const MAX_BACK = 4;
    let startIdx = -1;
    for (let i = lastNonEmptyIdx - 1, back = 0; i >= 0 && back < MAX_BACK; i--, back++) {
      if (/[."”'")]\s*$/.test(preambleLines[i])) { startIdx = i + 1; break; }
    }
    if (startIdx === -1 && lastNonEmptyIdx === 0) startIdx = 0;
    if (startIdx !== -1) {
      closing = preambleLines.slice(startIdx, lastNonEmptyIdx + 1).join("\n").trim();
      openingLines = preambleLines.slice(0, startIdx);
    }
  }
  const preamble = openingLines.join("\n").trim();
  const clauses = matches.map((m, i) => {
    const end = i + 1 < matches.length ? matches[i + 1].idx : bodyEnd;
    let contentStart = m.idx + 1;
    let heading = m.inline;
    if (!heading && contentStart < end && looksLikeHeading(lines[contentStart])) {
      heading = lines[contentStart].trim();
      contentStart += 1;
    }
    const content = lines.slice(contentStart, end).join("\n");
    return { title: prettyHeading(heading), content: toHtmlParagraphs(content) };
  });
  return { preamble, closing, clauses };
}

function extractedTextToSingleClause(rawText: string): { title: string; content: string }[] {
  const escapeHtml = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  // PENTING: JANGAN nebak mana "baris kosong ganda = paragraf baru" vs mana
  // "cuma baris tunggal biasa" lalu buang salah satunya — banyak extractor
  // (pdf-parse termasuk, ketemu pas testing PDF hasil reportlab) BALIKIN
  // TIAP BARIS dipisah newline TUNGGAL, TERMASUK antar paragraf yang beda
  // (nggak ada baris kosong sama sekali di teks mentahnya walau di PDF-nya
  // kelihatan berjarak). Kalau newline tunggal ini di-collapse jadi spasi
  // (perilaku lama), SEMUA baris nempel jadi satu paragraf raksasa tanpa
  // jeda — persis bug yang dilaporkan user. Jadi di sini setiap newline,
  // TUNGGAL ATAUPUN GANDA, SELALU dipertahankan sbg <br> (baris kosong
  // ganda dapat <br><br> — jarak lebih lega) — tanpa asumsi struktur
  // apapun, cuma preserve line-break persis apa adanya dari hasil ekstrak.
  const toHtmlParagraphs = (block: string): string => {
    const trimmed = block.replace(/[ \t]+/g, " ").replace(/\n{3,}/g, "\n\n").trim();
    if (!trimmed) return "<p></p>";
    const withBreaks = escapeHtml(trimmed)
      .replace(/\n[ \t]*\n/g, "<br><br>")
      .replace(/\n/g, "<br>");
    return `<p>${withBreaks}</p>`;
  };
  const whole = rawText.trim();
  return whole ? [{ title: "", content: toHtmlParagraphs(whole) }] : [];
}

// Ekstrak teks mentah dari PDF (teks asli, BUKAN hasil scan/gambar) atau
// DOCX, lalu jadikan satu clause siap-edit (lihat extractedTextToSingleClause).
// SENGAJA tanpa OCR (lihat diskusi produk) — utk PDF hasil scan/foto,
// pdf-parse akan mengembalikan teks kosong/nyaris kosong, dan endpoint ini
// otomatis melapor `supported:false` dgn pesan yg jelas, bukan berpura-pura
// berhasil dgn hasil kosong/berantakan.
app.post("/api/master-contracts/extract-text", requireAuth, upload.single("file"), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "Tidak ada berkas diunggah" });
  const name = (req.file.originalname || "").toLowerCase();
  const mime = req.file.mimetype || "";
  try {
    let text = "";
    let pageCount = 1;
    if (mime === "application/pdf" || name.endsWith(".pdf")) {
      // pdf-parse v2: API class-based (PDFParse), BUKAN lagi fungsi
      // pdf(buffer) seperti v1 — lihat README paketnya utk migrasi.
      const { PDFParse } = await import("pdf-parse");
      const parser = new PDFParse({ data: req.file.buffer });
      const result = await parser.getText();
      await parser.destroy();
      text = String(result?.text || "");
      // pdf-parse v2 menyisipkan marker batas halaman "-- N of M --" di antara
      // tiap halaman — kalau tidak dibuang, ikut kebawa jadi bagian ISI pasal
      // terakhir per halaman (ketemu pas smoke test manual). Dibuang di sini,
      // BUKAN cuma di-trim, karena posisinya bisa di tengah teks (antar
      // halaman), bukan cuma di ujung.
      text = text.replace(/^\s*--\s*\d+\s+of\s+\d+\s*--\s*$/gim, "");
      // Footer/header "Halaman 1 dari 2" / "Page 1 of 2" dari dokumen ASLI
      // (bukan marker pdf-parse di atas) ikut ke-extract juga karena
      // posisinya literal di teks halaman — kalau tidak dibuang, muncul
      // sebagai baris nyempil di tengah pasal (di batas antar halaman) atau
      // di awal dokumen (ketuker jadi "bagian narasi pembuka"). Dibuang di
      // sini juga, dgn alasan sama persis: bisa di tengah teks, bukan cuma
      // di ujung.
      text = text.replace(/^\s*Halaman\s+\d+\s+dari\s+\d+\s*$/gim, "");
      text = text.replace(/^\s*Page\s+\d+\s+of\s+\d+\s*$/gim, "");
      pageCount = Number(result?.total) || 1;
    } else if (
      mime === "application/vnd.openxmlformats-officedocument.wordprocessingml.document" ||
      name.endsWith(".docx")
    ) {
      const { value } = await mammoth.extractRawText({ buffer: req.file.buffer });
      text = String(value || "");
    } else {
      return res.json({
        supported: false,
        reason: "Format berkas ini (selain PDF/.docx teks-asli) belum bisa dibaca otomatis tanpa OCR — misalnya .doc lama atau hasil scan/gambar.",
        text: "",
        clauses: [],
      });
    }
    const cleaned = text.replace(/\u0000/g, "").trim();
    // Heuristik deteksi "PDF ini sebenarnya hasil scan/gambar (atau raster
    // hasil export screenshot, mis. html2canvas)" — dicek PER HALAMAN, bukan
    // cuma total, supaya dokumen panjang tapi tiap halamannya minim teks
    // (footer doang, isinya gambar) tetap kena deteksi. ~150 karakter/halaman
    // adalah ambang longgar — kontrak sungguhan biasanya ratusan-ribuan
    // karakter per halaman.
    const avgCharsPerPage = cleaned.length / Math.max(1, pageCount);
    if (cleaned.length < 20 || avgCharsPerPage < 150) {
      return res.json({
        supported: false,
        reason: "Nyaris tidak ada teks yang bisa dibaca dari berkas ini — kemungkinan hasil scan/foto (gambar) atau PDF hasil export gambar, bukan PDF teks asli. Fitur ini sengaja TIDAK memakai OCR, jadi pasal tidak bisa diekstrak otomatis untuk berkas seperti ini.",
        text: cleaned,
        clauses: [],
      });
    }
    // Coba dulu deteksi struktur "PASAL N" (lihat
    // extractedTextToStructuredClauses) supaya dokumen upload yang
    // formatnya rapi tampil terpisah per pasal + narasi pembuka di preview,
    // sama seperti mode "Buat dari Template". Kalau tidak cukup yakin
    // (< 2 heading pasal terdeteksi), jatuh balik ke perilaku lama: seluruh
    // isi file ikut utuh (urut, apa adanya) jadi SATU pasal tanpa judul,
    // tanpa preamble terpisah — supaya format dokumen yang tidak dikenali
    // tetap aman (isi tidak pernah hilang/ketuker cuma karena tebakan
    // struktur meleset).
    const structured = extractedTextToStructuredClauses(cleaned);
    const clauses = structured ? structured.clauses : extractedTextToSingleClause(cleaned);
    const preambleOut = structured ? structured.preamble : "";
    const closingOut = structured ? structured.closing : "";
    res.json({ supported: true, text: cleaned, preamble: preambleOut, clauses, closing: closingOut });
  } catch (err: any) {
    logger.error({ err }, "Gagal mengekstrak teks dari berkas upload");
    res.json({
      supported: false,
      reason: "Gagal membaca berkas ini (kemungkinan rusak atau format tidak didukung).",
      text: "",
      clauses: [],
    });
  }
});

// Upload lampiran dokumen DCS (Word/PDF langsung, bukan form terstruktur di
// sistem) — hasilnya cuma URL, dipakai mengisi field `appendix[].url` yang
// sudah ada, tanpa perubahan skema.
app.post("/api/dcs/lampiran-upload", requireAuth, uploadLampiran.single("file"), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "Tidak ada berkas diunggah" });
  const stored = await storeFile(req.file.buffer, uploadFileKey(req.file.originalname), req.file.mimetype);
  res.json({ url: stored.url, name: req.file.originalname });
});

// Company logo upload (for the DCS letterhead preset). Returns both the
// public url (for the settings-page thumbnail) and the raw storage key (for
// dcs/routes.ts to fetchFile() at compose time) — same two-step convention
// as master-contracts/upload: this just uploads, the caller still needs to
// PUT /api/settings to actually persist the returned fields onto the tenant.
app.post("/api/settings/company-logo", requireAuth, requirePerm("settings.manage"), upload.single("file"), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "Tidak ada berkas" });
  if (!/^image\/(png|jpe?g)$/.test(req.file.mimetype)) {
    return res.status(400).json({ error: "Logo harus berformat PNG atau JPEG" });
  }
  const key = `company-logo-${Date.now()}-${req.file.originalname.replace(/[^\w.\-]/g, "_")}`;
  const stored = await storeFile(req.file.buffer, key, req.file.mimetype);
  res.json({ url: stored.url, key: stored.key, mimeType: req.file.mimetype });
});

// Upload logo Pihak Kedua — beda dari company-logo di atas (yang tenant-wide
// utk Pihak Pertama/perusahaan sendiri): ini per-kontrak, jadi TIDAK
// menyimpan ke appSettings sama sekali, cuma mengunggah berkas & balikin
// url/key-nya. Penyimpanan ke field party2LogoUrl kontrak terjadi lewat PUT
// /api/contracts/:id yang sudah ada (lihat komentar showLetterhead/
// party2LogoUrl di situ) — konsisten dgn alur "Edit Data Pihak & Kontrak" yg
// juga baru benar-benar tersimpan setelah tombol Simpan di modal itu diklik.
app.post("/api/contracts/:id/party2-logo", requireAuth, requirePerm("contract.edit"), upload.single("file"), async (req: AuthedRequest, res) => {
  if (!req.file) return res.status(400).json({ error: "Tidak ada berkas" });
  if (!/^image\/(png|jpe?g)$/.test(req.file.mimetype)) {
    return res.status(400).json({ error: "Logo harus berformat PNG atau JPEG" });
  }
  const key = `party2-logo-${req.params.id}-${Date.now()}-${req.file.originalname.replace(/[^\w.\-]/g, "_")}`;
  const stored = await storeFile(req.file.buffer, key, req.file.mimetype);
  res.json({ url: stored.url, key: stored.key, mimeType: req.file.mimetype });
});

// Bangun daftar rangkap fisik kontrak dari pilihan form (jumlah rangkap +
// bermeterai/tidak). Konvensi meterai rangkap 2 mengikuti praktik umum:
// rangkap pertama meterai di sisi Pihak Pertama, rangkap kedua di sisi
// Pihak Kedua — labelnya eksplisit agar tertulis jelas di arsip & cetakan.
function buildContractCopies(copyCount: number, hasMaterai: boolean): any[] {
  const count = copyCount === 2 ? 2 : 1;
  const now = new Date().toISOString();
  const pihak = ["Pihak Pertama", "Pihak Kedua"];
  return Array.from({ length: count }, (_, i) => {
    const idx = i + 1;
    const materaiOn = hasMaterai ? (count === 2 ? pihak[i] : pihak[0]) : undefined;
    const label = count === 2
      ? `Rangkap ${idx} — ${hasMaterai ? `Meterai pada ${materaiOn}` : "Tanpa Meterai"}`
      : `Rangkap Tunggal — ${hasMaterai ? `Meterai pada ${pihak[0]}` : "Tanpa Meterai"}`;
    return { index: idx, label, materaiOn, heldBy: pihak[i] || pihak[0], status: "Disimpan", updatedAt: now };
  });
}

app.post("/api/contracts", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  // HR/GA hanya membuat kontrak karyawan; kontrak eksternal lewat Legal.
  if (req.user!.role === "hr_ga" && !(req.body?.party2Type === "Karyawan" || req.body?.party2Type === "Employee")) {
    return res.status(403).json({ error: "HR/GA hanya dapat membuat kontrak karyawan. Kontrak eksternal diajukan lewat Permintaan Kontrak ke Legal." });
  }
  // Upload Dokumen: berkas ASLI user = dokumen kontrak utama. Metadata berkas
  // TIDAK dipercaya dari klien — dibaca ulang dari storage (ukuran, hash,
  // format) berdasarkan key hasil /api/master-contracts/upload. Dilakukan
  // SEBELUM loadDB() karena ada await (cache DB tetap koheren).
  const isUploadSource = req.body.creationMode === "upload";
  let originalDocument: StoredDocumentRef | undefined;
  if (isUploadSource) {
    const up = req.body.uploadedDocument || {};
    const key = typeof up.key === "string" ? up.key : "";
    const url = typeof up.url === "string" ? up.url : "";
    if (!/^file-\d+-\d+\.(pdf|docx|doc|jpg|png)$/i.test(key) || !url.endsWith("/" + key)) {
      return res.status(400).json({ error: "Berkas dokumen wajib diunggah untuk mode Upload Dokumen." });
    }
    let buf: Buffer;
    try {
      buf = await readStoredDocument({ key, url } as StoredDocumentRef, uploadDir);
    } catch {
      return res.status(400).json({ error: "Berkas yang diunggah tidak ditemukan di penyimpanan — unggah ulang." });
    }
    const fileName = cleanFileName(up.fileName, key);
    const format = sniffFormat(buf, fileName);
    if (!format) return res.status(400).json({ error: "Isi berkas tidak dikenali sebagai dokumen yang valid." });
    originalDocument = buildDocumentRef(buf, { url, key }, fileName, format, req.user!.name);
  }

  const db = loadDB();
  const tid = tenantOf(req);
  const company = companyNameFor(db, tid);
  const currentYear = new Date().getFullYear().toString();
  const isUpload = !!req.body.masterPdfUrl || isUploadSource;
  // Dokumen UNGGAH PDF murni: nomor diisi FREE TEXT (nomor dari vendor/penerbit),
  // BUKAN auto-generate — dan TIDAK mengonsumsi counter (nomor kita tetap urut
  // untuk dokumen yg dibuat di sistem). Kalau manualNumber kosong, jatuh ke
  // penomoran otomatis seperti biasa.
  const manualNumber = typeof req.body.manualNumber === "string" ? req.body.manualNumber.trim() : "";
  // Platform kerja sama (opsional) — wajib salah satu dari master data bila diisi.
  const platform = typeof req.body.platform === "string" ? req.body.platform.trim().slice(0, 60) : "";
  // Perusahaan (PT) — mengisi token {Company} di nomor & jadi folder utama
  // Arsip Eksternal. Diambil dari daftar Kelola Perusahaan; id tak dikenal
  // ditolak supaya tidak diam-diam menghasilkan nomor tanpa segmen perusahaan.
  const numberCompany = resolveNumberCompany(db, req.body.companyId);
  if (req.body.companyId && !numberCompany) {
    return res.status(400).json({ error: "Perusahaan yang dipilih tidak ditemukan atau tidak aktif (Konfigurasi > Kelola Perusahaan)." });
  }
  // Platform wajib milik PT yang dipilih — kecuali diisi manual lewat pilihan
  // "Lainnya" (platformCustom), yang otomatis jadi folder & segmen nomor baru.
  const platformErr = validateContractPlatform(db, tid, numberCompany?.id, platform, req.body.platformCustom === true);
  if (platformErr) return res.status(400).json({ error: platformErr });
  const bodyOperator = typeof req.body.operator === "string" && req.body.operator.trim() ? req.body.operator.trim().slice(0, 120) : undefined;
  let contractNumber: string, numberSeq: number | undefined, manualSeq: number | undefined;
  if (manualNumber) {
    contractNumber = manualNumber.slice(0, 80);
    numberSeq = undefined;
    {
      const dupText = (db.contracts as Contract[]).some((c) => c.tenantId === tid && (c.contractNumber || "").trim().toLowerCase() === contractNumber.trim().toLowerCase());
      if (dupText) return res.status(409).json({ error: `Nomor "${contractNumber}" sudah terpakai oleh dokumen lain.` });
      const wantSeq = parseManualSeq(db, tid, req.body.docType, contractNumber, { platform, company: numberCompany?.code, year: currentYear, operator: bodyOperator });
      if (wantSeq && seqTakenInScope(db, tid, req.body.category || "General", req.body.docType, currentYear, wantSeq, { platform, company: numberCompany?.code, operator: bodyOperator })) {
        return res.status(409).json({ error: `Nomor urut ${wantSeq} sudah terpakai untuk jenis dokumen, PT, dan platform ini. Pilih nomor lain atau kosongkan agar nomor dibuat otomatis.` });
      }
    }
    // Nomor manual ikut tercatat di urutan otomatis (scope: jenis + tahun + platform [+ PT]) sebagai "terpakai".
    manualSeq = claimManualNumber(db, tid, req.body.category || "General", req.body.docType, currentYear, contractNumber, { platform, company: numberCompany?.code, operator: bodyOperator }) ?? undefined;
  } else {
    const gen = generateContractNumber(db, tid, req.body.category, req.body.docType, currentYear, { platform, company: numberCompany?.code, operator: bodyOperator });
    contractNumber = gen.number;
    numberSeq = gen.seq;
  }

  const sharingFeeResult = normalizeSharingFeeItems(req.body.sharingFeeItems);
  if (!sharingFeeResult.ok) return res.status(400).json({ error: sharingFeeResult.error });

  const newContract: Contract = {
    id: "ctr-" + Date.now(),
    tenantId: tid,
    createdById: req.user!.id,
    createdByName: req.user!.name,
    requestingDivision: isDivisionRole(req.body.requestingDivision) ? req.body.requestingDivision : undefined,
    templateId: req.body.templateId || "",
    templateSnapshot: captureTemplateSnapshot(db, tid, req.body.templateId),
    contractNumber,
    numberSeq,
    manualSeq,
    title: req.body.title || `Dokumen Baru ${req.body.docType || req.body.category || ""}`.trim(),
    category: req.body.category || "General",
    party1Name: company,
    party2Name: req.body.party2Name,
    party2Type: req.body.party2Type || "Vendor",
    parties: req.body.parties || [
      { role: "Pihak Pertama", name: company },
      { role: "Pihak Kedua", name: req.body.party2Name || "Pihak Kedua" }
    ],
    startDate: req.body.startDate,
    endDate: req.body.endDate,
    contractValue: Number(req.body.contractValue) || 0,
    currency: req.body.currency || "IDR",
    // "Aktif" diizinkan langsung saat create: registrasi dokumen upload dari
    // Arsip adalah kontrak yang sudah berjalan — dia lahir Aktif, bukan Draft.
    status: ["Draft", "Aktif", "Archived"].includes(req.body.status) ? req.body.status : "Draft",
    reminderDaysBefore: req.body.reminderDaysBefore || 30,
    isAutoRenew: false, // fitur perpanjangan otomatis dihapus
    variables: req.body.variables || {},
    // Upload Dokumen: isi kontrak ADALAH berkasnya — tidak diparsing ke
    // struktur pasal template (itu yang dulu merusak kop/tabel/TTD).
    clauses: isUploadSource ? [] : (req.body.clauses || []),
    creationMode: isUploadSource ? "upload" : "smart",
    documentSource: isUploadSource ? "upload" : "template",
    originalDocument,
    currentDocument: originalDocument,
    currentDocumentVersion: originalDocument ? 0 : undefined,
    masterPdfUrl: originalDocument ? originalDocument.url : (req.body.masterPdfUrl || null),
    docType: req.body.docType || undefined,
    platform: platform || undefined,
    operator: typeof req.body.operator === "string" && req.body.operator.trim() ? req.body.operator.trim().slice(0, 120) : undefined,
    employmentType: typeof req.body.employmentType === "string" && req.body.employmentType.trim() ? req.body.employmentType.trim().slice(0, 80) : undefined,
    division: typeof req.body.division === "string" && req.body.division.trim() ? req.body.division.trim().slice(0, 80) : undefined,
    companyId: numberCompany?.id,
    companyName: numberCompany?.name,
    companyCode: numberCompany?.code,
    notes: req.body.notes || undefined,
    subFolderId: req.body.subFolderId || undefined,
    copies: buildContractCopies(Number(req.body.copyCount) || 1, !!req.body.hasMaterai),
    sharingFeeItems: sharingFeeResult.items.length > 0 ? sharingFeeResult.items : undefined,
    vendorSnapshot: buildVendorSnapshot(db, tid, req.body.vendorId),
    // Detail pihak opsional (narasi pembuka) — lihat comment di types.ts.
    party1Address: req.body.party1Address || undefined,
    party1Position: req.body.party1Position || undefined,
    party1IdLabel: req.body.party1IdLabel || undefined,
    party1IdNumber: req.body.party1IdNumber || undefined,
    party2Address: req.body.party2Address || undefined,
    party2Position: req.body.party2Position || undefined,
    party2IdLabel: req.body.party2IdLabel || undefined,
    party2IdNumber: req.body.party2IdNumber || undefined,
    signatureFormat: parseSignatureFormat(req.body.signatureFormat),
    customOpeningParagraph: req.body.customOpeningParagraph || undefined,
    // closingStatement dari file upload — sekarang jarang terisi lewat
    // extract-text (isi file sudah nyatu utuh di clause tunggal), tapi field
    // ini tetap didukung utk override manual lewat editor/create payload.
    closingStatement: req.body.closingStatement || undefined,
    attachmentSections: Array.isArray(req.body.attachmentSections) ? req.body.attachmentSections : undefined,
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString()
  };

  // .doc (Word 97-2003) tidak bisa dirender/diedit di browser: konversi ke
  // .docx sbg versi kerja (Versi 1). Original .doc tetap Versi 0 apa adanya.
  let convertedDoc: StoredDocumentRef | undefined;
  if (originalDocument?.format === "doc" && isOfficeConverterAvailable()) {
    try {
      const src = await readStoredDocument(originalDocument, uploadDir);
      const out = await convertDocToDocx(src);
      const name = originalDocument.fileName.replace(/\.doc$/i, "") + ".docx";
      const key = `contractdoc-${newContract.id}-${Date.now()}-conv.docx`;
      convertedDoc = buildDocumentRef(out, await storeFile(out, key, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"), name, "docx", req.user!.name);
    } catch (err) {
      logger.warn({ err }, "Konversi .doc -> .docx gagal saat membuat kontrak; berkas .doc tetap tersimpan");
    }
  }
  db.contracts.push(newContract);
  if (originalDocument) {
    // Version 0 = original. Tidak pernah diubah/dihapus oleh penyimpanan
    // berikutnya; tiap Save workspace menambah versi 1, 2, 3, ...
    db.versions.push({
      id: "ver-" + Date.now() + "-orig",
      tenantId: tid,
      contractId: newContract.id,
      version: 0,
      title: newContract.title,
      variables: {},
      clauses: [],
      updatedAt: originalDocument.uploadedAt,
      updatedBy: req.user!.name,
      comment: `Dokumen asli diunggah: ${originalDocument.fileName}`,
      kind: "document",
      isOriginal: true,
      file: originalDocument,
      editMethod: "original",
    } as ContractVersion);
    if (convertedDoc) {
      db.versions.push({
        id: "ver-" + Date.now() + "-conv",
        tenantId: tid,
        contractId: newContract.id,
        version: 1,
        title: newContract.title,
        variables: {},
        clauses: [],
        updatedAt: convertedDoc.uploadedAt,
        updatedBy: req.user!.name,
        comment: "Konversi otomatis .doc → .docx agar bisa dipratinjau & diedit (original .doc tetap utuh)",
        kind: "document",
        file: convertedDoc,
        sourceFile: originalDocument,
        basedOnVersion: 0,
        editMethod: "converted",
      } as ContractVersion);
      newContract.currentDocument = convertedDoc;
      newContract.currentDocumentVersion = 1;
    }
  }

  // Tautkan ke Pekerjaan Legal (opsional) — dropdown "Pilih Judul Pekerjaan
  // Legal" di form ini. Begitu tertaut, status Pekerjaan Legal berhenti bisa
  // diubah manual (lihat guard di PATCH /api/legal-jobs/:id/status) dan
  // selalu mengikuti Contract.status ini (lihat withLinkedContract di atas).
  const linkedLegalJobId = typeof req.body.linkedLegalJobId === "string" ? req.body.linkedLegalJobId.trim() : "";
  if (linkedLegalJobId) {
    const linkedJob = findLegalJob(db, tid, linkedLegalJobId);
    if (linkedJob && !linkedJob.linkedContractId && linkedJob.status !== "menunggu_persetujuan" && linkedJob.status !== "ditolak") {
      linkedJob.linkedContractId = newContract.id;
      // Permintaan dari divisi → dokumen ikut terlihat oleh divisi peminta.
      if (linkedJob.requestingDivision && !newContract.requestingDivision) newContract.requestingDivision = linkedJob.requestingDivision;
      linkedJob.updatedAt = new Date().toISOString();
      pushLegalTimeline(linkedJob, {
        label: `Ditautkan ke Kontrak: ${newContract.title} (${newContract.contractNumber})`,
        actor: req.user!.name,
        detail: "Status Pekerjaan Legal ini selanjutnya mengikuti status Kontrak secara otomatis.",
      }, linkedJob.updatedAt);
    }
  }

  pushAudit(db, req, {
    contractId: newContract.id, contractNumber: newContract.contractNumber,
    action: isUpload ? "Register Document" : "Create Contract",
    details: isUpload
      ? `Mendaftarkan dokumen kontrak upload: "${newContract.title}" (kategori ${newContract.category})`
      : `Membuat request kontrak baru: "${newContract.title}"`,
  });
  pushNotif(db, tid, {
    title: "Draft Kontrak Baru",
    message: `Draft kontrak baru ${newContract.contractNumber} telah dibuat.`,
    type: "info", contractId: newContract.id,
  });
  saveDB(db);
  res.json({ success: true, contract: newContract });
});

// Transisi status yang sah lewat PUT ini — mencontoh pola state-machine DCS
// (dcs/state-machine.ts, isLegalTransition/assertTransition). Draft→OnReview,
// OnReview→Draft/FullyApproved, dan FullyApproved→Aktif SENGAJA tidak ada di
// sini: masing-masing WAJIB lewat POST /:id/submit-review, /:id/approval-
// decision, atau /:id/activate, supaya efek samping (notifikasi approver,
// auto-patch addendum-ke-induk, dsb) tidak pernah bisa dilewati oleh
// panggilan PUT langsung (mis. lewat API/devtools).
// Archived/Terminated adalah status terminal (tidak ada transisi lanjutan).
// Aktif→TidakAktif ada DUA jalur yang berujung status sama: otomatis oleh
// reminders.ts (runReminderCheck) saat endDate terlewati, ATAU manual lewat
// PUT ini (mis. dinonaktifkan sebelum waktunya karena alasan bisnis) — baris
// di bawah ini yang mengizinkan jalur manual tsb. Dari TidakAktif, manusia
// menutupnya lewat Archived/Terminated; "menghidupkan lagi" = membuat kontrak
// baru atau Addendum, bukan flip status mentah balik ke Aktif.
const CONTRACT_PUT_TRANSITIONS: Record<ContractStatus, ContractStatus[]> = {
  Draft: [],
  OnReview: [],
  ApprovedInternal: [],
  ReviewEksternal: [],
  FinalReview: [],
  FullyApproved: [],
  // Arsip→Distribusi→Aktif hanya lewat pengumuman rilis & pembukaan notifikasi
  // (POST /:id/announce-release, POST /api/notifications/:id/open) — tidak
  // lewat PUT. Penutupan manual tetap boleh dari tahap mana pun yang berlaku.
  Arsip: ["TidakAktif", "Archived", "Terminated"],
  Distribusi: ["TidakAktif", "Archived", "Terminated"],
  Aktif: ["TidakAktif", "Archived", "Terminated"],
  TidakAktif: ["Archived", "Terminated"],
  Archived: [],
  Terminated: [],
};

app.put("/api/contracts/:id", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const idx = (db.contracts as Contract[]).findIndex((c) => c.id === req.params.id && c.tenantId === tid);
  if (idx === -1 || !canViewContract(viewerOf(db, req), db.contracts[idx])) return res.status(404).json({ error: "Contract not found" });
  const oldContract = db.contracts[idx];

  if (req.body.status !== undefined && req.body.status !== oldContract.status) {
    if (req.body.status === "Terminated") {
      return res.status(400).json({ error: "Kontrak hanya bisa diakhiri lewat Surat Pengakhiran: klik Akhiri Kontrak, buat suratnya, lalu tandatangani & aktifkan." });
    }
    const allowed = CONTRACT_PUT_TRANSITIONS[oldContract.status] || [];
    if (!allowed.includes(req.body.status)) {
      const hint = oldContract.status === "Draft" && req.body.status === "Aktif"
        ? ' Gunakan endpoint "Aktifkan Kontrak".' : "";
      return res.status(400).json({ error: `Transisi status ${oldContract.status} → ${req.body.status} tidak diizinkan lewat endpoint ini.${hint}` });
    }
  }

  // Memindahkan dokumen (ganti folder/kategori arsip): izin "contract.move" di matriks Hak Akses.
  {
    const movesFolder = req.body.subFolderId !== undefined && (req.body.subFolderId || "") !== ((oldContract as any).subFolderId || "");
    const movesCategory = req.body.category !== undefined && (req.body.category || "") !== (oldContract.category || "");
    if ((movesFolder || movesCategory) && !hasPerm(req, "contract.move")) {
      return res.status(403).json({ error: "Role Anda tidak punya izin memindahkan dokumen (atur di Konfigurasi > Hak Akses)." });
    }
  }

  // Field ISI kontrak hanya boleh diubah selagi Draft — sebelumnya kontrak
  // "terkunci" begitu Aktif cuma ditegakkan di frontend (isContractEditable);
  // panggilan API langsung tetap bisa mengubah clauses dst. pada kontrak
  // Aktif. category/subFolderId dikecualikan dari kuncian ini: itu soal
  // pengarsipan/filing (Pindahkan ke Arsip), bukan isi kontrak — wajar
  // dipindah folder kapan pun terlepas dari status.
  const canEditContent = oldContract.status === "Draft";

  const termin = normalizePaymentTerms(req.body.paymentTerms);
  if (!termin.ok) return res.status(400).json({ error: termin.error });
  const terminBaru = termin.items;
  const kewajiban = normalizeObligations(db, tid, req.body.obligations);
  if (!kewajiban.ok) return res.status(400).json({ error: kewajiban.error });
  const kewajibanBaru = kewajiban.items;
  const evaluasi = normalizeVendorEvaluation(req.body.vendorEvaluation, req.user!.name);
  if (!evaluasi.ok) return res.status(400).json({ error: evaluasi.error });

  // Versi DOKUMEN (kind "document", kontrak Upload) punya penomoran sendiri
  // (0 = original) — jangan ikut dihitung di nomor versi isi template.
  const newVersionNum = (db.versions.filter((v: ContractVersion) => v.contractId === oldContract.id && v.kind !== "document").length) + 1;
  // Kontrak Upload Dokumen: isinya adalah berkas (diversikan lewat
  // POST /:id/document-versions), bukan clauses — snapshot clauses di sini
  // tidak bermakna utk mereka, jadi dilewati.
  if (canEditContent && resolveDocumentSource(oldContract) === "template") {
    db.versions.push({
      id: "ver-" + Date.now(),
      tenantId: tid,
      contractId: oldContract.id,
      version: newVersionNum,
      title: oldContract.title,
      variables: oldContract.variables,
      clauses: oldContract.clauses,
      updatedAt: oldContract.updatedAt,
      updatedBy: req.user!.name,
      comment: req.body.comment || `Perubahan ke versi ${newVersionNum}`
    });
  }

  const contractBeforePut: Contract = oldContract;
  db.contracts[idx] = {
    ...oldContract,
    ...(canEditContent ? {
      title: req.body.title || oldContract.title,
      party2Name: req.body.party2Name || oldContract.party2Name,
      party2Type: req.body.party2Type || oldContract.party2Type,
      currency: req.body.currency || oldContract.currency,
      startDate: req.body.startDate || oldContract.startDate,
      endDate: req.body.endDate || oldContract.endDate,
      contractValue: req.body.contractValue !== undefined ? Number(req.body.contractValue) : oldContract.contractValue,
      reminderDaysBefore: req.body.reminderDaysBefore !== undefined ? Number(req.body.reminderDaysBefore) : oldContract.reminderDaysBefore,
      isAutoRenew: oldContract.isAutoRenew, // fitur perpanjangan dihapus: nilai lama tidak diubah dari klien
      variables: req.body.variables || oldContract.variables,
      clauses: req.body.clauses || oldContract.clauses,
      parties: req.body.parties || oldContract.parties,
      docType: req.body.docType !== undefined ? (req.body.docType || undefined) : oldContract.docType,
      templateId: req.body.templateId !== undefined ? req.body.templateId : oldContract.templateId,
      notes: req.body.notes !== undefined ? (req.body.notes || undefined) : oldContract.notes,
      amendmentAttachments: req.body.amendmentAttachments !== undefined ? req.body.amendmentAttachments : oldContract.amendmentAttachments,
      attachmentSections: req.body.attachmentSections !== undefined ? req.body.attachmentSections : oldContract.attachmentSections,
      party1Address: req.body.party1Address !== undefined ? (req.body.party1Address || undefined) : oldContract.party1Address,
      party1Position: req.body.party1Position !== undefined ? (req.body.party1Position || undefined) : oldContract.party1Position,
      party1IdLabel: req.body.party1IdLabel !== undefined ? (req.body.party1IdLabel || undefined) : oldContract.party1IdLabel,
      party1IdNumber: req.body.party1IdNumber !== undefined ? (req.body.party1IdNumber || undefined) : oldContract.party1IdNumber,
      party2Address: req.body.party2Address !== undefined ? (req.body.party2Address || undefined) : oldContract.party2Address,
      party2Position: req.body.party2Position !== undefined ? (req.body.party2Position || undefined) : oldContract.party2Position,
      party2IdLabel: req.body.party2IdLabel !== undefined ? (req.body.party2IdLabel || undefined) : oldContract.party2IdLabel,
      party2IdNumber: req.body.party2IdNumber !== undefined ? (req.body.party2IdNumber || undefined) : oldContract.party2IdNumber,
      // Sama level kuncinya dgn party2Address/Position di atas — logo Pihak
      // Kedua bagian dari identitas pihak yang disepakati, bukan preferensi
      // tampilan (beda dgn showLetterhead/showLetterheadLogo di bawah).
      party2LogoUrl: req.body.party2LogoUrl !== undefined ? (req.body.party2LogoUrl || undefined) : oldContract.party2LogoUrl,
      party2LogoKey: req.body.party2LogoKey !== undefined ? (req.body.party2LogoKey || undefined) : oldContract.party2LogoKey,
      party2LogoMimeType: req.body.party2LogoMimeType !== undefined ? (req.body.party2LogoMimeType || undefined) : oldContract.party2LogoMimeType,
      customOpeningParagraph: req.body.customOpeningParagraph !== undefined ? (req.body.customOpeningParagraph || undefined) : oldContract.customOpeningParagraph,
    } : {}),
    status: req.body.status !== undefined ? req.body.status : oldContract.status,
    terminationLetter: req.body.status === "Terminated" && oldContract.status !== "Terminated"
      ? { number: String(req.body.terminationLetter.number).trim(), date: String(req.body.terminationLetter.date), effectiveDate: String(req.body.terminationLetter.effectiveDate), reason: String(req.body.terminationLetter.reason).trim(), notes: String(req.body.terminationLetter.notes || "").trim() || undefined, createdBy: req.user!.name, createdAt: new Date().toISOString() }
      : (oldContract as any).terminationLetter,
    // Divisi peminta — hanya Legal/Admin yang menandai (menentukan divisi
    // mana yang ikut melihat dokumen ini).
    requestingDivision: req.body.requestingDivision !== undefined && ["admin", "legal", "super_admin"].includes(req.user!.role)
      ? (isDivisionRole(req.body.requestingDivision) ? req.body.requestingDivision : undefined)
      : oldContract.requestingDivision,
    // category/subFolderId: dipakai fitur "Pindahkan ke Arsip" (handleBulkMove
    // di App.tsx) — SELALU diizinkan terlepas dari status (lihat komentar
    // canEditContent di atas). subFolderId eksplisit boleh "" (pindah ke root
    // kategori, keluar dari sub folder manapun) makanya dicek lewat `in`,
    // bukan cuma truthy-check.
    category: req.body.category || oldContract.category,
    subFolderId: "subFolderId" in req.body ? (req.body.subFolderId || undefined) : oldContract.subFolderId,
    // Bahasa TAMPILAN dokumen (id / en / bilingual) juga selalu diizinkan,
    // seperti category/subFolderId di atas: memilih bahasa tampil TIDAK
    // mengubah naskah yang disepakati — teks sumber tetap utuh, versi bahasa
    // lain hanya rendering rujukan hasil terjemahan. Kalau ikut dikunci oleh
    // canEditContent, kontrak yang sudah Aktif (justru yang paling sering
    // perlu dibagikan ke pihak asing) tidak akan pernah bisa ditampilkan
    // dwibahasa.
    documentLanguage: req.body.documentLanguage !== undefined ? req.body.documentLanguage : oldContract.documentLanguage,
    sourceLanguage: req.body.sourceLanguage !== undefined ? req.body.sourceLanguage : oldContract.sourceLanguage,
    // bilingualLayout: susunan dwibahasa (berdampingan / atas-bawah) — preferensi
    // tampilan saja seperti documentLanguage, jadi juga selalu diizinkan.
    bilingualLayout: req.body.bilingualLayout !== undefined
      ? (req.body.bilingualLayout === "stacked" ? "stacked" : "side")
      : oldContract.bilingualLayout,
    // showLetterhead: preferensi tampilan (nyala/mati kop surat di preview &
    // export), sama seperti documentLanguage di atas — bukan isi naskah yang
    // disepakati, jadi juga SELALU diizinkan terlepas dari status kontrak.
    showLetterhead: req.body.showLetterhead !== undefined ? !!req.body.showLetterhead : oldContract.showLetterhead,
    // showLetterheadLogo: sama alasannya dgn showLetterhead di atas — preferensi
    // tampilan, bukan isi naskah, jadi juga selalu diizinkan.
    showLetterheadLogo: req.body.showLetterheadLogo !== undefined ? !!req.body.showLetterheadLogo : oldContract.showLetterheadLogo,
    // showMeteraiPlaceholder: preferensi tampilan juga, alasan sama.
    showMeteraiPlaceholder: req.body.signatureFormat !== undefined && parseSignatureFormat(req.body.signatureFormat)
      ? req.body.signatureFormat === "dua_rangkap"
      : req.body.showMeteraiPlaceholder !== undefined ? !!req.body.showMeteraiPlaceholder : oldContract.showMeteraiPlaceholder,
    // signatureFormat (Format TTD): preferensi tampilan juga — boleh diganti di
    // status apa pun (biasanya dipilih tepat sebelum cetak di Proses TTD).
    // showMeteraiPlaceholder di atas ikut disinkronkan untuk kompatibilitas.
    signatureFormat: req.body.signatureFormat !== undefined
      ? (parseSignatureFormat(req.body.signatureFormat) ?? oldContract.signatureFormat)
      : oldContract.signatureFormat,
    // Jumlah rangkap fisik (pelacakan scan per rangkap) ikut Format TTD selama belum ada rangkap yang diunggah/diproses.
    copies: (() => {
      const fmt = req.body.signatureFormat !== undefined ? parseSignatureFormat(req.body.signatureFormat) : null;
      const cur = (oldContract as any).copies as any[] | undefined;
      if (!fmt || !Array.isArray(cur) || cur.some((cp) => cp.fileUrl || (cp.status && cp.status !== "Disimpan"))) return cur;
      const want = fmt === "dua_rangkap" ? 2 : 1;
      if (cur.length === want) return cur;
      return buildContractCopies(want, fmt === "dua_rangkap" || cur.some((cp) => !!cp.materaiOn));
    })(),
    // useDigitalSignature (tombol "TTD Digital"): preferensi tampilan juga —
    // hanya menaruh gambar tanda tangan Pihak Pertama di kolom TTD, bukan isi
    // naskah. Aturan izin & status SAMA dengan Format TTD di atas.
    useDigitalSignature: req.body.useDigitalSignature !== undefined ? !!req.body.useDigitalSignature : oldContract.useDigitalSignature,
    // Termin pembayaran SELALU boleh diperbarui, terlepas dari status —
    // justru setelah kontrak Aktif-lah tagihan berjalan dan realisasinya
    // dicatat. Mengunci ini di balik canEditContent (Draft saja) akan membuat
    // fiturnya tidak berguna sama sekali. Ini catatan administratif, bukan
    // naskah yang disepakati, jadi tidak menyentuh isi dokumen.
    paymentTerms: terminBaru !== undefined ? terminBaru : oldContract.paymentTerms,
    // Alasannya sama seperti paymentTerms di atas: kewajiban justru dilacak
    // SELAMA kontrak berjalan, jadi tidak boleh dikunci oleh canEditContent.
    obligations: kewajibanBaru !== undefined ? kewajibanBaru : oldContract.obligations,
    // Evaluasi vendor SELALU boleh diisi terlepas status — kinerja biasanya
    // dinilai SETELAH kontrak berjalan atau selesai, sama seperti paymentTerms
    // & obligations di atas.
    vendorEvaluation: evaluasi.value !== undefined ? (evaluasi.value === null ? undefined : evaluasi.value) : oldContract.vendorEvaluation,
    updatedAt: new Date().toISOString()
  };
  pushAudit(db, req, {
    contractId: oldContract.id, contractNumber: oldContract.contractNumber,
    action: req.body.status === "Terminated" && oldContract.status !== "Terminated" ? "Terminate Contract" : canEditContent ? "Modify Clause / Details" : "Update Status/Location",
    details: canEditContent
      ? `Mengubah draf kontrak dan memperbarui ke versi ${newVersionNum}`
      : `Memperbarui status dan/atau lokasi arsip kontrak`,
  });
  if (canEditContent && Array.isArray(req.body.clauses) && resolveDocumentSource(oldContract) === "template") {
    recordTracklogFromClauses(db, contractBeforePut, db.contracts[idx], req.user!.name);
  }
  saveDB(db);
  res.json({ success: true, contract: db.contracts[idx] });
});

// Ajukan kontrak Draft ke approval matrix — 2 penanggung jawab berurutan.
// Selesai lewat POST /:id/approval-decision (approve tiap step / reject
// balik ke Draft), TIDAK lewat PUT (lihat komentar CONTRACT_PUT_TRANSITIONS).
// ---------------------------------------------------------------------------
// IMPOR MASSAL KONTRAK LAMA (migrasi arsip)
//
// Dipecah SENGAJA menjadi dua langkah — baca dulu, simpan kemudian:
//
//   1. /extract : unggah berkas, OCR tiap dokumen, kembalikan hasil bacaannya.
//                 TIDAK menulis apa pun ke register dan TIDAK membakar nomor.
//   2. /commit  : simpan baris-baris yang SUDAH ditinjau & dikoreksi manusia.
//
// Alasannya konkret: tanggal berakhir yang salah baca akan langsung meracuni
// mesin pengingat dan monitoring, dan baru ketahuan berbulan-bulan kemudian.
// OCR-nya bagus, tapi tidak untuk dipercaya buta pada ratusan dokumen.
// ---------------------------------------------------------------------------
const BULK_IMPORT_MAX_FILES = 25;

app.post("/api/contracts/bulk-import/extract", requireAuth, requirePerm("contract.bulk"),
  upload.array("files", BULK_IMPORT_MAX_FILES), async (req: AuthedRequest, res) => {
  const files = (req.files as Express.Multer.File[]) || [];
  if (files.length === 0) return res.status(400).json({ error: "Tidak ada berkas yang diunggah." });
  const db = loadDB();
  const tid = tenantOf(req);
  const md = withSettingsDefaults(rawSettingsFor(db, tid)).masterData;
  const categories = catsFor(db, tid);
  const docTypeNames = (md.docTypes || []).map((d: any) => (typeof d === "string" ? d : d.name));
  const hasRealKey = !!process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY !== "MY_GEMINI_API_KEY";

  const bacaSatu = async (file: Express.Multer.File) => {
    // Berkas disimpan lebih dulu supaya hasil unggahan tidak hilang walau
    // pembacaan AI-nya gagal — user tetap bisa melengkapi manual.
    const stored = await storeFile(file.buffer, uploadFileKey(file.originalname), file.mimetype);
    const baris: any = {
      fileName: file.originalname, masterPdfUrl: stored.url,
      title: file.originalname.replace(/\.[^.]+$/, ""),
      category: "", docType: "", party1Name: "", party2Name: "", party2Type: "",
      startDate: "", endDate: "", contractValue: 0, currency: "IDR",
      notes: "", ocrOk: false, ocrError: "",
    };
    if (!hasRealKey) { baris.ocrError = "GEMINI_API_KEY belum dikonfigurasi — isi manual."; return baris; }
    // Dicoba dua kali. Dalam impor batch, satu kegagalan SESAAT berarti satu
    // dokumen harus diketik ulang manual — biaya percobaan kedua jauh lebih
    // murah daripada itu. Kegagalan tetap dicatat ke log supaya bisa
    // didiagnosis, bukan cuma hilang ke dalam ocrError.
    for (let percobaan = 1; percobaan <= 2; percobaan++) {
    try {
      const response = await ai.models.generateContent({
        model: "gemini-3.5-flash",
        contents: [
          { inlineData: { mimeType: file.mimetype, data: file.buffer.toString("base64") } },
          { text: `Anda asisten arsip legal. Baca dokumen kontrak ini (OCR bila hasil scan/foto), ekstrak data pendaftaran arsip.
Pilih nilai PERSIS dari daftar berikut (jangan mengarang di luar daftar; kosongkan bila benar-benar tidak yakin):
- category: ${JSON.stringify(categories)}
- docType: ${JSON.stringify(docTypeNames)}
- party2Type: ${JSON.stringify(md.partyTypes || [])}
- currency: ${JSON.stringify(md.currencies || ["IDR"])}
Balas JSON: {"title","category","docType","party1Name","party2Name","party2Type","startDate":"YYYY-MM-DD atau null","endDate":"YYYY-MM-DD atau null","contractValue":0,"currency","documentNumber":"nomor dokumen asli yang tertulis di berkas atau null","notes":"ringkasan 1-2 kalimat"}` },
        ],
        config: { responseMimeType: "application/json" },
      });
      const p = parseAiJson(response.text) || {};
      Object.assign(baris, {
        title: p.title || baris.title,
        category: categories.includes(p.category) ? p.category : "",
        docType: docTypeNames.includes(p.docType) ? p.docType : "",
        party1Name: p.party1Name || "", party2Name: p.party2Name || "",
        party2Type: (md.partyTypes || []).includes(p.party2Type) ? p.party2Type : "",
        startDate: /^\d{4}-\d{2}-\d{2}$/.test(p.startDate || "") ? p.startDate : "",
        endDate: /^\d{4}-\d{2}-\d{2}$/.test(p.endDate || "") ? p.endDate : "",
        contractValue: Number(p.contractValue) || 0,
        currency: p.currency || "IDR",
        documentNumber: p.documentNumber || "",
        notes: p.notes || "", ocrOk: true, ocrError: "",
      });
      break; // berhasil — tidak perlu percobaan berikutnya
    } catch (err: any) {
      baris.ocrError = String(err?.message || err).slice(0, 160);
      logger.warn({ err, file: file.originalname, percobaan }, "Bulk import OCR attempt failed");
      if (percobaan < 2) await new Promise((r) => setTimeout(r, 1500));
    }
    }
    return baris;
  };

  // Diproses 3 sekaligus: cukup cepat untuk puluhan berkas, tapi tidak
  // menghajar kuota AI sampai seluruh batch gagal berjamaah.
  const hasil: any[] = [];
  for (let i = 0; i < files.length; i += 3) {
    hasil.push(...await Promise.all(files.slice(i, i + 3).map(bacaSatu)));
  }
  res.json({ success: true, rows: hasil, terbaca: hasil.filter((r) => r.ocrOk).length, total: hasil.length });
});

app.post("/api/contracts/bulk-import/commit", requireAuth, requirePerm("contract.bulk"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const rows: any[] = Array.isArray(req.body.rows) ? req.body.rows : [];
  if (rows.length === 0) return res.status(400).json({ error: "Tidak ada baris untuk disimpan." });
  if (rows.length > 200) return res.status(400).json({ error: "Maksimal 200 baris dalam satu kali impor." });

  const dibuat: any[] = [];
  const gagal: { baris: number; judul: string; alasan: string }[] = [];
  rows.forEach((r, i) => {
    const judul = String(r.title || "").trim();
    if (!judul) { gagal.push({ baris: i + 1, judul: "(tanpa judul)", alasan: "judul wajib diisi" }); return; }
    if (!r.startDate || !r.endDate) { gagal.push({ baris: i + 1, judul, alasan: "tanggal mulai & berakhir wajib diisi" }); return; }
    if (String(r.endDate) < String(r.startDate)) { gagal.push({ baris: i + 1, judul, alasan: "tanggal berakhir sebelum tanggal mulai" }); return; }

    // Nomor dokumen ASLI dari berkas dipakai apa adanya bila ada — dokumen
    // lama sudah beredar dengan nomor itu, menomori ulang justru memutus
    // jejaknya. Kalau kosong, baru sistem yang menerbitkan nomor.
    const nomorAsli = String(r.documentNumber || "").trim();
    const tahun = String(r.startDate).slice(0, 4);
    const gen = nomorAsli ? null : generateContractNumber(db, tid, r.category || "", r.docType || undefined, tahun, { platform: r.platform || undefined });
    const now = new Date().toISOString();
    const kontrak: any = {
      id: "ctr-" + Date.now() + "-" + i,
      tenantId: tid,
      contractNumber: nomorAsli || gen!.number,
      numberSeq: gen?.seq,
      title: judul,
      category: r.category || "",
      docType: r.docType || "",
      platform: r.platform || undefined,
      templateId: "",
      party1Name: r.party1Name || "", party2Name: r.party2Name || "", party2Type: r.party2Type || "",
      startDate: r.startDate, endDate: r.endDate,
      contractValue: Number(r.contractValue) || 0,
      currency: r.currency || "IDR",
      // Dokumen hasil migrasi masuk sebagai ARSIP: sudah pernah berjalan di
      // dunia nyata, jadi tidak boleh melewati alur Draft->approval lagi.
      status: "Archived",
      clauses: [], variables: {},
      masterPdfUrl: r.masterPdfUrl || "",
      notes: r.notes || "",
      reminderDaysBefore: 30, isAutoRenew: false,
      createdAt: now, updatedAt: now,
      importedAt: now, importedByName: req.user!.name,
    };
    db.contracts.push(kontrak);
    dibuat.push({ contractNumber: kontrak.contractNumber, title: judul, nomorAsli: !!nomorAsli });
  });

  if (dibuat.length > 0) {
    pushAudit(db, req, {
      action: "Impor Massal Kontrak",
      details: `Mengimpor ${dibuat.length} kontrak lama ke arsip (${dibuat.filter((d) => d.nomorAsli).length} memakai nomor asli dari berkas, ${dibuat.filter((d) => !d.nomorAsli).length} diberi nomor sistem)${gagal.length ? `; ${gagal.length} baris ditolak` : ""}`,
    });
    saveDB(db);
  }
  res.json({ success: true, created: dibuat.length, rows: dibuat, failed: gagal });
});

// Kirim pengingat untuk BANYAK kontrak sekaligus. Satu-satunya aksi massal
// yang belum ada (pindah arsip / unduh PDF zip / hapus sudah ada sejak lama).
//
// Dua hal yang membedakannya dari reminder otomatis di reminders.ts:
//  - ini dipicu manusia, jadi TIDAK ikut dedup harian lastReminderDate —
//    kalau seseorang sengaja menekan tombolnya, pesannya memang harus terkirim
//  - penerimanya ditargetkan (penanggung jawab approval bila dokumen sedang
//    direview, selain itu pembuat draftnya), bukan disiarkan sekantor
// ---------------------------------------------------------------------------
// RETENSI & PEMUSNAHAN ARSIP
//
// Prinsip yang dipegang: SISTEM TIDAK PERNAH menghapus atau memusnahkan apa
// pun secara otomatis. Ia hanya menghitung kapan sebuah dokumen SECARA
// KEBIJAKAN boleh dimusnahkan, dan mencatat KEPUTUSAN manusia (legal hold
// atau pemusnahan) — mengikuti standar records management (ISO 15489): bukti
// bahwa sesuatu pernah dimusnahkan harus tetap tercatat, bukan hilang begitu
// saja dari sistem.
//
// Dihitung, bukan disimpan: "tanggal boleh dimusnahkan" = kapan dokumen
// menjadi non-aktif (Archived/Terminated/TidakAktif) + retentionYears jenis
// dokumennya. Kalau disimpan mentah, mengubah kebijakan retensi jenis
// dokumen tidak akan pernah terefleksi ke dokumen yang sudah ada.
function retentionEligibleDate(db: any, tid: string, contract: Contract): string | null {
  const md = withSettingsDefaults(rawSettingsFor(db, tid)).masterData;
  const dt = (md.docTypes || []).find((d: any) => d.name === contract.docType);
  const years = dt?.retentionYears;
  if (!years) return null; // retensi belum diatur untuk jenis ini
  const nonAktifSejak = contract.updatedAt || contract.endDate;
  if (!nonAktifSejak) return null;
  const d = new Date(nonAktifSejak);
  d.setFullYear(d.getFullYear() + years);
  return d.toISOString().slice(0, 10);
}

// ---------------------------------------------------------------------------
// ANGGARAN vs NILAI KONTRAK
//
// CRUD sederhana untuk BudgetEntry — angka anggaran itu sendiri adalah
// keputusan perencanaan yang diinput manual, bukan sesuatu yang bisa
// diturunkan dari data lain. Perbandingan terhadap nilai kontrak AKTUAL
// dihitung di klien (murni agregasi dari contracts yang sudah dimuat, sama
// pola seperti Kalender Legal/Retensi Arsip/Performa Vendor) — tidak perlu
// endpoint agregasi terpisah di sini.
// ---------------------------------------------------------------------------
app.get("/api/budgets", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  res.json(scoped(db.budgets as BudgetEntry[], tenantOf(req)));
});

function normalizeBudgetBody(body: any): { ok: boolean; value?: Partial<BudgetEntry>; error?: string } {
  const year = Number(body.year);
  if (!Number.isInteger(year) || year < 2000 || year > 2100) return { ok: false, error: "Tahun anggaran tidak valid." };
  const category = String(body.category || "").trim();
  if (!category) return { ok: false, error: "Kategori wajib diisi." };
  const amount = Number(body.amount);
  if (!Number.isFinite(amount) || amount < 0) return { ok: false, error: "Nominal anggaran harus angka >= 0." };
  return {
    ok: true,
    value: {
      year, category, amount,
      department: String(body.department || "").trim() || undefined,
      notes: String(body.notes || "").slice(0, 300) || undefined,
    },
  };
}

app.post("/api/budgets", requireAuth, requirePerm("budgets.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const v = normalizeBudgetBody(req.body);
  if (!v.ok) return res.status(400).json({ error: v.error });
  const now = new Date().toISOString();
  const entry: BudgetEntry = {
    id: "bud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: tid, createdByName: req.user!.name, createdAt: now, updatedAt: now,
    ...(v.value as any),
  };
  if (!Array.isArray(db.budgets)) db.budgets = [];
  db.budgets.push(entry);
  pushAudit(db, req, { action: "Tambah Anggaran", details: `Anggaran ${entry.category} ${entry.year}${entry.department ? ` (${entry.department})` : ""}: Rp ${entry.amount.toLocaleString("id-ID")}` });
  saveDB(db);
  res.json({ success: true, entry });
});

app.put("/api/budgets/:id", requireAuth, requirePerm("budgets.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const entry = (db.budgets as BudgetEntry[]).find((b) => b.id === req.params.id && b.tenantId === tid);
  if (!entry) return res.status(404).json({ error: "Anggaran tidak ditemukan" });
  const v = normalizeBudgetBody(req.body);
  if (!v.ok) return res.status(400).json({ error: v.error });
  Object.assign(entry, v.value, { updatedAt: new Date().toISOString() });
  pushAudit(db, req, { action: "Ubah Anggaran", details: `Anggaran ${entry.category} ${entry.year}${entry.department ? ` (${entry.department})` : ""} diperbarui menjadi Rp ${entry.amount.toLocaleString("id-ID")}` });
  saveDB(db);
  res.json({ success: true, entry });
});

app.delete("/api/budgets/:id", requireAuth, requirePerm("budgets.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const entry = (db.budgets as BudgetEntry[]).find((b) => b.id === req.params.id && b.tenantId === tid);
  if (!entry) return res.status(404).json({ error: "Anggaran tidak ditemukan" });
  db.budgets = (db.budgets as BudgetEntry[]).filter((b) => b.id !== req.params.id);
  pushAudit(db, req, { action: "Hapus Anggaran", details: `Anggaran ${entry.category} ${entry.year} dihapus` });
  saveDB(db);
  res.json({ success: true });
});

app.post("/api/contracts/:id/legal-hold", requireAuth, requirePerm("retention.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const c = (db.contracts as Contract[]).find((x) => x.id === req.params.id && x.tenantId === tid);
  if (!c) return res.status(404).json({ error: "Contract not found" });
  const aktifkan = req.body.hold !== false;
  if (aktifkan) {
    const alasan = String(req.body.reason || "").trim();
    if (!alasan) return res.status(400).json({ error: "Alasan legal hold wajib diisi — ini akan tercatat di audit trail." });
    c.legalHold = true;
    c.legalHoldReason = alasan;
    c.legalHoldSetByName = req.user!.name;
    c.legalHoldSetAt = new Date().toISOString();
    pushAudit(db, req, { contractId: c.id, contractNumber: c.contractNumber, action: "Pasang Legal Hold", details: `Legal hold dipasang pada "${c.title}": ${alasan}` });
  } else {
    c.legalHold = false;
    pushAudit(db, req, { contractId: c.id, contractNumber: c.contractNumber, action: "Lepas Legal Hold", details: `Legal hold dilepas dari "${c.title}" (alasan sebelumnya: ${c.legalHoldReason || "-"})` });
    c.legalHoldReason = undefined; c.legalHoldSetByName = undefined; c.legalHoldSetAt = undefined;
  }
  saveDB(db);
  res.json({ success: true, contract: c });
});

app.post("/api/contracts/:id/mark-destroyed", requireAuth, requirePerm("retention.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const c = (db.contracts as Contract[]).find((x) => x.id === req.params.id && x.tenantId === tid);
  if (!c) return res.status(404).json({ error: "Contract not found" });
  if (c.destroyedAt) return res.status(400).json({ error: "Dokumen ini sudah tercatat dimusnahkan sebelumnya." });
  if (c.legalHold) return res.status(400).json({ error: "Tidak bisa dimusnahkan — sedang dalam legal hold. Lepas legal hold-nya dulu." });
  if (c.status !== "Archived" && c.status !== "Terminated" && c.status !== "TidakAktif") {
    return res.status(400).json({ error: "Hanya dokumen yang sudah tidak aktif (Tidak Berlaku/Diakhiri/Tidak Aktif) yang bisa ditandai dimusnahkan." });
  }
  const batas = retentionEligibleDate(db, tid, c);
  const hariIni = new Date().toISOString().slice(0, 10);
  if (!batas) return res.status(400).json({ error: "Jenis dokumen ini belum punya kebijakan retensi (atur di Konfigurasi > Jenis Dokumen)." });
  if (batas > hariIni) return res.status(400).json({ error: `Belum boleh dimusnahkan — masa retensi berakhir ${batas}.` });
  c.destroyedAt = new Date().toISOString();
  c.destroyedByName = req.user!.name;
  c.destroyedNote = String(req.body.note || "").slice(0, 300) || undefined;
  pushAudit(db, req, { contractId: c.id, contractNumber: c.contractNumber, action: "Catat Pemusnahan Arsip", details: `"${c.title}" ditandai dimusnahkan sesuai kebijakan retensi (batas ${batas})${c.destroyedNote ? ` — ${c.destroyedNote}` : ""}. Record metadata TETAP disimpan sebagai bukti pemusnahan (ISO 15489), bukan dihapus dari sistem.` });
  saveDB(db);
  res.json({ success: true, contract: c });
});

app.post("/api/contracts/bulk-reminder", requireAuth, requirePerm("contract.bulk"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const ids: string[] = Array.isArray(req.body.contractIds) ? req.body.contractIds.filter((x: unknown) => typeof x === "string") : [];
  if (ids.length === 0) return res.status(400).json({ error: "Pilih minimal satu dokumen." });
  if (ids.length > 200) return res.status(400).json({ error: "Maksimal 200 dokumen dalam satu kali kirim." });
  const pesanTambahan = String(req.body.message || "").slice(0, 500).trim();

  const terkirim: string[] = [];
  const dilewati: { contractNumber: string; alasan: string }[] = [];
  for (const id of ids) {
    const c = (db.contracts as Contract[]).find((x) => x.id === id && x.tenantId === tid);
    if (!c) { dilewati.push({ contractNumber: id, alasan: "tidak ditemukan" }); continue; }
    // Dokumen yang sudah selesai jalannya tidak punya tindakan tersisa —
    // mengingatkannya cuma jadi gangguan.
    if (c.status === "Archived" || c.status === "Terminated") {
      dilewati.push({ contractNumber: c.contractNumber, alasan: `berstatus ${unifiedStatusLabel(c.status)}` });
      continue;
    }
    const penerima = new Set<string>();
    // PARALLEL REVIEW: bisa ada beberapa langkah pending sekaligus — ingatkan SEMUA reviewer yang masih
    // menunggu, bukan cuma satu "giliran".
    const langkahPending = (c.approvalSteps || []).filter((s) => s.decision === "pending");
    if (isInternalApprovalStage(c.status) && langkahPending.length) {
      for (const langkah of langkahPending) {
        penerima.add(langkah.approverId);
        const approver = (db.users as User[]).find((u) => u.id === langkah.approverId && u.tenantId === tid);
        const pengganti = activeDelegateIdOf(approver);
        if (pengganti) penerima.add(pengganti);
      }
    }
    if (c.approvalSubmittedById) penerima.add(c.approvalSubmittedById);
    if (penerima.size === 0) penerima.add(req.user!.id); // minimal pengirimnya sendiri punya jejak

    const sisa = Math.ceil((new Date(c.endDate).getTime() - Date.now()) / 86400000);
    const konteks = isInternalApprovalStage(c.status) && langkahPending.length
      ? `menunggu persetujuan ${langkahPending.map((s) => s.approverName).join(", ")}`
      : Number.isFinite(sisa)
        ? (sisa < 0 ? `sudah lewat masa berlaku ${Math.abs(sisa)} hari` : `berakhir dalam ${sisa} hari`)
        : `berstatus ${c.status}`;
    pushNotif(db, tid, {
      title: "Pengingat Tindak Lanjut Dokumen",
      message: `${req.user!.name} mengingatkan: ${c.contractNumber} (${c.title}) — ${konteks}.${pesanTambahan ? ` Catatan: ${pesanTambahan}` : ""}`,
      type: "warning",
      contractId: c.id,
      targetUserIds: [...penerima],
    });
    terkirim.push(c.contractNumber);
  }

  if (terkirim.length > 0) {
    pushAudit(db, req, {
      action: "Kirim Pengingat Massal",
      details: `Mengirim pengingat untuk ${terkirim.length} dokumen: ${terkirim.slice(0, 8).join(", ")}${terkirim.length > 8 ? `, +${terkirim.length - 8} lainnya` : ""}${pesanTambahan ? ` — "${pesanTambahan}"` : ""}`,
    });
    saveDB(db);
  }
  res.json({ success: true, sent: terkirim.length, skipped: dilewati });
});

// Pihak pembuat dokumen: pengaju approval terakhir (atau pembuat) + admin.
// Peninjau yang meminta revisi tidak ikut menerima/menolak usulan atau
// mengajukan ulang. Dokumen lama tanpa data pembuat → semua staf berwenang.
function isDocumentOwnerSide(c: Contract, user: { id: string; role: string }) {
  if (user.role === "admin" || user.role === "super_admin") return true;
  const owner = c.approvalSubmittedById || c.createdById;
  if (!owner) return true;
  return owner === user.id;
}



// ===========================================================================================================
// PERBANDINGAN NARASI (src/narrative-compare.ts) — cocokkan berdasarkan ISI narasi, bukan nomor pasal.
// ===========================================================================================================
async function narrativeUnitsOf(db: any, contract: Contract): Promise<NarrativeUnit[]> {
  if (resolveDocumentSource(contract) === "upload") {
    const base = await reviewBaseBuffer(db, contract);
    if (base) return unitsFromParagraphs(await docxFinalParagraphs(base.buf));
    if (contract.ocrText) return unitsFromParagraphs(String(contract.ocrText).split(/\n/));
    return [];
  }
  const vars = (contract.variables || {}) as Record<string, string>;
  const render = (t: string) => t.replace(/\{\{\s*([\w.]+)\s*\}\}/g, (all, k: string) => (vars[k] ? String(vars[k]) : all));
  const clauses = (contract.clauses || []).slice().sort((a, b) => a.order - b.order).map((c) => ({ title: c.title, text: render(htmlToText(c.content || "")) }));
  return unitsFromClauses(clauses, { preamble: preambleComposer ? render(htmlToText(preambleComposer(db, contract))) : undefined });
}

// ---- Teks untuk MATRIKS SANDINGAN: pasal dibaca seperti tampilan dokumen ----
// Dokumen buatan sistem mencetak judul pasal tanpa tulisan "Pasal N", dan dokumen Word sering memakai penomoran
// otomatis. Bila teks tidak memuat "Pasal N", judul pasal kontrak di sistem dipakai sebagai penanda (anchorClauseTitles).
function withClauseAnchors(paragraphs: string[], contract: Contract): string[] {
  if (hasPasalHeadings(paragraphs)) return paragraphs;
  const clauses = (contract.clauses || []).slice().sort((a, b) => a.order - b.order);
  const vars = (contract.variables || {}) as Record<string, string>;
  const contents = clauses.map((c) => htmlToText(c.content || "").replace(/\{\{\s*([\w.]+)\s*\}\}/g, (all, k: string) => (vars[k] ? String(vars[k]) : all)));
  return anchorClauseTitles(paragraphs, clauses.map((c) => c.title || ""), contents) || paragraphs;
}
/**
 * Pasal di sistem dalam satu bahasa (id = judul/isi, en = titleEn/contentEn), untuk draft yang dokumennya sudah
 * DITERJEMAHKAN oleh sistem sehingga bahasanya beda dengan kontrak pembanding. null bila terjemahan tidak tersedia.
 */
function clauseUnitsInLanguage(contract: Contract, lang: "id" | "en"): NarrativeUnit[] | null {
  const clauses = (contract.clauses || []).slice().sort((a, b) => a.order - b.order);
  if (!clauses.length || !clauses.some((c) => c.titleEn || c.contentEn)) return null; // bukan hasil terjemahan sistem
  if (lang === "en" && clauses.some((c) => (c.content || "").trim() && !(c.contentEn || "").trim())) return null;
  const vars = (contract.variables || {}) as Record<string, string>;
  const render = (t: string) => t.replace(/\{\{\s*([\w.]+)\s*\}\}/g, (all, k: string) => (vars[k] ? String(vars[k]) : all));
  return unitsFromClauses(clauses.map((c) => ({
    title: (lang === "en" ? c.titleEn || c.title : c.title) || "",
    text: render(htmlToText((lang === "en" ? c.contentEn : c.content) || "")),
  })));
}

/** Draft kerja untuk matriks (dokumen belum Aktif). Dokumen template tetap memakai pasal di sistem. */
async function compareDraftUnitsOf(db: any, contract: Contract): Promise<NarrativeUnit[]> {
  if (resolveDocumentSource(contract) === "upload") {
    const base = await reviewBaseBuffer(db, contract);
    if (base) return unitsFromParagraphs(withClauseAnchors((await docxCompareParagraphs(base.buf)).paragraphs, contract));
    if (contract.ocrText) return unitsFromParagraphs(withClauseAnchors(String(contract.ocrText).split(/\n/), contract));
    return [];
  }
  return narrativeUnitsOf(db, contract);
}

// ---- Teks berkas BERTANDA TANGAN untuk Bandingkan dengan Dokumen (lihat src/signed-text.ts) ----
// Kontrak Aktif dibandingkan memakai isi berkas yang ditandatangani (masterPdfUrl), bukan draft di sistem.
// Dibaca sekali lalu disimpan sebagai .txt di penyimpanan; kontrak hanya menyimpan rujukannya. Tidak menyentuh
// pasal, ocrText, status, atau berkas bertanda tangan itu sendiri.
const SIGNED_TEXT_PROMPT = `Baca seluruh teks dokumen kontrak bertanda tangan ini (OCR). Salin teksnya APA ADANYA, jangan merangkum,
jangan memperbaiki, jangan menerjemahkan. Satu paragraf per elemen; judul pasal (mis. "Pasal 1") dan judul pasal di bawahnya
masing-masing elemen sendiri; butir daftar masing-masing elemen sendiri. Abaikan nomor halaman, paraf, cap/stempel, dan coretan
tanda tangan. Balas JSON: { "paragraphs": ["paragraf 1", "paragraf 2", ...] }.`;

// Sengaja bukan union diskriminan (narrowing `if (!r.ok)` tidak konsisten di berkas raksasa ini — lihat translate-gate.ts).
type SignedTextOutcome = { ok: boolean; status?: number; error?: string };
const signedTextInflight = new Map<string, Promise<SignedTextOutcome>>();
const signedTextLimiter = rateLimit({
  windowMs: 15 * 60 * 1000, limit: 20, standardHeaders: true, legacyHeaders: false,
  message: { error: "Terlalu banyak permintaan OCR. Coba lagi dalam beberapa menit." },
});

/** Baca teks berkas bertanda tangan kontrak `contractId` bila belum ada/kedaluwarsa. Aman dipanggil berulang. */
function ensureSignedText(contractId: string): Promise<SignedTextOutcome> {
  const running = signedTextInflight.get(contractId);
  if (running) return running;
  const job = (async (): Promise<SignedTextOutcome> => {
    const fail = (status: number, error: string): SignedTextOutcome => ({ ok: false, status, error });
    const c0 = ((loadDB().contracts || []) as Contract[]).find((c) => c.id === contractId);
    if (!c0) return fail(404, "Kontrak tidak ditemukan.");
    const sourceKey = signedSourceKeyOf(c0);
    if (!sourceKey || !c0.masterPdfUrl) return fail(400, "Kontrak ini belum punya berkas bertanda tangan.");
    if (isSignedTextReady(c0)) return { ok: true };

    let buf: Buffer;
    try {
      buf = await readStoredDocument({ key: sourceKey, url: c0.masterPdfUrl } as StoredDocumentRef, uploadDir);
    } catch (err) {
      logger.warn({ err, contractId }, "Teks TTD: gagal membaca berkas bertanda tangan");
      return fail(502, "Gagal mengambil berkas bertanda tangan dari penyimpanan. Coba lagi beberapa saat lagi.");
    }
    const format = sniffFormat(buf, sourceKey);
    let paragraphs: string[] = [];
    let method: "pdf-text" | "ocr" | "docx" = "ocr";
    if (format === "docx") {
      paragraphs = (await docxFinalParagraphs(buf)).map((p) => p.trim()).filter(Boolean);
      method = "docx";
    } else if (format === "pdf") {
      try {
        const pages = await pdfPageTexts(buf);
        const reflowed = reflowPdfText(pages.join("\n\n"));
        if (hasUsableTextLayer(reflowed, pages.length)) { paragraphs = reflowed; method = "pdf-text"; }
      } catch (err) {
        logger.warn({ err, contractId }, "Teks TTD: teks PDF tidak terbaca, lanjut OCR");
      }
    } else if (format !== "image") {
      return fail(415, "Format berkas bertanda tangan tidak dikenali (harus PDF, JPG, PNG, atau Word).");
    }
    if (!paragraphs.length) {
      // Scan TTD basah (tanpa lapisan teks) → OCR dengan Gemini.
      if (!isGeminiConfigured()) return fail(503, "OCR belum tersedia — GEMINI_API_KEY belum dikonfigurasi di server. Hubungi admin.");
      if (buf.length > 14 * 1024 * 1024) return fail(413, "Berkas bertanda tangan terlalu besar untuk OCR (maks. ±14 MB).");
      const mime = format === "pdf" ? "application/pdf" : buf[0] === 0x89 ? "image/png" : "image/jpeg";
      try {
        const response = await ai.models.generateContent({
          model: "gemini-3.5-flash",
          contents: [{ inlineData: { mimeType: mime, data: buf.toString("base64") } }, { text: SIGNED_TEXT_PROMPT }],
          config: { responseMimeType: "application/json" },
        });
        const raw: any = parseAiJson(response.text);
        const list: unknown[] = Array.isArray(raw) ? raw : Array.isArray(raw?.paragraphs) ? raw.paragraphs : [];
        paragraphs = list.map((p) => (typeof p === "string" ? p.replace(/\s+/g, " ").trim() : "")).filter(Boolean);
      } catch (err) {
        logger.warn({ err, contractId }, "Teks TTD: OCR gagal");
        return fail(502, "OCR gagal membaca berkas bertanda tangan. Coba lagi beberapa saat lagi.");
      }
      method = "ocr";
    }
    if (!paragraphs.length) return fail(422, "Tidak ada teks yang terbaca dari berkas bertanda tangan (kosong atau buram).");

    const text = paragraphs.join("\n");
    const stored = await storeFile(Buffer.from(text, "utf8"), uploadFileKey("teks-ttd.txt"), "text/plain");
    // Pembacaan bisa memakan waktu — tulis hanya bila berkas bertanda tangan masih SAMA dengan yang dibaca.
    const db = loadDB();
    const c = ((db.contracts || []) as Contract[]).find((x) => x.id === contractId);
    if (!c || signedSourceKeyOf(c) !== sourceKey) return fail(409, "Berkas bertanda tangan berubah selama dibaca. Coba lagi.");
    c.signedText = { key: stored.key, url: stored.url, sourceKey, method, at: new Date().toISOString(), chars: text.length };
    saveDB(db);
    logger.info({ contractId, method, chars: text.length }, "Teks TTD tersimpan");
    return { ok: true };
  })().catch((err): SignedTextOutcome => {
    logger.error({ err, contractId }, "Teks TTD: gagal");
    return { ok: false, status: 500, error: "Gagal membaca teks berkas bertanda tangan." };
  }).finally(() => { signedTextInflight.delete(contractId); });
  signedTextInflight.set(contractId, job);
  return job;
}

/** Narasi teks bertanda tangan (null = belum dibaca / berkas sudah diganti). */
async function signedNarrativeUnitsOf(contract: Contract): Promise<NarrativeUnit[] | null> {
  if (!isSignedTextReady(contract) || !contract.signedText) return null;
  const buf = await readStoredDocument({ key: contract.signedText.key, url: contract.signedText.url } as StoredDocumentRef, uploadDir);
  return unitsFromParagraphs(withClauseAnchors(buf.toString("utf8").split(/\n/), contract));
}

// Jalankan baca teks berkas bertanda tangan secara manual (mis. kontrak Aktif lama sebelum fitur ini ada).
// Hanya membaca berkas & menyimpan hasil bacanya — tidak mengubah isi/status kontrak.
app.post("/api/contracts/:id/signed-text", requireAuth, signedTextLimiter, async (req: AuthedRequest, res) => {
  const contract = findOwnedContract(loadDB(), req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  const r = await ensureSignedText(contract.id);
  if (!r.ok) return res.status(r.status || 500).json({ error: r.error || "Gagal membaca teks berkas bertanda tangan." });
  const fresh = findOwnedContract(loadDB(), req, req.params.id);
  res.json({ success: true, signedText: fresh?.signedText || null });
});

app.post("/api/compare/narrative", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  try {
    const side = async (id: unknown, text: unknown): Promise<{ label: string; units: NarrativeUnit[]; source?: string; contract?: Contract } | null> => {
      if (typeof id === "string" && id) {
        const c = findOwnedContract(db, req, id);
        if (!c) return null;
        // Kontrak Aktif dibandingkan memakai isi berkas BERTANDA TANGAN; dokumen lain memakai draft kerjanya.
        if (c.status === "Aktif") {
          const units = await signedNarrativeUnitsOf(c);
          if (!units) {
            throw Object.assign(new Error(`Teks berkas bertanda tangan ${c.contractNumber} belum dibaca (OCR). Jalankan OCR dulu, lalu bandingkan lagi.`), {
              status: 409, code: "SIGNED_TEXT_MISSING", contractId: c.id,
            });
          }
          return { label: `${c.contractNumber} — ${c.title}`, units, source: c.signedText!.method };
        }
        return { label: `${c.contractNumber} — ${c.title}`, units: await compareDraftUnitsOf(db, c), source: "draft", contract: c };
      }
      if (typeof text === "string" && text.trim()) return { label: "Teks", units: unitsFromParagraphs(text.slice(0, 400000).split(/\n/)) };
      return null;
    };
    // Berkas .docx pembanding yang diunggah (base64, tidak disimpan): dibaca sebagai teks akhir (markup diterima).
    const docxSide = async (b64: unknown, name: unknown): Promise<{ label: string; units: NarrativeUnit[] } | null> => {
      if (typeof b64 !== "string" || !b64) return null;
      const buf = Buffer.from(b64, "base64");
      if (buf.length > 6 * 1024 * 1024) throw Object.assign(new Error("Berkas pembanding maksimal 6 MB."), { status: 413 });
      if (buf.subarray(0, 2).toString("latin1") !== "PK") throw Object.assign(new Error("Berkas pembanding harus .docx."), { status: 400 });
      return { label: typeof name === "string" && name ? name.slice(0, 120) : "Berkas unggahan", units: unitsFromParagraphs((await docxCompareParagraphs(buf)).paragraphs) };
    };
    // Kontrak PEMBANDING (sisi lama) wajib berstatus Aktif: fitur ini untuk melihat perbedaan dokumen dengan
    // kontrak yang sedang berlaku. Sisi "dokumen ini" (newContractId) boleh status apa saja. Berkas .docx
    // unggahan tidak terkena aturan ini (tidak punya status).
    if (!req.body?.oldDocx && typeof req.body?.oldContractId === "string" && req.body.oldContractId) {
      const target = findOwnedContract(db, req, req.body.oldContractId);
      if (target && target.status !== "Aktif") {
        return res.status(409).json({ code: "COMPARE_TARGET_NOT_ACTIVE", error: "Dokumen pembanding harus kontrak yang berstatus Aktif." });
      }
    }
    const left = (await docxSide(req.body?.oldDocx, req.body?.oldDocxName)) || await side(req.body?.oldContractId, req.body?.oldText);
    const right = (await docxSide(req.body?.newDocx, req.body?.newDocxName)) || await side(req.body?.newContractId, req.body?.newText);
    if (!left || !right) return res.status(400).json({ error: "Pilih dua dokumen (atau isi dua teks) untuk dibandingkan." });
    if (left.units.length > 3000 || right.units.length > 3000) return res.status(413).json({ error: "Dokumen terlalu panjang untuk dibandingkan sekaligus." });
    // Matriks hanya berisi Pasal (tanpa pembukaan/identitas/tanda tangan), berlabel sampai ayat/angka.
    const oldPasal = pasalOnlyUnits(left.units);
    let newPasal = pasalOnlyUnits(right.units);
    // Bahasa berbeda (mis. draft sudah diterjemahkan ke Inggris, kontrak Aktif berbahasa Indonesia): kalimat tidak
    // bisa dicocokkan. Bila draft itu diterjemahkan oleh sistem, pakai teks pasal di sistem dalam bahasa pembanding.
    const oldLang = detectLanguage(oldPasal.units.map((u) => u.text));
    let newLang = detectLanguage(newPasal.units.map((u) => u.text));
    const rightSide = right as { label: string; units: NarrativeUnit[]; source?: string; contract?: Contract };
    if (oldLang !== "unknown" && newLang !== "unknown" && oldLang !== newLang && rightSide.source === "draft" && rightSide.contract) {
      const alt = clauseUnitsInLanguage(rightSide.contract, oldLang);
      if (alt && alt.length) {
        newPasal = pasalOnlyUnits(alt);
        newLang = oldLang;
        rightSide.source = oldLang === "id" ? "system-id" : "system-en";
      }
    }
    const result = compareNarratives(oldPasal.units, newPasal.units);
    res.json({
      oldLabel: left.label, newLabel: right.label, oldSource: (left as any).source || "upload", newSource: (right as any).source || "upload",
      pasalDetected: { old: oldPasal.detected, new: newPasal.detected }, languages: { old: oldLang, new: newLang }, ...result,
    });
  } catch (err: any) {
    if (err?.status) return res.status(err.status).json({ error: err.message, ...(err.code ? { code: err.code, contractId: err.contractId } : {}) });
    logger.error({ err }, "Perbandingan narasi gagal");
    res.status(500).json({ error: err?.message || "Gagal membandingkan dokumen." });
  }
});
// ===========================================================================================================
// TRACKLOG — riwayat perubahan independen dari markup editor (lihat tracklog.ts). Append-only; hanya internal.
// ===========================================================================================================
const EXTERNAL_SUFFIX_RE = /\(Pihak Eksternal\)\s*$/;
function tracklogOf(db: any): TracklogEntry[] { if (!db.tracklogEntries) db.tracklogEntries = []; return db.tracklogEntries as TracklogEntry[]; }
function pushTracklog(db: any, e: Omit<TracklogEntry, "id">): TracklogEntry {
  const entry: TracklogEntry = { id: "tl-" + Date.now().toString(36) + "-" + randomBytes(5).toString("hex"), ...e };
  tracklogOf(db).push(entry);
  return entry;
}
function tracklogFromExtracted(contract: Contract, c: ExtractedChange, opts: { source: TracklogEntry["source"]; side: "internal" | "external"; documentVersion?: number; note?: string }): Omit<TracklogEntry, "id"> {
  return {
    tenantId: contract.tenantId, contractId: contract.id, kind: c.kind, before: c.before.slice(0, 4000), after: c.after.slice(0, 4000),
    author: c.author, authorSide: EXTERNAL_SUFFIX_RE.test(c.author) ? "external" : opts.side, at: new Date().toISOString(), docDate: c.docDate || undefined,
    documentVersion: opts.documentVersion, markupId: c.markupId || undefined,
    location: { paragraphIndex: c.paragraphIndex, paragraphText: c.paragraphText, section: c.section || undefined, prefix: c.prefix, suffix: c.suffix },
    language: contract.sourceLanguage === "en" ? "en" : "id", source: opts.source, note: opts.note,
  };
}
/** Catat perubahan terlacak yang BARU di `next` dibanding `prev` (keduanya berkas Word). */
async function recordTracklogFromDocx(db: any, contract: Contract, prev: Buffer | null, next: Buffer, opts: { source: TracklogEntry["source"]; side: "internal" | "external"; documentVersion?: number }): Promise<number> {
  try {
    const before = prev ? await extractTrackedChanges(prev) : [];
    const after = await extractTrackedChanges(next);
    const fresh = newChanges(before, after);
    for (const c of fresh) pushTracklog(db, tracklogFromExtracted(contract, c, opts));
    return fresh.length;
  } catch (err) {
    logger.warn({ err, contractId: contract.id }, "Tracklog: gagal membaca perubahan dari berkas");
    return 0;
  }
}
/** Salin markup yang ADA di berkas tetapi belum tercatat di Tracklog (data lama / sebelum diterjemahkan). */
async function backfillTracklogFromDocx(db: any, contract: Contract, buf: Buffer, documentVersion?: number, note?: string): Promise<number> {
  try {
    const known = new Map<string, number>();
    for (const e of tracklogOf(db)) {
      if (e.contractId !== contract.id || e.source === "clause-edit" || e.kind === "event") continue;
      const k = changeKey({ kind: e.kind as ExtractedChange["kind"], author: e.author, before: e.before, after: e.after });
      known.set(k, (known.get(k) || 0) + 1);
    }
    let added = 0;
    for (const c of await extractTrackedChanges(buf)) {
      const k = changeKey(c); const n = known.get(k) || 0;
      if (n > 0) { known.set(k, n - 1); continue; }
      pushTracklog(db, tracklogFromExtracted(contract, c, { source: "editor", side: "internal", documentVersion, note: note || "Dicatat dari markup yang sudah ada di berkas." }));
      added++;
    }
    return added;
  } catch (err) {
    logger.warn({ err, contractId: contract.id }, "Tracklog: backfill gagal");
    return 0;
  }
}
function tracklogEvent(db: any, contract: Contract, author: string, source: TracklogEntry["source"], note: string, documentVersion?: number) {
  pushTracklog(db, {
    tenantId: contract.tenantId, contractId: contract.id, kind: "event", before: "", after: "", author, authorSide: "internal",
    at: new Date().toISOString(), documentVersion, location: {}, language: contract.sourceLanguage === "en" ? "en" : "id", source, note,
  });
}
const clauseTextsOf = (c: Contract) => (c.clauses || []).slice().sort((a, b) => a.order - b.order)
  .map((x) => ({ id: x.id, title: x.title, text: htmlToText(x.content || "") }));
/**
 * Edit langsung di editor utama (tanpa Track Changes) tidak meninggalkan markup di berkas, jadi dicatat dari selisih
 * TAMPILAN FINAL sebelum/sesudah per bagian (Pasal). Menerima perubahan terlacak tidak mengubah tampilan final, jadi
 * tidak tercatat dua kali; menolak perubahan terlacak tercatat sebagai pengembalian teks.
 */
async function recordTracklogFromDirectEdit(db: any, contract: Contract, prev: Buffer, next: Buffer, author: string, documentVersion?: number): Promise<number> {
  const [pp, np] = await Promise.all([docxFinalParagraphs(prev), docxFinalParagraphs(next)]);
  const units = (paras: string[]) => sectionsFromParagraphs(paras).map((x) => ({ id: x.key, title: x.title, text: x.text }));
  let count = 0;
  for (const ch of clauseChanges(units(pp), units(np))) {
    const probe = (ch.prefix.slice(-20) + ch.after).trim() || ch.paragraphText.slice(0, 40);
    const pi = np.findIndex((x) => probe && x.includes(probe));
    pushTracklog(db, {
      tenantId: contract.tenantId, contractId: contract.id, kind: ch.kind, before: ch.before, after: ch.after, author, authorSide: "internal",
      at: new Date().toISOString(), documentVersion,
      location: { section: ch.clauseTitle || undefined, paragraphIndex: pi >= 0 ? pi : undefined, paragraphText: pi >= 0 ? np[pi].slice(0, 2000) : undefined, prefix: ch.prefix, suffix: ch.suffix },
      language: contract.sourceLanguage === "en" ? "en" : "id", source: "editor", note: "Edit langsung di editor (tanpa Track Changes).",
    });
    count++;
  }
  return count;
}

function recordTracklogFromClauses(db: any, before: Contract, after: Contract, author: string) {
  for (const ch of clauseChanges(clauseTextsOf(before), clauseTextsOf(after))) {
    pushTracklog(db, {
      tenantId: after.tenantId, contractId: after.id, kind: ch.kind, before: ch.before, after: ch.after, author, authorSide: "internal",
      at: new Date().toISOString(), location: { clauseId: ch.clauseId, section: ch.clauseTitle, paragraphText: ch.paragraphText, prefix: ch.prefix, suffix: ch.suffix,
        paragraphIndex: Math.max(0, (after.clauses || []).slice().sort((a, b) => a.order - b.order).findIndex((x) => x.id === ch.clauseId)) },
      language: after.sourceLanguage === "en" ? "en" : "id", source: "clause-edit",
    });
  }
}

// GET Tracklog (INTERNAL saja — tidak ada padanan endpoint publik/eksternal). Lokasi dicari ulang di dokumen sekarang.
app.get("/api/contracts/:id/tracklog", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  try {
    let paragraphs: string[] = [];
    let clauseIds: string[] = [];
    const isUpload = resolveDocumentSource(contract) === "upload";
    if (isUpload) {
      const base = await reviewBaseBuffer(db, contract);
      if (base) {
        // Markup lama yang belum pernah tercatat (dokumen sebelum fitur ini) disalin sekali ke Tracklog.
        if (await backfillTracklogFromDocx(db, contract, base.buf, base.version)) saveDB(db);
        paragraphs = await docxFinalParagraphs(base.buf);
      }
    } else {
      const list = clauseTextsOf(contract);
      paragraphs = list.map((x) => x.text); clauseIds = list.map((x) => x.id);
    }
    const entries = tracklogOf(loadDB()).filter((e) => e.contractId === contract.id && e.tenantId === contract.tenantId)
      .slice().sort((a, b) => b.at.localeCompare(a.at))
      .map((e) => {
        if (e.kind === "event") return { ...e, resolved: { status: "not_found" as const, note: e.note || "" } };
        const loc = !isUpload && e.location.clauseId
          ? (() => {
            const ci = clauseIds.indexOf(e.location.clauseId!);
            const r = resolveLocation(e, ci >= 0 ? [paragraphs[ci]] : paragraphs);
            return ci >= 0 && r.paragraphIndex !== undefined ? { ...r, paragraphIndex: ci } : r;
          })()
          : resolveLocation(e, paragraphs);
        // Untuk plugin navigasi: kemunculan ke-berapa teks itu di paragrafnya + potongan paragraf (pencocokan bila indeks bergeser).
        const para = loc.paragraphIndex !== undefined ? paragraphs[loc.paragraphIndex] || "" : "";
        let occurrence = 0;
        if (loc.status === "text" && loc.searchText && loc.start !== undefined) {
          for (let at = para.indexOf(loc.searchText); at >= 0 && at < loc.start; at = para.indexOf(loc.searchText, at + 1)) occurrence++;
        }
        return { ...e, resolved: { ...loc, occurrence, paragraphText: para.slice(0, 120), clauseId: !isUpload && loc.paragraphIndex !== undefined ? clauseIds[loc.paragraphIndex] : undefined } };
      });
    res.json({ entries, documentSource: isUpload ? "upload" : "template", paragraphCount: paragraphs.length });
  } catch (err: any) {
    logger.error({ err, contractId: contract.id }, "Gagal membaca Tracklog");
    res.status(500).json({ error: err?.message || "Gagal membaca Tracklog." });
  }
});

// ===========================================================================================================
// BASELINE KONTEN SESI REVIEW & VALIDITAS APPROVAL (lihat content-baseline.ts)
//  - Tombol "Disetujui" internal & eksternal ditentukan oleh KONTEN (tampilan final) vs baseline sesi reviewer,
//    bukan oleh ada/tidaknya markup, komentar, atau riwayat revisi.
//  - Approval reviewer dibawa ke ronde berikutnya selama bagian dalam cakupannya tidak berubah.
// ===========================================================================================================
// Narasi pembuka didefinisikan di dalam startServer(); referensinya dipasang saat server mulai.
let preambleComposer: ((db: any, contract: Contract) => string) | null = null;
const internalSessionKey = (contract: Contract, step: ContractApprovalStep) => `int:${contract.approvalRound || 0}:${step.id}`;
const externalSessionKey = (contract: Contract) => `ext:${contract.externalRoundCount || 0}`;

function pendingSuggestionsOf(db: any, contract: Contract, view: "internal" | "external"): PendingSuggestion[] {
  return ((db.clauseComments as ClauseComment[]) || [])
    .filter((c) => c.contractId === contract.id && !c.parentId && !c.resolved
      && (c.kind === "strike" || c.kind === "replace") && (!c.status || c.status === "pending")
      && (view === "internal" || isExternallyVisibleComment(c)))
    .map((c) => ({
      id: c.id, clauseId: c.docAnchor ? `__doc__:${c.docAnchor.paraIndex}` : c.clauseId, kind: c.kind as "strike" | "replace",
      quote: c.anchor?.quote || "", replacement: c.replacement, start: c.anchor?.start, end: c.anchor?.end,
    }));
}

/** Sidik konten dokumen saat ini, seperti dilihat pihak internal (master) atau eksternal (salinan ronde). */
async function contentSnapshotOf(db: any, contract: Contract, view: "internal" | "external"): Promise<ContentSnapshot & { documentVersion?: number }> {
  const pending = pendingSuggestionsOf(db, contract, view);
  // Usulan coret/ganti berjangkar paragraf dicatat di bagian tempat teksnya (lokasi tak pasti → masuk semua cakupan).
  const pendingSection = () => {
    if (!pending.length) return [];
    const text = pending.slice().sort((a, b) => a.id.localeCompare(b.id))
      .map((p) => `␟${p.clauseId}␟${p.kind}␟${p.quote}␟${p.kind === "replace" ? p.replacement || "" : ""}`).join("\n");
    return [{ key: UNPLACED_KEY, title: "Usulan coret/ganti yang menunggu", text }];
  };
  if (resolveDocumentSource(contract) === "upload") {
    if (view === "external" && contract.externalReviewCopy && contract.externalReviewCopy.round === (contract.externalRoundCount || 0)) {
      const paras = await docxFinalParagraphs(await readStoredDocument(contract.externalReviewCopy.workFile, uploadDir));
      return { ...docxSnapshotFromParagraphs(paras, pending), documentVersion: contract.externalReviewCopy.masterVersion };
    }
    const base = await reviewBaseBuffer(db, contract);
    if (base) {
      const paras = await docxFinalParagraphs(base.buf);
      return { ...docxSnapshotFromParagraphs(paras, pending), documentVersion: base.version };
    }
    // Berkas non-Word (PDF/gambar) tidak bisa diubah di mode tinjau: identitas berkas = kontennya.
    const versions = uploadedDocumentVersions(db, contract);
    const cur = currentDocumentVersionNumber(contract, versions);
    const file = versions.find((v) => v.version === cur)?.file || contract.currentDocument;
    return { ...snapshotOf([{ key: "__file__", title: "Berkas dokumen", text: `file:${file?.sha256 || "-"}` }, ...pendingSection()]), documentVersion: cur };
  }
  const sections = templateSections({
    preamble: preambleComposer ? preambleComposer(db, contract) : "",
    clauses: (contract.clauses || []).map((c) => ({ id: c.id, title: c.title, content: c.content, order: c.order })),
    variables: contract.variables as Record<string, string>,
    pending: pending.filter((p) => !p.clauseId.startsWith("__doc__")),
  });
  return snapshotOf(sections);
}

function baselineFrom(snap: ContentSnapshot & { documentVersion?: number }, session: string): ReviewBaseline {
  return { hash: snap.hash, length: snap.text.length, capturedAt: new Date().toISOString(), documentVersion: snap.documentVersion, session, sections: sectionHashes(snap) };
}

/** Pastikan SETIAP langkah pending (parallel review: bisa lebih dari satu sekaligus) punya baseline (idempoten).
 * Dipanggil saat matriks dibuka/diperbarui (submit, revoke) dan dibaca (review-session). */
async function ensureStepBaseline(contractId: string): Promise<void> {
  try {
    const pre = loadDB();
    const c0 = (pre.contracts as Contract[]).find((c) => c.id === contractId);
    const missing0 = c0 && isInternalApprovalStage(c0.status)
      ? (c0.approvalSteps || []).filter((st) => st.decision === "pending" && !(st.baseline && st.baseline.session === internalSessionKey(c0, st)))
      : [];
    if (!c0 || !missing0.length) return;
    const snap = await contentSnapshotOf(pre, c0, "internal");
    const db = loadDB();
    const c = (db.contracts as Contract[]).find((x) => x.id === contractId);
    if (!c) return;
    let changed = false;
    for (const s0 of missing0) {
      const step = (c.approvalSteps || []).find((st) => st.id === s0.id && st.decision === "pending");
      if (!step || (step.baseline && step.baseline.session === internalSessionKey(c, step))) continue;
      step.baseline = baselineFrom(snap, internalSessionKey(c, step));
      changed = true;
    }
    if (changed) saveDB(db);
  } catch (err) {
    logger.warn({ err, contractId }, "Gagal mengambil baseline konten sesi review internal");
  }
}

/** Baseline sesi eksternal ronde berjalan (Word: dari salinan yang dikirim; template: konten saat ronde dibuka). */
async function ensureExternalBaseline(contractId: string): Promise<ReviewBaseline | null> {
  try {
    const pre = loadDB();
    const c0 = (pre.contracts as Contract[]).find((c) => c.id === contractId);
    if (!c0 || c0.status !== "ReviewEksternal") return null;
    const round = c0.externalRoundCount || 0;
    if (c0.externalBaseline && c0.externalBaseline.round === round) return c0.externalBaseline;
    let snap: ContentSnapshot & { documentVersion?: number };
    if (resolveDocumentSource(c0) === "upload") {
      const copy = await ensureExternalCopy(c0);
      if (copy) {
        const s0 = await docxSnapshot(await readStoredDocument(copy.baselineFile, uploadDir));
        snap = { ...s0, documentVersion: copy.masterVersion };
      } else snap = await contentSnapshotOf(pre, c0, "external");
    } else snap = await contentSnapshotOf(pre, c0, "external");
    const db = loadDB();
    const c = (db.contracts as Contract[]).find((x) => x.id === contractId);
    if (!c) return null;
    if (!c.externalBaseline || c.externalBaseline.round !== round) {
      c.externalBaseline = { ...baselineFrom(snap, externalSessionKey(c)), round };
      saveDB(db);
    }
    return c.externalBaseline;
  } catch (err) {
    logger.warn({ err, contractId }, "Gagal mengambil baseline konten sesi review eksternal");
    return null;
  }
}

function editorPendingFor(contract: Contract, userKey: string, session: string): boolean {
  const v = contract.reviewEditorPending?.[userKey];
  return !!v && v.split("|")[0] === session;
}
function setEditorPending(db: any, contract: Contract, userKey: string, session: string, dirty: boolean) {
  const map = { ...(contract.reviewEditorPending || {}) };
  if (dirty) map[userKey] = `${session}|${new Date().toISOString()}`; else delete map[userKey];
  contract.reviewEditorPending = Object.keys(map).length ? map : undefined;
}
/** Document Server mengirim berkas / menutup editor → perubahan editor tidak lagi "belum tersimpan". */
function clearEditorPending(contractId: string, _session: string, ...userKeys: string[]) {
  const db = loadDB();
  const c = (db.contracts as Contract[]).find((x) => x.id === contractId);
  if (!c?.reviewEditorPending) return;
  let changed = false;
  for (const k of userKeys) if (k && c.reviewEditorPending[k]) { delete c.reviewEditorPending[k]; changed = true; }
  if (!changed) return;
  if (!Object.keys(c.reviewEditorPending).length) c.reviewEditorPending = undefined;
  saveDB(db);
}

const GATE_MESSAGES: Record<string, string> = {
  content_changed: "Belum bisa Disetujui: isi dokumen berubah dibanding saat sesi review Anda dimulai (termasuk perubahan spasi/tanda baca). Pilih \"Minta Revisi\", atau kembalikan isinya persis seperti semula.",
  editor_unsaved: "Belum bisa Disetujui: masih ada perubahan di editor Word yang belum tersimpan. Tutup/simpan editor dulu, lalu periksa kembali.",
};
function gatePayload(snap: ContentSnapshot, gate: GateResult, baseline: ReviewBaseline | undefined | null) {
  const titles = new Map(snap.sections.map((x) => [x.key, x.title] as const));
  return {
    canApprove: gate.canApprove, reason: gate.reason,
    message: gate.canApprove ? null : GATE_MESSAGES[gate.reason] || null,
    changedSections: gate.changedSections.map((k) => ({ key: k, title: titles.get(k) || (k === "__usulan__" ? "Usulan coret/ganti" : "Bagian yang dihapus") })),
    baseline: baseline ? { capturedAt: baseline.capturedAt, documentVersion: baseline.documentVersion ?? null, session: baseline.session } : null,
  };
}

// PARALLEL REVIEW: sejak matriks approval menjadi paralel, boleh ada LEBIH DARI SATU langkah "pending"
// sekaligus (satu per reviewer yang belum memutuskan) — tidak ada lagi "giliran" tunggal. Fungsi ini mencari
// langkah pending yang BERHAK diputuskan oleh `userId`: miliknya sendiri lebih diutamakan, lalu delegasi,
// baru override admin. `explicitStepId` dipakai saat pemanggil (mis. admin yang berhak atas beberapa langkah
// sekaligus) perlu menunjuk langkah yang mana secara eksplisit.
function findActiveStepFor(db: any, tid: string, contract: Contract, userId: string, userRole: string, explicitStepId?: string): ContractApprovalStep | undefined {
  const pending = (contract.approvalSteps || []).filter((st) => st.decision === "pending").sort((a, b) => a.order - b.order);
  if (!pending.length) return undefined;
  if (explicitStepId) {
    const s = pending.find((st) => st.id === explicitStepId);
    if (!s) return undefined;
    const entitled = s.approverId === userId || canActAsDelegate(db, tid, s.approverId, userId) || userRole === "admin" || userRole === "super_admin";
    return entitled ? s : undefined;
  }
  const own = pending.find((st) => st.approverId === userId);
  if (own) return own;
  const delegated = pending.find((st) => canActAsDelegate(db, tid, st.approverId, userId));
  if (delegated) return delegated;
  if (userRole === "admin" || userRole === "super_admin") return pending[0];
  return undefined;
}

/** Keadaan tombol Disetujui untuk reviewer internal — SETIAP reviewer yang masih pending dicek independen
 * (parallel review), bukan hanya satu langkah "giliran". */
async function internalGateFor(db: any, contract: Contract, userId: string, userRole: string, tid: string, explicitStepId?: string) {
  const step = findActiveStepFor(db, tid, contract, userId, userRole, explicitStepId);
  if (!step) return null;
  const session = internalSessionKey(contract, step);
  const snap = await contentSnapshotOf(db, contract, "internal");
  const baseline = step.baseline && step.baseline.session === session ? step.baseline : undefined;
  const gate = evaluateApprovalGate(baseline, snap, { editorUnsaved: editorPendingFor(contract, userId, session) });
  return { step, session, snap, baseline, gate };
}

app.post("/api/contracts/:id/submit-review", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (contract.status === "Draft" && contract.revisionStage && !isDocumentOwnerSide(contract, req.user!)) {
    return res.status(403).json({ error: `Revisi ditindaklanjuti & diajukan ulang oleh pembuat dokumen (${contract.approvalSubmittedByName || "pengaju"}).` });
  }
  // Review Final Internal tanpa approver otomatis (approver ronde terakhir
  // sudah nonaktif) → pengguna memilih approver sendiri lewat endpoint ini.
  const isFinalSubmit = contract.status === "FinalReview"
    && !(contract.approvalSteps || []).some((st) => st.decision === "pending");
  if (contract.status !== "Draft" && !isFinalSubmit) {
    return res.status(400).json({ error: "Hanya kontrak berstatus Draft yang bisa diajukan untuk persetujuan." });
  }

  // Matriks approval FLEKSIBEL: 1..N penanggung jawab berurutan (dulu dikunci
  // tepat 2 — tidak cocok untuk semua perusahaan). Batas atas wajar (8) untuk
  // cegah abuse; tidak boleh kosong/berulang. Handler approval-decision sudah
  // generik memproses N langkah, jadi tak perlu diubah.
  let approverIds: string[] = Array.isArray(req.body.approverIds) ? req.body.approverIds.filter((x: unknown) => typeof x === "string" && x) : [];
  // Ajukan ulang hasil revisi internal: rantai reviewer ronde sebelumnya TETAP
  // dipakai (urutan sama, mulai lagi dari reviewer pertama) — Legal tidak perlu
  // memilih ulang. Untuk memilih rantai baru, kirim approverIds secara eksplisit.
  if (approverIds.length < 1 && contract.status === "Draft" && contract.revisionStage && (contract.approvalSteps || []).length > 0) {
    approverIds = [...contract.approvalSteps!].sort((x, y) => x.order - y.order).map((st) => st.approverId);
  }
  if (approverIds.length < 1) {
    return res.status(400).json({ error: "Pilih minimal 1 penanggung jawab." });
  }
  if (approverIds.length > 8) {
    return res.status(400).json({ error: "Maksimal 8 penanggung jawab dalam satu matriks approval." });
  }
  if (new Set(approverIds).size !== approverIds.length) {
    return res.status(400).json({ error: "Penanggung jawab tidak boleh sama/berulang dalam satu matriks." });
  }
  const approvers = approverIds.map((id) => (db.users as User[]).find((u) => u.id === id && u.tenantId === tid && u.active));
  if (approvers.some((u) => !u)) {
    return res.status(400).json({ error: "Salah satu penanggung jawab tidak valid/tidak aktif." });
  }
  if (approvers.some((u) => !canBeApprover(u!.role))) {
    return res.status(400).json({ error: "Penanggung jawab tidak boleh berperan sebagai Viewer." });
  }

  // Konten saat diajukan = dasar baseline reviewer pertama & penilaian validitas approval lama.
  let snap: (ContentSnapshot & { documentVersion?: number }) | null = null;
  try { snap = await contentSnapshotOf(db, contract, "internal"); }
  catch (err) { logger.warn({ err, contractId: contract.id }, "Gagal membaca konten saat pengajuan review"); }
  // Ajukan ulang hasil revisi: approval reviewer yang sudah menyetujui tetap berlaku (approval mandiri, tanpa cakupan pasal).
  // Approval dibawa hanya pada revisi INTERNAL (peminta revisi mengulang, yang sudah setuju tetap). Revisi dari
  // pihak EKSTERNAL belum pernah dilihat siapa pun di internal → semua reviewer meninjau ulang.
  const isResubmission = !isFinalSubmit && contract.revisionStage === "internal";
  const prevRound = isResubmission ? (contract.approvalHistory || []).slice().reverse().find((r) => r.outcome === "rejected" || r.outcome === "approved") : undefined;
  const prevSteps = prevRound?.steps || [];
  const plan = prevRound ? planCarryOver(prevSteps.map((st) => ({ ...st, approvedSnapshot: st.approvedSnapshot })), approvers.map((u) => u!.id), snap) : null;
  const now = new Date().toISOString();
  const steps: ContractApprovalStep[] = approvers.map((u, i) => {
    const prev = prevSteps.find((st) => st.approverId === u!.id);
    const decision = plan?.get(u!.id);
    const base: ContractApprovalStep = {
      id: "aps-" + Date.now() + "-" + i,
      order: i + 1,
      approverId: u!.id, approverName: u!.name, approverRole: u!.role,
      decision: "pending",
    };
    if (decision?.carry && prev) {
      return {
        ...base, decision: "approved", decidedAt: prev.decidedAt, ...(prev.approvedSnapshot ? { approvedSnapshot: prev.approvedSnapshot } : {}),
        carriedOver: { fromRound: prevRound!.round, approvedAt: prev.decidedAt || prev.approvedSnapshot?.at || "", reason: decision.reason },
        comment: `Approval ronde ${prevRound!.round} tetap berlaku — ${decision.reason}.`,
      };
    }
    return base;
  });
  // Selalu ada minimal satu reviewer yang meninjau hasil revisi.
  if (!steps.some((st) => st.decision === "pending")) {
    const last = steps[steps.length - 1];
    Object.assign(last, { decision: "pending", decidedAt: undefined, approvedSnapshot: undefined, carriedOver: undefined, comment: undefined });
  }
  // PARALLEL REVIEW: setiap reviewer yang pending di ronde ini aktif SERENTAK (tidak menunggu giliran) — semuanya
  // dapat startedAt (dasar SLA masing-masing) dan baseline konten sendiri sejak saat ini.
  const allPending = steps.filter((st) => st.decision === "pending");
  const firstPending = allPending[0];
  for (const st of allPending) {
    st.startedAt = now;
    if (snap) st.baseline = { ...baselineFrom(snap, ""), session: "" }; // sesi diisi setelah nomor ronde naik
  }
  contract.approvalSteps = steps;
  contract.approvalRound = (contract.approvalRound || 0) + 1;
  for (const st of allPending) if (st.baseline) st.baseline.session = internalSessionKey(contract, st);
  contract.approvalSubmittedById = req.user!.id;
  (contract as any).approvalRoundStartedAt = new Date().toISOString();
  contract.approvalSubmittedByName = req.user!.name;
  // Revisi selesai dikerjakan → tutup entri revisi yang masih terbuka dan
  // kembalikan dokumen ke Review Internal. Ini berlaku untuk revisi internal
  // MAUPUN eksternal: revisi eksternal wajib lewat review internal dulu
  // sebelum akses ke pihak eksternal dibuka lagi.
  const closingRevision = isFinalSubmit ? null : (contract.revisionStage || null);
  if (closingRevision) {
    const open = (contract.revisionHistory || []).slice().reverse().find((r) => !r.resubmittedAt);
    if (open) { open.resubmittedAt = new Date().toISOString(); open.resubmittedBy = req.user!.name; }
  }
  contract.revisionStage = null;
  contract.status = isFinalSubmit ? "FinalReview" : "OnReview";
  contract.updatedAt = new Date().toISOString();

  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: closingRevision ? "Ajukan Ulang Persetujuan (Hasil Revisi)" : "Ajukan Review Internal",
    details: `${closingRevision ? `Mengajukan ulang hasil revisi ${closingRevision} untuk` : "Mengajukan"} kontrak "${contract.title}" untuk review internal ${steps.map((s) => s.approverName + (s.carriedOver ? " (approval tetap berlaku)" : "")).join(" → ")}`,
  });
  for (const st of steps.filter((x) => x.carriedOver)) {
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber, action: "Approval Tetap Berlaku",
      details: `Persetujuan ${st.approverName} dari ronde ${st.carriedOver!.fromRound} dibawa ke ronde ${contract.approvalRound}: ${st.carriedOver!.reason}.`,
    });
  }
  // Approval mandiri: reviewer yang sudah menyetujui tidak ditanya ulang, tapi DIKABARI bila isi dokumen berubah
  // sejak ia menyetujui — ia bisa menarik approval-nya sendiri (POST /approval-revoke) bila keberatan.
  const changedFor = steps.filter((st) => st.carriedOver && (plan?.get(st.approverId)?.changed.length || 0) > 0);
  for (const st of changedFor) {
    pushNotif(db, tid, {
      title: "Ada Perubahan Setelah Anda Menyetujui",
      message: `Kontrak ${contract.contractNumber} direvisi setelah Anda menyetujui. Approval Anda tetap berlaku — cek perubahannya di Tracklog; bila keberatan, tarik approval Anda.`,
      type: "info", contractId: contract.id, targetUserIds: [st.approverId],
    });
  }
  pushNotif(db, tid, {
    title: "Kontrak Menunggu Persetujuan",
    message: `Kontrak ${contract.contractNumber} diajukan untuk persetujuan — menunggu ${allPending.map((s) => s.approverName).join(", ")}.`,
    type: "info", contractId: contract.id,
    // PARALLEL REVIEW: semua reviewer yang pending di ronde ini diberi tahu sekaligus (+ pengaju) — tidak ada lagi
    // konsep "giliran" tunggal.
    targetUserIds: Array.from(new Set([...allPending.map((s) => s.approverId), req.user!.id])),
  });
  saveDB(db);
  for (const st of allPending) {
    sendPushToUser(st.approverId, {
      title: "Menunggu Persetujuan Anda",
      body: `Kontrak ${contract.contractNumber} ("${contract.title}") menunggu review Anda.`,
      url: `/?contract=${contract.id}`,
      tag: `approval-${contract.id}`,
    }).catch((err) => logger.warn({ err }, "Push for submit-review failed"));
  }
  for (const st of changedFor) {
    sendPushToUser(st.approverId, {
      title: "Ada Perubahan Setelah Anda Menyetujui",
      body: `Kontrak ${contract.contractNumber} ("${contract.title}") direvisi. Approval Anda tetap berlaku — cek Tracklog.`,
      url: `/?contract=${contract.id}`,
      tag: `approval-${contract.id}`,
    }).catch((err) => logger.warn({ err }, "Push for carried approval change failed"));
  }
  if (allPending.some((st) => !st.baseline)) await ensureStepBaseline(contract.id);
  emitReviewEvent(contract.id, "submitted", { by: req.user!.name });

  res.json({ success: true, contract: (loadDB().contracts as Contract[]).find((c) => c.id === contract.id) || contract });
});

// Approve/reject langkah approval matrix milik approver ybs — PARALLEL REVIEW: beberapa langkah bisa pending
// sekaligus, dan keputusan satu reviewer tidak menunggu/mengubah keputusan reviewer lain.
app.post("/api/contracts/:id/approval-decision", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (!isInternalApprovalStage(contract.status)) {
    return res.status(400).json({ error: "Kontrak ini tidak sedang dalam proses review." });
  }
  const isFinalStage = contract.status === "FinalReview";

  const decision: string = req.body.decision;
  const comment: string = (req.body.comment || "").trim();
  if (decision !== "approved" && decision !== "rejected") {
    return res.status(400).json({ error: "Keputusan tidak valid." });
  }
  // Revisi berbasis Mode Tinjau: yang direvisi adalah komentar/coret/ganti
  // yang ditandai approver di dokumen. Catatan ringkasan opsional — tapi
  // minimal salah satu harus ada supaya pembuat tahu apa yang diperbaiki.
  // Revisi internal hanya mengikat komentar INTERNAL yang masih terbuka;
  // usulan pihak eksternal yang belum diputuskan ikut dibawa saat Review
  // Final (internal tidak setuju dengan versi yang disetujui eksternal).
  const revisionCommentIds = decision === "rejected"
    ? openReviewCommentIds(db, contract.id, (c) => !c.external)
    : [];
  if (decision === "rejected" && !comment && revisionCommentIds.length === 0) {
    return res.status(400).json({ error: "Tandai dulu bagian yang perlu direvisi di Mode Tinjau (komentar / coret / ganti), atau isi catatan revisi." });
  }

  const steps = contract.approvalSteps || [];
  // PARALLEL REVIEW: tidak ada lagi "giliran" tunggal — bisa ada beberapa langkah pending sekaligus (satu per
  // reviewer). `stepId` opsional dipakai bila pemanggil (admin/delegasi) berhak atas lebih dari satu langkah
  // sekaligus dan perlu menunjuk yang mana; bila tidak dikirim, dipilih langkah milik si pemanggil sendiri dulu.
  const requestedStepId = typeof req.body.stepId === "string" ? req.body.stepId : undefined;
  const currentStep = findActiveStepFor(db, tid, contract, req.user!.id, req.user!.role, requestedStepId);
  if (!currentStep) {
    return res.status(400).json(requestedStepId
      ? { error: "Langkah persetujuan itu tidak ditemukan, sudah diputuskan, atau bukan wewenang Anda." }
      : { error: "Tidak ada langkah persetujuan yang menunggu dan menjadi wewenang Anda." });
  }
  // Disetujui ditentukan oleh KONTEN, bukan markup: konten sekarang (tampilan final) harus sama persis dengan
  // baseline sesi reviewer ini. Komentar/markup lama/riwayat revisi tidak berpengaruh.
  let approvedSnap: (ContentSnapshot & { documentVersion?: number }) | null = null;
  if (decision === "approved") {
    const g = await internalGateFor(db, contract, req.user!.id, req.user!.role, tid, currentStep.id);
    if (g) {
      approvedSnap = g.snap;
      if (!g.gate.canApprove) {
        return res.status(409).json({ code: g.gate.reason === "editor_unsaved" ? "EDITOR_UNSAVED" : "CONTENT_CHANGED", error: GATE_MESSAGES[g.gate.reason], ...gatePayload(g.snap, g.gate, g.baseline) });
      }
    }
  }
  // Admin OVERRIDE: admin/super_admin boleh memutuskan langkah mana pun atas
  // nama approver yang ditunjuk (mis. approver tak tersedia) — tercatat jelas di
  // audit & komentar langkah sebagai "override admin". Approver yang ditunjuk tetap
  // bisa memutuskan langkahnya sendiri seperti biasa, kapan saja (paralel).
  // Urutan pemeriksaan disengaja: pemilik langkah → pengganti resmi (delegasi)
  // → override admin. Delegasi didahulukan dari override supaya keputusan
  // tercatat sebagai "pengganti yang ditunjuk", bukan "admin turun tangan" —
  // dua hal yang sangat berbeda saat diaudit.
  const isOwnTurn = currentStep.approverId === req.user!.id;
  const isDelegate = !isOwnTurn && canActAsDelegate(db, tid, currentStep.approverId, req.user!.id);
  const isAdminOverride = !isOwnTurn && !isDelegate
    && (req.user!.role === "admin" || req.user!.role === "super_admin");
  if (!isOwnTurn && !isDelegate && !isAdminOverride) {
    return res.status(403).json({ error: "Langkah persetujuan ini bukan wewenang Anda." });
  }

  const overrideNote = isDelegate
    ? ` [dijalankan ${req.user!.name} sebagai pengganti ${currentStep.approverName} (delegasi)]`
    : isAdminOverride ? ` [override oleh admin ${req.user!.name}, atas nama ${currentStep.approverName}]` : "";
  if (isDelegate) {
    currentStep.decidedByDelegateId = req.user!.id;
    currentStep.decidedByDelegateName = req.user!.name;
  }
  currentStep.decision = decision;
  currentStep.comment = (comment + overrideNote).trim() || undefined;
  currentStep.decidedAt = new Date().toISOString();
  // Snapshot konten yang DISETUJUI — dasar menilai apakah approval ini masih berlaku di ronde berikutnya.
  if (decision === "approved" && approvedSnap) {
    currentStep.approvedSnapshot = { hash: approvedSnap.hash, sections: sectionHashes(approvedSnap), documentVersion: approvedSnap.documentVersion, at: currentStep.decidedAt };
  }
  contract.updatedAt = new Date().toISOString();

  const archiveRound = (outcome: "approved" | "rejected") => {
    if (!contract.approvalHistory) contract.approvalHistory = [];
    contract.approvalHistory.push({
      round: contract.approvalRound || 1,
      steps: steps.map((s) => ({ ...s })),
      submittedById: contract.approvalSubmittedById || "",
      submittedByName: contract.approvalSubmittedByName || "",
      submittedAt: contract.updatedAt!,
      outcome,
      resolvedAt: new Date().toISOString(),
    });
  };

  if (decision === "rejected") {
    archiveRound("rejected");
    // Ditolak = ada revisi dari review internal. Dokumen kembali bisa diedit
    // (status Draft) dengan penanda revisionStage "internal"; begitu diajukan
    // lagi (submit-review), status otomatis kembali ke Review Internal.
    // Revisi di Review Final = "balik ke awal": dokumen kembali Draft
    // (Revisi Internal) dan nanti harus lewat Review Internal → Acc Internal
    // → Review Eksternal → Review Final lagi.
    const fromStatus = contract.status;
    contract.status = "Draft";
    contract.revisionStage = "internal";
    if (!contract.revisionHistory) contract.revisionHistory = [];
    contract.revisionHistory.push({
      id: "rev-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
      stage: "internal", note: comment, requestedBy: req.user!.name, requestedAt: new Date().toISOString(),
      fromStatus, commentIds: revisionCommentIds,
    });
    const revSummary = `${revisionCommentIds.length} komentar/usulan di Mode Tinjau${comment ? ` — "${comment}"` : ""}`;
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: isFinalStage ? "Revisi dari Review Final Internal" : "Revisi Internal (Approval Matrix)",
      details: `${req.user!.name} meminta revisi kontrak "${contract.title}": ${revSummary}`,
    });
    pushNotif(db, tid, {
      title: isFinalStage ? "Review Final: Kontrak Perlu Revisi" : "Kontrak Perlu Revisi (Internal)",
      message: `Kontrak ${contract.contractNumber} dikembalikan untuk revisi oleh ${req.user!.name}: ${revSummary}`,
      type: "warning", contractId: contract.id,
      targetUserIds: Array.from(new Set([contract.approvalSubmittedById, contract.createdById, req.user!.id].filter(Boolean) as string[])),
    });
    saveDB(db);
    if (contract.approvalSubmittedById) {
      sendPushToUser(contract.approvalSubmittedById, {
        title: "Kontrak Perlu Revisi",
        body: `${req.user!.name} meminta revisi "${contract.title}": ${revSummary}`,
        url: `/?contract=${contract.id}`,
        tag: `approval-${contract.id}`,
      }).catch((err) => logger.warn({ err }, "Push for rejection failed"));
    }
    return res.json({ success: true, contract });
  }

  // PARALLEL REVIEW: langkah lain yang masih pending (bila ada) SUDAH aktif dan punya baseline sendiri sejak
  // pengajuan/penarikan — tidak perlu "dioper" giliran lagi di sini. Kontrak baru lanjut status kalau INI
  // adalah langkah pending TERAKHIR (semua reviewer wajib sudah memutuskan).
  const stillPending = steps.filter((s) => s.decision === "pending");
  if (stillPending.length) {
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: "Setujui Kontrak (Approval Matrix)",
      details: `${req.user!.name} menyetujui langkahnya (${currentStep.approverName}) — masih menunggu ${stillPending.map((s) => s.approverName).join(", ")} (review paralel, tidak saling tunggu).`,
    });
    saveDB(db);
  } else if (isFinalStage) {
    // Review Final Internal disetujui → benar-benar disetujui DUA pihak.
    archiveRound("approved");
    contract.status = "FullyApproved";
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: "Review Final Internal Disetujui",
      details: `${req.user!.name} mengonfirmasi versi yang disetujui pihak eksternal — kontrak "${contract.title}" masuk Proses TTD`,
    });
    pushNotif(db, tid, {
      title: "Proses TTD: Kontrak Siap Ditandatangani",
      message: `Kontrak ${contract.contractNumber} disetujui internal & pihak kedua — masuk tahap Proses TTD, siap diunduh untuk TTD basah.`,
      type: "success", contractId: contract.id,
    });
    saveDB(db);
    if (contract.approvalSubmittedById) {
      sendPushToUser(contract.approvalSubmittedById, {
        title: "Kontrak Disetujui Penuh",
        body: `"${contract.title}" disetujui kedua pihak — siap diunduh untuk TTD basah.`,
        url: `/?contract=${contract.id}`,
        tag: `approval-${contract.id}`,
      }).catch((err) => logger.warn({ err }, "Push for final approval failed"));
    }
  } else {
    archiveRound("approved");
    // Acc internal TIDAK langsung ke Proses TTD lagi: dokumen masuk
    // "Disetujui Internal" dan menunggu dibuka ke pihak eksternal (Review
    // Eksternal). Pengecualian kompatibilitas: kontrak LAMA yang sudah
    // disetujui pihak eksternal sebelum matriks (alur lama, belum pernah
    // memakai alur baru) langsung FullyApproved seperti dulu.
    const legacyExternallyApproved = !contract.externalRoundCount && (contract.externalApprovals?.length || 0) > 0;
    // Surat Pengakhiran: cukup persetujuan internal — tidak ada review/approval eksternal. Langsung Proses TTD;
    // pihak eksternal nanti hanya menerima pemberitahuan (pengumuman rilis eksternal) setelah surat berlaku.
    const isTerminationLetter = !!contract.terminatesContractId;
    contract.status = legacyExternallyApproved || isTerminationLetter ? "FullyApproved" : "ApprovedInternal";
    const okMsg = isTerminationLetter
      ? "disetujui internal — Surat Pengakhiran langsung masuk Proses TTD (tanpa review eksternal)."
      : legacyExternallyApproved
      ? "disetujui penuh — siap diunduh untuk TTD basah."
      : "disetujui internal — siap dikirim ke pihak eksternal untuk review.";
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: "Setujui Kontrak (Approval Matrix)",
      details: `${req.user!.name} menyetujui langkah terakhir — kontrak "${contract.title}" ${okMsg}`,
    });
    pushNotif(db, tid, {
      title: legacyExternallyApproved || isTerminationLetter ? "Kontrak Disetujui Penuh" : "Kontrak Disetujui Internal",
      message: `Kontrak ${contract.contractNumber} ${okMsg}`,
      type: "success", contractId: contract.id,
    });
    saveDB(db);
    if (contract.approvalSubmittedById) {
      sendPushToUser(contract.approvalSubmittedById, {
        title: legacyExternallyApproved ? "Kontrak Disetujui Penuh" : "Kontrak Disetujui Internal",
        body: `"${contract.title}" ${okMsg}`,
        url: `/?contract=${contract.id}`,
        tag: `approval-${contract.id}`,
      }).catch((err) => logger.warn({ err }, "Push for full approval failed"));
    }
  }

  emitReviewEvent(contract.id, "approval-decision", { by: req.user!.name, decision, stepId: currentStep.id });
  res.json({ success: true, contract });
});


// Tarik approval (approval mandiri): reviewer yang SUDAH menyetujui di ronde berjalan — termasuk approval yang
// dibawa dari ronde sebelumnya — boleh menariknya sendiri selama review internal masih berjalan. Langkahnya
// kembali "Menunggu" dan langsung aktif untuk dirinya sendiri (PARALLEL REVIEW — tidak ada giliran bersama).
app.post("/api/contracts/:id/approval-revoke", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (!isInternalApprovalStage(contract.status)) {
    return res.status(400).json({ error: "Approval hanya bisa ditarik selama review internal masih berjalan." });
  }
  const steps = contract.approvalSteps || [];
  const step = steps.find((st) => st.approverId === req.user!.id && st.decision === "approved");
  if (!step) return res.status(400).json({ error: "Tidak ada approval Anda yang bisa ditarik di ronde ini." });
  const reason = String(req.body?.reason || "").trim().slice(0, 500);
  const wasCarried = !!step.carriedOver;
  // PARALLEL REVIEW: menarik approval membuat langkah ini aktif KEMBALI untuk si penarik sendiri, langsung
  // (tidak ada "giliran" yang berpindah ke orang lain — reviewer lain yang masih pending tidak terpengaruh).
  Object.assign(step, {
    decision: "pending", decidedAt: undefined, approvedSnapshot: undefined, carriedOver: undefined,
    baseline: undefined, decidedByDelegateId: undefined, decidedByDelegateName: undefined,
    startedAt: new Date().toISOString(),
    comment: reason ? `Approval ditarik: ${reason}` : "Approval ditarik.",
  });
  contract.updatedAt = new Date().toISOString();
  const stillPending = steps.filter((st) => st.decision === "pending").map((st) => st.approverName);
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber, action: "Tarik Approval",
    details: `${req.user!.name} menarik approval${wasCarried ? " (yang dibawa dari ronde sebelumnya)" : ""} pada ronde ${contract.approvalRound || 1}${reason ? ` — "${reason}"` : ""}. Masih menunggu: ${stillPending.join(", ")}.`,
  });
  pushNotif(db, tid, {
    title: "Approval Ditarik",
    message: `${req.user!.name} menarik approval kontrak ${contract.contractNumber}${reason ? `: "${reason}"` : ""}. Masih menunggu: ${stillPending.join(", ")}.`,
    type: "warning", contractId: contract.id,
    targetUserIds: Array.from(new Set([contract.approvalSubmittedById, req.user!.id].filter(Boolean) as string[])),
  });
  saveDB(db);
  await ensureStepBaseline(contract.id);
  emitReviewEvent(contract.id, "approval-revoked", { by: req.user!.name });
  res.json({ success: true, contract: (loadDB().contracts as Contract[]).find((c) => c.id === contract.id) || contract });
});

// Keadaan tombol "Disetujui" untuk user yang login — PARALLEL REVIEW: setiap reviewer dicek independen
// (langkahnya sendiri / sebagai delegasi / override admin), bukan hanya satu "giliran" di seluruh matriks.
// Stream Server-Sent Events untuk SATU kontrak — dipakai Mode Tinjau supaya reviewer lain (BP/AE dll) melihat
// komentar/keputusan baru tanpa refresh manual (lihat emitReviewEvent). Siapa pun yang boleh melihat kontrak
// ini boleh berlangganan (sama dengan aturan baca kontrak, bukan aturan putuskan approval).
app.get("/api/contracts/:id/review-events", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  res.writeHead(200, {
    "Content-Type": "text/event-stream", "Cache-Control": "no-cache, no-transform", Connection: "keep-alive",
    "X-Accel-Buffering": "no", // nginx: jangan buffer stream ini
  });
  res.write(`retry: 3000\n\n`);
  const send = (payload: any) => { try { res.write(`data: ${JSON.stringify(payload)}\n\n`); } catch { /* koneksi sudah putus */ } };
  const unsubscribe = subscribeReviewEvents(contract.id, send);
  // Ping berkala: jaga koneksi tetap hidup lewat proxy/load balancer yang menutup koneksi idle.
  const ping = setInterval(() => { try { res.write(": ping\n\n"); } catch { /* abaikan */ } }, 25000);
  req.on("close", () => { clearInterval(ping); unsubscribe(); });
});

app.get("/api/contracts/:id/review-session", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (!isInternalApprovalStage(contract.status)) return res.json({ active: false });
  await ensureStepBaseline(contract.id);
  const fresh = (loadDB().contracts as Contract[]).find((c) => c.id === contract.id)!;
  const explicitStepId = typeof req.query.stepId === "string" ? req.query.stepId : undefined;
  const g = await internalGateFor(loadDB(), fresh, req.user!.id, req.user!.role, tid, explicitStepId);
  if (!g) return res.json({ active: false });
  const me = [req.user!.id, ...(viewerOf(db, req).actingForIds || [])];
  // Reviewer lain yang juga masih pending di ronde ini — supaya UI bisa menampilkan status paralel semua orang.
  const others = (fresh.approvalSteps || [])
    .filter((st) => st.id !== g.step.id)
    .map((st) => ({ stepId: st.id, approverId: st.approverId, approverName: st.approverName, decision: st.decision, decidedAt: st.decidedAt }));
  res.json({ active: true, isMyTurn: me.includes(g.step.approverId), stepId: g.step.id, session: g.session, others, ...gatePayload(g.snap, g.gate, g.baseline), editorUnsaved: g.gate.reason === "editor_unsaved" });
});

// Editor Word melaporkan ada/tidaknya perubahan yang BELUM tersimpan ke server (Document Server baru mengirim
// berkas setelah editor ditutup). Selama "dirty", server menolak Disetujui; dibersihkan saat berkas diterima.
// PARALLEL REVIEW: dicatat pada langkah milik reviewer yang sedang login secara spesifik (tiap reviewer punya
// sesi/baseline sendiri), bukan pada "langkah pending" tunggal.
app.post("/api/contracts/:id/review-session/activity", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const explicitStepId = typeof req.body?.stepId === "string" ? req.body.stepId : undefined;
  const step = isInternalApprovalStage(contract.status) ? findActiveStepFor(db, tid, contract, req.user!.id, req.user!.role, explicitStepId) : undefined;
  if (!step) return res.json({ recorded: false });
  setEditorPending(db, contract, req.user!.id, internalSessionKey(contract, step), req.body?.dirty !== false);
  saveDB(db);
  res.json({ recorded: true });
});

// Delete contract
app.delete("/api/contracts/:id", requireAuth, requirePerm("contract.delete"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const target = findOwnedContract(db, req, req.params.id);
  if (!target) return res.status(404).json({ error: "Contract not found" });
  // Opsional: kembalikan nomor dokumen ke kolam agar bisa dipakai dokumen
  // berikutnya (dokumen batal terbit). Hanya boleh untuk dokumen yang BELUM
  // pernah beredar — lihat canReleaseContractNumber.
  let numberReleased = false;
  if (req.query.releaseNumber === "1" || req.body?.releaseNumber === true) {
    const gate = canReleaseContractNumber(target);
    if (!gate.ok) return res.status(400).json({ error: gate.reason });
    numberReleased = releaseContractNumber(db, tid, target);
  }
  unclaimManualNumber(db, tid, target);
  db.contracts = (db.contracts as Contract[]).filter((c) => !(c.id === req.params.id && c.tenantId === tid));
  pushAudit(db, req, {
    contractId: target.id, contractNumber: target.contractNumber, action: "Delete Contract",
    details: `Menghapus kontrak "${target.title}"${numberReleased ? ` — nomor ${target.contractNumber} dilepas & bisa dipakai dokumen berikutnya` : ""}`,
  });
  saveDB(db);
  res.json({ success: true, numberReleased });
});

// Apakah nomor sebuah dokumen boleh dilepas untuk dipakai ulang?
// Prinsipnya: nomor yang SUDAH PERNAH BEREDAR tidak boleh dipakai ulang, karena
// akan menghasilkan dua dokumen berbeda dengan nomor sama. Aman hanya kalau
// dokumen masih Draft, belum pernah diekspor/dibagikan, dan bukan nomor manual
// (nomor manual milik penerbit lain — tidak pernah mengambil dari counter kita).
function canReleaseContractNumber(c: Contract): { ok: boolean; reason?: string } {
  if (typeof c.numberSeq !== "number") {
    return { ok: false, reason: "Nomor dokumen ini tidak berasal dari penomoran otomatis (nomor bebas dari penerbit), jadi tidak ada yang perlu dilepas." };
  }
  if (c.status !== "Draft") {
    return { ok: false, reason: `Nomor hanya bisa dilepas selama dokumen masih Draft. Status sekarang: ${c.status}.` };
  }
  if (c.exportedPdfUrl || c.externalReviewToken) {
    return { ok: false, reason: "Dokumen ini sudah pernah diekspor/dibagikan, jadi nomornya berpotensi sudah beredar di luar dan tidak boleh dipakai ulang." };
  }
  return { ok: true };
}

// Kembalikan seq ke kolam `released` pada scope counter yang sama.
function releaseContractNumber(db: any, tid: string, c: Contract): boolean {
  if (typeof c.numberSeq !== "number") return false;
  const year = (c.createdAt || new Date().toISOString()).slice(0, 4);
  const key = contractScopeKey(tid, c.category, c.docType, year, c.platform, scopeCompany(contractMaskFor(db, tid, c.docType, (c as any).operator).mask, c.companyCode), operatorScope(db, tid, (c as any).operator)?.code || "");
  if (!Array.isArray(db.numberCounters)) db.numberCounters = [];
  const rec = (db.numberCounters as any[]).find((r) => r.id === key);
  if (!rec) return false;
  const released: number[] = Array.isArray(rec.released) ? rec.released : [];
  if (released.includes(c.numberSeq)) return true; // idempoten
  // Kalau yang dilepas kebetulan nomor TERAKHIR, cukup mundurkan counter —
  // lebih bersih daripada menyimpannya di kolam.
  if (rec.seq === c.numberSeq) { rec.seq = c.numberSeq - 1; return true; }
  rec.released = [...released, c.numberSeq].sort((a, b) => a - b);
  return true;
}

// Lepas nomor TANPA menghapus dokumennya (mis. dokumen mau ditulis ulang dari
// awal tapi arsipnya masih ingin disimpan sebentar).
// Klasifikasi arsip eksternal (PT / Jenis Dokumen / Platform; Mitra-Operator = isian, bukan folder) — urusan
// FILING, jadi boleh di status apa pun (seperti Pindahkan ke Arsip). Nomor
// dokumen yang sudah terbit TIDAK diubah. Dipakai untuk menata dokumen lama
// yang belum punya PT/Platform ("Belum Diklasifikasi" di Arsip Eksternal).
app.post("/api/contracts/:id/classify", requireAuth, requirePerm("contract.classify"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  const company = resolveNumberCompany(db, req.body.companyId);
  if (!company) return res.status(400).json({ error: "Pilih perusahaan (PT)." });
  // Kontrak KARYAWAN: PT / Kategori Karyawan / Jenis / Divisi — tanpa platform.
  if (req.body.internal === true) {
    const employmentType = String(req.body.employmentType || "").trim().slice(0, 80);
    const docTypeI = String(req.body.docType || "").trim().slice(0, 80);
    const division = String(req.body.division || "").trim().slice(0, 80);
    if (!employmentType || !docTypeI) return res.status(400).json({ error: "PT, Kategori, dan Jenis Dokumen wajib diisi." });
    const beforeI = [contract.companyName, contract.employmentType, contract.docType].map((x) => x || "-").join(" / ");
    contract.companyId = company.id;
    contract.companyName = company.name;
    contract.companyCode = company.code;
    contract.employmentType = employmentType;
    contract.docType = docTypeI;
    contract.division = division || undefined;
    contract.updatedAt = new Date().toISOString();
    pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Klasifikasi Arsip", details: `${beforeI} → ${company.name} / ${employmentType} / ${docTypeI}${division ? ` (${division})` : ""} (nomor dokumen tidak berubah)` });
    saveDB(db);
    return res.json({ success: true, contract });
  }
  const platform = String(req.body.platform || "").trim().slice(0, 60);
  // Kategori tidak lagi dipilih manual (bukan level arsip) — tetap tersimpan
  // sebagai kunci template/nomor: pakai kiriman klien bila ada, kalau tidak
  // pertahankan yang sudah ada.
  const category = String(req.body.category || contract.category || "General").trim().slice(0, 80);
  const docType = String(req.body.docType || "").trim().slice(0, 80);
  const operator = String(req.body.operator || "").trim().slice(0, 120);
  if (!platform || !docType) return res.status(400).json({ error: "PT, Jenis Dokumen, dan Platform wajib diisi." });
  const platformErr = validateContractPlatform(db, tid, company.id, platform, req.body.platformCustom === true);
  if (platformErr) return res.status(400).json({ error: platformErr });
  const before = [contract.companyName, contract.docType, contract.platform, contract.operator].map((x) => x || "-").join(" / ");
  contract.companyId = company.id;
  contract.companyName = company.name;
  contract.companyCode = company.code;
  contract.platform = platform;
  contract.operator = operator || undefined;
  contract.category = category;
  contract.docType = docType;
  contract.updatedAt = new Date().toISOString();
  if (req.body.requestingDivision !== undefined && ["admin", "legal", "super_admin"].includes(req.user!.role)) {
    contract.requestingDivision = isDivisionRole(req.body.requestingDivision) ? req.body.requestingDivision : undefined;
  }
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Klasifikasi Arsip", details: `${before} → ${company.name} / ${docType} / ${platform} / ${operator || "-"} (nomor dokumen tidak berubah)` });
  saveDB(db);
  res.json({ success: true, contract });
});

app.post("/api/contracts/:id/release-number", requireAuth, requirePerm("contract.classify"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const target = findOwnedContract(db, req, req.params.id);
  if (!target) return res.status(404).json({ error: "Contract not found" });
  const gate = canReleaseContractNumber(target);
  if (!gate.ok) return res.status(400).json({ error: gate.reason });
  const freed = target.contractNumber;
  releaseContractNumber(db, tid, target);
  target.contractNumber = "";
  target.numberSeq = undefined;
  target.updatedAt = new Date().toISOString();
  pushAudit(db, req, {
    contractId: target.id, contractNumber: freed, action: "Lepas Nomor Dokumen",
    details: `Melepas nomor ${freed} dari "${target.title}" — nomor kembali ke kolam dan bisa dipakai dokumen berikutnya`,
  });
  saveDB(db);
  res.json({ success: true, releasedNumber: freed, contract: target });
});

// RANGKAP KONTRAK (physical copies) — update status/pemegang/penerima satu
// rangkap, atau upload scan berkas rangkap tsb. Kontrak lama (dibuat sebelum
// fitur ini) belum punya `copies`; endpoint update menginisialisasi on-demand
// lewat req.body.initCopies agar arsip lama bisa mulai dilacak juga.
app.put("/api/contracts/:id/copies/:index", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if ((!contract.copies || contract.copies.length === 0) && req.body.initCopies) {
    contract.copies = buildContractCopies(Number(req.body.initCopies.copyCount) || 1, !!req.body.initCopies.hasMaterai);
  }
  const copy = (contract.copies || []).find((c: any) => c.index === Number(req.params.index));
  if (!copy) return res.status(404).json({ error: "Rangkap tidak ditemukan pada kontrak ini" });
  if (req.body.status !== undefined) copy.status = String(req.body.status);
  if (req.body.heldBy !== undefined) copy.heldBy = String(req.body.heldBy);
  if (req.body.assignedTo !== undefined) copy.assignedTo = String(req.body.assignedTo) || undefined;
  copy.updatedAt = new Date().toISOString();
  contract.updatedAt = copy.updatedAt;
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Update Rangkap",
    details: `${copy.label}: status "${copy.status}"${copy.assignedTo ? ` → ${copy.assignedTo}` : ""} (pemegang: ${copy.heldBy})`,
  });
  saveDB(db);
  res.json({ success: true, contract });
});

app.post("/api/contracts/:id/copies/:index/upload", requireAuth, requirePerm("contract.edit"), upload.single("file"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (!req.file) return res.status(400).json({ error: "No file uploaded" });
  const copy = (contract.copies || []).find((c: any) => c.index === Number(req.params.index));
  if (!copy) return res.status(404).json({ error: "Rangkap tidak ditemukan pada kontrak ini" });
  const stored = await storeFile(req.file.buffer, uploadFileKey(req.file.originalname), req.file.mimetype);
  copy.fileUrl = stored.url;
  copy.updatedAt = new Date().toISOString();
  contract.updatedAt = copy.updatedAt;
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Upload Berkas Rangkap",
    details: `Mengunggah scan untuk ${copy.label}`,
  });
  saveDB(db);
  res.json({ success: true, contract });
});

// 5. SIKLUS HIDUP KONTRAK — aktivasi FullyApproved → Aktif.
// Aktivasi WAJIB disertai unggahan bukti tanda tangan (hasil scan dokumen
// yang sudah ditandatangani/bermeterai di luar sistem) — status Aktif baru
// "terkoneksi" ke berkas nyata, bukan cuma klik tombol tanpa bukti. Berkas
// itu jadi masterPdfUrl kontrak ini (dipakai watermark CONTROLLED selanjutnya).
// Verifikasi ulang: hitung ulang SHA-256 berkas yang SAAT INI tersimpan dan
// bandingkan dengan checksum yang dicatat saat aktivasi. Tanpa endpoint ini,
// hash yang "disimpan lalu tidak pernah dicek lagi" nilainya jauh lebih
// kecil — kalau seseorang mengganti berkas langsung di storage, tidak ada
// cara mengetahuinya. Read-only, tidak mengubah apa pun.
app.get("/api/contracts/:id/verify-integrity", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (!contract.activationProofHash || !contract.activationProofKey) {
    return res.status(400).json({ error: "Kontrak ini tidak punya checksum aktivasi tersimpan (diaktifkan sebelum fitur ini ada, atau bukan berkas hasil aktivasi)." });
  }
  try {
    const buf = await fetchFile(contract.activationProofKey);
    const currentHash = sha256(buf);
    res.json({ success: true, match: currentHash === contract.activationProofHash, storedHash: contract.activationProofHash, currentHash });
  } catch (err: any) {
    res.status(404).json({ error: `Berkas tidak ditemukan di penyimpanan: ${String(err?.message || err).slice(0, 150)}` });
  }
});

// Tahap "Proses TTD" -> "Dokumen Kembali" (diisi dari Detail Pekerjaan Legal).
// 1) Catat pengiriman dokumen fisik untuk tanda tangan: jumlah rangkap, tanggal
//    kirim, media. 2) Catat penerimaan kembali: jumlah rangkap & tanggal terima.
// Hanya untuk kontrak FullyApproved; aktivasi (di bawah) baru boleh setelah (2).
function pushLinkedJobTimeline(db: any, contract: Contract, req: AuthedRequest, label: string, detail?: string) {
  const job = ((db.legalJobs || []) as LegalJob[]).find((j) => j.linkedContractId === contract.id && j.tenantId === contract.tenantId);
  if (!job) return;
  job.updatedAt = new Date().toISOString();
  pushLegalTimeline(job, { label, actor: req.user!.name, detail }, job.updatedAt);
}
const isoDateOnly = (v: any): string | null => {
  const t = typeof v === "string" ? v.trim().slice(0, 10) : "";
  return /^\d{4}-\d{2}-\d{2}$/.test(t) && !isNaN(new Date(t).getTime()) ? t : null;
};
app.post("/api/contracts/:id/signing-dispatch", requireAuth, requirePerm("signing.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (contract.status !== "FullyApproved") {
    return res.status(400).json({ error: "Pengiriman dokumen fisik hanya bisa dicatat pada tahap Proses TTD (kontrak sudah disetujui penuh)." });
  }
  if (contract.signingReceipt) {
    return res.status(400).json({ error: "Dokumen sudah dicatat kembali — pengiriman tidak bisa diubah lagi." });
  }
  const copies = Number(req.body.copies);
  const sentDate = isoDateOnly(req.body.sentDate);
  const medium = typeof req.body.medium === "string" ? req.body.medium.trim().slice(0, 60) : "";
  if (!Number.isInteger(copies) || copies < 1 || copies > 20) return res.status(400).json({ error: "Jumlah rangkap harus bilangan bulat antara 1 dan 20." });
  if (!sentDate) return res.status(400).json({ error: "Tanggal kirim tidak valid." });
  if (!medium) return res.status(400).json({ error: "Media pengiriman wajib diisi (contoh: Kurir)." });
  const now = new Date().toISOString();
  contract.signingDispatch = { copies, sentDate, medium, recordedAt: now, recordedBy: req.user!.name };
  contract.updatedAt = now;
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Catat Pengiriman Dokumen TTD",
    details: `${copies} rangkap dikirim pada ${sentDate} via ${medium}`,
  });
  pushLinkedJobTimeline(db, contract, req, "Dokumen fisik dikirim untuk tanda tangan", `${copies} rangkap · ${sentDate} · ${medium}`);
  saveDB(db);
  res.json({ success: true, contract });
});


// ===== TTD DIGITAL (alternatif TTD basah) =====
// Legal memilih penanda tangan per pihak. Internal = akun (login lalu tanda tangani); eksternal =
// link publik + KODE OTOMATIS (6 digit) yang wajib diinput. Tanda tangan = gambar yang diunggah atau
// digambar langsung. Setelah semua menandatangani, tahap Pengiriman & Dokumen Kembali tercatat otomatis.
const signCookieName = (t: string) => `sgc_${String(t).slice(0, 12)}`;
const DS_MAX_IMG = 1_500_000;
function dsImageFromDataUrl(v: unknown): { buf: Buffer; mime: string; ext: string } | null {
  const m = typeof v === "string" ? v.match(/^data:(image\/(png|jpeg));base64,([A-Za-z0-9+/=]+)$/) : null;
  if (!m) return null;
  const buf = Buffer.from(m[3], "base64");
  if (!buf.length || buf.length > DS_MAX_IMG) return null;
  return { buf, mime: m[1], ext: m[2] === "png" ? "png" : "jpg" };
}
function dsFindByToken(db: any, token: string): { contract: Contract; signer: DigitalSigner } | null {
  if (!token) return null;
  for (const c of db.contracts as Contract[]) {
    const sg = c.digitalSigning?.signers?.find((x) => x.token === token);
    if (sg) return { contract: c, signer: sg };
  }
  return null;
}
function dsCodeState(sg: DigitalSigner): "active" | "expired" | "none" {
  if (!sg.code) return "none";
  return sg.codeExpiresAt && new Date(sg.codeExpiresAt) < new Date() ? "expired" : "active";
}
function dsFinalize(db: any, contract: Contract, actor: string) {
  const ds = contract.digitalSigning;
  if (!ds || ds.completedAt || !ds.externalRequested || !ds.signers.every((x) => x.signedAt)) return;
  const now = new Date().toISOString();
  const today = now.slice(0, 10);
  ds.completedAt = now;
  if (!contract.signingDispatch) contract.signingDispatch = { copies: 1, sentDate: today, medium: "TTD Digital", recordedAt: now, recordedBy: actor };
  contract.signingReceipt = { copies: 1, receivedDate: today, recordedAt: now, recordedBy: actor };
  contract.updatedAt = now;
  const job = ((db.legalJobs || []) as LegalJob[]).find((j) => j.linkedContractId === contract.id && j.tenantId === contract.tenantId);
  if (job) { job.updatedAt = now; pushLegalTimeline(job, { label: "TTD digital lengkap", actor, detail: `${ds.signers.length} penanda tangan` }, now); }
  pushNotif(db, contract.tenantId, {
    title: "TTD Digital Lengkap",
    message: `Semua penanda tangan kontrak ${contract.contractNumber} (${contract.title}) sudah menandatangani. Langkah berikutnya: terbitkan dokumen TTD digital → Arsip (tanpa unggah TTD basah).`,
    type: "success", contractId: contract.id, legalJobId: job?.id,
  });
}
async function dsStoreImage(contract: Contract, signer: DigitalSigner, img: { buf: Buffer; mime: string; ext: string }) {
  const key = `digsig-${contract.id.replace(/[^\w-]/g, "")}-${signer.id}-${Date.now()}.${img.ext}`;
  const stored = await storeFile(img.buf, key, img.mime);
  signer.imageKey = stored.key || key; signer.imageUrl = stored.url;
}

// Gambar TTD per pihak (indeks 0 = Pihak Pertama, 1 = Pihak Kedua), diambil dari penanda tangan yang SUDAH
// menandatangani pada alur TTD Digital. Dipakai untuk menyisipkan tanda tangan ke area yang sudah tersedia
// di dalam dokumen (bukan sekadar lembar terpisah). Bila satu pihak punya >1 penanda tangan, dipakai yang
// pertama ditemukan sudah menandatangani — keterbatasan ini dilaporkan, bukan diam-diam diasumsikan benar.
async function digitalSigningImages(contract: Contract): Promise<(DigitalSignatureInput | undefined)[]> {
  const ds = contract.digitalSigning;
  const out: (DigitalSignatureInput | undefined)[] = [];
  if (!ds) return out;
  for (const sg of ds.signers) {
    if (!sg.signedAt) continue;
    const idx = sg.party - 1;
    if (out[idx]) continue;
    const buf = await dsReadImage(sg);
    if (buf) out[idx] = { bytes: buf };
  }
  return out;
}
/** Peran+nama per pihak untuk tabel tanda tangan, diturunkan dari daftar penanda tangan TTD Digital. */
function digitalSigningSignatureInputs(contract: Contract): SignatureInput[] {
  const ds = contract.digitalSigning;
  if (!ds || !ds.signers.length) return [];
  const byParty = new Map<number, DigitalSigner>();
  for (const sg of ds.signers) if (!byParty.has(sg.party)) byParty.set(sg.party, sg);
  const maxParty = Math.max(...ds.signers.map((x) => x.party));
  const out: SignatureInput[] = [];
  for (let p = 1; p <= maxParty; p++) {
    const sg = byParty.get(p);
    out.push({ role: sg?.role || (p === 1 ? "Pihak Pertama" : "Pihak Kedua"), name: sg?.name || "" });
  }
  return out;
}

app.post("/api/contracts/:id/digital-signing/start", requireAuth, requirePerm("signing.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (contract.status !== "FullyApproved") return res.status(400).json({ error: "TTD digital hanya bisa dimulai pada tahap Proses TTD (kontrak sudah disetujui penuh)." });
  if (contract.signingReceipt) return res.status(400).json({ error: "Dokumen sudah dicatat kembali." });
  if (contract.digitalSigning?.signers?.some((x) => x.signedAt)) return res.status(400).json({ error: "Sudah ada penanda tangan yang menandatangani — daftar tidak bisa diganti." });
  const raw = Array.isArray(req.body?.signers) ? req.body.signers : [];
  if (raw.length < 1 || raw.length > 8) return res.status(400).json({ error: "Tambahkan 1–8 penanda tangan." });
  const tid = tenantOf(req);
  const signers: DigitalSigner[] = [];
  for (const [i, r] of raw.entries()) {
    const party: 1 | 2 = Number(r?.party) === 2 ? 2 : 1;
    const kind: "internal" | "external" = r?.kind === "external" ? "external" : "internal";
    const base: DigitalSigner = { id: "sg-" + Date.now() + "-" + i, party, role: party === 1 ? "Pihak Pertama" : "Pihak Kedua", name: "", title: String(r?.title || "").trim().slice(0, 80) || undefined, kind };
    if (kind === "internal") {
      const u = (db.users as User[]).find((x) => x.id === r?.userId && x.tenantId === tid && x.active);
      if (!u) return res.status(400).json({ error: `Penanda tangan internal #${i + 1}: pilih pengguna yang valid.` });
      base.userId = u.id; base.name = u.name;
    } else {
      const name = String(r?.name || "").trim().slice(0, 80);
      if (!name) return res.status(400).json({ error: `Penanda tangan eksternal #${i + 1}: nama wajib diisi.` });
      const days = Number(r?.codeExpiresInDays);
      base.name = name;
      base.token = randomBytes(24).toString("hex");
      base.code = String(randomInt(100000, 1000000));
      base.codeExpiresAt = Number.isFinite(days) && days > 0 ? new Date(Date.now() + days * 86400000).toISOString() : null;
    }
    signers.push(base);
  }
  contract.digitalSigning = { startedAt: new Date().toISOString(), startedBy: req.user!.name, signers, externalRequested: signers.some((x) => x.kind === "external") };
  contract.updatedAt = new Date().toISOString();
  for (const sg of signers.filter((x) => x.kind === "internal")) {
    pushNotif(db, tid, {
      title: "Permintaan Tanda Tangan Digital",
      message: `Anda diminta menandatangani kontrak ${contract.contractNumber} (${contract.title}) sebagai ${sg.role}. Buka Pekerjaan Legal → detail pekerjaan → TTD Digital.`,
      type: "info", contractId: contract.id, targetUserIds: [sg.userId],
    });
  }
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Mulai TTD Digital", details: `${signers.length} penanda tangan (${signers.filter((x) => x.kind === "external").length} eksternal).` });
  saveDB(db);
  res.json({ success: true, contract, links: signers.filter((x) => x.token).map((x) => ({ id: x.id, url: `${shareBaseUrl(req)}/?signToken=${x.token}`, code: x.code })) });
});

app.post("/api/contracts/:id/digital-signing/sign", requireAuth, async (req: AuthedRequest, res) => {
  const img = dsImageFromDataUrl(req.body?.image);
  if (!img) return res.status(400).json({ error: "Gambar tanda tangan tidak valid (PNG/JPG, maks 1,5 MB)." });
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const sg = contract.digitalSigning?.signers?.find((x) => x.id === req.body?.signerId);
  if (!sg || sg.kind !== "internal") return res.status(404).json({ error: "Penanda tangan tidak ditemukan." });
  if (sg.userId !== req.user!.id) return res.status(403).json({ error: "Hanya " + sg.name + " yang boleh menandatangani bagian ini." });
  if (sg.signedAt) return res.status(400).json({ error: "Sudah menandatangani." });
  await dsStoreImage(contract, sg, img);
  sg.signedAt = new Date().toISOString(); sg.method = req.body?.method === "draw" ? "draw" : "upload";
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "TTD Digital (Internal)", details: `${sg.name} (${sg.role}) menandatangani.` });
  dsFinalize(db, contract, req.user!.name);
  saveDB(db);
  res.json({ success: true, contract });
});


// Setelah SEMUA penanda tangan internal selesai, Legal mengajukan TTD digital ke pihak
// eksternal: sistem membuat link + kode akses. Pihak eksternal hanya menandatangani
// satu dokumen (rangkap 1).
app.post("/api/contracts/:id/digital-signing/add-external", requireAuth, requirePerm("signing.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const ds = contract.digitalSigning;
  if (!ds || contract.status !== "FullyApproved") return res.status(400).json({ error: "TTD digital belum dimulai." });
  if (ds.completedAt) return res.status(400).json({ error: "TTD digital sudah lengkap." });
  if (ds.signers.some((x) => x.kind === "internal" && !x.signedAt)) return res.status(400).json({ error: "Tunggu semua penanda tangan internal menandatangani dulu." });
  const raw = Array.isArray(req.body?.signers) ? req.body.signers : [req.body];
  const links: { id: string; url: string; code: string }[] = [];
  for (const [i, r] of raw.entries()) {
    const name = String(r?.name || "").trim().slice(0, 80);
    if (!name) return res.status(400).json({ error: `Penanda tangan eksternal #${i + 1}: nama wajib diisi.` });
    const days = Number(r?.codeExpiresInDays);
    const sg: DigitalSigner = {
      id: "sg-" + Date.now() + "-x" + i, party: 2, role: "Pihak Kedua", name, title: String(r?.title || "").trim().slice(0, 80) || undefined,
      kind: "external", token: randomBytes(24).toString("hex"), code: String(randomInt(100000, 1000000)),
      codeExpiresAt: Number.isFinite(days) && days > 0 ? new Date(Date.now() + days * 86400000).toISOString() : null,
    };
    ds.signers.push(sg);
    links.push({ id: sg.id, url: `${shareBaseUrl(req)}/?signToken=${sg.token}`, code: sg.code! });
  }
  ds.externalRequested = true;
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Ajukan TTD Digital ke Eksternal", details: `Link TTD dibuat untuk: ${ds.signers.filter((x) => x.kind === "external").map((x) => x.name).join(", ")}` });
  saveDB(db);
  res.json({ success: true, contract, links });
});

async function dsReadImage(sg: DigitalSigner): Promise<Buffer | null> {
  try {
    if (sg.imageUrl && sg.imageUrl.startsWith("/uploads/")) {
      const lp = path.join(uploadDir, path.basename(sg.imageUrl));
      return fs.existsSync(lp) ? fs.readFileSync(lp) : null;
    }
    return sg.imageKey ? await fetchFile(sg.imageKey) : null;
  } catch { return null; }
}

// Terbitkan dokumen TTD digital: tempel gambar tanda tangan semua penanda tangan ke dokumen
// (rangkap 1) sebagai halaman pengesahan, simpan sebagai berkas resmi → status Arsip.
// Tidak ada langkah unggah TTD basah.
app.post("/api/contracts/:id/digital-signing/finalize", requireAuth, requirePerm("signing.manage"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const ds = contract.digitalSigning;
  if (!ds || !ds.completedAt) return res.status(400).json({ error: "Semua penanda tangan harus sudah menandatangani." });
  if (contract.status !== "FullyApproved") return res.status(400).json({ error: "Dokumen sudah tidak berada di tahap Proses TTD." });
  const versionsBefore = uploadedDocumentVersions(db, contract);
  const curNumBefore = currentDocumentVersionNumber(contract, versionsBefore);
  let loaded: ContractFileForView;
  try { loaded = await loadContractFileForView(contract); } catch (err: any) { return res.status(err?.status || 500).json({ error: err?.message || "Gagal membaca dokumen." }); }
  // Sisipkan tanda tangan ke AREA tanda tangan yang sudah ada di badan dokumen (bukan sekadar lembar
  // terpisah) selama dokumen masih berformat Word — area ini dibangun ulang per pihak & per rangkap oleh
  // signatureBlockXml/sigTable (template-docx.ts), yang sama persis dipakai fitur Tata Letak Word, supaya
  // posisi & proporsi gambar konsisten dan dua rangkap tervalidasi independen (dibangun ulang, bukan ditebak).
  let embeddedInBody = false;
  let embedNote: string | undefined;
  if (!loaded.isPdf && /wordprocessingml|msword/i.test(loaded.mime)) {
    try {
      const digitalArr = await digitalSigningImages(contract);
      const sigInputs = digitalSigningSignatureInputs(contract);
      if (sigInputs.length && digitalArr.some(Boolean)) {
        // Rangkap & meterai HARUS mengikuti dokumen yang sudah dipilih lewat Tata Letak Word (disimpan di
        // contract.copies + blok TTD di dalam .docx), BUKAN contract.signatureFormat — field itu hanya dipakai
        // alur template non-Word dan kosong untuk dokumen Word, sehingga dulu dua rangkap selalu turun jadi
        // "Rangkap tunggal" begitu TTD digital diterbitkan. Urutan: isi dokumen → contract.copies → signatureFormat.
        const hasCopyState = Array.isArray(contract.copies) && contract.copies.length > 0;
        const cs = hasCopyState ? copyStateOf(contract) : null;
        const docIsTwo = await hasTwoCopies(loaded.buf).catch(() => false);
        const copies: 1 | 2 = docIsTwo || cs?.copies === 2 || (!cs && contract.signatureFormat === "dua_rangkap") ? 2 : 1;
        const meterai = cs ? cs.meterai : !!contract.showMeteraiPlaceholder;
        const signedDocx = await patchLayout(loaded.buf, { ttd: { signatures: sigInputs, options: { copies, meterai }, digital: digitalArr } });
        loaded = { ...loaded, buf: await refreshTailExact(signedDocx) };
        embeddedInBody = true;
      } else {
        embedNote = "Tidak ada gambar TTD penanda tangan yang bisa disisipkan ke badan dokumen; tanda tangan tetap dilampirkan sebagai lembar bukti terpisah.";
      }
    } catch (err) {
      logger.warn({ err, contractId: contract.id }, "TTD Digital: gagal menyisipkan tanda tangan ke badan dokumen Word, lanjut dengan lembar bukti terpisah");
      embedNote = "Tanda tangan tidak dapat disisipkan ke area dokumen asli (dokumen tidak dibangun sistem ini) — dilampirkan sebagai lembar bukti terpisah.";
    }
  } else if (!loaded.isPdf) {
    embedNote = "Dokumen sumber bukan berkas Word/PDF — tanda tangan hanya bisa dilampirkan sebagai lembar bukti terpisah.";
  }
  if (!loaded.isPdf && /wordprocessingml|msword/i.test(loaded.mime)) {
    try { loaded = { buf: await convertedPdfFor(loaded.buf), mime: "application/pdf", fileName: loaded.fileName.replace(/\.[^.]+$/, "") + ".pdf", isPdf: true }; }
    catch { return res.status(500).json({ error: "Gagal mengonversi dokumen Word ke PDF." }); }
  }
  if (!loaded.isPdf) return res.status(400).json({ error: "Dokumen berformat Word/gambar — ekspor ke PDF dulu agar tanda tangan bisa ditempel, atau pakai TTD basah." });
  const doc = await PDFDocument.load(loaded.buf);
  // Tanda tangan sudah ada di badan dokumen → tidak ada lembar bukti terpisah. Lembar ini hanya dibuat sebagai
  // cadangan bila tanda tangan tidak bisa disisipkan (mis. sumber PDF/non-Word), supaya tanda tangan tetap terlihat.
  if (!embeddedInBody) {
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);
    const W = 595.28, H = 841.89, M = 56;
    let page = doc.addPage([W, H]);
    const t = (txt: string, x: number, y: number, size = 10, f = font) => page.drawText(sanitizeForStandardFont(txt), { x, y, size, font: f, color: rgb(0.1, 0.1, 0.1) });
    t("LEMBAR BUKTI TANDA TANGAN DIGITAL", M, H - M - 10, 14, bold);
    t(`${contract.contractNumber} - ${contract.title}`.slice(0, 95), M, H - M - 30, 9);
    t("Rangkap 1 - ditandatangani secara elektronik oleh para pihak berikut:", M, H - M - 46, 9);
    let y = H - M - 80;
    for (const sg of ds.signers.slice().sort((a, b) => a.party - b.party)) {
      if (y < 190) { page = doc.addPage([W, H]); y = H - M - 20; }
      t(`${sg.role}${sg.kind === "external" ? " (eksternal)" : " (internal)"}`, M, y, 9, bold);
      const buf = await dsReadImage(sg);
      if (buf) {
        try {
          const img = sg.imageKey?.endsWith(".png") || sg.imageUrl?.endsWith(".png") ? await doc.embedPng(buf) : await doc.embedJpg(buf).catch(() => doc.embedPng(buf));
          const scale = Math.min(180 / img.width, 70 / img.height, 1);
          page.drawImage(img, { x: M, y: y - 12 - img.height * scale, width: img.width * scale, height: img.height * scale });
        } catch { t("[gambar tanda tangan tidak dapat dibaca]", M, y - 30, 8); }
      }
      t(sg.name, M, y - 100, 10, bold);
      if (sg.title) t(sg.title, M, y - 113, 9);
      t(`Ditandatangani: ${sg.signedAt ? new Date(sg.signedAt).toLocaleString("id-ID") : "-"} (${sg.method === "draw" ? "digambar" : "unggah gambar"})`, M, y - 126, 8);
      y -= 150;
    }
  }
  const out = Buffer.from(await doc.save());
  const proofHash = sha256(out);
  const fname = `${contract.contractNumber.replace(/\//g, "-")}-TTD-digital.pdf`;
  const stored = await storeFile(out, uploadFileKey(fname), "application/pdf");
  contract.masterPdfUrl = stored.url;
  contract.activationProofHash = proofHash;
  contract.activationProofKey = stored.key;
  contract.status = "Arsip";
  contract.updatedAt = new Date().toISOString();
  ds.finalizedAt = contract.updatedAt; ds.finalPdfUrl = stored.url;
  const linkedJob = ((db.legalJobs || []) as LegalJob[]).find((j) => j.linkedContractId === contract.id && j.tenantId === contract.tenantId);
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber, action: "Activate Contract",
    details: `Menerbitkan dokumen TTD digital "${contract.title}" (SHA-256: ${proofHash.slice(0, 16)}…) — status Arsip`,
  });
  applyArchiveEffects(db, req, contract, "TTD digital diterbitkan", fname, linkedJob?.id);
  // Integrasi Versioning: hasil TTD tersimpan lewat mekanisme versi yang sama dipakai fitur lain
  // (Translate, Layout, dst.) — bukan hanya masterPdfUrl — supaya riwayat versi tetap konsisten dan
  // versi sebelumnya (V.1 dst.) tidak tersentuh/tertimpa.
  try {
    const file = buildDocumentRef(out, stored, fname, "pdf", req.user!.name);
    pushDocumentVersion(db, req, contract, file, {
      comment: `TTD Digital diterbitkan (${embeddedInBody ? "tanda tangan disisipkan ke badan dokumen" : "tanda tangan dilampirkan sebagai lembar terpisah"}) — SHA-256 ${proofHash.slice(0, 16)}…`,
      basedOnVersion: curNumBefore, editMethod: "sign", forceNew: true,
    });
  } catch (err) {
    logger.warn({ err, contractId: contract.id }, "TTD Digital: gagal mencatat versi dokumen (masterPdfUrl tetap tersimpan)");
  }
  saveDB(db);
  // Baca teks PDF final TTD digital di latar belakang (untuk Bandingkan dengan Dokumen).
  void ensureSignedText(contract.id);
  res.json({ success: true, contract, signatureEmbedNote: embedNote, signatureEmbeddedInBody: embeddedInBody });
});

// Kode & link penanda tangan eksternal: kedaluwarsakan sekarang / buat ulang (token + kode baru).
app.post("/api/contracts/:id/digital-signing/:signerId/code", requireAuth, requirePerm("signing.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  const sg = contract?.digitalSigning?.signers?.find((x) => x.id === req.params.signerId);
  if (!contract || !sg || sg.kind !== "external") return res.status(404).json({ error: "Penanda tangan eksternal tidak ditemukan." });
  if (sg.signedAt) return res.status(400).json({ error: "Sudah menandatangani." });
  if (req.body?.action === "expire") sg.codeExpiresAt = new Date(Date.now() - 1000).toISOString();
  else {
    const days = Number(req.body?.codeExpiresInDays);
    sg.token = randomBytes(24).toString("hex"); sg.code = String(randomInt(100000, 1000000));
    sg.codeExpiresAt = Number.isFinite(days) && days > 0 ? new Date(Date.now() + days * 86400000).toISOString() : null;
  }
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: req.body?.action === "expire" ? "Kedaluwarsa Kode TTD" : "Kode TTD Dibuat Ulang", details: `Penanda tangan ${sg.name}.` });
  saveDB(db);
  res.json({ success: true, contract, url: `${shareBaseUrl(req)}/?signToken=${sg.token}`, code: sg.code });
});

// --- Publik (tanpa login): halaman tanda tangan eksternal ---
function dsGate(req: express.Request, res: express.Response): { contract: Contract; signer: DigitalSigner } | null {
  const db = loadDB();
  const f = dsFindByToken(db, String(req.params.token || ""));
  if (!f) { res.status(404).json({ error: "Link tanda tangan tidak valid atau sudah diganti." }); return null; }
  if (f.contract.status !== "FullyApproved") { res.status(410).json({ error: "Dokumen ini tidak lagi menunggu tanda tangan." }); return null; }
  const st = dsCodeState(f.signer);
  if (st !== "active") { res.status(403).json({ error: "Kode akses sudah kedaluwarsa. Minta kode baru ke tim Legal.", codeExpired: true }); return null; }
  const got = String((req as any).cookies?.[signCookieName(req.params.token)] || "");
  const want = reviewCodeProof("sig:" + req.params.token, f.signer.code!);
  if (!(got.length === want.length && timingSafeEqual(Buffer.from(got), Buffer.from(want)))) { res.status(401).json({ error: "Masukkan kode akses.", codeRequired: true }); return null; }
  return f;
}
app.get("/api/public/sign/:token", (req, res) => {
  const f = dsFindByToken(loadDB(), String(req.params.token || ""));
  if (!f) return res.status(404).json({ error: "Link tanda tangan tidak valid atau sudah diganti." });
  const st = dsCodeState(f.signer);
  if (st === "expired") return res.status(403).json({ error: "Kode akses sudah kedaluwarsa. Minta kode baru ke tim Legal.", codeExpired: true });
  const got = String((req as any).cookies?.[signCookieName(req.params.token)] || "");
  const want = f.signer.code ? reviewCodeProof("sig:" + req.params.token, f.signer.code) : "";
  const unlocked = !!want && got.length === want.length && timingSafeEqual(Buffer.from(got), Buffer.from(want));
  if (!unlocked) return res.status(401).json({ error: "Masukkan kode akses.", codeRequired: true });
  res.json({ title: f.contract.title, number: f.contract.contractNumber, signerName: f.signer.name, role: f.signer.role, signed: !!f.signer.signedAt });
});
app.post("/api/public/sign/:token/unlock", rateLimit({ windowMs: 10 * 60 * 1000, max: 20, standardHeaders: true, legacyHeaders: false, message: { error: "Terlalu banyak percobaan kode. Coba lagi beberapa menit lagi." } }), (req, res) => {
  const f = dsFindByToken(loadDB(), String(req.params.token || ""));
  if (!f) return res.status(404).json({ error: "Link tanda tangan tidak valid atau sudah diganti." });
  if (dsCodeState(f.signer) !== "active") return res.status(403).json({ error: "Kode akses sudah kedaluwarsa. Minta kode baru ke tim Legal.", codeExpired: true });
  const a = Buffer.from(String(req.body?.code || "").trim().toLowerCase()), b = Buffer.from(String(f.signer.code).toLowerCase());
  if (a.length !== b.length || !timingSafeEqual(a, b)) return res.status(401).json({ error: "Kode salah." });
  const maxAge = f.signer.codeExpiresAt ? Math.max(1000, new Date(f.signer.codeExpiresAt).getTime() - Date.now()) : 7 * 86400000;
  res.cookie(signCookieName(req.params.token), reviewCodeProof("sig:" + req.params.token, f.signer.code!), { httpOnly: true, sameSite: "lax", secure: req.secure, maxAge, path: `/api/public/sign/${req.params.token}` });
  res.json({ success: true });
});
app.get("/api/public/sign/:token/document", async (req, res) => {
  const f = dsGate(req, res); if (!f) return;
  try {
    let loaded = await loadContractFileForView(f.contract);
    // Pihak eksternal selalu menerima PDF (rangkap 1): dokumen Word dikonversi dulu.
    if (!loaded.isPdf && /wordprocessingml|msword/i.test(loaded.mime)) {
      // Markup & komentar internal dibuang dulu (salinan bersih) sebelum dijadikan PDF untuk pihak luar.
      const clean = /wordprocessingml/i.test(loaded.mime) ? await externalFacingBuffer(loaded.buf, loaded.mime) : loaded.buf;
      loaded = { buf: await convertedPdfFor(clean), mime: "application/pdf", fileName: loaded.fileName.replace(/\.[^.]+$/, "") + ".pdf", isPdf: true };
    }
    res.setHeader("Content-Type", loaded.mime); res.setHeader("Cache-Control", "private, no-store"); res.setHeader("X-Robots-Tag", "noindex, nofollow");
    res.setHeader("Content-Disposition", contentDisposition("inline", loaded.fileName));
    res.send(loaded.buf);
  } catch (err: any) { res.status(err?.status || 500).json({ error: err?.message || "Dokumen belum tersedia." }); }
});
app.post("/api/public/sign/:token/submit", async (req, res) => {
  const f = dsGate(req, res); if (!f) return;
  if (f.signer.signedAt) return res.status(400).json({ error: "Anda sudah menandatangani." });
  const img = dsImageFromDataUrl(req.body?.image);
  if (!img) return res.status(400).json({ error: "Gambar tanda tangan tidak valid (PNG/JPG, maks 1,5 MB)." });
  const db = loadDB();
  const again = dsFindByToken(db, String(req.params.token));
  if (!again || again.signer.signedAt) return res.status(400).json({ error: "Sudah menandatangani." });
  await dsStoreImage(again.contract, again.signer, img);
  again.signer.signedAt = new Date().toISOString(); again.signer.method = req.body?.method === "draw" ? "draw" : "upload";
  db.audits.unshift({
    id: "aud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6), tenantId: again.contract.tenantId,
    userId: "external", userName: again.signer.name, userRole: "external", timestamp: new Date().toISOString(), ipAddress: req.ip || "127.0.0.1",
    contractId: again.contract.id, contractNumber: again.contract.contractNumber, action: "TTD Digital (Eksternal)",
    details: `${again.signer.name} (${again.signer.role}) menandatangani lewat link.`,
  });
  dsFinalize(db, again.contract, again.signer.name);
  saveDB(db);
  res.json({ success: true });
});

app.post("/api/contracts/:id/signing-receipt", requireAuth, requirePerm("signing.manage"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (contract.status !== "FullyApproved") {
    return res.status(400).json({ error: "Penerimaan dokumen hanya bisa dicatat pada tahap Proses TTD (kontrak sudah disetujui penuh)." });
  }
  if (!contract.signingDispatch) {
    return res.status(400).json({ error: "Catat pengiriman dokumen (jumlah rangkap, tanggal kirim, media) terlebih dahulu." });
  }
  const copies = Number(req.body.copies);
  const receivedDate = isoDateOnly(req.body.receivedDate);
  if (!Number.isInteger(copies) || copies < 1 || copies > 20) return res.status(400).json({ error: "Jumlah rangkap diterima harus bilangan bulat antara 1 dan 20." });
  if (!receivedDate) return res.status(400).json({ error: "Tanggal terima tidak valid." });
  if (receivedDate < contract.signingDispatch.sentDate) {
    return res.status(400).json({ error: "Tanggal terima tidak boleh lebih awal dari tanggal kirim." });
  }
  const now = new Date().toISOString();
  contract.signingReceipt = { copies, receivedDate, recordedAt: now, recordedBy: req.user!.name };
  contract.updatedAt = now;
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Catat Penerimaan Dokumen TTD",
    details: `${copies} rangkap diterima kembali pada ${receivedDate}`,
  });
  pushLinkedJobTimeline(db, contract, req, "Dokumen kembali", `${copies} rangkap diterima · ${receivedDate}`);
  pushNotif(db, tenantOf(req), {
    title: "Dokumen Kembali",
    message: `Dokumen TTD kontrak ${contract.contractNumber} (${contract.title}) sudah diterima kembali (${copies} rangkap). Langkah berikutnya: unggah scan TTD basah → Arsip.`,
    type: "info", contractId: contract.id,
    legalJobId: ((db.legalJobs || []) as LegalJob[]).find((j) => j.linkedContractId === contract.id && j.tenantId === contract.tenantId)?.id,
  });
  saveDB(db);
  res.json({ success: true, contract });
});

// Efek lanjutan setelah dokumen bertanda tangan masuk Arsip (dipakai /activate = TTD basah
// dan finalisasi TTD digital): timeline, notifikasi, addendum → induk, addendum lama
// otomatis tidak berlaku, surat pengakhiran → induk berakhir.
function applyArchiveEffects(db: any, req: AuthedRequest, contract: Contract, how: string, proofName: string, linkedJobId?: string) {
  pushLinkedJobTimeline(db, contract, req, `Status → Arsip (${how})`, `Bukti TTD: ${proofName}`);
  pushNotif(db, tenantOf(req), {
    title: "Kontrak Masuk Arsip",
    message: `Dokumen bertanda tangan kontrak ${contract.contractNumber} sudah diarsipkan (${how}) — status Arsip. Langkah berikutnya: umumkan rilis ke tim internal (Distribusi/Implementasi).`,
    type: "success", contractId: contract.id, legalJobId: linkedJobId,
  });

  // Addendum: kalau mengamandemen kontrak induk & jangka waktu/nilainya
  // beda dari induk saat ini, tempelkan perubahan itu ke induk (efek nyata
  // "perpanjangan/perubahan via addendum"). Dibungkus try/catch supaya
  // kegagalan di sini TIDAK membatalkan aktivasi addendum itu sendiri —
  // induk yang somehow sudah tidak Aktif lagi cukup dilewati diam-diam.
  if (contract.amendsContractId) {
    try {
      const parent = (db.contracts as Contract[]).find((c) => c.id === contract.amendsContractId && c.tenantId === contract.tenantId);
      if (parent && isInForce(parent.status)) {
        const changedFields: string[] = [];
        if (contract.endDate && contract.endDate !== parent.endDate) {
          changedFields.push(`Tanggal Berakhir: ${parent.endDate} → ${contract.endDate}`);
          parent.endDate = contract.endDate;
        }
        if (contract.contractValue && contract.contractValue !== parent.contractValue) {
          changedFields.push(`Nilai Kontrak: ${parent.contractValue} → ${contract.contractValue}`);
          parent.contractValue = contract.contractValue;
        }
        if (changedFields.length > 0) {
          parent.updatedAt = new Date().toISOString();
          pushAudit(db, req, {
            contractId: parent.id, contractNumber: parent.contractNumber,
            action: "Update via Addendum",
            details: `Diperbarui via ${contract.contractNumber}: ${changedFields.join("; ")}`,
          });
        }
      }
    } catch (err) {
      logger.warn({ err, contractId: contract.id }, "Gagal menerapkan addendum ke kontrak induk — aktivasi addendum tetap berhasil");
    }
  }

  // Addendum baru yang sudah aktif menggantikan addendum sebelumnya pada induk
  // yang sama: addendum lama otomatis "Tidak Berlaku" (Archived).
  if (contract.amendsContractId) {
    try {
      const myTime = new Date(contract.createdAt).getTime();
      for (const sib of db.contracts as Contract[]) {
        if (sib.id === contract.id || sib.tenantId !== contract.tenantId) continue;
        if (sib.amendsContractId !== contract.amendsContractId) continue;
        if (new Date(sib.createdAt).getTime() >= myTime) continue;
        if (!isInForce(sib.status) && sib.status !== "TidakAktif") continue;
        sib.status = "Archived" as any;
        sib.updatedAt = new Date().toISOString();
        pushAudit(db, req, {
          contractId: sib.id, contractNumber: sib.contractNumber,
          action: "Superseded by Addendum",
          details: `Addendum ${sib.contractNumber} otomatis Tidak Berlaku karena digantikan ${contract.contractNumber}`,
        });
      }
    } catch (err) {
      logger.warn({ err, contractId: contract.id }, "Gagal menandai addendum lama sebagai tidak berlaku");
    }
  }

  // Surat Pengakhiran: begitu suratnya ditandatangani (diaktifkan), kontrak
  // induk resmi berakhir (Terminated).
  if (contract.terminatesContractId) {
    try {
      const parent = (db.contracts as Contract[]).find((c) => c.id === contract.terminatesContractId && c.tenantId === contract.tenantId);
      if (parent && parent.status !== "Terminated") {
        parent.status = "Terminated" as any;
        (parent as any).terminationLetter = { number: contract.contractNumber, date: new Date().toISOString().split("T")[0], effectiveDate: contract.startDate, reason: contract.terminationReason || "", createdBy: req.user!.name, createdAt: new Date().toISOString(), letterId: contract.id };
        parent.updatedAt = new Date().toISOString();
        pushAudit(db, req, { contractId: parent.id, contractNumber: parent.contractNumber, action: "Terminate Contract", details: `Kontrak diakhiri via Surat Pengakhiran ${contract.contractNumber}` });
      }
    } catch (err) {
      logger.warn({ err, contractId: contract.id }, "Gagal menerapkan pengakhiran ke kontrak induk");
    }
  }

}

app.post("/api/contracts/:id/activate", requireAuth, requirePerm("signing.manage"), upload.single("file"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (contract.status !== "FullyApproved") {
    return res.status(400).json({ error: "Kontrak baru bisa diaktifkan setelah disetujui penuh lewat approval matrix." });
  }
  // Kontrak yang dikerjakan lewat Pekerjaan Legal wajib melewati tahap
  // Dokumen Kembali dulu. Kontrak tanpa Pekerjaan Legal tidak terpengaruh.
  const linkedJobForActivation = ((db.legalJobs || []) as LegalJob[]).find((j) => j.linkedContractId === contract.id && j.tenantId === contract.tenantId);
  if (linkedJobForActivation && !contract.signingReceipt) {
    return res.status(400).json({ error: "Catat pengiriman dan penerimaan dokumen fisik (tahap Dokumen Kembali) di Detail Pekerjaan Legal sebelum mengaktifkan kontrak." });
  }
  if (!req.file) {
    return res.status(400).json({ error: "Unggah berkas bukti tanda tangan (hasil scan dokumen yang sudah ditandatangani) untuk mengaktifkan kontrak." });
  }

  // Checksum dihitung dari buffer SEBELUM diunggah — bukti berkas yang
  // benar-benar diterima server saat itu, bukan berkas yang mungkin
  // berbeda hasil unggahan ulang. Lihat catatan panjang di types.ts
  // (Contract.activationProofHash) soal ini BUKAN e-meterai/TTD elektronik.
  const proofHash = sha256(req.file.buffer);
  const stored = await storeFile(req.file.buffer, uploadFileKey(req.file.originalname), req.file.mimetype);
  contract.masterPdfUrl = stored.url;
  contract.activationProofHash = proofHash;
  contract.activationProofKey = stored.key;
  // Alur Okt 2026: unggah TTD basah → "Arsip" (BUKAN langsung Aktif). Kontrak
  // sudah mengikat & masuk monitoring masa berlaku sejak sini (isInForce);
  // Aktif baru setelah rilis diumumkan & semua penerima membuka notifikasinya.
  contract.status = "Arsip";
  contract.updatedAt = new Date().toISOString();

  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Activate Contract",
    details: `Mengunggah bukti TTD basah kontrak "${contract.title}" ("${req.file.originalname}", SHA-256: ${proofHash.slice(0, 16)}…) — status Arsip, terkunci dari editing & masuk monitoring masa berlaku`,
  });
  applyArchiveEffects(db, req, contract, "TTD basah diunggah", req.file.originalname, linkedJobForActivation?.id);

  saveDB(db);
  // Baca teks scan bertanda tangan di latar belakang (untuk Bandingkan dengan Dokumen). Gagal = bisa diulang manual.
  void ensureSignedText(contract.id);
  res.json({ success: true, contract });
});

// Pengumuman rilis: setelah kontrak AKTIF 100%, tim Legal/Admin mengumumkan
// "kontrak ini sudah rilis" ke orang-orang yang dipilih PER NAMA, lengkap
// dengan keterangan bebas. Bisa dikirim berkali-kali (mis. menyusul orang
// lain); tiap pengumuman dicatat di contract.releaseAnnouncements + Audit Trail.
app.post("/api/contracts/:id/announce-release", requireAuth, requirePerm("release.announce"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (!isInForce(contract.status)) {
    return res.status(400).json({ error: "Pengumuman rilis hanya bisa dikirim setelah bukti TTD basah diunggah (status Arsip)." });
  }
  const ids = sanitizeReleaseRecipients(db, tid, req.body.userIds);
  if (ids.length === 0) return res.status(400).json({ error: "Pilih minimal satu penerima." });
  const note = String(req.body.note || "").trim().slice(0, 1000);
  const names = (db.users as User[]).filter((u) => ids.includes(u.id)).map((u) => u.name);
  const entryId = "rel-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6);
  const job = ((db.legalJobs || []) as LegalJob[]).find((j) => j.linkedContractId === contract.id && j.tenantId === contract.tenantId);
  pushNotif(db, tid, {
    title: "Kontrak Telah Rilis",
    message: `Kontrak "${contract.title}" (${contract.contractNumber}) sudah ditandatangani dan resmi berlaku. Diumumkan oleh ${req.user!.name}.${note ? ` Keterangan: ${note}` : ""}`,
    type: "success", contractId: contract.id, targetUserIds: ids,
    // Klik notifikasi → tercatat "sudah dibuka" oleh penerima tsb (POST
    // /api/notifications/:id/open), lalu PDF resmi kontrak terbuka di tab baru.
    linkUrl: `/api/contracts/${contract.id}/view-pdf`,
    releaseAnnouncementId: entryId,
    releaseNote: note || undefined,
    legalJobId: job?.id,
  });
  const notificationId = (db.notifications as SystemNotification[])[0]?.id;
  const entry = {
    id: entryId,
    createdAt: new Date().toISOString(),
    byId: req.user!.id, byName: req.user!.name,
    audience: "internal" as const,
    userIds: ids, names, note: note || undefined,
    openedBy: {} as Record<string, string>,
    notificationId,
  };
  contract.releaseAnnouncements = [entry, ...(contract.releaseAnnouncements || [])];
  // Arsip → Distribusi/Implementasi. Kontrak yang sudah Aktif lalu
  // mengumumkan lagi ke penerima tambahan kembali ke Distribusi sampai
  // penerima baru itu juga membuka notifikasinya.
  const prevStatus = contract.status;
  contract.status = "Distribusi";
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Announce Release",
    details: `Mengumumkan rilis kontrak "${contract.title}" ke: ${names.join(", ")}${note ? ` — Keterangan: ${note}` : ""}`,
  });
  if (prevStatus !== "Distribusi") {
    pushLinkedJobTimeline(db, contract, req, "Status → Distribusi/Implementasi", `Rilis diumumkan ke ${names.length} orang: ${names.join(", ")}`);
  }
  saveDB(db);
  res.json({ success: true, contract });
});

// Semua penerima SEMUA pengumuman rilis internal sudah membuka notifikasinya?
function releaseAllOpened(contract: Contract): boolean {
  const internal = (contract.releaseAnnouncements || []).filter((a) => (a.audience || "internal") === "internal");
  if (internal.length === 0) return false;
  // Pengumuman lama (sebelum fitur ini, tanpa openedBy) dianggap sudah dibuka.
  return internal.every((a) => !a.openedBy || (a.userIds || []).every((uid) => !!a.openedBy?.[uid]));
}

// Pengumuman rilis EKSTERNAL: tidak ada penerima per nama — sistem membuat
// LINK PUBLIK (tanpa login) ke PDF resmi kontrak, lalu Legal/Admin menyalin
// & membagikannya sendiri (WA/email). Token dipakai ulang supaya link yang
// sudah tersebar tidak mati tiap kali tombol diklik.
function releaseShareUrl(req: express.Request, token: string): string {
  return `${shareBaseUrl(req)}/api/public/release/${token}`;
}

app.post("/api/contracts/:id/announce-release-external", requireAuth, requirePerm("release.announce"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (!isInForce(contract.status)) {
    return res.status(400).json({ error: "Pengumuman rilis hanya bisa dikirim setelah bukti TTD basah diunggah (status Arsip)." });
  }
  if (!contract.masterPdfUrl && !contract.exportedPdfUrl && !contract.currentDocument) {
    return res.status(409).json({ error: "Kontrak ini belum memiliki berkas PDF resmi untuk dibagikan." });
  }
  const note = String(req.body?.note || "").trim().slice(0, 1000);
  if (!contract.releaseShareToken) contract.releaseShareToken = randomBytes(24).toString("hex");
  // Kode akses otomatis (6 digit) — baru di setiap pengumuman eksternal; link tetap sama.
  contract.releaseAccessCode = String(randomInt(100000, 1000000));
  const relDays = Number(req.body?.codeExpiresInDays);
  contract.releaseCodeExpiresAt = Number.isFinite(relDays) && relDays > 0 ? new Date(Date.now() + relDays * 86400000).toISOString() : null;
  const url = releaseShareUrl(req, contract.releaseShareToken);
  const entry = {
    id: "rel-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    createdAt: new Date().toISOString(),
    byId: req.user!.id, byName: req.user!.name,
    audience: "external" as const,
    userIds: [], names: [], note: note || undefined,
  };
  contract.releaseAnnouncements = [entry, ...(contract.releaseAnnouncements || [])];
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Announce Release (External)",
    details: `Membuat link rilis eksternal kontrak "${contract.title}"${note ? ` — Keterangan: ${note}` : ""}`,
  });
  saveDB(db);
  res.json({ success: true, url, accessCode: contract.releaseAccessCode, codeExpiresAt: contract.releaseCodeExpiresAt || null, contract });
});

app.post("/api/contracts/:id/release-external/code/expire", requireAuth, requirePerm("release.announce"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  contract.releaseCodeExpiresAt = new Date(Date.now() - 1000).toISOString();
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Expire Release Code", details: "Kode akses link rilis eksternal dikedaluwarsakan." });
  saveDB(db);
  res.json({ success: true, contract });
});

// Hitung urutan addendum ("Addendum Kesebelas") + referensi addendum terakhir
// on-the-fly dari data existing — tidak disimpan, supaya tidak basi kalau ada
// addendum yang dihapus. Dipakai frontend untuk preview nomor urut sebelum submit.
const ADDENDUM_ORDINALS = ["", "Pertama", "Kedua", "Ketiga", "Keempat", "Kelima", "Keenam", "Ketujuh", "Kedelapan", "Kesembilan", "Kesepuluh", "Kesebelas", "Kedua Belas", "Ketiga Belas", "Keempat Belas", "Kelima Belas"];
function addendumOrdinal(n: number): string {
  return ADDENDUM_ORDINALS[n] || `Ke-${n}`;
}

// Versi server dari getAddendumInfo() di src/App.tsx — dipakai HANYA buat
// menyusun teks sumber terjemahan (recital & closing addendum, lihat
// composeAddendumRecitalForTranslation/composeAddendumClosingForTranslation
// di bawah). Cari induk (parent) & addendum sebelumnya (previous) dari
// db.contracts, persis logika frontend, supaya kalimat "yang telah diubah
// terakhir kali melalui Addendum ... Nomor ... tanggal ..." konsisten.
function getAddendumInfoServer(db: any, contract: Contract): { parent: Contract | null; previous: Contract | null; ordinal: string } | null {
  if (!contract.amendsContractId) return null;
  const all = db.contracts as Contract[];
  const parent = all.find((c) => c.id === contract.amendsContractId) || null;
  const siblings = all
    .filter((c) => c.amendsContractId === contract.amendsContractId)
    .sort((a, b) => new Date(a.createdAt).getTime() - new Date(b.createdAt).getTime());
  const myIndex = siblings.findIndex((c) => c.id === contract.id);
  const sequence = myIndex >= 0 ? myIndex + 1 : siblings.length + 1;
  const previous = myIndex > 0 ? siblings[myIndex - 1] : null;
  return { parent, previous, ordinal: addendumOrdinal(sequence) };
}

app.get("/api/contracts/:id/addendum-context", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const parent = findOwnedContract(db, req, req.params.id);
  if (!parent) return res.status(404).json({ error: "Contract not found" });
  const existing = (db.contracts as Contract[])
    .filter((c) => c.tenantId === parent.tenantId && c.amendsContractId === parent.id)
    .sort((a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime());
  const amendmentSequence = existing.length + 1;
  const previousAddendum = existing[0]
    ? { number: existing[0].contractNumber, createdAt: existing[0].createdAt, ordinal: addendumOrdinal(existing.length) }
    : null;
  res.json({ amendmentSequence, ordinal: addendumOrdinal(amendmentSequence), previousAddendum });
});

// Buat Addendum: dokumen SATELIT yang mengamandemen kontrak induk (induk
// tetap hidup, tidak digantikan — beda dari /renew yang membuat kontrak
// pengganti independen). Hanya valid untuk kontrak induk yang sudah Aktif
// (amandemen cuma masuk akal untuk kontrak yang sudah mengikat).
app.post("/api/contracts/:id/addendum", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const parent = findOwnedContract(db, req, req.params.id);
  if (!parent) return res.status(404).json({ error: "Contract not found" });
  if (!isInForce(parent.status)) {
    return res.status(400).json({ error: "Addendum hanya bisa dibuat untuk kontrak yang sudah berlaku (Arsip / Distribusi / Aktif)." });
  }

  // Pertahanan berlapis — validasi yang sama sudah ada di frontend
  // (handleSubmitAddendum), tapi endpoint ini juga bisa dipanggil langsung.
  const effectiveAddendumStart = req.body.startDate || new Date().toISOString().split("T")[0];
  const effectiveAddendumEnd = req.body.endDate || parent.endDate;
  if (effectiveAddendumEnd <= effectiveAddendumStart) {
    return res.status(400).json({ error: "Tanggal berakhir addendum harus setelah tanggal mulainya (hari ini, kecuali diisi manual)." });
  }

  // sharingFeeItems TIDAK wajib dikirim ulang — kalau addendum ini memang
  // tidak mengubah skema bagi hasil, ia mewarisi apa adanya dari induk.
  // Kalau dikirim (mis. addendum yang justru mengubah persentase/nominal
  // fee), req.body menang — sama seperti pola contractValue di bawah.
  const sharingFeeResult = normalizeSharingFeeItems(req.body.sharingFeeItems);
  if (!sharingFeeResult.ok) return res.status(400).json({ error: sharingFeeResult.error });

  const ADDENDUM_DOC_TYPE = "Addendum / Amandemen";
  const currentYear = new Date().getFullYear().toString();
  const { number: contractNumber, seq: numberSeq } = generateContractNumber(db, tid, parent.category, ADDENDUM_DOC_TYPE, currentYear, { platform: parent.platform, company: parent.companyCode, operator: (parent as any).operator });

  const newAddendum: Contract = {
    id: "ctr-" + Date.now(),
    tenantId: tid,
    templateId: req.body.templateId || "",
    templateSnapshot: captureTemplateSnapshot(db, tid, req.body.templateId),
    contractNumber,
    numberSeq,
    title: req.body.title || `Addendum ${parent.title}`,
    category: parent.category,
    // Addendum ikut platform kerja sama & perusahaan kontrak induknya.
    platform: parent.platform,
    operator: (parent as any).operator,
    companyId: parent.companyId,
    companyName: parent.companyName,
    companyCode: parent.companyCode,
    party1Name: parent.party1Name,
    party2Name: parent.party2Name,
    party2Type: parent.party2Type,
    parties: parent.parties,
    // startDate addendum = tanggal penandatanganan addendum ini sendiri
    // (default hari ini, dipakai paragraf pembuka "Pada hari ini, tanggal..."),
    // BUKAN startDate kontrak induk — endDate-lah yang membawa "jangka waktu
    // baru" dan itu yang ditempelkan ke induk saat addendum diaktifkan.
    startDate: req.body.startDate || new Date().toISOString().split("T")[0],
    endDate: req.body.endDate || parent.endDate,
    contractValue: req.body.contractValue !== undefined && req.body.contractValue !== "" ? Number(req.body.contractValue) : parent.contractValue,
    currency: parent.currency,
    status: "Draft",
    reminderDaysBefore: parent.reminderDaysBefore,
    isAutoRenew: false,
    variables: { ...parent.variables },
    // Pasal boleh dikirim dari client: cascade dari Template Addendum (kalau
    // dikonfigurasi) digabung pasal perubahan otomatis (jangka waktu/nilai,
    // dihitung dari selisih endDate/contractValue vs induk) — lihat
    // buildAddendumAutoClauses di App.tsx. Kosong = tetap seperti dulu,
    // diisi manual lewat Editor Pasal setelah addendum dibuat.
    clauses: Array.isArray(req.body.clauses) ? req.body.clauses : [],
    masterPdfUrl: null,
    docType: ADDENDUM_DOC_TYPE,
    amendsContractId: parent.id,
    amendmentAttachments: Array.isArray(req.body.amendmentAttachments) ? req.body.amendmentAttachments : [],
    attachmentSections: Array.isArray(req.body.attachmentSections) ? req.body.attachmentSections : [],
    // Default 2 rangkap bermeterai (praktik umum: tiap pihak pegang 1 asli
    // bermeterai) — bisa diubah dari form Addendum, sama seperti kontrak baru.
    copies: buildContractCopies(Number(req.body.copyCount) || 2, req.body.hasMaterai !== false),
    sharingFeeItems: req.body.sharingFeeItems !== undefined
      ? (sharingFeeResult.items.length > 0 ? sharingFeeResult.items : undefined)
      : parent.sharingFeeItems,
    // Addendum tidak pernah memilih ulang vendor/customer — identitas pihak
    // mengikuti induk (mengubah pihak berarti kontrak baru, bukan addendum).
    vendorSnapshot: parent.vendorSnapshot,
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
  };

  db.contracts.push(newAddendum);
  pushAudit(db, req, {
    contractId: newAddendum.id, contractNumber: newAddendum.contractNumber,
    action: "Create Addendum",
    details: `Membuat Addendum untuk kontrak "${parent.title}" (${parent.contractNumber})`,
  });
  pushNotif(db, tid, {
    title: "Addendum Baru Dibuat",
    message: `Addendum ${newAddendum.contractNumber} dibuat untuk kontrak ${parent.contractNumber}.`,
    type: "info", contractId: newAddendum.id,
  });
  saveDB(db);
  res.json({ success: true, contract: newAddendum });
});

// Buat Surat Pengakhiran: dokumen SATELIT (seperti Addendum) yang diedit lewat
// editor yang sama dan melewati alur review/TTD. Saat surat diaktifkan
// (/activate), kontrak induk otomatis berstatus Terminated.
app.post("/api/contracts/:id/termination", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const parent = findOwnedContract(db, req, req.params.id);
  if (!parent) return res.status(404).json({ error: "Contract not found" });
  if (!isInForce(parent.status) && parent.status !== "TidakAktif") {
    return res.status(400).json({ error: "Surat Pengakhiran hanya bisa dibuat untuk kontrak yang sudah berlaku (Arsip / Distribusi / Aktif) atau Tidak Aktif." });
  }
  if (parent.status === "Terminated") return res.status(400).json({ error: "Kontrak ini sudah diakhiri." });
  const open = (db.contracts as Contract[]).find((c) => c.terminatesContractId === parent.id && c.tenantId === tid && !["Terminated", "Archived"].includes(c.status) && c.status !== "Aktif");
  if (open) return res.status(409).json({ error: `Sudah ada Surat Pengakhiran yang sedang diproses (${open.contractNumber}). Selesaikan atau gunakan surat tersebut.` });
  const reason = String(req.body.reason || "").trim();
  const effectiveDate = String(req.body.effectiveDate || "").trim();
  if (!reason || !effectiveDate) return res.status(400).json({ error: "Alasan dan tanggal efektif pengakhiran wajib diisi." });
  const DOC_TYPE = "Surat Pengakhiran/Pemutusan";
  const dt = ((db as any).settings?.masterData?.docTypes || []).find?.((d: any) => d.name === DOC_TYPE);
  const templateId = req.body.templateId || dt?.defaultTemplateId || "";
  const currentYear = new Date().getFullYear().toString();
  const { number: contractNumber, seq: numberSeq } = generateContractNumber(db, tid, parent.category, DOC_TYPE, currentYear, { platform: parent.platform, company: parent.companyCode, operator: (parent as any).operator });
  const today = new Date().toISOString().split("T")[0];
  const letter: Contract = {
    id: "ctr-" + Date.now(),
    tenantId: tid,
    templateId,
    templateSnapshot: captureTemplateSnapshot(db, tid, templateId),
    contractNumber, numberSeq,
    title: req.body.title || `Surat Pengakhiran ${parent.title}`,
    category: parent.category,
    platform: parent.platform,
    companyId: parent.companyId, companyName: parent.companyName, companyCode: parent.companyCode,
    party1Name: parent.party1Name, party2Name: parent.party2Name, party2Type: parent.party2Type,
    parties: parent.parties,
    startDate: effectiveDate,
    endDate: effectiveDate,
    contractValue: 0,
    currency: parent.currency,
    status: "Draft",
    reminderDaysBefore: parent.reminderDaysBefore,
    isAutoRenew: false,
    variables: { ...parent.variables },
    clauses: Array.isArray(req.body.clauses) ? req.body.clauses : [],
    masterPdfUrl: null,
    docType: DOC_TYPE,
    terminatesContractId: parent.id,
    terminationReason: reason,
    copies: buildContractCopies(Number(req.body.copyCount) || 2, req.body.hasMaterai !== false),
    vendorSnapshot: parent.vendorSnapshot,
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
  } as Contract;
  db.contracts.push(letter);
  pushAudit(db, req, {
    contractId: letter.id, contractNumber: letter.contractNumber,
    action: "Create Termination Letter",
    details: `Membuat Surat Pengakhiran untuk kontrak "${parent.title}" (${parent.contractNumber}), efektif ${effectiveDate}. Alasan: ${reason}`,
  });
  pushAudit(db, req, {
    contractId: parent.id, contractNumber: parent.contractNumber,
    action: "Create Termination Letter",
    details: `Surat Pengakhiran ${letter.contractNumber} dibuat (menunggu penandatanganan).`,
  });
  saveDB(db);
  res.json({ success: true, contract: letter });
});

// Resolve base URL untuk tautan yang dibagikan keluar (email/WA)
function shareBaseUrl(req: express.Request): string {
  return process.env.APP_URL && process.env.APP_URL !== "MY_APP_URL"
    ? process.env.APP_URL.replace(/\/$/, "")
    : `${req.protocol}://${req.get("host")}`;
}

// 6b-watermark. VIEW PDF DENGAN WATERMARK REAKTIF — berkas asli (clean)
// tidak pernah dimodifikasi; watermark di-stamp in-memory setiap kali
// endpoint ini dipanggil, berdasarkan status kontrak saat itu:
//   Aktif             → biru  "CONTROLLED COPY"
//   Terminated        → merah "UNCONTROLLED COPY — TIDAK BERLAKU / TERMINATED"
//   Archived          → merah "UNCONTROLLED COPY — DIARSIPKAN / ARCHIVED"
//   Draft/lainnya     → abu   "DRAFT — NOT FOR USE"
// Ini berlaku tanpa melihat masa berlaku (endDate) — status DB yang menentukan.
// Stempel watermark kontrak (CONTROLLED/UNCONTROLLED sesuai status) ke PDF
// in-memory. Dipakai /view-pdf dan unduhan dokumen workspace Upload.
async function stampContractWatermark(cleanBuf: Buffer, contract: Contract, userName: string): Promise<Buffer> {
  // Resolusi watermark berdasarkan status kontrak
  interface WmSpec { banner: string; footer: string; r: number; g: number; b: number; bannerOpacity: number; footerOpacity: number; }
  const accessedAt = new Date().toISOString().replace("T", " ").slice(0, 19) + " UTC";
  const docRef = `${contract.contractNumber}`;

  let spec: WmSpec;
  // Arsip/Distribusi/Aktif = sudah ditandatangani & berlaku → salinan terkendali.
  if (isInForce(contract.status)) {
    spec = {
      banner: "CONTROLLED COPY",
      footer: `CONTROLLED COPY · ${docRef} · Accessed by ${userName} on ${accessedAt}`,
      r: 0.16, g: 0.32, b: 0.75,
      bannerOpacity: 0.10, footerOpacity: 0.55,
    };
  } else if (contract.status === "TidakAktif") {
    spec = {
      banner: "UNCONTROLLED COPY — TIDAK AKTIF / KEDALUWARSA",
      footer: `UNCONTROLLED / EXPIRED · ${docRef} · Retrieved by ${userName} on ${accessedAt}`,
      r: 0.80, g: 0.12, b: 0.12,
      bannerOpacity: 0.14, footerOpacity: 0.65,
    };
  } else if (contract.status === "Terminated") {
    spec = {
      banner: "UNCONTROLLED COPY — TIDAK BERLAKU / TERMINATED",
      footer: `UNCONTROLLED / TERMINATED · ${docRef} · Retrieved by ${userName} on ${accessedAt}`,
      r: 0.80, g: 0.12, b: 0.12,
      bannerOpacity: 0.14, footerOpacity: 0.65,
    };
  } else if (contract.status === "Archived") {
    spec = {
      banner: "UNCONTROLLED COPY — TIDAK BERLAKU / ARCHIVED",
      footer: `UNCONTROLLED / ARCHIVED · ${docRef} · Retrieved by ${userName} on ${accessedAt}`,
      r: 0.80, g: 0.12, b: 0.12,
      bannerOpacity: 0.14, footerOpacity: 0.65,
    };
  } else {
    // Draft atau status tak dikenal
    spec = {
      banner: `DRAFT — NOT FOR USE (${contract.status.toUpperCase()})`,
      footer: `DRAFT · ${docRef} · Accessed by ${userName} on ${accessedAt}`,
      r: 0.45, g: 0.45, b: 0.45,
      bannerOpacity: 0.12, footerOpacity: 0.55,
    };
  }

  // Stamp watermark in-memory via pdf-lib
  const pdfDoc = await PDFDocument.load(cleanBuf);
  const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const color = rgb(spec.r, spec.g, spec.b);
  for (const page of pdfDoc.getPages()) {
    const { width, height } = page.getSize();
    // Diagonal tiled banner
    const bannerSize = 42;
    const stepX = Math.max(spec.banner.length * bannerSize * 0.35, 320);
    const stepY = 190;
    for (let y = -height; y < height * 2; y += stepY) {
      for (let x = -width; x < width * 2; x += stepX) {
        page.drawText(spec.banner, {
          x, y, size: bannerSize, font, color,
          opacity: spec.bannerOpacity, rotate: degrees(45),
        });
      }
    }
    // Footer provenance strip
    page.drawText(spec.footer, {
      x: 24, y: 14, size: 7.5, font, color,
      opacity: spec.footerOpacity, maxWidth: width - 48,
    });
  }
  return Buffer.from(await pdfDoc.save());
}

// Ambil berkas resmi kontrak yang berlaku (bersih, tanpa watermark). Dipakai
// /view-pdf (internal, login) dan /api/public/release/:token (link rilis
// eksternal) supaya keduanya menyajikan dokumen yang PERSIS sama.
// Melempar { status, message } kalau berkas tidak tersedia.
interface ContractFileForView { buf: Buffer; mime: string; fileName: string; isPdf: boolean; }
async function loadContractFileForView(contract: Contract): Promise<ContractFileForView> {
  const fail = (status: number, message: string) => Object.assign(new Error(message), { status });
  // Kontrak Upload Dokumen yang belum diaktivasi: berkas yang berlaku adalah
  // versi dokumen TERKINI di workspace (bukan masterPdfUrl = original).
  // Berkas non-PDF (Word/gambar) disajikan apa adanya dgn mime aslinya —
  // dulu .docx ikut disajikan sbg application/pdf dan jadi rusak.
  if (resolveDocumentSource(contract) === "upload" && !contract.activationProofKey) {
    const ref = contract.currentDocument || contract.originalDocument || legacyDocumentRef(contract);
    if (ref && ref.format !== "pdf") {
      const buf = await readStoredDocument(ref, uploadDir);
      return { buf, mime: ref.mimeType, fileName: ref.fileName, isPdf: false };
    }
  }
  const uploadRef = resolveDocumentSource(contract) === "upload" && !contract.activationProofKey ? contract.currentDocument : undefined;
  // Ambil URL berkas PDF (prioritas: versi dokumen terkini utk kontrak
  // Upload, lalu masterPdfUrl, fallback: exportedPdfKey)
  const fileUrl = uploadRef?.url || contract.masterPdfUrl || contract.exportedPdfUrl;
  if (!fileUrl) throw fail(409, "Kontrak ini belum memiliki berkas PDF yang diunggah.");

  // Fetch berkas — lokal (/uploads/...) atau cloud (S3/GCS)
  let buf: Buffer;
  if (fileUrl.startsWith("/uploads/")) {
    const localPath = path.join(uploadDir, path.basename(fileUrl));
    if (!fs.existsSync(localPath)) throw fail(404, "Berkas PDF tidak ditemukan di server.");
    buf = fs.readFileSync(localPath);
  } else {
    // Cloud: gunakan exportedPdfKey jika ada, fallback basename dari URL
    const storageKey = uploadRef?.key || contract.exportedPdfKey
      || (contract.masterPdfUrl ? path.basename(new URL(contract.masterPdfUrl).pathname) : null);
    if (!storageKey) throw fail(409, "Tidak dapat menentukan storage key berkas PDF.");
    buf = await fetchFile(storageKey);
  }
  const fileName = `${contract.contractNumber.replace(/\//g, "-")}-${contract.status}.pdf`;
  return { buf, mime: "application/pdf", fileName, isPdf: true };
}

app.get("/api/contracts/:id/view-pdf", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  // Sebelum approval matrix selesai, dokumen TIDAK BOLEH DIBAGIKAN/DIUNDUH ke
  // luar sistem (lihat gate serupa di /export-share, itu tetap ketat) — tapi
  // endpoint INI juga dipakai utk sekadar MELIHAT berkas milik sendiri di
  // dalam app (panel "Dokumen/Template Anda (Diunggah)" & "Berkas Resmi" di
  // preview kontrak). Draft karenanya diizinkan lewat sini: user berhak lihat
  // file yang BARU SAJA dia unggah sendiri walau belum diajukan approval —
  // yang tetap diblokir cuma status "belum jelas sama sekali" (mis. hasil
  // impor data lama tanpa status valid), bukan Draft yang wajar.
  if (!["Draft", "ApprovedInternal", "ReviewEksternal", "FinalReview", "FullyApproved", "Arsip", "Distribusi", "Aktif", "TidakAktif", "Archived", "Terminated"].includes(contract.status)) {
    return res.status(403).json({ error: "Dokumen belum bisa diunduh — selesaikan approval matriks terlebih dahulu." });
  }

  let loaded: ContractFileForView;
  try {
    loaded = await loadContractFileForView(contract);
  } catch (err: any) {
    return res.status(err?.status || 500).json({ error: err?.message || "Gagal membaca berkas." });
  }
  // Cetak untuk TTD basah (?print=1): berkas Word dibuat SALINAN BERSIH — semua perubahan diterima, komentar &
  // daftar penulis dibuang — lalu dikonversi ke PDF. Berkas master (Track Changes + komentar) TIDAK diubah.
  if (!loaded.isPdf && req.query.print === "1" && sniffFormat(loaded.buf, loaded.fileName) === "docx") {
    const clean = await buildExternalCopy(loaded.buf);
    const base = loaded.fileName.replace(/\.docx?$/i, "");
    try {
      const pdf = await convertedPdfFor(clean);
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Cache-Control", "private, no-store");
      res.setHeader("Content-Disposition", contentDisposition(req.query.download === "1" ? "attachment" : "inline", `${base} (final).pdf`));
      return res.send(pdf);
    } catch (err) {
      logger.warn({ err, contractId: contract.id }, "Konversi PDF gagal — mengirim Word bersih");
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      res.setHeader("Cache-Control", "private, no-store");
      res.setHeader("Content-Disposition", contentDisposition("attachment", `${base} (final).docx`));
      return res.send(clean);
    }
  }
  // Berkas non-PDF (Word/gambar) disajikan apa adanya dgn mime aslinya.
  if (!loaded.isPdf) {
    res.setHeader("Content-Type", loaded.mime);
    res.setHeader("Content-Disposition", contentDisposition(req.query.download === "1" ? "attachment" : "inline", loaded.fileName));
    return res.send(loaded.buf);
  }

  try {
    const cleanBuf = loaded.buf;

    // Watermark kontrak OPSIONAL — default MATI (tidak mandatory utk kontrak &
    // karyawan). Kalau setelan mati, sajikan PDF BERSIH apa adanya. DCS punya
    // watermark wajib sendiri (modul DCS), tak dipengaruhi setelan ini.
    const wmSettings = withSettingsDefaults(rawSettingsFor(db, tenantOf(req)));
    if (!wmSettings.contractWatermark) {
      pushAudit(db, req, {
        contractId: contract.id, contractNumber: contract.contractNumber,
        action: "View PDF",
        details: `${req.user!.name} membuka PDF kontrak "${contract.title}" [status: ${contract.status}] — watermark nonaktif (opsi).`,
      });
      saveDB(db);
      const safeName = contract.contractNumber.replace(/\//g, "-");
      const disp = req.query.download === "1" ? "attachment" : "inline";
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Length", cleanBuf.length);
      res.setHeader("Content-Disposition", `${disp}; filename="${safeName}-${contract.status}.pdf"`);
      return res.send(cleanBuf);
    }

    const userName = req.user!.name;
    const stamped = await stampContractWatermark(cleanBuf, contract, userName);

    // Catat audit trail bahwa dokumen dilihat
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: "View PDF (Watermarked)",
      details: `${userName} membuka PDF kontrak "${contract.title}" [status: ${contract.status}] dengan watermark ${isInForce(contract.status) ? "CONTROLLED" : "UNCONTROLLED"}.`,
    });
    saveDB(db);

    const safeFileName = contract.contractNumber.replace(/\//g, "-");
    const disposition = req.query.download === "1" ? "attachment" : "inline";
    res.setHeader("Content-Type", "application/pdf");
    res.setHeader("Content-Length", stamped.length);
    res.setHeader("Content-Disposition", `${disposition}; filename="${safeFileName}-${contract.status}.pdf"`);
    res.send(stamped);
  } catch (err: any) {
    logger.error({ err, contractId: contract.id }, "Watermark PDF gagal");
    res.status(500).json({ error: "Gagal memproses watermark PDF: " + (err?.message || "unknown error") });
  }
});

// PUBLIK (tanpa login) — link rilis eksternal. Dibuka pihak luar dari link
// yang disalin Legal/Admin; langsung menampilkan PDF resmi kontrak di browser
// (sama dgn /view-pdf internal). Rate-limited via apiLimiter (/api/).
// Hanya berlaku selama kontrak berstatus Aktif.
function releaseLinkErrorPage(res: express.Response, status: number, title: string, message: string) {
  const esc = (t: string) => t.replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]!));
  res.status(status).type("html").send(`<!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(title)}</title></head><body style="font-family:system-ui,sans-serif;background:#f4f6fb;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;padding:16px"><div style="background:#fff;border-radius:20px;padding:32px;max-width:420px;text-align:center;box-shadow:0 10px 30px rgba(15,23,42,.08)"><h1 style="font-size:18px;margin:0 0 8px;color:#0f172a">${esc(title)}</h1><p style="font-size:14px;color:#64748b;margin:0;line-height:1.5">${esc(message)}</p></div></body></html>`);
}

const reviewCodeProof = (token: string, code: string) =>
  createHmac("sha256", process.env.JWT_SECRET || "dev-only-insecure-secret-change-me").update(`${token}:${code}`).digest("hex");
const releaseCookieName = (token: string) => `rlc_${String(token).slice(0, 12)}`;
function releaseCodePage(res: express.Response, token: string) {
  res.status(401).type("html").send(`<!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Masukkan Kode Akses</title></head><body style="font-family:system-ui,sans-serif;background:#f4f6fb;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;padding:16px"><form id="f" style="background:#fff;border-radius:20px;padding:32px;max-width:380px;width:100%;text-align:center;box-shadow:0 10px 30px rgba(15,23,42,.08)"><h1 style="font-size:18px;margin:0 0 8px;color:#0f172a">Masukkan Kode Akses</h1><p style="font-size:13px;color:#64748b;margin:0 0 16px;line-height:1.5">Dokumen ini dilindungi. Masukkan kode yang dikirim oleh tim Legal.</p><input id="c" autocomplete="off" autofocus style="width:100%;box-sizing:border-box;padding:12px;border:1px solid #cbd5e1;border-radius:12px;font-size:18px;letter-spacing:4px;text-align:center"><p id="e" style="color:#e11d48;font-size:12px;min-height:16px;margin:8px 0"></p><button style="width:100%;padding:12px;border:0;border-radius:999px;background:#635BFF;color:#fff;font-weight:700;cursor:pointer">Buka Dokumen</button></form><script>document.getElementById("f").onsubmit=async function(ev){ev.preventDefault();var r=await fetch("/api/public/release/${token}/unlock",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({code:document.getElementById("c").value})});var d=await r.json().catch(function(){return{}});if(r.ok)location.reload();else document.getElementById("e").textContent=d.error||"Gagal"}</script></body></html>`);
}
app.post("/api/public/release/:token/unlock", rateLimit({ windowMs: 10 * 60 * 1000, max: 20, standardHeaders: true, legacyHeaders: false, message: { error: "Terlalu banyak percobaan kode. Coba lagi beberapa menit lagi." } }), (req, res) => {
  const token = String(req.params.token || "");
  const contract = token ? (loadDB().contracts as Contract[]).find((c) => c.releaseShareToken === token) : undefined;
  if (!contract || !contract.releaseAccessCode) return res.status(404).json({ error: "Link tidak valid." });
  if (contract.releaseCodeExpiresAt && new Date(contract.releaseCodeExpiresAt) < new Date()) return res.status(403).json({ error: "Kode akses sudah kedaluwarsa. Minta kode baru ke tim Legal." });
  const a = Buffer.from(String(req.body?.code || "").trim().toLowerCase()), b = Buffer.from(contract.releaseAccessCode.toLowerCase());
  if (a.length !== b.length || !timingSafeEqual(a, b)) return res.status(401).json({ error: "Kode salah." });
  const maxAge = contract.releaseCodeExpiresAt ? Math.max(1000, new Date(contract.releaseCodeExpiresAt).getTime() - Date.now()) : 30 * 86400000;
  res.cookie(releaseCookieName(token), reviewCodeProof("rel:" + token, contract.releaseAccessCode), { httpOnly: true, sameSite: "lax", secure: req.secure, maxAge, path: `/api/public/release/${token}` });
  res.json({ success: true });
});

app.get("/api/public/release/:token", async (req, res) => {
  const token = String(req.params.token || "");
  const db = loadDB();
  const contract = token ? (db.contracts as Contract[]).find((c) => c.releaseShareToken === token) : undefined;
  if (!contract) return releaseLinkErrorPage(res, 404, "Link tidak valid", "Link dokumen ini tidak ditemukan atau sudah tidak berlaku.");
  if (!isInForce(contract.status)) {
    return releaseLinkErrorPage(res, 410, "Dokumen tidak lagi berlaku", "Kontrak ini sudah tidak berstatus aktif, sehingga link publiknya dinonaktifkan.");
  }
  if (!contract.releaseAccessCode) return releaseLinkErrorPage(res, 403, "Kode akses belum diterbitkan", "Minta tim Legal membuat ulang link rilis untuk mendapatkan kode akses.");
  if (contract.releaseCodeExpiresAt && new Date(contract.releaseCodeExpiresAt) < new Date()) {
    return releaseLinkErrorPage(res, 403, "Kode akses kedaluwarsa", "Kode akses dokumen ini sudah tidak berlaku. Minta kode baru ke tim Legal.");
  }
  {
    const got = String((req as any).cookies?.[releaseCookieName(token)] || "");
    const want = reviewCodeProof("rel:" + token, contract.releaseAccessCode);
    if (!(got.length === want.length && timingSafeEqual(Buffer.from(got), Buffer.from(want)))) return releaseCodePage(res, token);
  }
  try {
    const loaded = await loadContractFileForView(contract);
    let buf = loaded.isPdf ? loaded.buf : await externalFacingBuffer(loaded.buf, loaded.mime);
    if (loaded.isPdf && withSettingsDefaults(rawSettingsFor(db, contract.tenantId)).contractWatermark) {
      buf = await stampContractWatermark(buf, contract, "Pihak Eksternal (link publik)");
    }
    db.audits.unshift({
      id: "aud-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
      tenantId: contract.tenantId,
      userId: "external", userName: "Pihak Eksternal", userRole: "external",
      timestamp: new Date().toISOString(),
      ipAddress: req.ip || "127.0.0.1",
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: "View PDF (Link Rilis Eksternal)",
      details: `PDF kontrak "${contract.title}" dibuka lewat link rilis eksternal.`,
    });
    saveDB(db);
    res.setHeader("Content-Type", loaded.mime);
    res.setHeader("Content-Length", buf.length);
    res.setHeader("Cache-Control", "private, no-store");
    res.setHeader("X-Robots-Tag", "noindex, nofollow");
    res.setHeader("Content-Disposition", contentDisposition(req.query.download === "1" ? "attachment" : "inline", loaded.fileName));
    res.send(buf);
  } catch (err: any) {
    logger.error({ err, contractId: contract.id }, "Gagal menyajikan PDF link rilis eksternal");
    releaseLinkErrorPage(res, err?.status || 500, "Dokumen belum tersedia", err?.message || "Gagal membuka dokumen.");
  }
});

// 6c. EXPORT PDF UNTUK DIBAGIKAN (email / WA) — penerima bisa unduh, print,
// lalu tanda tangan basah. Frontend meng-generate PDF dari preview kontrak
// dan mengunggahnya ke sini; untuk dokumen upload (masterPdfUrl) file yang
// sudah ada dipakai langsung tanpa generate ulang.
app.post("/api/contracts/:id/export-share", requireAuth, upload.single("file"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  // Sebelum approval matrix selesai, dokumen tidak boleh diunduh/dibagikan sama sekali.
  if (!["FullyApproved", "Arsip", "Distribusi", "Aktif", "TidakAktif", "Archived", "Terminated"].includes(contract.status)) {
    return res.status(400).json({ error: "Dokumen belum bisa diunduh — selesaikan approval matriks terlebih dahulu." });
  }

  let fileUrl: string;
  if (req.file) {
    const stored = await storeFile(req.file.buffer, uploadFileKey(req.file.originalname), req.file.mimetype);
    fileUrl = stored.url;
    contract.exportedPdfUrl = fileUrl;
    contract.exportedPdfKey = stored.key; // untuk fetch ulang server-side (lampiran email)
  } else if (resolveDocumentSource(contract) === "upload" && !contract.activationProofKey && contract.currentDocument) {
    // Upload Dokumen: bagikan versi dokumen TERKINI dari workspace, bukan
    // original (masterPdfUrl) yang mungkin sudah direvisi.
    fileUrl = contract.currentDocument.url;
  } else if (contract.masterPdfUrl) {
    fileUrl = contract.masterPdfUrl;
  } else {
    return res.status(400).json({ error: "Tidak ada berkas PDF: unggah hasil export atau pastikan kontrak punya dokumen upload" });
  }

  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Export & Share PDF",
    details: `Menyiapkan tautan PDF kontrak untuk dibagikan (print & TTD basah): ${fileUrl}`,
  });
  saveDB(db);

  // fileUrl is already absolute when it came from cloud storage — only a
  // local /uploads/... path needs the app's own base URL prefixed onto it.
  const absoluteUrl = fileUrl.startsWith("/") ? `${shareBaseUrl(req)}${fileUrl}` : fileUrl;
  res.json({ success: true, url: fileUrl, absoluteUrl });
});

// Send a previously-generated share link by email. Scoped to a contract the
// caller already owns and to a fixed template (not free-form content), so an
// authenticated user can't turn this into an open relay for arbitrary email.
app.post("/api/contracts/:id/export-share/email", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });

  const to = String(req.body.email || "");
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(to)) {
    return res.status(400).json({ error: "Alamat email tidak valid." });
  }
  const url = contract.exportedPdfUrl || contract.masterPdfUrl;
  if (!url) return res.status(400).json({ error: "Belum ada dokumen PDF untuk kontrak ini." });
  const absoluteUrl = url.startsWith("http") ? url : `${shareBaseUrl(req)}${url}`;

  if (!isEmailConfigured()) {
    return res.status(503).json({ error: "SMTP belum dikonfigurasi di server. Gunakan tautan manual (mailto/WA) sebagai gantinya." });
  }

  // Lampirkan PDF-nya langsung bila berkasnya bisa diambil dari storage —
  // penerima tidak wajib klik tautan. Gagal fetch (mis. berkas legacy tanpa
  // key tersimpan) bukan alasan menggagalkan email: fallback link-only.
  // Fallback basename(url) aman selama uploadFileKey() menghasilkan key flat
  // tanpa segmen path.
  let attachments: { filename: string; content: Buffer; contentType: string }[] | undefined;
  try {
    const key = contract.exportedPdfKey || path.basename(new URL(absoluteUrl).pathname);
    const buf = await fetchFile(key);
    if (buf.length <= 10 * 1024 * 1024) {
      attachments = [{ filename: `Kontrak_${contract.contractNumber.replace(/\//g, "-")}.pdf`, content: buf, contentType: "application/pdf" }];
    }
  } catch (err) {
    logger.warn({ err, contractId: contract.id }, "PDF attachment fetch failed — sending link-only email");
  }

  const result = await sendEmail({
    to,
    subject: `Dokumen Kontrak untuk Ditandatangani: ${contract.contractNumber}`,
    html: emailTemplate({
      title: "Dokumen Kontrak Siap Ditandatangani",
      bodyHtml: `<p>Silakan unduh, cetak, dan tandatangani dokumen kontrak berikut:</p>
        <p><b>${contract.title}</b><br/>No. ${contract.contractNumber}</p>
        ${attachments ? "<p>Dokumen PDF terlampir pada email ini; tautan unduh juga tersedia di bawah.</p>" : ""}
        <p>Setelah ditandatangani, mohon kirimkan kembali hasil scan dokumen kepada kami.</p>`,
      ctaLabel: "Unduh Dokumen PDF",
      ctaUrl: absoluteUrl,
    }),
    attachments,
  });

  if (result.sent) {
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: "Email PDF Kontrak",
      details: `Mengirim tautan dokumen PDF via email ke ${to}`,
    });
    saveDB(db);
  }

  res.json({ success: result.sent, error: result.error });
});

// 6d. OCR DOKUMEN HARDCOPY/SCAN — membaca berkas (PDF/JPG/PNG) lewat Gemini
// vision dan menyimpan teksnya di contract.ocrText (dipakai pencarian &
// Compare). Pasal kontrak HANYA diisi/ditimpa bila isinya memang boleh diubah
// (lihat ocrCanWriteClauses) — selain itu OCR cuma mengisi ocrText.
//
// Prinsip: bila pembacaan gagal (API key belum diisi, AI error/kuota, balasan
// tidak bisa diurai, dokumen kosong) endpoint MEMBALAS ERROR dan TIDAK
// mengubah data apa pun. Dulu kegagalan disimpan sebagai "hasil OCR simulasi"
// (teks & pasal placeholder): ocrText yang sudah bagus tertimpa, dan bila
// pasal ikut ditimpa pasal asli diganti pasal palsu tanpa cadangan.
const ocrLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 20,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Terlalu banyak permintaan OCR. Coba lagi dalam beberapa menit." },
});

// Isi prompt TIDAK diubah dari versi sebelumnya (sudah teruji dengan Gemini).
const OCR_PROMPT = `Lakukan OCR penuh pada dokumen kontrak ini, lalu strukturkan menjadi pasal-pasal.
            Balas JSON: { "fullText": "seluruh teks dokumen", "clauses": [ { "title": "Judul Pasal", "content": "Isi pasal" } ] }.
            Jika dokumen tidak memiliki struktur pasal, bagi ke bagian-bagian logis dengan judul deskriptif.`;

type OcrClause = { title: string; content: string };

// Pasal kontrak hanya boleh diisi/ditimpa OCR bila isinya boleh diubah:
// dokumen disusun di sistem (isi dokumen Upload ADALAH berkasnya, bukan pasal),
// berstatus Draft, dan — saat revisi — oleh sisi pembuat/pengaju. Sama dengan
// isContractEditable di App.tsx dan aturan canEditContent di PUT /api/contracts/:id.
function ocrCanWriteClauses(c: Contract, user: { id: string; role: string }): boolean {
  return resolveDocumentSource(c) === "template"
    && c.status === "Draft"
    && (!c.revisionStage || isDocumentOwnerSide(c, user));
}

// Ambil berkas yang akan di-OCR dari penyimpanan — lokal ATAU cloud (S3/R2).
// Kontrak Upload yang belum diaktivasi memakai versi dokumen terkini; selain
// itu memakai masterPdfUrl (berkas upload / bukti TTD basah). Dulu berkas
// hanya dicari di disk lokal, sehingga OCR selalu gagal bila cloud storage aktif.
async function loadOcrSourceFile(contract: Contract): Promise<{ buf: Buffer; fileName: string; key?: string }> {
  const fail = (status: number, message: string) => Object.assign(new Error(message), { status });
  const useWorkingDocument = resolveDocumentSource(contract) === "upload" && !contract.activationProofKey;
  const ref = useWorkingDocument
    ? (contract.currentDocument || contract.originalDocument || legacyDocumentRef(contract))
    : undefined;
  if (ref) return { buf: await readStoredDocument(ref, uploadDir), fileName: ref.fileName, key: ref.key };
  const url = contract.masterPdfUrl;
  if (!url) throw fail(400, "Kontrak ini tidak memiliki dokumen upload untuk di-OCR");
  const fileName = path.basename(url.split("?")[0]);
  const key = contract.activationProofKey || fileName;
  return { buf: await readStoredDocument({ key, url } as StoredDocumentRef, uploadDir), fileName, key };
}

// Rapikan balasan Gemini menjadi { fullText, clauses } yang pasti bertipe benar,
// atau null bila tidak ada teks sama sekali. Menerima objek { fullText, clauses }
// maupun array pasal di level atas.
function normalizeOcrPayload(raw: any): { fullText: string; clauses: OcrClause[] } | null {
  const rawClauses: any[] = Array.isArray(raw) ? raw : Array.isArray(raw?.clauses) ? raw.clauses : [];
  const clauses: OcrClause[] = [];
  for (const c of rawClauses) {
    const title = typeof c?.title === "string" ? c.title.trim() : "";
    const content = typeof c?.content === "string" ? c.content.trim() : "";
    if (!title && !content) continue;
    clauses.push({ title: title || "Bagian Dokumen", content });
  }
  let fullText = !Array.isArray(raw) && typeof raw?.fullText === "string" ? raw.fullText.trim() : "";
  if (!fullText && clauses.length > 0) fullText = clauses.map((c) => `${c.title}\n${c.content}`.trim()).join("\n\n");
  if (!fullText) return null;
  // Ada teks tetapi tanpa pasal → jadikan satu bagian utuh (jangan sampai pasal jadi kosong).
  if (clauses.length === 0) clauses.push({ title: "Isi Dokumen", content: fullText });
  return { fullText, clauses };
}

app.post("/api/contracts/:id/ocr", requireAuth, requirePerm("contract.edit"), ocrLimiter, async (req: AuthedRequest, res) => {
  const contract0 = findOwnedContract(loadDB(), req, req.params.id);
  if (!contract0) return res.status(404).json({ error: "Contract not found" });
  if (!contract0.masterPdfUrl) {
    return res.status(400).json({ error: "Kontrak ini tidak memiliki dokumen upload untuk di-OCR" });
  }
  // Hanya boolean true yang dianggap permintaan menimpa pasal.
  const wantOverwrite = req.body?.overwrite === true;
  if (wantOverwrite && !ocrCanWriteClauses(contract0, req.user!)) {
    return res.status(409).json({ error: "Pasal hanya bisa ditimpa hasil OCR pada dokumen yang disusun di sistem dan masih berstatus Draft. Jalankan OCR tanpa menimpa pasal untuk hanya mengambil teksnya." });
  }
  if (!isGeminiConfigured()) {
    return res.status(503).json({ error: "OCR belum tersedia — GEMINI_API_KEY belum dikonfigurasi di server. Hubungi admin. Tidak ada data yang diubah." });
  }

  let source: { buf: Buffer; fileName: string; key?: string };
  try {
    source = await loadOcrSourceFile(contract0);
  } catch (err: any) {
    logger.warn({ err, contractId: contract0.id }, "OCR: gagal membaca berkas dokumen");
    const known = typeof err?.status === "number";
    return res.status(known ? err.status : 502).json({
      error: known ? String(err.message) : "Gagal mengambil berkas dari penyimpanan. Coba lagi beberapa saat lagi.",
    });
  }

  const format = sniffFormat(source.buf, source.fileName);
  if (format !== "pdf" && format !== "image") {
    const isWord = format === "docx" || format === "doc";
    return res.status(415).json({
      error: isWord
        ? "OCR hanya untuk berkas PDF, JPG, atau PNG. Dokumen Word sudah berupa teks — tidak perlu di-OCR."
        : "Format berkas tidak dikenali. OCR hanya mendukung PDF, JPG, atau PNG.",
    });
  }
  const mime = format === "pdf" ? "application/pdf" : source.buf[0] === 0x89 ? "image/png" : "image/jpeg";
  // Berkas dikirim inline (base64, +33%) — batas request Gemini ±20 MB.
  if (source.buf.length > 14 * 1024 * 1024) {
    return res.status(413).json({ error: "Berkas terlalu besar untuk OCR (maks. ±14 MB). Kompres atau pecah berkas lalu coba lagi." });
  }

  let aiText: string | undefined;
  let aiFinishReason = "";
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: [
        { inlineData: { mimeType: mime, data: source.buf.toString("base64") } },
        { text: OCR_PROMPT },
      ],
      config: { responseMimeType: "application/json" },
    });
    aiText = response.text;
    aiFinishReason = String(response.candidates?.[0]?.finishReason || "");
  } catch (err) {
    logger.warn({ err, contractId: contract0.id }, "Gemini OCR failed");
    return aiErrorResponse(res, err, "OCR gagal membaca dokumen. Tidak ada data yang diubah. Coba lagi beberapa saat lagi.");
  }

  let payload: { fullText: string; clauses: OcrClause[] } | null;
  try {
    payload = normalizeOcrPayload(parseAiJson(aiText));
  } catch (err) {
    logger.warn({ err, finishReason: aiFinishReason, contractId: contract0.id }, "OCR: balasan AI tidak bisa diurai");
    return res.status(502).json({
      error: aiFinishReason === "MAX_TOKENS"
        ? "Dokumen terlalu panjang untuk dibaca sekaligus — hasil AI terpotong. Tidak ada data yang diubah. Pecah dokumen menjadi beberapa berkas lalu coba lagi."
        : "Hasil pembacaan AI tidak bisa diurai. Tidak ada data yang diubah. Coba jalankan OCR sekali lagi.",
    });
  }
  if (!payload) {
    logger.warn({ finishReason: aiFinishReason, contractId: contract0.id }, "OCR: AI tidak mengembalikan teks");
    return res.status(422).json({ error: "Tidak ada teks yang terbaca dari dokumen ini (kosong, buram, atau bukan dokumen teks). Tidak ada data yang diubah." });
  }

  // Bila yang di-OCR adalah berkas BERTANDA TANGAN kontrak ini, hasilnya sekaligus dipakai Bandingkan dengan Dokumen
  // (contract.signedText) — supaya kontrak yang sudah di-OCR tidak lagi tertulis "Belum di-OCR". Gagal menyimpan
  // tidak menggagalkan OCR.
  const signedKeyAtOcr = signedSourceKeyOf(contract0);
  let signedTextFromOcr: SignedTextRef | null = null;
  if (signedKeyAtOcr && source.key === signedKeyAtOcr) {
    try {
      const text = reflowPdfText(payload.fullText).join("\n");
      if (text) {
        const stored = await storeFile(Buffer.from(text, "utf8"), uploadFileKey("teks-ttd.txt"), "text/plain");
        signedTextFromOcr = { key: stored.key, url: stored.url, sourceKey: signedKeyAtOcr, method: "ocr", at: new Date().toISOString(), chars: text.length };
      }
    } catch (err) {
      logger.warn({ err, contractId: contract0.id }, "OCR: gagal menyimpan teks berkas bertanda tangan");
    }
  }

  // Panggilan AI bisa memakan puluhan detik — ambil ulang kontrak & periksa
  // status TERBARU sebelum menulis (mungkin sudah diajukan/dikunci/dihapus).
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const canWriteClauses = ocrCanWriteClauses(contract, req.user!);
  if (wantOverwrite && !canWriteClauses) {
    return res.status(409).json({ error: "Status dokumen berubah selama OCR berjalan, pasal tidak ditimpa dan tidak ada data yang diubah. Muat ulang halaman lalu coba lagi." });
  }
  const hadClauses = (contract.clauses || []).length > 0;
  // Pasal hanya ditulis bila diizinkan DAN (diminta menimpa ATAU pasal masih kosong).
  const writeClauses = canWriteClauses && (wantOverwrite || !hadClauses);

  if (writeClauses) {
    if (hadClauses) {
      // Cadangkan pasal lama ke Riwayat Versi sebelum ditimpa (pola yang sama
      // dengan PUT /api/contracts/:id) supaya bisa dipulihkan.
      const verNo = (db.versions as ContractVersion[]).filter((v) => v.contractId === contract.id && v.kind !== "document").length + 1;
      (db.versions as ContractVersion[]).push({
        id: "ver-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6) + "-ocr",
        tenantId: contract.tenantId,
        contractId: contract.id,
        version: verNo,
        title: contract.title,
        variables: contract.variables,
        clauses: contract.clauses,
        updatedAt: contract.updatedAt,
        updatedBy: req.user!.name,
        comment: "Cadangan otomatis — pasal ditimpa hasil OCR",
      });
    }
    contract.clauses = payload.clauses.map((c, i) => ({
      id: `ocr-cls-${Date.now()}-${i}`,
      title: c.title,
      content: c.content,
      order: i + 1,
    }));
    // Pasal lama diganti total (id-nya juga berubah) → terjemahan EN yang
    // menempel di pasal SEBELUMNYA sudah tidak berpadanan dengan teks sumber
    // yang baru. Jangan biarkan pasal baru diam-diam tampil dengan
    // terjemahan basi (salah/menyesatkan) — bersihkan, paksa terjemahan
    // ulang saat toggle EN/ID+EN dipilih lagi (lihat handleSetDocumentLanguage).
    if (contract.preambleEn || contract.translationUpdatedAt) {
      contract.preambleEn = undefined;
      contract.preambleEnOriginal = undefined;
      contract.translationUpdatedAt = undefined;
      contract.translationSimulated = undefined;
      contract.translationWarnings = undefined;
      if (contract.documentLanguage && contract.documentLanguage !== "id") contract.documentLanguage = "id";
    }
  }
  contract.ocrText = payload.fullText;
  if (signedTextFromOcr && signedSourceKeyOf(contract) === signedTextFromOcr.sourceKey) contract.signedText = signedTextFromOcr;
  contract.ocrSimulated = false;
  contract.updatedAt = new Date().toISOString();

  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "OCR Dokumen",
    details: `Membaca dokumen "${source.fileName}" via Gemini OCR (${payload.fullText.length} karakter). ${
      writeClauses
        ? `Pasal ${hadClauses ? "ditimpa (versi lama dicadangkan di Riwayat Versi)" : "diisi"}: ${contract.clauses.length} pasal.`
        : "Pasal tidak diubah — hanya teks OCR yang disimpan."
    }`,
  });
  saveDB(db);

  res.json({ success: true, contract, clausesUpdated: writeClauses });
});

// 7. VERSION CONTROL COMPARISON & HISTORI
app.get("/api/contracts/:id/versions", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const versions = (db.versions as ContractVersion[]).filter((v) => v.contractId === contract.id);
  res.json(versions);
});


// 7b. DOCUMENT WORKSPACE (documentSource "upload")
//
// Berkas yang diunggah user adalah dokumen kontrak UTAMA. Endpoint di bawah
// menyajikan berkas asli/versi apa adanya (layout 100% asli), dan menyimpan
// hasil edit workspace sebagai VERSI BARU — original (versi 0) tidak pernah
// ditimpa. Kontrak "template" tidak memakai endpoint ini sama sekali.
const DOC_VIEW_STATUSES = ["Draft", "OnReview", "ApprovedInternal", "ReviewEksternal", "FinalReview", "FullyApproved", "Arsip", "Distribusi", "Aktif", "TidakAktif", "Archived", "Terminated"];
const DOC_DOWNLOAD_STATUSES = ["FullyApproved", "Arsip", "Distribusi", "Aktif", "TidakAktif", "Archived", "Terminated"];

function uploadedDocumentVersions(db: any, contract: Contract): ContractVersion[] {
  const list = documentVersionsOf(db.versions as ContractVersion[], contract.id);
  if (list.length > 0) return list;
  // Kontrak upload lama (sebelum versioning dokumen): original = masterPdfUrl.
  const legacy = contract.originalDocument || legacyDocumentRef(contract);
  if (!legacy) return [];
  return [{
    id: `legacy-${contract.id}`, tenantId: contract.tenantId, contractId: contract.id, version: 0,
    title: contract.title, variables: {}, clauses: [], updatedAt: legacy.uploadedAt, updatedBy: "",
    comment: "Dokumen asli (data lama)", kind: "document", isOriginal: true, file: legacy, editMethod: "original",
  }];
}

function currentDocumentVersionNumber(contract: Contract, versions: ContractVersion[]): number {
  if (typeof contract.currentDocumentVersion === "number") return contract.currentDocumentVersion;
  return versions.length ? versions[versions.length - 1].version : 0;
}

// Berkas versi AKTIF utk Mode Tinjau / review eksternal. Kontrak upload
// menyimpan clauses: [] (isinya BERKAS), jadi review menampilkan berkas asli
// apa adanya (baca-saja) — bukan narasi/pasal template, bukan teks hasil ekstrak.
// .doc lama ditampilkan lewat konversi ke .docx (bila LibreOffice tersedia).
type ReviewViewFormat = "pdf" | "docx" | "image" | "unsupported";
function currentUploadedFileForReview(db: any, contract: Contract): {
  ref: StoredDocumentRef; version: number; viewFormat: ReviewViewFormat; asDocx: boolean;
} | null {
  const versions = uploadedDocumentVersions(db, contract);
  const cur = currentDocumentVersionNumber(contract, versions);
  const ver = versions.find((v) => v.version === cur) || versions[versions.length - 1];
  if (!ver?.file) return null;
  const f = String(ver.file.format);
  let viewFormat: ReviewViewFormat = "unsupported";
  let asDocx = false;
  if (f === "pdf") viewFormat = "pdf";
  else if (f === "docx") viewFormat = "docx";
  else if (f === "image") viewFormat = "image";
  else if (f === "doc" && isOfficeConverterAvailable()) { viewFormat = "docx"; asDocx = true; }
  return { ref: ver.file, version: ver.version, viewFormat, asDocx };
}

app.get("/api/contracts/:id/document-versions", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const versions = uploadedDocumentVersions(db, contract);
  res.json({
    documentSource: resolveDocumentSource(contract),
    currentVersion: currentDocumentVersionNumber(contract, versions),
    versions,
    // officeToPdf: unduh .docx sbg PDF SELALU bisa (fallback mammoth+pdf-lib
    // kalau LibreOffice belum ada). officeToPdfExact: true = hasilnya persis
    // tata letak asli (LibreOffice), false = teks polos (fallback, tanpa
    // tabel/gambar/format) — dipakai utk pesan info di pop-up unduhan.
    capabilities: { onlyOffice: onlyOfficeSettings().enabled, docConversion: isOfficeConverterAvailable(), pdfTextEdit: true, pdfToWord: true, officeToPdf: true, officeToPdfExact: isOfficeConverterAvailable() },
  });
});

// ?version=<n>|original|current (default current), ?download=1 utk unduh.
app.get("/api/contracts/:id/document", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (resolveDocumentSource(contract) !== "upload") {
    return res.status(409).json({ error: "Kontrak ini dibuat dari template — tidak punya berkas dokumen upload." });
  }
  if (!DOC_VIEW_STATUSES.includes(contract.status)) {
    return res.status(403).json({ error: "Dokumen belum bisa dibuka." });
  }
  const download = req.query.download === "1";
  // Kebijakan yang sama dengan Export/Kirim PDF: sebelum approval matriks
  // selesai, dokumen boleh DILIHAT di dalam sistem tapi tidak diunduh.
  if (download && !DOC_DOWNLOAD_STATUSES.includes(contract.status)) {
    return res.status(403).json({ error: "Dokumen belum bisa diunduh — selesaikan approval matriks terlebih dahulu." });
  }
  const versions = uploadedDocumentVersions(db, contract);
  const q = String(req.query.version ?? "current");
  const wanted = q === "original" ? 0 : q === "current" ? currentDocumentVersionNumber(contract, versions) : Number(q);
  const ver = versions.find((v) => v.version === wanted);
  if (!ver?.file) return res.status(404).json({ error: `Versi dokumen ${q} tidak ditemukan.` });
  // ?source=1 : berkas yang diunggah user utk versi hasil konversi (.doc asli).
  const fileRef = req.query.source === "1" && ver.sourceFile ? ver.sourceFile : ver.file;

  try {
    let buf = await readStoredDocument(fileRef, uploadDir);
    // ?as=docx : pratinjau .doc lewat konversi (tidak membuat versi baru).
    if (req.query.as === "docx" && fileRef.format === "doc") {
      const out = await convertedDocxFor(buf);
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      res.setHeader("Cache-Control", "private, no-store");
      res.setHeader("X-Converted-From", "doc");
      return res.send(out);
    }
    // ?format=pdf (bersama download=1) : unduh versi .docx yang sedang aktif
    // sebagai PDF hasil konversi LibreOffice. TIDAK membuat versi baru & TIDAK
    // mengubah berkas .docx yang tersimpan — murni format unduhan yang dipilih
    // pengguna di pop-up "Download". Hanya berlaku utk sumber .docx; format
    // lain (pdf/doc/image) mengabaikan parameter ini dan lanjut ke unduhan
    // biasa di bawah, supaya perilaku lama tidak berubah.
    if (download && req.query.format === "pdf" && fileRef.format === "docx") {
      let pdfBuf: Buffer;
      try {
        pdfBuf = await convertedPdfFor(buf);
      } catch (convErr: any) {
        logger.error({ err: convErr, contractId: contract.id }, "Gagal mengonversi dokumen ke PDF");
        return res.status(convErr?.status || 500).json({ error: convErr?.message || "Gagal mengonversi dokumen ke PDF." });
      }
      pushAudit(db, req, {
        contractId: contract.id, contractNumber: contract.contractNumber,
        action: "Download Document",
        details: `${req.user!.name} mengunduh dokumen "${ver.file.fileName}" (versi ${ver.version}${ver.isOriginal ? " — original" : ""}) sebagai PDF (dikonversi dari Word).`,
      });
      saveDB(db);
      const pdfName = ver.file.fileName.replace(/\.docx$/i, "") + ".pdf";
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Length", pdfBuf.length);
      res.setHeader("Cache-Control", "private, no-store");
      res.setHeader("X-Document-Version", String(ver.version));
      res.setHeader("X-Converted-To", "pdf");
      res.setHeader("Content-Disposition", contentDisposition("attachment", pdfName));
      return res.send(pdfBuf);
    }
    const wmSettings = withSettingsDefaults(rawSettingsFor(db, tenantOf(req)));
    if (download && fileRef.format === "pdf" && wmSettings.contractWatermark) {
      buf = await stampContractWatermark(buf, contract, req.user!.name);
    }
    if (download) {
      pushAudit(db, req, {
        contractId: contract.id, contractNumber: contract.contractNumber,
        action: "Download Document",
        details: `${req.user!.name} mengunduh dokumen "${ver.file.fileName}" (versi ${ver.version}${ver.isOriginal ? " — original" : ""}).`,
      });
      saveDB(db);
    }
    const outName = ver.file.fileName;
    res.setHeader("Content-Type", fileRef.mimeType);
    res.setHeader("Content-Length", buf.length);
    res.setHeader("Cache-Control", "private, no-store");
    res.setHeader("X-Document-Version", String(ver.version));
    res.setHeader("Content-Disposition", contentDisposition(download ? "attachment" : "inline", fileRef === ver.file ? outName : fileRef.fileName));
    res.send(buf);
  } catch (err: any) {
    logger.error({ err, contractId: contract.id }, "Gagal membaca berkas dokumen kontrak");
    res.status(err?.status || 500).json({ error: err?.message || "Gagal membaca berkas dokumen." });
  }
});

// ---------------------------------------------------------------------------
// ONLYOFFICE Document Server — editor .docx persis Word (lihat onlyoffice.ts).
// ---------------------------------------------------------------------------
// Kebijakan pasal (wajib/terlindungi) dari database — satu-satunya sumber yang dipercaya.
function clausePolicyMap(db: any, tenantId: string): PolicyMap {
  const out: PolicyMap = {};
  for (const c of (db.clauses || []) as any[]) {
    if (c.tenantId && c.tenantId !== tenantId) continue;
    if (c.isMandatory || c.isProtected) out[c.id] = { isMandatory: !!c.isMandatory, isProtected: !!c.isProtected };
  }
  return out;
}

const OO_FILE_TTL = 60 * 60 * 12; // 12 jam: tautan berkas & callback hidup selama sesi edit

// ---- Sinkron data sistem <-> variabel di dokumen Word (gabungan tiga arah dgn potret terakhir) ----
const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;
const formatShortDateId = (iso: string) => {
  const d = new Date(iso);
  return isNaN(d.getTime()) ? iso : d.toLocaleDateString("id-ID", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" });
};
const ID_MONTHS: Record<string, string> = { januari: "01", februari: "02", maret: "03", april: "04", mei: "05", juni: "06", juli: "07", agustus: "08", september: "09", oktober: "10", november: "11", desember: "12" };
/** "Rabu, 1 Juli 2026" / "31 Desember 2026" -> "2026-07-01"; null bila tidak terbaca. */
function parseIdDate(text: string): string | null {
  const m = /(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/.exec(text || "");
  if (!m) return null;
  const mm = ID_MONTHS[m[2].toLowerCase()];
  const d = Number(m[1]);
  if (!mm || d < 1 || d > 31) return null;
  return `${m[3]}-${mm}-${String(d).padStart(2, "0")}`;
}
/** Nilai yang SEHARUSNYA tampil di variabel dokumen, menurut data sistem saat ini. */
function desiredWordValues(db: any, c: Contract): Record<string, string> {
  const st = withSettingsDefaults(rawSettingsFor(db, c.tenantId));
  const vals: Record<string, string> = {};
  for (const [k, v] of Object.entries(c.variables || {})) {
    if (typeof v === "string") vals[k] = ISO_DATE.test(v) ? formatShortDateId(v) : v;
  }
  Object.assign(vals, {
    StartDate: c.startDate ? new Date(c.startDate).toLocaleDateString("id-ID", { weekday: "long", day: "numeric", month: "long", year: "numeric", timeZone: "UTC" }) : "",
    Party1Name: st.companyName || "[Nama perusahaan belum diisi]",
    Party1Address: c.party1Address || st.companyAddress || "[Alamat perusahaan belum diisi]",
    Party1Representative: st.companyRepresentative || "[Nama perwakilan belum diisi]",
    Party1RepTitle: st.companyRepresentativeTitle || "[Jabatan perwakilan belum diisi]",
    Party2Name: c.party2Name,
    Party2Address: c.party2Address || (c.variables as any)?.Address || "[Alamat belum diisi]",
  });
  if (c.endDate) vals.EndDate = formatShortDateId(c.endDate);
  return vals;
}

/**
 * Gabungkan data sistem dan isi dokumen. Potret terakhir (contract.wordSync) menentukan siapa yang berubah:
 *  - data sistem berubah  -> tulis ke dokumen;
 *  - isi dokumen berubah  -> bila variabel biasa (bukan tanggal/identitas), tulis balik ke data sistem.
 * Dikembalikan dokumen baru bila ada yang perlu ditulis ke dokumen.
 */
async function reconcileWordValues(db: any, c: Contract, docx: Buffer): Promise<{ docx?: Buffer; pushed: string[]; pulled: string[] }> {
  const inDoc = await listVariables(docx);
  const want = desiredWordValues(db, c);
  const snap: Record<string, string> = { ...(c.wordSync || {}) };
  const push: Record<string, string> = {};
  const pushed: string[] = [], pulled: string[] = [];
  for (const [key, docVal] of Object.entries(inDoc)) {
    const sys = want[key];
    if (sys === undefined) continue;
    if (snap[key] === undefined) { snap[key] = docVal; continue; } // pertama kali: catat saja
    if (sys !== snap[key]) {
      if (sys !== docVal) { push[key] = sys; pushed.push(key); }
      snap[key] = sys;
    } else if (docVal !== snap[key]) {
      // Isi dokumen berubah, data sistem tidak: salin balik bila bisa dibaca dengan aman.
      const identity: Record<string, () => void> = {
        Party2Name: () => { if (docVal.trim()) c.party2Name = docVal.trim(); },
        Party2Address: () => { if (docVal.trim() && !docVal.startsWith("[")) c.party2Address = docVal.trim(); },
      };
      const iso = parseIdDate(docVal);
      if (key === "StartDate" && iso) { c.startDate = iso; pulled.push(key); snap[key] = docVal; }
      else if (key === "EndDate" && iso) { c.endDate = iso; if (typeof c.variables?.EndDate === "string") (c.variables as any).EndDate = iso; pulled.push(key); snap[key] = docVal; }
      else if (identity[key]) { identity[key](); pulled.push(key); snap[key] = docVal; }
      else if (typeof c.variables?.[key] === "string" && ISO_DATE.test(c.variables[key] as string)) {
        if (iso) { (c.variables as any)[key] = iso; pulled.push(key); }
        snap[key] = docVal;
      } else if (typeof c.variables?.[key] === "string" && !(key in { StartDate: 1, EndDate: 1, Party1Name: 1, Party1Address: 1, Party1Representative: 1, Party1RepTitle: 1 })) {
        (c.variables as any)[key] = docVal; pulled.push(key); snap[key] = docVal;
      } else snap[key] = docVal; // tidak bisa dibaca aman (mis. identitas Pihak Pertama dari pengaturan): dibiarkan
    }
  }
  c.wordSync = snap;
  if (!pushed.length) return { pushed, pulled };
  const out = await setVariables(docx, push);
  return { docx: out.changed ? out.docx : undefined, pushed, pulled };
}

/** Pada draft Word: selaraskan sebelum editor dibuka. Mengembalikan true bila ada versi baru. */
async function syncWordDocument(req: AuthedRequest, contractId: string): Promise<boolean> {
  const pre = loadDB();
  const c0 = findOwnedContract(pre, req, contractId);
  if (!c0 || c0.status !== "Draft") return false;
  const vers = uploadedDocumentVersions(pre, c0);
  const curNum = currentDocumentVersionNumber(c0, vers);
  const curVer = vers.find((v) => v.version === curNum);
  if (!curVer?.file || curVer.file.format !== "docx") return false;
  const buf = await readStoredDocument(curVer.file, uploadDir);
  const work = JSON.parse(JSON.stringify(c0)) as Contract;
  const r = await reconcileWordValues(pre, work, buf);
  // Variabel di paragraf Inggris ("@en") mengikuti nilai Indonesianya (tanggal diterjemahkan).
  let outDocx = r.docx;
  const enSync = await refreshEnglishVars(outDocx ?? buf, desiredWordValues(pre, work));
  if (enSync.changed) outDocx = enSync.docx;
  let stored: Awaited<ReturnType<typeof storeFile>> | undefined;
  if (outDocx) stored = await storeFile(outDocx, `contractdoc-${c0.id.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`, DOCX_MIME);
  const db = loadDB();
  const contract = findOwnedContract(db, req, contractId);
  if (!contract || contract.status !== "Draft") return false;
  if (currentDocumentVersionNumber(contract, uploadedDocumentVersions(db, contract)) !== curNum) return false;
  contract.wordSync = work.wordSync;
  if (r.pulled.length) {
    contract.variables = { ...(contract.variables || {}), ...(work.variables || {}) };
    contract.startDate = work.startDate; contract.endDate = work.endDate;
    contract.party2Name = work.party2Name; contract.party2Address = work.party2Address;
  }
  let made = false;
  if (outDocx && stored) {
    const file = buildDocumentRef(outDocx, stored, curVer.file.fileName, "docx", req.user!.name);
    pushDocumentVersion(db, req, contract, file, { comment: `Disinkronkan dengan data sistem (${[...r.pushed, ...(enSync.changed ? ["terjemahan Inggris"] : [])].join(", ")})`, basedOnVersion: curNum, editMethod: "sync" });
    made = true;
  }
  if (made || r.pulled.length || JSON.stringify(c0.wordSync || {}) !== JSON.stringify(work.wordSync || {})) {
    if (r.pulled.length) pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Word Sync", details: `Variabel diubah di dokumen Word dan disalin ke data sistem: ${r.pulled.join(", ")}.` });
    saveDB(db);
  }
  return made;
}



// ---- Ukur halaman tanda tangan dengan render sungguhan (ONLYOFFICE -> PDF) ------------------------------------
// Salinan "tulisan sehalaman dengan TTD" pada rangkap 2 butuh tahu teks apa saja yang jatuh di halaman TTD.
// Perkiraan dari panjang teks bisa meleset, jadi dokumen dirender oleh Document Server lalu teks halaman TTD dibaca.
// Gagal/tak tersedia -> diam-diam memakai perkiraan.
const tmpDocs = new Map<string, { buf: Buffer; exp: number }>();
app.get("/api/onlyoffice/tmp/:token", (req, res) => {
  const hit = tmpDocs.get(req.params.token);
  if (!hit || hit.exp < Date.now()) return res.status(404).end();
  res.setHeader("Content-Type", DOCX_MIME);
  res.setHeader("Cache-Control", "no-store");
  res.send(hit.buf);
});

async function dsConvertToPdf(buf: Buffer): Promise<Buffer | null> {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return null;
  const token = randomBytes(24).toString("hex");
  tmpDocs.set(token, { buf, exp: Date.now() + 120_000 });
  try {
    const payload = { async: false, filetype: "docx", key: `m${Date.now()}${randomBytes(4).toString("hex")}`, outputtype: "pdf", title: "ukur.docx", url: `${oo.appUrl}/api/onlyoffice/tmp/${token}` };
    const jwtTok = signDsPayload(oo, payload);
    const r = await fetch(`${oo.internalUrl}/converter`, {
      method: "POST",
      headers: { "Content-Type": "application/json", Accept: "application/json", Authorization: `Bearer ${jwtTok}` },
      body: JSON.stringify({ ...payload, token: jwtTok }),
      signal: AbortSignal.timeout(45_000),
    });
    const j: any = await r.json().catch(() => ({}));
    if (!j?.fileUrl || j.error || !isAllowedDsDownloadUrl(oo, j.fileUrl)) { logger.warn({ resp: j }, "Konversi ONLYOFFICE ke PDF tidak berhasil"); return null; }
    const pdf = await fetch(rewriteDsUrlToInternal(oo, j.fileUrl), { signal: AbortSignal.timeout(45_000) });
    return pdf.ok ? Buffer.from(await pdf.arrayBuffer()) : null;
  } catch (err) {
    logger.warn({ err }, "Tidak bisa merender dokumen lewat ONLYOFFICE");
    return null;
  } finally {
    tmpDocs.delete(token);
    for (const [k, v] of tmpDocs) if (v.exp < Date.now()) tmpDocs.delete(k);
  }
}

async function pdfPageTexts(pdf: Buffer): Promise<string[]> {
  const { PDFParse } = await import("pdf-parse");
  const parser = new PDFParse({ data: pdf });
  try {
    const r: any = await parser.getText();
    if (Array.isArray(r?.pages) && r.pages.length) return r.pages.map((p: any) => String(p?.text || ""));
    return String(r?.text || "").split(/^\s*--\s*\d+\s+of\s+\d+\s*--\s*$/gim);
  } finally { await parser.destroy().catch(() => {}); }
}

/** Dokumen dua rangkap: segarkan salinan halaman TTD dari hasil render sungguhan (perkiraan tetap dipakai bila gagal). */
async function refreshTailExact(buf: Buffer): Promise<Buffer> {
  try {
    if (!(await hasTwoCopies(buf))) return buf;
    const pdf = await dsConvertToPdf(buf);
    if (!pdf) return buf;
    const text = signaturePageText(await pdfPageTexts(pdf));
    if (text === null) return buf;
    return await refreshRangkapTail(buf, text);
  } catch (err) {
    logger.warn({ err }, "Salinan rangkap 2 memakai perkiraan (render tidak tersedia)");
    return buf;
  }
}

// Plugin "Sisipkan Pasal": daftar pasal Library Klausul (bentuk ringkas) + nilai variabel kontrak. Token tautan, bukan cookie.
const OO_PLUGIN_GUID = "asc.{9F4C7A52-3E1B-4B7D-8C6A-2D5E7A1B0C33}";
app.options("/api/onlyoffice/plugin/clauses/:id", (_req, res) => {
  res.setHeader("Access-Control-Allow-Origin", "*"); res.setHeader("Access-Control-Allow-Headers", "content-type"); res.status(204).end();
});
app.get("/api/onlyoffice/plugin/clauses/:id", (req, res) => {
  res.setHeader("Access-Control-Allow-Origin", "*");
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.status(404).end();
  const claims = verifyLink(oo, req.query.t, "plugin", req.params.id);
  if (!claims) return res.status(401).json({ error: "Tautan tidak valid atau kedaluwarsa." });
  const db = loadDB();
  const contract = (db.contracts as Contract[]).find((c) => c.id === claims.contractId && c.tenantId === claims.tenantId);
  if (!contract) return res.status(404).end();
  const clauses = scoped(db.clauses as Clause[], claims.tenantId).map((c) => ({
    id: c.id, title: c.title, category: c.category, mandatory: !!c.isMandatory, protected: !!c.isProtected,
    blocks: clauseToPluginBlocks(c.content),
  }));
  res.json({ clauses, values: desiredWordValues(db, contract) });
});

// Plugin "Panel CLM": data/bahasa/tata letak dari dalam editor. Tautan bertoken (kind "plugin"); aksi diteruskan ke
// endpoint yang sama dengan UI utama (word-layout / word-language) atas nama pengguna pembuka editor.
const OO_PANEL_GUID = "asc.{5B2E8C41-7D3A-4F96-A1C8-3E9D0B6F2A57}";
// Plugin sistem navigasi Tracklog: dipasang di editor INTERNAL (termasuk mode tinjau), tidak di editor pihak eksternal.
const OO_NAV_GUID = "asc.{9E4C2A7B-31D8-4B5F-8C06-D72F1A93E4B8}";
const navPluginFor = (req: express.Request) => ({ configUrl: `${ooPluginBase(req)}/onlyoffice-plugins/tracklog-nav/config.json`, guid: OO_NAV_GUID, options: {} });
app.options("/api/onlyoffice/plugin/panel/:id/:action?", (_req, res) => {
  res.setHeader("Access-Control-Allow-Origin", "*"); res.setHeader("Access-Control-Allow-Headers", "content-type"); res.status(204).end();
});
async function panelProxy(req: express.Request, res: express.Response) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.status(404).end();
  const claims = verifyLink(oo, req.query.t, "plugin", req.params.id);
  if (!claims) return res.status(401).json({ error: "Tautan tidak valid atau kedaluwarsa." });
  const db = loadDB();
  const user = (db.users as any[]).find((u) => u.id === claims.userId && u.tenantId === claims.tenantId);
  if (!user) return res.status(401).json({ error: "Pengguna tidak ditemukan." });
  const action = req.params.action || "";
  if (action && !["layout", "language", "translate", "translate-info"].includes(action)) return res.status(404).json({ error: "Aksi tidak dikenal." });
  const targetPath = action === "language" ? "word-language" : action === "translate" ? "translate" : action === "translate-info" ? "translate-info" : "word-layout";
  const target = `http://127.0.0.1:${PORT}/api/contracts/${encodeURIComponent(claims.contractId)}/${targetPath}`;
  const isPost = req.method === "POST";
  try {
    const r = await fetch(target, {
      method: isPost ? "POST" : "GET",
      headers: { "Content-Type": "application/json", Cookie: `${AUTH_COOKIE}=${signToken(user)}` },
      body: isPost ? JSON.stringify(req.body || {}) : undefined,
    });
    const text = await r.text();
    res.status(r.status).type("application/json").send(text);
  } catch (err: any) {
    logger.warn({ err }, "Panel CLM: gagal meneruskan permintaan");
    res.status(502).json({ error: "Gagal menghubungi server." });
  }
}
// Plugin "Asisten Hukum": meneruskan /ask & /status ke Asisten Hukum utama (/api/ai/lawyer-assistant) atas nama pembuka editor.
const OO_LAWYER_GUID = "asc.{C7A1D3E9-52B4-4F08-9E6A-8B1D4F70A2C5}";
app.options("/api/onlyoffice/plugin/lawyer/:id/:action", (_req, res) => {
  res.setHeader("Access-Control-Allow-Origin", "*"); res.setHeader("Access-Control-Allow-Headers", "content-type"); res.status(204).end();
});
async function lawyerProxy(req: express.Request, res: express.Response) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.status(404).end();
  const claims = verifyLink(oo, req.query.t, "plugin", req.params.id);
  if (!claims) return res.status(401).json({ error: "Tautan tidak valid atau kedaluwarsa." });
  const db = loadDB();
  const user = (db.users as any[]).find((u) => u.id === claims.userId && u.tenantId === claims.tenantId);
  if (!user) return res.status(401).json({ error: "Pengguna tidak ditemukan." });
  const action = req.params.action;
  if (!["ask", "status"].includes(action)) return res.status(404).json({ error: "Aksi tidak dikenal." });
  const isAsk = action === "ask";
  try {
    const r = await fetch(`http://127.0.0.1:${PORT}/api/ai/lawyer-assistant${isAsk ? "" : "/status"}`, {
      method: isAsk ? "POST" : "GET",
      headers: { "Content-Type": "application/json", Cookie: `${AUTH_COOKIE}=${signToken(user)}` },
      body: isAsk ? JSON.stringify(req.body || {}) : undefined,
    });
    res.status(r.status).type("application/json").send(await r.text());
  } catch (err: any) {
    logger.warn({ err }, "Asisten Hukum plugin: gagal meneruskan permintaan");
    res.status(502).json({ error: "Gagal menghubungi server." });
  }
}
app.get("/api/onlyoffice/plugin/lawyer/:id/:action", lawyerProxy);
app.post("/api/onlyoffice/plugin/lawyer/:id/:action", lawyerProxy);
app.get("/api/onlyoffice/plugin/panel/:id/:action?", panelProxy);
app.post("/api/onlyoffice/plugin/panel/:id/:action?", panelProxy);

// Konfigurasi editor utk satu versi dokumen. enabled:false => frontend memakai editor lama.
app.get("/api/contracts/:id/onlyoffice/config", requireAuth, async (req: AuthedRequest, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.json({ enabled: false });
  if (req.query.mode !== "view" && req.query.version === "current" && hasPerm(req, "contract.edit")) {
    try { await syncWordDocument(req, req.params.id); } catch (err) { logger.warn({ err, contractId: req.params.id }, "Sinkron data ke dokumen Word dilewati"); }
  }
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (resolveDocumentSource(contract) !== "upload") return res.status(409).json({ error: "Hanya untuk kontrak hasil Upload Dokumen." });
  if (!DOC_VIEW_STATUSES.includes(contract.status)) return res.status(403).json({ error: "Dokumen belum bisa dibuka." });
  const versions = uploadedDocumentVersions(db, contract);
  const current = currentDocumentVersionNumber(contract, versions);
  const q = String(req.query.version ?? "current");
  const wanted = q === "original" ? 0 : q === "current" ? current : Number(q);
  const ver = versions.find((v) => v.version === wanted);
  if (!ver?.file) return res.status(404).json({ error: `Versi dokumen ${q} tidak ditemukan.` });
  if (ver.file.format !== "docx") return res.json({ enabled: false });
  // Berkas fisiknya harus ada: kalau hilang dari penyimpanan, Document Server gagal
  // mengunduh lalu editor refresh/blank sendiri. Beri pesan jelas sebelum editor dibuka.
  try { await readStoredDocument(ver.file, uploadDir); }
  catch { return res.status(410).json({ error: "File dokumen tidak ada di server Anda.", code: "FILE_MISSING" }); }
  // Boleh mengedit hanya: versi aktif, kontrak Draft, punya izin edit, dan diminta mode edit.
  // Selama Review Eksternal master DIKUNCI (markup tamu digabung ke master; simpanan internal akan menimpanya).
  const canEdit = req.query.mode !== "view" && wanted === current && contract.status !== "ReviewEksternal" && (
    (contract.status === "Draft" && hasPerm(req, "contract.edit")) ||
    (isFullAccessRole(req.user!.role) && REVIEW_DOC_STATUSES.includes(contract.status))); // tim Legal/Admin: tetap bisa mengedit selama tinjauan
  // Sesi baru per pembukaan editor; sesi yang sama menimpa versi yang dibuatnya sendiri.
  const session = randomUUID();
  const claims = { contractId: contract.id, version: wanted, userId: req.user!.id, tenantId: contract.tenantId, session };
  const fileUrl = `${oo.appUrl}/api/onlyoffice/file/${contract.id}?t=${encodeURIComponent(signLink(oo, { ...claims, kind: "file" }, OO_FILE_TTL))}`;
  const callbackUrl = `${oo.appUrl}/api/onlyoffice/callback/${contract.id}?t=${encodeURIComponent(signLink(oo, { ...claims, kind: "callback" }, OO_FILE_TTL))}`;
  const editorConfig = buildEditorConfig(oo, {
    contractId: contract.id, fileName: ver.file.fileName, version: wanted, sha256: ver.file.sha256,
    canEdit, keyVariant: CLAUSE_OVERRIDE_ROLES.includes(req.user!.role) ? "u" : "l", user: { id: req.user!.id, name: req.user!.name }, fileUrl, callbackUrl,
    nav: navPluginFor(req),
    panel: {
      configUrl: `${ooPluginBase(req)}/onlyoffice-plugins/panel-clm/config.json`,
      guid: OO_PANEL_GUID,
      options: {
        panelUrl: `${ooPluginBase(req)}/api/onlyoffice/plugin/panel/${contract.id}`,
        token: signLink(oo, { ...claims, kind: "plugin" }, OO_FILE_TTL),
      },
    },
    lawyer: {
      configUrl: `${ooPluginBase(req)}/onlyoffice-plugins/asisten-hukum/config.json`,
      guid: OO_LAWYER_GUID,
      options: {
        panelUrl: `${ooPluginBase(req)}/api/onlyoffice/plugin/lawyer/${contract.id}`,
        token: signLink(oo, { ...claims, kind: "plugin" }, OO_FILE_TTL),
      },
    },
    plugin: {
      configUrl: `${ooPluginBase(req)}/onlyoffice-plugins/sisipkan-pasal/config.json`,
      guid: OO_PLUGIN_GUID,
      options: {
        listUrl: `${(process.env.ONLYOFFICE_PLUGIN_BASE_URL || `${req.protocol}://${req.get("host")}`).replace(/\/+$/, "")}/api/onlyoffice/plugin/clauses/${contract.id}?t=${encodeURIComponent(signLink(oo, { ...claims, kind: "plugin" }, OO_FILE_TTL))}`,
      },
    },
  });
  res.json({ enabled: true, documentServerUrl: oo.publicUrl, config: editorConfig, canEdit, version: wanted });
});

// DS mengambil berkas lewat tautan bertoken (tanpa cookie login).
app.get("/api/onlyoffice/file/:id", async (req, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.status(404).end();
  const claims = verifyLink(oo, req.query.t, "file", req.params.id);
  if (!claims) return res.status(401).json({ error: "Tautan tidak valid atau kedaluwarsa." });
  const db = loadDB();
  const contract = (db.contracts as Contract[]).find((c) => c.id === claims.contractId && c.tenantId === claims.tenantId);
  if (!contract) return res.status(404).end();
  const ver = uploadedDocumentVersions(db, contract).find((v) => v.version === claims.version);
  if (!ver?.file) return res.status(404).end();
  try {
    let buf = await readStoredDocument(ver.file, uploadDir);
    buf = await unhideLegacyLanguage(buf);
    // Kunci pasal mengikuti peran pembuka: legal/admin boleh mengubah pasal terlindungi, staf lain terkunci.
    const opener = (db.users as User[]).find((u) => u.id === claims.userId);
    const policy = clausePolicyMap(db, contract.tenantId);
    if (opener && Object.keys(policy).length) {
      buf = await applyLocks(buf, policy, { unlockProtected: CLAUSE_OVERRIDE_ROLES.includes(opener.role) });
    }
    res.setHeader("Content-Type", ver.file.mimeType);
    res.setHeader("Content-Length", buf.length);
    res.setHeader("Cache-Control", "private, no-store");
    res.send(buf);
  } catch (err: any) {
    logger.error({ err, contractId: contract.id }, "ONLYOFFICE: gagal membaca berkas");
    res.status(500).end();
  }
});

// DS mengirim hasil edit. status 2 = siap disimpan (editor ditutup), 6 = simpan paksa (Ctrl+S / autosave).
app.post("/api/onlyoffice/callback/:id", async (req, res) => {
  const oo = onlyOfficeSettings();
  const fail = (msg: string, code = 1) => { logger.warn({ contractId: req.params.id, msg }, "ONLYOFFICE callback: simpan ditolak"); return res.json({ error: code, message: msg }); };
  if (!oo.enabled) return fail("ONLYOFFICE tidak aktif");
  const claims = verifyLink(oo, req.query.t, "callback", req.params.id);
  if (!claims) return res.status(401).json({ error: 1, message: "Tautan tidak valid atau kedaluwarsa." });
  const ds = verifyDsRequest(oo, req.headers, req.body);
  if (!ds) return res.status(403).json({ error: 1, message: "Tanda tangan Document Server tidak valid." });
  const status = Number(ds.status);
  logger.info({ contractId: req.params.id, status }, "ONLYOFFICE callback diterima");
  if (status !== 2 && status !== 6) {
    if (status === 3 || status === 7) logger.error({ contractId: claims.contractId, status }, "ONLYOFFICE: DS gagal menyimpan dokumen");
    return res.json({ error: 0 });
  }
  if (!isAllowedDsDownloadUrl(oo, ds.url)) return fail("Alamat hasil edit tidak diizinkan");
  try {
    const dl = await fetch(rewriteDsUrlToInternal(oo, ds.url));
    if (!dl.ok) return fail(`Gagal mengunduh hasil edit (${dl.status})`);
    let buf = Buffer.from(await dl.arrayBuffer());
    if (buf.length > 40 * 1024 * 1024) return fail("Berkas hasil edit terlalu besar");
    if (sniffFormat(buf, "x.docx") !== "docx") return fail("Hasil edit bukan berkas Word yang valid");

    const pre = loadDB();
    const c0 = (pre.contracts as Contract[]).find((c) => c.id === claims.contractId && c.tenantId === claims.tenantId);
    if (!c0) return fail("Kontrak tidak ditemukan");
    // Penjaga pasal wajib/terlindungi (lapis penentu — kunci di editor hanya lapis pertama).
    const saver = (pre.users as User[]).find((u) => u.id === claims.userId && u.active);
    if (!saver) return fail("Pengguna tidak aktif");
    // Draft: sesuai izin biasa. Tahap tinjauan (review internal/eksternal/final): Legal, Admin & Super Admin tetap boleh mengedit.
    if (c0.status !== "Draft" && !(isFullAccessRole(saver.role) && REVIEW_DOC_STATUSES.includes(c0.status))) {
      return fail("Dokumen hanya bisa diubah selagi kontrak berstatus Draft (atau oleh tim Legal/Admin saat tinjauan).");
    }
    // Editor yang terlanjur terbuka sebelum Review Eksternal dimulai pun tidak boleh menimpa master.
    if (c0.status === "ReviewEksternal") {
      return fail("Dokumen terkunci selama Review Eksternal berjalan. Perubahan internal bisa dilakukan setelah ronde ini selesai.");
    }
    const policy0 = clausePolicyMap(pre, c0.tenantId);
    if (Object.keys(policy0).length) {
      const vers0 = uploadedDocumentVersions(pre, c0);
      const cur0 = vers0.find((v) => v.version === currentDocumentVersionNumber(c0, vers0));
      if (cur0?.file) {
        const baseline = await readStoredDocument(cur0.file, uploadDir);
        const violations = await checkTemplateEdit({ baseline, edited: buf, policy: policy0, canOverride: CLAUSE_OVERRIDE_ROLES.includes(saver.role) });
        if (violations.length) {
          logger.warn({ contractId: c0.id, userId: saver.id, violations }, "ONLYOFFICE: penyimpanan ditolak (pasal wajib/terlindungi)");
          return fail(violations.map((v) => v.message).join(" "));
        }
      }
      // Simpan dengan kunci lengkap supaya pembuka berikutnya (staf biasa) kembali terkunci.
      buf = await applyLocks(buf, policy0, { unlockProtected: false });
    }
    const key = `contractdoc-${claims.contractId.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`;
    const stored = await storeFile(buf, key, DOCX_MIME);

    const db = loadDB();
    const contract = (db.contracts as Contract[]).find((c) => c.id === claims.contractId && c.tenantId === claims.tenantId);
    if (!contract) return fail("Kontrak tidak ditemukan");
    const user = (db.users as User[]).find((u) => u.id === claims.userId && u.active);
    if (!user) return fail("Pengguna tidak aktif");
    const actor = { user: stripUser(user), ip: req.ip, query: { tenantId: claims.tenantId }, body: {} } as unknown as AuthedRequest;
    const versions = uploadedDocumentVersions(db, contract);
    const current = currentDocumentVersionNumber(contract, versions);
    const currentVer = versions.find((v) => v.version === current);
    const fileName = currentVer?.file?.fileName || "dokumen.docx";
    const file = buildDocumentRef(buf, stored, fileName, "docx", user.name);
    if (currentVer?.file && currentVer.file.sha256 === file.sha256) return res.json({ error: 0 }); // tidak ada perubahan isi
    // Tracklog: perubahan langsung (tanpa markup) dihitung dari berkas sebelum disimpan.
    if (currentVer?.file) {
      try { await recordTracklogFromDirectEdit(db, contract, await readStoredDocument(currentVer.file, uploadDir), buf, user.name, current); }
      catch (err) { logger.warn({ err, contractId: contract.id }, "Tracklog: gagal mencatat edit langsung"); }
    }

    let savedVersion = current;
    if (currentVer && (currentVer.working || currentVer.editSession === claims.session)) {
      // Draf kerja: simpan-otomatis menimpa draf yang sama, tidak menumpuk versi. Versi resmi dibuat user lewat "Simpan Versi Baru".
      currentVer.file = file;
      currentVer.working = true;
      currentVer.editSession = claims.session;
      currentVer.updatedAt = new Date().toISOString();
      currentVer.updatedBy = user.name;
      contract.currentDocument = file;
      contract.updatedAt = currentVer.updatedAt;
      savedVersion = currentVer.version;
    } else {
      if (current !== claims.version) return fail(`Dokumen sudah diperbarui ke versi ${current} oleh pengguna lain.`);
      const ver = pushDocumentVersion(db, actor, contract, file, {
        comment: "Draf kerja (belum disimpan sebagai versi)", basedOnVersion: claims.version, editMethod: "onlyoffice",
      });
      ver.editSession = claims.session;
      ver.working = true;
      savedVersion = ver.version;
    }
    saveDB(db);
    // PARALLEL REVIEW — SSE: beri tahu reviewer lain dokumen baru saja disimpan (bukan isi/konten, cuma sinyal
    // "tarik ulang"); hanya sampai di sini kalau sha256 BENAR-BENAR berubah (lihat early-return di atas) dan
    // saveDB() berhasil, jadi tidak ada notifikasi berulang untuk callback DS yang tidak membawa perubahan nyata.
    emitReviewEvent(contract.id, "document-saved", { by: user.name, version: savedVersion });
    res.json({ error: 0 });
  } catch (err: any) {
    logger.error({ err, contractId: claims.contractId }, "ONLYOFFICE: gagal menyimpan hasil edit");
    fail(err?.message || "Gagal menyimpan");
  }
});

// Ubah kontrak "Buat dari Template" menjadi dokumen Word (.docx) yang diedit di ONLYOFFICE.
// Searah: setelah ini kontrak bersumber "upload" (berkas .docx = dokumen utama); data pasal/variabel
// di kontrak tetap tersimpan, tetapi tidak lagi dipakai untuk tampilan. Narasi pembuka & kalimat
// penutup pembuka dirakit klien (butuh pengaturan perusahaan, kategori, dst) lalu dikirim ke sini.
// data:image/png;base64,... -> byte (PNG/JPEG saja); selain itu undefined.
function decodeDataUrl(u: unknown): Buffer | undefined {
  if (typeof u !== "string") return undefined;
  const m = /^data:image\/(png|jpe?g);base64,([A-Za-z0-9+/=\s]+)$/i.exec(u);
  if (!m) return undefined;
  const buf = Buffer.from(m[2].replace(/\s+/g, ""), "base64");
  return buf.length && buf.length <= 5 * 1024 * 1024 ? buf : undefined;
}

// Gambar di dalam isi pasal: muat yang bisa dimuat (data URL & /uploads/ milik server); sisanya dilewati.
function loadClauseImages(contents: string[]): Record<string, Buffer> {
  const out: Record<string, Buffer> = {};
  for (const html of contents) {
    for (const src of extractImageSrcs(html || "")) {
      if (out[src]) continue;
      if (src.startsWith("data:")) { const b = decodeDataUrl(src); if (b) out[src] = b; continue; }
      const m = /^(?:https?:\/\/[^/]+)?\/uploads\/([\w.\-]+)$/.exec(src);
      if (m) {
        const fp = path.join(uploadDir, path.basename(m[1]));
        try { if (fs.existsSync(fp)) { const b = fs.readFileSync(fp); if (b.length <= 5 * 1024 * 1024) out[src] = b; } } catch { /* dilewati */ }
      }
    }
  }
  return out;
}

// Jumlah rangkap & status meterai kontrak, dibaca dari contract.copies (default: 2 rangkap, bermeterai).
function copyStateOf(c: Contract): { copies: 1 | 2; meterai: boolean } {
  const list = c.copies || [];
  return { copies: list.length === 1 ? 1 : 2, meterai: list.length ? list.some((x: any) => !!x.materaiOn) : true };
}

// Bahan kop surat & kolom tanda tangan dari pengaturan perusahaan + kontrak (sama dengan preview template).
// `want` menimpa pengaturan kontrak: kop/logo/ttd = false mematikan bagian itu.
async function layoutInputsFor(
  db: any, c: Contract, want: { kop?: boolean; logo?: boolean; ttd?: boolean; meterai?: boolean; copies?: 1 | 2; digital?: boolean },
): Promise<{ letterhead?: LetterheadInput; signatures?: SignatureInput[]; signatureOptions: SignatureOptions; digital?: DigitalSignatureInput }> {
  const st = rawSettingsFor(db, c.tenantId);
  let letterhead: LetterheadInput | undefined;
  if (st.companyName && (want.kop ?? (c.showLetterhead ?? true))) {
    let logo: LetterheadInput["logo"];
    if ((want.logo ?? (c.showLetterheadLogo ?? true)) && st.companyLogoKey) {
      try { logo = { bytes: await fetchFile(st.companyLogoKey), mimeType: st.companyLogoMimeType || "" }; } catch { /* kop tanpa logo */ }
    }
    letterhead = {
      name: st.companyName, address: st.companyAddress || undefined,
      contact: [st.companyPhone && `Telp. ${st.companyPhone}`, st.companyFax && `Fax. ${st.companyFax}`, st.companyMobile && `Mobile. ${st.companyMobile}`].filter(Boolean).join("  ") || undefined,
      web: [st.companyWebsite && `Website: ${st.companyWebsite}`, st.companyEmail && `Email: ${st.companyEmail}`].filter(Boolean).join("  ") || undefined,
      registration: st.companyRegistrationNumber || undefined,
      logo,
    };
  }
  const signatures: SignatureInput[] | undefined = (want.ttd ?? true)
    ? (c.parties?.length
        ? (c.parties as any[]).map((p, i) => ({ role: p.role, name: i === 0 ? (st.companyName || c.party1Name || p.name) : i === 1 ? (c.party2Name || p.name) : p.name }))
        : [{ role: "PIHAK PERTAMA", name: st.companyName || c.party1Name || "" }, { role: "PIHAK KEDUA", name: c.party2Name || "" }]
      ).map((p: any) => ({ role: String(p.role || ""), name: String(p.name || "") }))
    : undefined;
  const st0 = copyStateOf(c);
  let digital: DigitalSignatureInput | undefined;
  if (signatures && (want.digital ?? !!c.useDigitalSignature)) {
    const bytes = decodeDataUrl(rawSettingsFor(db, c.tenantId).ttdDigital?.dataUrl);
    if (bytes) digital = { bytes };
  }
  return { letterhead, signatures, digital, signatureOptions: { copies: want.copies ?? st0.copies, meterai: want.meterai ?? st0.meterai } };
}

// Materialisasi kontrak TEMPLATE (clauses JSON) menjadi berkas .docx & versi dokumen PERTAMA (V.1),
// dipakai fitur Translate agar kontrak template juga masuk ke alur versioning dokumen (pushDocumentVersion)
// yang sama dengan kontrak upload — BUKAN sistem versioning baru. Sengaja hanya mengambil irisan minimal dari
// /convert-to-word (bangun docx dari clauses apa adanya, Bahasa Indonesia, lalu simpan sbg versi) — TANPA
// menyentuh/mengubah endpoint /convert-to-word itu sendiri (fitur lain yang sudah berjalan, di luar cakupan
// perubahan ini). Dipanggil hanya saat kontrak BELUM punya versi dokumen (documentSource masih "template").
async function materializeTemplateAsDocxVersion(
  db: any, req: AuthedRequest, contract: Contract,
): Promise<{ file: StoredDocumentRef; version: ContractVersion }> {
  const policy = clausePolicyMap(db, contract.tenantId);
  const clauses = [...(contract.clauses || [])].sort((a, b) => a.order - b.order).map((cl) => ({
    id: cl.id, title: cl.title, content: cl.content,
    isMandatory: !!policy[cl.id]?.isMandatory, isProtected: !!policy[cl.id]?.isProtected,
  }));
  const { letterhead, signatures, signatureOptions, digital } = await layoutInputsFor(db, contract, {});
  const images = loadClauseImages(clauses.flatMap((c) => [c.content]));
  let buf = await buildTemplateDocx({
    title: contract.title,
    docType: String(contract.docType || "Surat Perjanjian Kerjasama").toUpperCase(),
    numberLine: `NOMOR: ${contract.contractNumber}`,
    letterhead, signatures, signatureOptions, digitalSignature: digital, images,
    opening: preambleComposer ? preambleComposer(db, contract) : "", closing: "", clauses,
    values: { ...(contract.variables || {}), ...desiredWordValues(db, contract) },
  });
  buf = await refreshTailExact(buf);
  const fileName = cleanFileName(contract.title + ".docx", "dokumen.docx");
  const key = `contractdoc-${contract.id.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`;
  const stored = await storeFile(buf, key, DOCX_MIME);
  const file = buildDocumentRef(buf, stored, fileName.endsWith(".docx") ? fileName : fileName + ".docx", "docx", req.user!.name);
  const version = pushDocumentVersion(db, req, contract, file, {
    comment: "Dibuat dari template (dimaterialisasi otomatis utk fitur Translate)", basedOnVersion: 0, editMethod: "converted",
  });
  return { file, version };
}

app.post("/api/contracts/:id/convert-to-word", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.status(409).json({ error: "Editor Word (ONLYOFFICE) belum diaktifkan di server ini." });
  const str = (v: unknown, max: number) => (typeof v === "string" ? v.slice(0, max) : "");
  const opening = str(req.body?.opening, 30000);
  const closing = str(req.body?.closing, 5000);
  const tokens: Record<string, string> = {};
  if (req.body?.tokens && typeof req.body.tokens === "object") {
    for (const [k, v] of Object.entries(req.body.tokens as Record<string, unknown>).slice(0, 300)) {
      if (typeof v === "string") tokens[k.slice(0, 80)] = v.slice(0, 2000);
    }
  }
  const pre = loadDB();
  const c0 = findOwnedContract(pre, req, req.params.id);
  if (!c0) return res.status(404).json({ error: "Contract not found" });
  if (resolveDocumentSource(c0) !== "template") return res.status(409).json({ error: "Kontrak ini sudah berupa dokumen Word/upload." });
  if (c0.status !== "Draft") return res.status(400).json({ error: "Hanya kontrak berstatus Draft yang bisa diubah ke editor Word." });
  // Dokumen Word selalu disusun dalam Bahasa Indonesia dulu; bila kontrak memilih EN / ID+EN, isinya
  // diterjemahkan AI sesudahnya (satu jalur yang sama dengan tombol bahasa di toolbar).
  const wantLang: DocLanguage = c0.documentLanguage === "en" || c0.documentLanguage === "bilingual" ? c0.documentLanguage : "id";
  const wantLayout: BilingualLayoutMode = c0.bilingualLayout === "stacked" ? "stacked" : "side";
  const policy = clausePolicyMap(pre, c0.tenantId);
  const clauses = [...(c0.clauses || [])].sort((a, b) => a.order - b.order).map((cl) => ({
    id: cl.id,
    title: cl.title,
    content: cl.content,
    isMandatory: !!policy[cl.id]?.isMandatory,
    isProtected: !!policy[cl.id]?.isProtected,
  }));
  const { letterhead, signatures, signatureOptions, digital } = await layoutInputsFor(pre, c0, {});
  const images = loadClauseImages(clauses.flatMap((c) => [c.content]));
  try {
    let buf = await buildTemplateDocx({
      title: c0.title,
      docType: String(c0.docType || "Surat Perjanjian Kerjasama").toUpperCase(),
      numberLine: `NOMOR: ${c0.contractNumber}`,
      letterhead,
      signatures,
      signatureOptions,
      digitalSignature: digital,
      images,
      opening, closing, clauses,
      values: { ...(c0.variables || {}), ...tokens, ...desiredWordValues(pre, c0) },
    });
    let langNote = "";
    let finalLang: DocLanguage = "id";
    let convStash: LangStash = {};
    if (wantLang !== "id") {
      try {
        if (!isGeminiConfigured()) throw new Error("GEMINI_API_KEY belum diisi");
        const vals = { ...(c0.variables || {}), ...tokens, ...desiredWordValues(pre, c0) };
        const src = await listTranslatable(buf);
        buf = await applyTranslations(buf, await translateParagraphs(src, "English"), { values: vals });
        const r = await setLanguageMode(buf, wantLang, wantLayout, {}, vals);
        buf = r.docx; convStash = r.stash;
        finalLang = wantLang;
      } catch (e: any) {
        logger.warn({ err: e, contractId: c0.id }, "Terjemahan dokumen Word gagal saat konversi");
        langNote = `Dokumen dibuat dalam Bahasa Indonesia; terjemahan otomatis gagal (${e?.message || "AI tidak tersedia"}). Pilih bahasa lagi lewat tombol ID / EN / ID+EN di toolbar.`;
      }
    }
    buf = await refreshTailExact(buf);
    const fileName = cleanFileName(c0.title + ".docx", "dokumen.docx");
    const key = `contractdoc-${c0.id.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`;
    const stored = await storeFile(buf, key, DOCX_MIME);
    const db = loadDB();
    const contract = findOwnedContract(db, req, req.params.id);
    if (!contract) return res.status(404).json({ error: "Contract not found" });
    if (resolveDocumentSource(contract) !== "template" || contract.status !== "Draft") return res.status(409).json({ error: "Status kontrak berubah; muat ulang halaman." });
    const file = buildDocumentRef(buf, stored, fileName.endsWith(".docx") ? fileName : fileName + ".docx", "docx", req.user!.name);
    const ver = pushDocumentVersion(db, req, contract, file, {
      comment: "Dibuat dari template — diedit di editor Word", basedOnVersion: 0, editMethod: "converted",
    });
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber, action: "Convert To Word",
      details: `${req.user!.name} mengubah kontrak template menjadi dokumen Word (${clauses.length} pasal) · SHA-256 ${file.sha256.slice(0, 16)}…`,
    });
    contract.documentLanguage = finalLang;
    await saveLangStash(contract, convStash);
    saveDB(db);
    res.json({ success: true, contract, version: ver, ...(langNote ? { warning: langNote } : {}) });
  } catch (err: any) {
    logger.error({ err, contractId: req.params.id }, "Gagal mengubah kontrak template ke Word");
    res.status(500).json({ error: err?.message || "Gagal membuat dokumen Word." });
  }
});

// Tata letak dokumen Word: nyala/mati kop surat, logo, tanda tangan, meterai & jumlah rangkap — kapan saja.
// Hanya blok kop/tanda tangan yang disentuh; isi dokumen hasil ketikan tidak berubah.
app.get("/api/contracts/:id/word-layout", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const c = findOwnedContract(db, req, req.params.id);
  if (!c) return res.status(404).json({ error: "Contract not found" });
  const ver = uploadedDocumentVersions(db, c).find((v) => v.version === currentDocumentVersionNumber(c, uploadedDocumentVersions(db, c)));
  if (!ver?.file || ver.file.format !== "docx") return res.json({ available: false });
  try {
    const fileBuf = await readStoredDocument(ver.file, uploadDir);
    const lay = await readLayout(fileBuf);
    const lang = await readLanguage(fileBuf, await loadLangStash(c));
    res.json({ available: true, ...lay, lang: lang.mode, hasNew: lang.hasNew, layout: lang.mode === "bilingual" ? lang.layout : (c.bilingualLayout === "stacked" ? "stacked" : "side"), translated: lang.translated, geminiReady: isGeminiConfigured(), digitalAvailable: !!rawSettingsFor(db, c.tenantId).ttdDigital?.dataUrl, ...copyStateOf(c), editable: c.status === "Draft" });
  } catch {
    res.json({ available: false });
  }
});

app.post("/api/contracts/:id/word-layout", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const b = req.body || {};
  const bool = (v: unknown) => (typeof v === "boolean" ? v : undefined);
  const want = { kop: bool(b.kop), logo: bool(b.logo), ttd: bool(b.ttd), digital: bool(b.digital), meterai: bool(b.meterai), copies: b.copies === 1 ? 1 as const : b.copies === 2 ? 2 as const : undefined, refreshTail: b.refreshTail === true };
  const pre = loadDB();
  const c0 = findOwnedContract(pre, req, req.params.id);
  if (!c0) return res.status(404).json({ error: "Contract not found" });
  if (c0.status !== "Draft") return res.status(400).json({ error: "Tata letak hanya bisa diubah selagi dokumen Draft." });
  const versions = uploadedDocumentVersions(pre, c0);
  const curNum = currentDocumentVersionNumber(c0, versions);
  const curVer = versions.find((v) => v.version === curNum);
  if (!curVer?.file || curVer.file.format !== "docx") return res.status(409).json({ error: "Dokumen ini bukan dokumen Word." });
  try {
    const buf = await readStoredDocument(curVer.file, uploadDir);
    const state = await readLayout(buf);
    const patch: LayoutPatch = {};
    const kopOn = want.kop ?? state.kop;
    const logoOn = want.logo ?? (want.kop === true ? (c0.showLetterheadLogo ?? true) : state.logo);
    const ttdOn = want.ttd ?? state.ttd;
    const ttdChanged = want.ttd !== undefined || want.meterai !== undefined || want.copies !== undefined || want.digital !== undefined;
    if (want.kop !== undefined || want.logo !== undefined) {
      const lay = await layoutInputsFor(pre, c0, { kop: kopOn, logo: logoOn, ttd: false });
      patch.kop = kopOn && lay.letterhead ? { letterhead: lay.letterhead } : null;
      if (kopOn && !lay.letterhead) return res.status(409).json({ error: "Nama perusahaan belum diisi di pengaturan, jadi kop surat belum bisa dibuat." });
    }
    if (ttdChanged) {
      const lay = await layoutInputsFor(pre, c0, { ttd: true, meterai: want.meterai, copies: want.copies, digital: want.digital });
      if (want.digital === true && !lay.digital) return res.status(409).json({ error: "TTD Digital belum diatur oleh Super Admin di Konfigurasi." });
      patch.ttd = ttdOn && lay.signatures ? { signatures: lay.signatures, options: lay.signatureOptions, digital: lay.digital } : null;
    }
    const out = await refreshTailExact(await patchLayout(buf, patch));
    const key = `contractdoc-${c0.id.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`;
    const stored = await storeFile(out, key, DOCX_MIME);
    const db = loadDB();
    const contract = findOwnedContract(db, req, req.params.id);
    if (!contract || contract.status !== "Draft") return res.status(409).json({ error: "Status kontrak berubah; muat ulang halaman." });
    const nowVers = uploadedDocumentVersions(db, contract);
    if (currentDocumentVersionNumber(contract, nowVers) !== curNum) return res.status(409).json({ error: "Dokumen baru saja diperbarui; muat ulang lalu coba lagi." });
    const file = buildDocumentRef(out, stored, curVer.file.fileName, "docx", req.user!.name);
    const parts = [
      want.kop !== undefined ? `kop ${kopOn ? "nyala" : "mati"}` : "", want.logo !== undefined ? `logo ${logoOn ? "nyala" : "mati"}` : "",
      want.ttd !== undefined ? `tanda tangan ${ttdOn ? "nyala" : "mati"}` : "", want.meterai !== undefined ? `meterai ${want.meterai ? "ya" : "tidak"}` : "",
      want.copies ? `${want.copies} rangkap` : "", want.digital !== undefined ? `TTD digital ${want.digital ? "nyala" : "mati"}` : "",
      want.refreshTail ? "salinan rangkap 2 diperbarui" : "",
    ].filter(Boolean).join(", ");
    const ver = pushDocumentVersion(db, req, contract, file, { comment: `Tata letak: ${parts}`, basedOnVersion: curNum, editMethod: "layout" });
    if (want.kop !== undefined) contract.showLetterhead = kopOn;
    if (want.logo !== undefined) contract.showLetterheadLogo = logoOn;
    if (want.digital !== undefined) contract.useDigitalSignature = want.digital;
    if (want.meterai !== undefined || want.copies !== undefined) {
      const cur = copyStateOf(contract);
      contract.copies = buildContractCopies(want.copies ?? cur.copies, want.meterai ?? cur.meterai);
    }
    pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Word Layout", details: `${req.user!.name} mengubah tata letak dokumen Word (${parts}).` });
    saveDB(db);
    res.json({ success: true, contract, version: ver });
  } catch (err: any) {
    logger.error({ err, contractId: req.params.id }, "Gagal mengubah tata letak dokumen Word");
    res.status(500).json({ error: err?.message || "Gagal mengubah tata letak." });
  }
});

// Terjemahkan isi dokumen Word dengan AI (paragraf demi paragraf) & ganti bahasa tampilan (id / bilingual / en).
// Tidak ada teks yang dihapus: paragraf Inggris disisipkan di bawah paragraf Indonesia, bahasa lain disembunyikan.
// Bahasa yang sedang tidak tampil di dokumen Word disimpan di storage (bukan di dokumen: ONLYOFFICE membuang bagian yang tak dikenal).
async function loadLangStash(c: Contract): Promise<LangStash> {
  if (!c.langStashKey) return {};
  try { return JSON.parse((await fetchFile(c.langStashKey)).toString("utf8")) as LangStash; } catch { return {}; }
}
async function saveLangStash(c: Contract, stash: LangStash): Promise<void> {
  if (!Object.keys(stash).length) { c.langStashKey = undefined; return; }
  const key = `langstash-${c.id.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.json`;
  await storeFile(Buffer.from(JSON.stringify(stash), "utf8"), key, "application/json");
  c.langStashKey = key;
}

async function translateParagraphs(texts: string[], to: "English" | "Bahasa Indonesia"): Promise<string[]> {
  const uniq = Array.from(new Set(texts));
  const out = new Map<string, string>();
  const chunks: string[][] = [];
  let cur: string[] = [], size = 0;
  for (const t of uniq) {
    if (cur.length && (cur.length >= 40 || size + t.length > 6000)) { chunks.push(cur); cur = []; size = 0; }
    cur.push(t); size += t.length;
  }
  if (cur.length) chunks.push(cur);
  const run = async (items: string[]): Promise<string[]> => {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda Penerjemah Tersumpah spesialis kontrak. Terjemahkan SETIAP elemen array JSON berikut ke ${to}, formal dan presisi.
Aturan: kembalikan HANYA array JSON berisi string dengan jumlah elemen PERSIS ${items.length} dan urutan sama; pertahankan angka, nama orang/perusahaan, dan teks dalam kurung siku; jangan menambah penjelasan, jangan menggabung/memecah elemen.
Penanda format: teks dapat memuat tag seperti <f1>...</f1> (huruf tebal/miring/dll) dan token {{NamaVariabel}}. Salin tag dan token itu PERSIS (jangan diterjemahkan, jangan dihapus, jangan ditambah); tag membungkus kata-kata terjemahan yang padanannya, token variabel ditaruh di tempat yang sesuai dalam kalimat terjemahan.
${JSON.stringify(items)}`,
      config: { responseMimeType: "application/json" },
    });
    const r = parseAiJson(response.text);
    if (!Array.isArray(r) || r.length !== items.length) throw new Error("Hasil terjemahan AI tidak sesuai jumlah paragraf.");
    return r.map((x: unknown) => String(x ?? ""));
  };
  for (let i = 0; i < chunks.length; i += 3) {
    await Promise.all(chunks.slice(i, i + 3).map(async (c) => {
      let res: string[];
      try { res = await run(c); } catch { res = await run(c); }
      c.forEach((t, k) => out.set(t, res[k]));
    }));
  }
  return texts.map((t) => out.get(t) || "");
}

app.post("/api/contracts/:id/word-language", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const mode: DocLanguage | null = ["id", "bilingual", "en"].includes(req.body?.mode) ? req.body.mode : null;
  if (!mode) return res.status(400).json({ error: "Bahasa tidak dikenal." });
  const retranslate = req.body?.retranslate === true;
  const pre = loadDB();
  const c0 = findOwnedContract(pre, req, req.params.id);
  if (!c0) return res.status(404).json({ error: "Contract not found" });
  const layout: BilingualLayoutMode = req.body?.layout === "stacked" ? "stacked" : req.body?.layout === "side" ? "side" : (c0.bilingualLayout === "stacked" ? "stacked" : "side");
  if (c0.status !== "Draft") return res.status(400).json({ error: "Bahasa dokumen hanya bisa diubah selagi Draft." });
  const versions = uploadedDocumentVersions(pre, c0);
  const curNum = currentDocumentVersionNumber(c0, versions);
  const curVer = versions.find((v) => v.version === curNum);
  if (!curVer?.file || curVer.file.format !== "docx") return res.status(409).json({ error: "Dokumen ini bukan dokumen Word." });
  try {
    let buf = await readStoredDocument(curVer.file, uploadDir);
    // Ada coretan (Track Changes)? Versi bercoretan tetap tersimpan utuh di Riwayat Versi; penggantian bahasa
    // dikerjakan di salinan yang perubahannya sudah diterapkan, lalu disimpan sebagai versi berikutnya. Tanpa tombol tambahan.
    const hadMarks = await hasTrackedChanges(buf);
    const markedBuf = buf; // markup sebelum diterapkan — disalin ke Tracklog supaya riwayatnya tidak hilang
    if (hadMarks) buf = await acceptAllChanges(buf);
    let stash = await loadLangStash(c0);
    const state = await readLanguage(buf, stash);
    const vals = desiredWordValues(pre, c0);
    const needsAi = mode !== "id" && (!state.translated || retranslate || state.hasNew);
    if (needsAi) {
      if (!isGeminiConfigured()) return res.status(503).json({ error: "Terjemahan otomatis butuh GEMINI_API_KEY yang aktif. Isi API key di .env lalu coba lagi." });
      // pasang dulu semua bahasa yang tersimpan, supaya terjemahan menyentuh dokumen utuh
      if (state.translated) ({ docx: buf, stash } = await setLanguageMode(buf, "bilingual", "stacked", stash, vals));
      const onlyNew = state.translated && !retranslate;
      const src = await listTranslatable(buf, { onlyNew });
      if (!src.length && !state.translated) return res.status(409).json({ error: "Tidak ada teks yang bisa diterjemahkan." });
      if (src.length) buf = await applyTranslations(buf, await translateParagraphs(src, "English"), { onlyNew, values: vals });
    }
    if (state.translated || needsAi || mode !== "id") { ({ docx: buf, stash } = await setLanguageMode(buf, mode, layout, stash, vals)); buf = await refreshTailExact(buf); }
    const stored = await storeFile(buf, `contractdoc-${c0.id.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`, DOCX_MIME);
    const db = loadDB();
    const contract = findOwnedContract(db, req, req.params.id);
    if (!contract || contract.status !== "Draft") return res.status(409).json({ error: "Status kontrak berubah; muat ulang halaman." });
    if (currentDocumentVersionNumber(contract, uploadedDocumentVersions(db, contract)) !== curNum) return res.status(409).json({ error: "Dokumen baru saja diperbarui; muat ulang lalu coba lagi." });
    const file = buildDocumentRef(buf, stored, curVer.file.fileName, "docx", req.user!.name);
    const label = { id: "Indonesia", bilingual: `Indonesia + English (${layout === "side" ? "kiri-kanan" : "atas-bawah"})`, en: "English" }[mode];
    const ver = pushDocumentVersion(db, req, contract, file, { comment: `Bahasa dokumen: ${label}${retranslate ? " (terjemahan diperbarui)" : ""}${hadMarks ? ` — coretan sebelumnya tetap tersimpan di Versi ${curNum}` : ""}`, basedOnVersion: curNum, editMethod: hadMarks ? "review" : "layout", forceNew: hadMarks });
    contract.documentLanguage = mode;
    contract.bilingualLayout = layout;
    await saveLangStash(contract, stash);
    pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Word Language", details: `${req.user!.name} mengubah bahasa dokumen Word menjadi ${label}${retranslate ? " dan memperbarui terjemahan" : ""}.` });
    // Tracklog: markup lama dicatat dulu (bila belum), lalu peristiwa penerjemahan. Riwayat tidak dihapus.
    await backfillTracklogFromDocx(db, contract, markedBuf, curNum, "Disalin dari markup sebelum bahasa dokumen diubah.");
    tracklogEvent(db, contract, req.user!.name, "word-language", `Bahasa dokumen Word diubah menjadi ${label}${retranslate ? " (terjemahan diperbarui)" : ""}. Posisi markup lama mungkin tidak cocok lagi; riwayat tetap tersedia di Tracklog dan lokasinya dicari ulang.`, ver.version);
    saveDB(db);
    res.json({ success: true, contract, version: ver });
  } catch (err: any) {
    logger.error({ err, contractId: req.params.id }, "Gagal mengubah bahasa dokumen Word");
    aiErrorResponse(res, err, err?.message || "Gagal mengubah bahasa dokumen.");
  }
});

function pushDocumentVersion(
  db: any, req: AuthedRequest, contract: Contract, file: StoredDocumentRef,
  opts: { comment: string; basedOnVersion: number; editMethod: ContractVersion["editMethod"]; sourceFile?: StoredDocumentRef; /** true = selalu jadikan versi permanen baru (draf kerja dikukuhkan dulu). */ forceNew?: boolean },
): ContractVersion {
  const versions = uploadedDocumentVersions(db, contract);
  // Kontrak upload lama: materialisasi dulu versi 0 (original) supaya
  // riwayat lengkap & original tetap bisa dibuka setelah versi baru ada.
  if (versions.length === 1 && versions[0].id.startsWith("legacy-")) {
    const orig = { ...versions[0], id: "ver-" + Date.now() + "-orig" };
    db.versions.push(orig);
    if (!contract.originalDocument) contract.originalDocument = orig.file;
  }
  // Ada draf kerja? Aksi tata letak/bahasa/sinkron melebur ke draf itu; aksi lain menjadikannya versi permanen dulu.
  const curNumber = currentDocumentVersionNumber(contract, versions);
  const working = versions.find((v) => v.version === curNumber && v.working);
  // Aksi OTOMATIS (sinkron data, tata letak, simpan-otomatis editor, tinjauan) tidak pernah menaikkan nomor versi sendiri:
  // hasilnya masuk ke draf kerja. Versi resmi baru dibuat user lewat "Simpan Versi Baru".
  const auto = !opts.forceNew && (opts.editMethod === "layout" || opts.editMethod === "sync" || opts.editMethod === "onlyoffice" || opts.editMethod === "review");
  if (working) {
    if (auto) {
      working.file = file;
      working.updatedAt = new Date().toISOString();
      working.updatedBy = req.user!.name;
      contract.currentDocument = file;
      contract.updatedAt = working.updatedAt;
      return working;
    }
    working.working = false;
    working.comment = working.comment.startsWith("Draf kerja") ? "Perubahan di editor Word" : working.comment;
  }
  const nextNum = versions.length ? Math.max(...versions.map((v) => v.version)) + 1 : 1;
  const ver: ContractVersion = {
    id: "ver-" + Date.now() + "-doc" + nextNum,
    tenantId: contract.tenantId,
    contractId: contract.id,
    version: nextNum,
    title: contract.title,
    variables: {},
    clauses: [],
    updatedAt: new Date().toISOString(),
    updatedBy: req.user!.name,
    comment: auto ? `Draf kerja — ${opts.comment}` : opts.comment,
    kind: "document",
    file,
    basedOnVersion: opts.basedOnVersion,
    editMethod: opts.editMethod,
    ...(auto ? { working: true } : {}),
    ...(opts.sourceFile ? { sourceFile: opts.sourceFile } : {}),
  };
  db.versions.push(ver);
  contract.currentDocument = file;
  contract.currentDocumentVersion = nextNum;
  contract.documentSource = "upload";
  contract.updatedAt = ver.updatedAt;
  return ver;
}

// Simpan hasil edit workspace (atau revisi yang diunggah) sbg versi BARU.
// Multipart: file, comment, baseVersion (versi yang sedang diedit — cegah
// menimpa perubahan orang lain), editMethod.
app.post("/api/contracts/:id/document-versions", requireAuth, requirePerm("contract.edit"),
  uploadContractDoc.single("file"), async (req: AuthedRequest, res) => {
  if (!req.file) return res.status(400).json({ error: "Berkas versi baru wajib dikirim." });
  const fileName = cleanFileName(req.file.originalname);
  const format = sniffFormat(req.file.buffer, fileName);
  if (!format) return res.status(400).json({ error: "Isi berkas tidak dikenali sebagai PDF, Word, JPG, atau PNG yang valid." });
  const key = `contractdoc-${String(req.params.id).replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}${extForFormat(format, fileName)}`;
  // Simpan berkas dulu (await) sebelum loadDB(), sama seperti POST /api/contracts.
  let stored;
  {
    const pre = loadDB();
    const c = findOwnedContract(pre, req, req.params.id);
    if (!c) return res.status(404).json({ error: "Contract not found" });
    if (resolveDocumentSource(c) !== "upload") return res.status(409).json({ error: "Versi dokumen hanya untuk kontrak hasil Upload Dokumen." });
    if (c.status !== "Draft") return res.status(400).json({ error: "Dokumen hanya bisa diubah selagi kontrak berstatus Draft." });
    stored = await storeFile(req.file.buffer, key, req.file.mimetype);
  }
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const versions = uploadedDocumentVersions(db, contract);
  const current = currentDocumentVersionNumber(contract, versions);
  const baseVersion = req.body.baseVersion !== undefined && req.body.baseVersion !== "" ? Number(req.body.baseVersion) : current;
  if (baseVersion !== current) {
    return res.status(409).json({ error: `Dokumen sudah diperbarui ke versi ${current} oleh pengguna lain. Muat ulang workspace sebelum menyimpan.`, currentVersion: current });
  }
  const editMethod = ["docx-inline", "pdf-overlay", "revision-upload"].includes(req.body.editMethod) ? req.body.editMethod : "revision-upload";
  const comment = String(req.body.comment || "").trim().slice(0, 500);
  let file = buildDocumentRef(req.file.buffer, stored, fileName, format, req.user!.name);
  let sourceFile: StoredDocumentRef | undefined;
  let method = editMethod;
  // Revisi .doc: simpan .doc apa adanya sbg sourceFile, versi kerjanya .docx
  // hasil konversi supaya langsung bisa dipratinjau & diedit.
  if (format === "doc" && isOfficeConverterAvailable()) {
    try {
      const out = await convertedDocxFor(req.file.buffer);
      const conv = await storeFile(out, key.replace(/\.doc$/i, "") + "-conv.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      sourceFile = file;
      file = buildDocumentRef(out, conv, fileName.replace(/\.doc$/i, "") + ".docx", "docx", req.user!.name);
      method = "revision-upload";
    } catch (err) {
      logger.warn({ err }, "Konversi revisi .doc gagal — disimpan sbg .doc");
    }
  }
  const ver = pushDocumentVersion(db, req, contract, file, {
    sourceFile,
    comment: comment || `Perubahan dokumen ke versi ${versions.length ? Math.max(...versions.map((v) => v.version)) + 1 : 1}`,
    basedOnVersion: baseVersion,
    editMethod: method,
  });
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Save Document Version",
    details: `Menyimpan dokumen versi ${ver.version} (dari versi ${baseVersion}, metode ${editMethod}): "${file.fileName}" · SHA-256 ${file.sha256.slice(0, 16)}… — original tetap utuh.`,
  });
  saveDB(db);
  res.json({ success: true, contract, version: ver });
});

// Cache hasil konversi .doc -> .docx utk pratinjau (per hash isi berkas).
const convertedCache = new Map<string, Buffer>();
async function convertedDocxFor(buf: Buffer): Promise<Buffer> {
  const key = sha256(buf);
  const hit = convertedCache.get(key);
  if (hit) return hit;
  const out = await convertDocToDocx(buf);
  convertedCache.set(key, out);
  if (convertedCache.size > 20) convertedCache.delete(convertedCache.keys().next().value!);
  return out;
}

// Karakter di luar Latin-1 tidak didukung StandardFonts pdf-lib (WinAnsi) dan
// akan membuat drawText() melempar error — ganti dgn padanan ASCII/tanda "?"
// supaya fallback di bawah tidak pernah gagal karena karakter aneh.
function sanitizeForStandardFont(s: string): string {
  return s
    .replace(/[‘’]/g, "'")
    .replace(/[“”]/g, '"')
    .replace(/[–—]/g, "-")
    .replace(/…/g, "...")
    .replace(/\t/g, "    ")
    .replace(/[^\x00-\xFF]/g, "?");
}

// Fallback konversi .docx -> PDF TANPA LibreOffice (100% npm, sudah jadi
// dependency proyek ini: mammoth + pdf-lib — tidak ada instalasi tambahan
// apa pun di server/komputer). Isi teks lengkap diambil apa adanya, tapi tata
// letak disederhanakan jadi teks polos berjajar (tanpa tabel, gambar, atau
// format asli seperti bold/rata tengah). Dipakai otomatis saat LibreOffice
// belum terpasang, supaya tombol "Download" -> PDF tetap selalu berfungsi.
async function plainTextDocxToPdf(buf: Buffer): Promise<Buffer> {
  const { value: rawText } = await mammoth.extractRawText({ buffer: buf });
  const pdfDoc = await PDFDocument.create();
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontSize = 11;
  const lineHeight = fontSize * 1.45;
  const pageWidth = 595.28; // A4 dalam point
  const pageHeight = 841.89;
  const margin = 56;
  const maxWidth = pageWidth - margin * 2;

  const lines: string[] = [];
  for (const rawPara of rawText.split(/\r?\n/)) {
    const para = sanitizeForStandardFont(rawPara);
    if (!para.trim()) { lines.push(""); continue; }
    let cur = "";
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const test = cur ? `${cur} ${word}` : word;
      if (cur && font.widthOfTextAtSize(test, fontSize) > maxWidth) {
        lines.push(cur);
        cur = word;
      } else {
        cur = test;
      }
    }
    lines.push(cur);
  }

  let page = pdfDoc.addPage([pageWidth, pageHeight]);
  let y = pageHeight - margin;
  for (const line of lines) {
    if (y < margin) {
      page = pdfDoc.addPage([pageWidth, pageHeight]);
      y = pageHeight - margin;
    }
    if (line) page.drawText(line, { x: margin, y, size: fontSize, font, color: rgb(0.12, 0.12, 0.12) });
    y -= lineHeight;
  }
  return Buffer.from(await pdfDoc.save());
}

// Cache hasil konversi .docx -> PDF utk unduhan format PDF (per hash isi berkas).
// Terpisah dari convertedCache (yang isinya .docx) supaya tidak tertukar.
const convertedPdfCache = new Map<string, Buffer>();
async function convertedPdfFor(buf: Buffer): Promise<Buffer> {
  const key = sha256(buf);
  const hit = convertedPdfCache.get(key);
  if (hit) return hit;
  // LibreOffice (bila terpasang) menghasilkan PDF yg identik dgn tata letak
  // asli. Kalau belum terpasang, fallback mammoth+pdf-lib di atas dipakai
  // otomatis supaya tombol PDF tetap selalu berfungsi — 100% gratis & open
  // source, tanpa instalasi tambahan.
  const out = isOfficeConverterAvailable()
    ? await convertDocxToPdf(buf)
    : await plainTextDocxToPdf(buf);
  convertedPdfCache.set(key, out);
  if (convertedPdfCache.size > 20) convertedPdfCache.delete(convertedPdfCache.keys().next().value!);
  return out;
}

function assertEditableUploadContract(contract: Contract | undefined, res: any): contract is Contract {
  if (!contract) { res.status(404).json({ error: "Contract not found" }); return false; }
  if (resolveDocumentSource(contract) !== "upload") { res.status(409).json({ error: "Versi dokumen hanya untuk kontrak hasil Upload Dokumen." }); return false; }
  if (contract.status !== "Draft") { res.status(400).json({ error: "Dokumen hanya bisa diubah selagi kontrak berstatus Draft." }); return false; }
  return true;
}

// Konversi versi aktif .doc -> .docx sebagai versi BARU (agar bisa diedit).
app.post("/api/contracts/:id/document-versions/convert", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const pre = findOwnedContract(loadDB(), req, req.params.id);
  if (!assertEditableUploadContract(pre, res)) return;
  const preVersions = uploadedDocumentVersions(loadDB(), pre);
  const cur = preVersions.find((v) => v.version === currentDocumentVersionNumber(pre, preVersions));
  if (!cur?.file || cur.file.format !== "doc") return res.status(400).json({ error: "Versi aktif bukan berkas .doc." });
  try {
    const out = await convertedDocxFor(await readStoredDocument(cur.file, uploadDir));
    const name = cur.file.fileName.replace(/\.doc$/i, "") + ".docx";
    const stored = await storeFile(out, `contractdoc-${pre.id.replace(/[^\w-]/g, "")}-${Date.now()}-conv.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    const db = loadDB();
    const contract = findOwnedContract(db, req, req.params.id)!;
    const versions = uploadedDocumentVersions(db, contract);
    const current = currentDocumentVersionNumber(contract, versions);
    if (current !== cur.version) return res.status(409).json({ error: "Dokumen sudah berubah. Muat ulang workspace." });
    const ver = pushDocumentVersion(db, req, contract, buildDocumentRef(out, stored, name, "docx", req.user!.name), {
      comment: `Konversi .doc → .docx agar bisa diedit (dari ${cur.isOriginal ? "original" : `versi ${cur.version}`})`,
      basedOnVersion: current, editMethod: "converted", sourceFile: cur.file,
    });
    pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Convert Document", details: `Konversi "${cur.file.fileName}" ke .docx sebagai versi ${ver.version}.` });
    saveDB(db);
    res.json({ success: true, contract, version: ver });
  } catch (err: any) {
    res.status(err?.status || 500).json({ error: err?.message || "Konversi gagal." });
  }
});

// "Edit seperti Word": ubah versi aktif PDF -> .docx sebagai versi BARU
// (pdf-to-docx.ts, tanpa Python/layanan luar). PDF-nya tetap tersimpan utuh
// di versi sebelumnya & jadi sourceFile versi baru ini.
app.post("/api/contracts/:id/document-versions/pdf-to-docx", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const pre = findOwnedContract(loadDB(), req, req.params.id);
  if (!assertEditableUploadContract(pre, res)) return;
  const preVersions = uploadedDocumentVersions(loadDB(), pre);
  const cur = preVersions.find((v) => v.version === currentDocumentVersionNumber(pre, preVersions));
  if (!cur?.file || cur.file.format !== "pdf") return res.status(400).json({ error: "Versi aktif bukan berkas PDF." });
  try {
    const { docx, stats } = await convertPdfToDocx(await readStoredDocument(cur.file, uploadDir));
    const baseName = (preVersions.find((v) => v.isOriginal)?.file?.fileName || cur.file.fileName).replace(/\.pdf$/i, "").replace(/\s*\(v\d+\)$/, "");
    const db = loadDB();
    const contract = findOwnedContract(db, req, req.params.id)!;
    const versions = uploadedDocumentVersions(db, contract);
    const current = currentDocumentVersionNumber(contract, versions);
    if (current !== cur.version) return res.status(409).json({ error: "Dokumen sudah berubah. Muat ulang workspace." });
    const nextNum = versions.length ? Math.max(...versions.map((v) => v.version)) + 1 : 1;
    const stored = await storeFile(docx, `contractdoc-${contract.id.replace(/[^\w-]/g, "")}-${Date.now()}-pdf2docx.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    const ver = pushDocumentVersion(db, req, contract, buildDocumentRef(docx, stored, `${baseName} (v${nextNum}).docx`, "docx", req.user!.name), {
      comment: `Diubah dari PDF ke Word agar bisa diedit seperti Word (dari ${cur.isOriginal ? "original" : `versi ${cur.version}`})`,
      basedOnVersion: current, editMethod: "pdf-to-docx", sourceFile: cur.file,
    });
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber, action: "Convert Document",
      details: `Konversi PDF "${cur.file.fileName}" ke Word sebagai versi ${ver.version} (${stats.paragraphs} paragraf, ${stats.tables} tabel, ${stats.images} gambar). PDF asli tetap utuh.`,
    });
    saveDB(db);
    res.json({ success: true, contract, version: ver, stats });
  } catch (err: any) {
    if (!err?.status) logger.error({ err, contractId: pre.id }, "Gagal mengubah PDF ke Word");
    res.status(err?.status || 500).json({ error: err?.message || "Gagal mengubah PDF ke Word." });
  }
});

// Tata letak teks PDF (baris-baris yang bisa diedit) utk versi tertentu.
app.get("/api/contracts/:id/document/pdf-layout", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const versions = uploadedDocumentVersions(db, contract);
  const q = String(req.query.version ?? "current");
  const wanted = q === "current" ? currentDocumentVersionNumber(contract, versions) : Number(q);
  const ver = versions.find((v) => v.version === wanted);
  if (!ver?.file || ver.file.format !== "pdf") return res.status(400).json({ error: "Versi ini bukan PDF." });
  try {
    const layout = await extractPdfLayout(await readStoredDocument(ver.file, uploadDir));
    res.json({ version: ver.version, ...layout });
  } catch (err: any) {
    logger.error({ err, contractId: contract.id }, "Gagal membaca tata letak teks PDF");
    res.status(err?.status || 500).json({ error: err?.message || "Gagal membaca teks PDF." });
  }
});

// Simpan edit TEKS ASLI PDF (+ teks baru & redaksi) sebagai versi baru.
app.post("/api/contracts/:id/document-versions/pdf-edit", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const pre = findOwnedContract(loadDB(), req, req.params.id);
  if (!assertEditableUploadContract(pre, res)) return;
  const preVersions = uploadedDocumentVersions(loadDB(), pre);
  const current0 = currentDocumentVersionNumber(pre, preVersions);
  const baseVersion = req.body.baseVersion !== undefined ? Number(req.body.baseVersion) : current0;
  if (baseVersion !== current0) return res.status(409).json({ error: `Dokumen sudah diperbarui ke versi ${current0}. Muat ulang workspace sebelum menyimpan.`, currentVersion: current0 });
  const base = preVersions.find((v) => v.version === current0);
  if (!base?.file || base.file.format !== "pdf") return res.status(400).json({ error: "Versi aktif bukan PDF." });
  const edits = Array.isArray(req.body.edits) ? req.body.edits.slice(0, 2000).map((e: any) => ({ lineId: String(e.lineId), oldText: String(e.oldText ?? ""), newText: String(e.newText ?? "").slice(0, 2000) })) : [];
  const addTexts = Array.isArray(req.body.addTexts) ? req.body.addTexts.slice(0, 500).map((a: any) => ({ page: Number(a.page), x: Number(a.x), y: Number(a.y), text: String(a.text ?? "").slice(0, 4000), size: Number(a.size) })) : [];
  const covers = Array.isArray(req.body.covers) ? req.body.covers.slice(0, 500).map((c: any) => ({ page: Number(c.page), x: Number(c.x), y: Number(c.y), w: Number(c.w), h: Number(c.h) })) : [];
  if (!edits.length && !addTexts.some((a: any) => a.text.trim()) && !covers.length) return res.status(400).json({ error: "Tidak ada perubahan untuk disimpan." });
  try {
    const result = await applyPdfEdits(await readStoredDocument(base.file, uploadDir), { edits, addTexts, covers });
    const originalName = (preVersions.find((v) => v.isOriginal)?.file?.fileName || base.file.fileName).replace(/\.pdf$/i, "").replace(/\s*\(v\d+\)$/, "");
    const db = loadDB();
    const contract = findOwnedContract(db, req, req.params.id)!;
    const versions = uploadedDocumentVersions(db, contract);
    const current = currentDocumentVersionNumber(contract, versions);
    if (current !== current0) return res.status(409).json({ error: "Dokumen sudah diperbarui oleh pengguna lain. Muat ulang workspace." });
    const nextNum = versions.length ? Math.max(...versions.map((v) => v.version)) + 1 : 1;
    const stored = await storeFile(result.pdf, `contractdoc-${contract.id.replace(/[^\w-]/g, "")}-${Date.now()}-v${nextNum}.pdf`, "application/pdf");
    const summary = [
      result.changedLines ? `${result.changedLines} baris teks diubah` : "",
      result.added ? `${result.added} teks baru` : "",
      result.covered ? `${result.covered} area dihapus (redaksi)` : "",
    ].filter(Boolean).join(", ");
    const ver = pushDocumentVersion(db, req, contract, buildDocumentRef(result.pdf, stored, `${originalName} (v${nextNum}).pdf`, "pdf", req.user!.name), {
      comment: String(req.body.comment || "").trim().slice(0, 500) || summary,
      basedOnVersion: current, editMethod: "pdf-text",
    });
    pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Save Document Version", details: `Edit teks PDF → versi ${ver.version} (${summary}${result.fallbackLines ? `; ${result.fallbackLines} baris memakai font pengganti` : ""}). Original tetap utuh.` });
    saveDB(db);
    res.json({ success: true, contract, version: ver, fallbackLines: result.fallbackLines });
  } catch (err: any) {
    logger.error({ err, contractId: pre.id }, "Gagal menerapkan edit PDF");
    res.status(err?.status || 500).json({ error: err?.message || "Gagal menyimpan edit PDF." });
  }
});

// Kembalikan ke versi lama = buat versi BARU yang menunjuk berkas versi itu
// (riwayat tidak pernah ditulis ulang/dihapus).
// ---------------------------------------------------------------------------
// TINJAUAN DENGAN TRACK CHANGES (internal & eksternal) — SATU DOKUMEN, seperti Word.
// Peninjau membuka dokumen utama di editor Word dalam mode tinjau (Lacak Perubahan dipaksa menyala): semua
// tambah/ganti/coret & komentar tercatat dengan nama + waktu di DALAM berkas itu sendiri. Versi bersih/versi
// coretan = cara melihat (Mode Tampilan: Final / Markup), bukan berkas terpisah. Terima/Tolak tidak wajib;
// selama tidak ditekan, semua jejak tetap ada.
// ---------------------------------------------------------------------------
const REVIEW_DOC_STATUSES = ["Draft", "OnReview", "ApprovedInternal", "ReviewEksternal", "FinalReview"];

async function reviewBaseBuffer(db: any, contract: Contract): Promise<{ buf: Buffer; file: StoredDocumentRef; version: number } | null> {
  const versions = uploadedDocumentVersions(db, contract);
  const cur = currentDocumentVersionNumber(contract, versions);
  const ver = versions.find((v) => v.version === cur);
  const file = ver?.file;
  if (!file || file.format !== "docx") return null;
  let buf = await readStoredDocument(file, uploadDir);
  buf = await unhideLegacyLanguage(buf);
  return { buf, file, version: cur };
}

// ---------------------------------------------------------------------------
// PEMISAHAN MARKUP INTERNAL ↔ EKSTERNAL (lihat review-isolation.ts).
// Berkas dokumen utama = MASTER: menyimpan SEMUA markup (internal + eksternal) dan hanya dibuka tim internal.
// Pihak eksternal TIDAK PERNAH menerima master: tiap ronde dibuatkan SALINAN bersih (semua perubahan diterima —
// jadi HASIL revisi internal terlihat — tetapi markup, komentar & daftar penulis dibuang dari DALAM berkas).
// Markup eksternal dikerjakan di salinan itu lalu digabung kembali ke master dengan nama "(Pihak Eksternal)".
// Ini dilakukan di server (berkas yang dikirim), bukan disembunyikan di tampilan.
// ---------------------------------------------------------------------------
const externalCopyInflight = new Map<string, Promise<ExternalReviewCopy | null>>();

/** Salinan eksternal ronde berjalan; dibuat dari master saat pertama dibutuhkan (satu per ronde). */
async function ensureExternalCopy(contract: Contract): Promise<ExternalReviewCopy | null> {
  const round = contract.externalRoundCount || 0;
  const existing = contract.externalReviewCopy;
  if (existing && existing.round === round) return existing;
  const running = externalCopyInflight.get(contract.id);
  if (running) return running;
  const job = (async () => {
    const base = await reviewBaseBuffer(loadDB(), contract);
    if (!base) return null;
    const copyBuf = await buildExternalCopy(base.buf); // melempar error bila masih ada jejak internal (fail-closed)
    const safeId = contract.id.replace(/[^\w-]/g, "");
    const stored = await storeFile(copyBuf, `contractdoc-${safeId}-ext-r${round}-${Date.now()}.docx`, DOCX_MIME);
    const ref = buildDocumentRef(copyBuf, stored, base.file.fileName.replace(/\.docx$/i, "") + " (salinan eksternal).docx", "docx", "Sistem");
    const db = loadDB();
    const fresh = (db.contracts as Contract[]).find((c) => c.id === contract.id);
    if (!fresh) return null;
    if (!fresh.externalReviewCopy || fresh.externalReviewCopy.round !== round) {
      fresh.externalReviewCopy = { round, masterVersion: base.version, masterFile: base.file, baselineFile: ref, workFile: ref };
      saveDB(db);
    }
    return fresh.externalReviewCopy ?? null;
  })().finally(() => externalCopyInflight.delete(contract.id));
  externalCopyInflight.set(contract.id, job);
  return job;
}

/** Berkas .docx yang boleh dilihat/diunduh pihak eksternal: selalu salinan bersih, tidak pernah master. */
async function externalSafeDocx(contract: Contract, buf: Buffer): Promise<Buffer> {
  if (contract.status === "ReviewEksternal") {
    const copy = await ensureExternalCopy(contract);
    if (copy) return readStoredDocument(copy.workFile, uploadDir);
  }
  return buildExternalCopy(buf);
}

/** Berkas Word apa pun yang keluar ke pihak eksternal (link TTD/rilis) dibersihkan dulu; PDF/gambar apa adanya. */
async function externalFacingBuffer(buf: Buffer, mime: string): Promise<Buffer> {
  if (/wordprocessingml/i.test(mime) || sniffFormat(buf, "x.docx") === "docx") return buildExternalCopy(buf);
  return buf;
}

/** Simpan hasil review eksternal: berkas kerja eksternal selalu disimpan; markupnya digabung ke master bila bisa. */
async function saveExternalReviewResult(
  contract: Contract, buf: Buffer, reviewer: string, ip: string | undefined,
): Promise<{ ok: true; message?: undefined } | { ok: false; message: string }> {
  const copy = contract.externalReviewCopy;
  if (!copy || copy.round !== (contract.externalRoundCount || 0)) return { ok: false, message: "Salinan eksternal ronde ini tidak ditemukan." };
  const baselineBuf = await readStoredDocument(copy.baselineFile, uploadDir);
  // Penjaga: tamu hanya boleh menambah jejak. Tampilan "Original" harus sama dengan salinan yang dikirim.
  if ((await originalTextOf(buf)) !== (await originalTextOf(baselineBuf))) return { ok: false, message: "Ada perubahan di luar Track Changes. Aktifkan Lacak Perubahan lalu ulangi." };
  const safeId = contract.id.replace(/[^\w-]/g, "");
  const prevWorkBuf = await readStoredDocument(copy.workFile, uploadDir);
  const workStored = await storeFile(buf, `contractdoc-${safeId}-ext-r${copy.round}-work-${Date.now()}.docx`, DOCX_MIME);
  const workRef = buildDocumentRef(buf, workStored, copy.baselineFile.fileName, "docx", reviewer);
  // Selalu digabung dari master awal ronde + berkas kerja terbaru, sehingga simpan berulang tidak menggandakan markup.
  const masterBuf = await unhideLegacyLanguage(await readStoredDocument(copy.masterFile, uploadDir));
  const merged = await mergeExternalMarkup({ master: masterBuf, baseline: baselineBuf, returned: buf });
  let mergedRef: StoredDocumentRef | null = null;
  if (merged.ok) {
    const mStored = await storeFile(merged.buf, `contractdoc-${safeId}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`, DOCX_MIME);
    mergedRef = buildDocumentRef(merged.buf, mStored, copy.masterFile.fileName, "docx", reviewer);
  }

  const db = loadDB();
  const c = (db.contracts as Contract[]).find((x) => x.id === contract.id);
  if (!c || !c.externalReviewCopy || c.externalReviewCopy.round !== copy.round) return { ok: false, message: "Ronde review eksternal sudah berganti." };
  c.externalReviewCopy.workFile = workRef;
  const actor = { user: { id: "external", name: reviewer, role: "External" }, ip, query: { tenantId: c.tenantId }, body: {} } as unknown as AuthedRequest;
  const now = new Date().toISOString();
  // Tracklog: perubahan eksternal baru (dibanding simpanan sebelumnya) dicatat terpisah dari markup.
  await recordTracklogFromDocx(db, c, prevWorkBuf, buf, { source: "external-merge", side: "external", documentVersion: copy.masterVersion });
  if (merged.ok && mergedRef) {
    const versions = uploadedDocumentVersions(db, c);
    const cur = currentDocumentVersionNumber(c, versions);
    const curVer = versions.find((v) => v.version === cur);
    if (curVer && (curVer.working || curVer.editMethod === "review")) {
      curVer.file = mergedRef; curVer.updatedAt = now; curVer.updatedBy = reviewer;
      c.currentDocument = mergedRef; c.updatedAt = now;
    } else {
      pushDocumentVersion(db, actor, c, mergedRef, { comment: "Tinjauan eksternal (Track Changes) — digabung ke master", basedOnVersion: copy.masterVersion, editMethod: "review" });
    }
    c.externalUnmerged = (c.externalUnmerged || []).filter((u) => u.round !== copy.round);
    pushAudit(db, actor, {
      contractId: c.id, contractNumber: c.contractNumber, action: "Review Track Changes",
      details: `${reviewer} menyimpan markup eksternal ronde ${copy.round}; digabung ke master (${merged.stats.inserted} sisipan, ${merged.stats.deleted} coretan, ${merged.stats.comments} komentar, ${merged.stats.paragraphsAdded} paragraf baru). SHA-256 ${mergedRef.sha256.slice(0, 16)}…`,
    });
  } else if (!merged.ok) {
    c.externalUnmerged = [...(c.externalUnmerged || []).filter((u) => u.round !== copy.round), { round: copy.round, savedAt: now, by: reviewer, file: workRef, reason: merged.reason }];
    pushAudit(db, actor, {
      contractId: c.id, contractNumber: c.contractNumber, action: "Review Eksternal Belum Digabung",
      details: `${reviewer} menyimpan berkas review eksternal ronde ${copy.round}, tetapi belum bisa digabung otomatis ke master: ${merged.reason}. Master tidak diubah; berkas eksternal tersimpan utuh (SHA-256 ${workRef.sha256.slice(0, 16)}…).`,
    });
    pushNotif(db, c.tenantId, {
      title: "Markup Eksternal Perlu Digabung Manual",
      message: `Berkas review eksternal kontrak "${c.title}" tersimpan, tetapi belum bisa digabung otomatis ke master (${merged.reason}).`,
      type: "warning", contractId: c.id,
    });
  }
  saveDB(db);
  return { ok: true };
}

// Markup eksternal yang gagal digabung otomatis: unduh berkasnya / coba gabung lagi ke master saat ini.
// Penggabung memvalidasi sendiri (teks "terima semua" master harus = salinan yang dikirim, tampilan Original master
// tidak berubah, markup internal tidak berkurang) → kalau master sudah diubah isinya sejak itu, ditolak aman.
app.get("/api/contracts/:id/external-unmerged/file", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const entry = (contract.externalUnmerged || []).slice(-1)[0];
  if (!entry) return res.status(404).json({ error: "Tidak ada berkas eksternal yang belum digabung." });
  try {
    const buf = await readStoredDocument(entry.file, uploadDir);
    res.setHeader("Content-Type", DOCX_MIME);
    res.setHeader("Content-Disposition", contentDisposition("attachment", `${entry.file.fileName.replace(/\.docx$/i, "")} (eksternal ${entry.by}).docx`));
    res.send(buf);
  } catch (err: any) { res.status(err?.status || 500).json({ error: err?.message || "Gagal membaca berkas." }); }
});

app.post("/api/contracts/:id/external-unmerged/retry", requireAuth, requirePerm("contract.edit"), async (req: AuthedRequest, res) => {
  const db0 = loadDB();
  const contract = findOwnedContract(db0, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const entry = (contract.externalUnmerged || []).slice(-1)[0];
  const copy = contract.externalReviewCopy;
  if (!entry || !copy || copy.round !== entry.round) return res.status(400).json({ error: "Tidak ada berkas eksternal ronde ini yang menunggu digabung." });
  if (contract.status === "ReviewEksternal") return res.status(409).json({ error: "Review eksternal masih berjalan — penggabungan terjadi otomatis saat pihak eksternal menyimpan." });
  const base = await reviewBaseBuffer(db0, contract);
  if (!base) return res.status(400).json({ error: "Dokumen utama bukan berkas Word." });
  const [baselineBuf, returned] = await Promise.all([readStoredDocument(copy.baselineFile, uploadDir), readStoredDocument(entry.file, uploadDir)]);
  const merged = await mergeExternalMarkup({ master: base.buf, baseline: baselineBuf, returned });
  if (!merged.ok) return res.status(422).json({ error: `Masih belum bisa digabung: ${merged.reason}` });
  const safeId = contract.id.replace(/[^\w-]/g, "");
  const mStored = await storeFile(merged.buf, `contractdoc-${safeId}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`, DOCX_MIME);
  const mergedRef = buildDocumentRef(merged.buf, mStored, base.file.fileName, "docx", entry.by);
  const db = loadDB();
  const c = (db.contracts as Contract[]).find((x) => x.id === contract.id);
  if (!c) return res.status(404).json({ error: "Contract not found" });
  const versions = uploadedDocumentVersions(db, c);
  if (currentDocumentVersionNumber(c, versions) !== base.version) return res.status(409).json({ error: "Dokumen baru saja berubah — coba lagi." });
  pushDocumentVersion(db, req, c, mergedRef, { comment: `Tinjauan eksternal ${entry.by} (Track Changes) — digabung ulang ke master`, basedOnVersion: base.version, editMethod: "review" });
  c.externalUnmerged = c.externalUnmerged.filter((u) => u.round !== entry.round);
  if (!c.externalUnmerged.length) c.externalUnmerged = undefined;
  c.updatedAt = new Date().toISOString();
  pushAudit(db, req, {
    contractId: c.id, contractNumber: c.contractNumber, action: "Review Track Changes",
    details: `${req.user!.name} menggabung ulang markup eksternal ${entry.by} ronde ${entry.round} ke master (${merged.stats.inserted} sisipan, ${merged.stats.deleted} coretan, ${merged.stats.comments} komentar, ${merged.stats.paragraphsAdded} paragraf baru). SHA-256 ${mergedRef.sha256.slice(0, 16)}…`,
  });
  saveDB(db);
  res.json({ success: true, stats: merged.stats, contract: c });
});

function reviewEditorConfig(oo: ReturnType<typeof onlyOfficeSettings>, contract: Contract, base: { file: StoredDocumentRef; version: number }, who: { id: string; name: string }, keyVariant = "rv", nav?: { configUrl: string; guid: string; options: Record<string, unknown> }) {
  const session = randomUUID();
  const claims = { contractId: contract.id, version: base.version, userId: who.id, tenantId: contract.tenantId, session, reviewer: who.name };
  const fileUrl = `${oo.appUrl}/api/onlyoffice/review-file/${contract.id}?t=${encodeURIComponent(signLink(oo, { ...claims, kind: "rfile" }, OO_FILE_TTL))}`;
  const callbackUrl = `${oo.appUrl}/api/onlyoffice/review-callback/${contract.id}?t=${encodeURIComponent(signLink(oo, { ...claims, kind: "rcallback" }, OO_FILE_TTL))}`;
  return buildEditorConfig(oo, {
    contractId: contract.id, fileName: base.file.fileName, version: base.version, sha256: base.file.sha256,
    canEdit: false, review: true, keyVariant, user: who, fileUrl, callbackUrl, nav,
  });
}

app.get("/api/contracts/:id/review-doc/config", requireAuth, async (req: AuthedRequest, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.json({ enabled: false });
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (resolveDocumentSource(contract) !== "upload") return res.json({ enabled: false });
  if (!REVIEW_DOC_STATUSES.includes(contract.status)) return res.status(403).json({ error: "Dokumen tidak sedang dalam tahap tinjauan." });
  if (!canReviewContract(viewerOf(db, req), contract, actionOverridesFor(db, contract.tenantId))) return res.status(403).json({ error: "Anda belum ditunjuk untuk meninjau dokumen ini." });
  const base = await reviewBaseBuffer(db, contract);
  if (!base) return res.json({ enabled: false });
  const config = reviewEditorConfig(oo, contract, base, { id: req.user!.id, name: req.user!.name }, "rv", navPluginFor(req));
  res.json({ enabled: true, documentServerUrl: oo.publicUrl, config });
});

app.get("/api/onlyoffice/review-file/:id", async (req, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.status(404).end();
  const claims = verifyLink(oo, req.query.t, "rfile", req.params.id);
  if (!claims) return res.status(401).json({ error: "Tautan tidak valid atau kedaluwarsa." });
  const db = loadDB();
  const contract = (db.contracts as Contract[]).find((c) => c.id === claims.contractId && c.tenantId === claims.tenantId);
  if (!contract) return res.status(404).end();
  try {
    // Tamu eksternal HANYA dilayani salinan bersih ronde ini — tidak pernah master yang berisi markup internal.
    const buf = claims.userId === "external"
      ? (contract.externalReviewCopy && contract.externalReviewCopy.round === (contract.externalRoundCount || 0)
        ? await readStoredDocument(contract.externalReviewCopy.workFile, uploadDir) : null)
      : (await reviewBaseBuffer(db, contract))?.buf ?? null;
    if (!buf) return res.status(404).end();
    res.setHeader("Content-Type", DOCX_MIME);
    res.setHeader("Content-Length", buf.length);
    res.setHeader("Cache-Control", "private, no-store");
    res.send(buf);
  } catch (err) {
    logger.error({ err, contractId: contract.id }, "ONLYOFFICE: gagal membaca berkas tinjauan");
    res.status(500).end();
  }
});

app.post("/api/onlyoffice/review-callback/:id", async (req, res) => {
  const oo = onlyOfficeSettings();
  const fail = (msg: string) => { logger.warn({ contractId: req.params.id, msg }, "ONLYOFFICE review-callback: simpan ditolak"); return res.json({ error: 1, message: msg }); };
  if (!oo.enabled) return fail("ONLYOFFICE tidak aktif");
  const claims = verifyLink(oo, req.query.t, "rcallback", req.params.id);
  if (!claims) return res.status(401).json({ error: 1, message: "Tautan tidak valid atau kedaluwarsa." });
  const ds = verifyDsRequest(oo, req.headers, req.body);
  if (!ds) return res.status(403).json({ error: 1, message: "Tanda tangan Document Server tidak valid." });
  const status = Number(ds.status);
  logger.info({ contractId: req.params.id, status }, "ONLYOFFICE review-callback diterima");
  const editorUsers: string[] = [claims.userId, ...(Array.isArray(ds.users) ? ds.users.map((u: unknown) => String(u)) : [])];
  // 4 = editor ditutup tanpa perubahan → tidak ada lagi perubahan yang "belum tersimpan".
  if (status === 4) { clearEditorPending(claims.contractId, "", ...editorUsers); return res.json({ error: 0 }); }
  if (status !== 2 && status !== 6) return res.json({ error: 0 });
  if (!isAllowedDsDownloadUrl(oo, ds.url)) return fail("Alamat hasil edit tidak diizinkan");
  try {
    const dl = await fetch(rewriteDsUrlToInternal(oo, ds.url));
    if (!dl.ok) return fail(`Gagal mengunduh hasil tinjauan (${dl.status})`);
    const buf = Buffer.from(await dl.arrayBuffer());
    if (buf.length > 40 * 1024 * 1024) return fail("Berkas terlalu besar");
    if (sniffFormat(buf, "x.docx") !== "docx") return fail("Hasil tinjauan bukan berkas Word yang valid");
    const db = loadDB();
    const contract = (db.contracts as Contract[]).find((c) => c.id === claims.contractId && c.tenantId === claims.tenantId);
    if (!contract) return fail("Kontrak tidak ditemukan");
    if (!REVIEW_DOC_STATUSES.includes(contract.status)) return fail("Dokumen tidak sedang dalam tahap tinjauan.");
    if (claims.userId === "external") {
      // Tamu eksternal bekerja di SALINAN bersih; markupnya digabung ke master (master tidak pernah dikirim ke tamu).
      if (contract.status !== "ReviewEksternal") return fail("Review eksternal sedang tidak dibuka.");
      const saved = await saveExternalReviewResult(contract, buf, claims.reviewer || "Pihak Eksternal", req.ip);
      if (saved.ok) clearEditorPending(contract.id, externalSessionKey(contract), "external");
      return saved.ok ? res.json({ error: 0 }) : fail(saved.message);
    }
    // Selama Review Eksternal berjalan, master dikunci: perubahan internal akan tertimpa saat markup eksternal digabung.
    if (contract.status === "ReviewEksternal") return fail("Dokumen terkunci selama Review Eksternal berjalan. Perubahan internal bisa dilakukan setelah ronde ini selesai.");
    const base = await reviewBaseBuffer(db, contract);
    if (!base) return fail("Dokumen utama tidak ditemukan");
    // Penjaga: peninjau hanya boleh menambah jejak (Track Changes/komentar). Tampilan "Original" (semua perubahan
    // ditolak) harus sama persis dengan dokumen sebelum ditinjau — tidak boleh ada ubahan diam-diam di luar jejak.
    if ((await originalTextOf(buf)) !== (await originalTextOf(base.buf))) {
      return fail("Ada perubahan di luar Track Changes. Aktifkan Lacak Perubahan lalu ulangi.");
    }
    const key = `contractdoc-${contract.id.replace(/[^\w-]/g, "")}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`;
    const stored = await storeFile(buf, key, DOCX_MIME);
    const file = buildDocumentRef(buf, stored, base.file.fileName, "docx", claims.reviewer || "Peninjau");
    if (base.file.sha256 === file.sha256) { clearEditorPending(contract.id, "", ...editorUsers); return res.json({ error: 0 }); }
    const versions = uploadedDocumentVersions(db, contract);
    const curVer = versions.find((v) => v.version === base.version);
    if (curVer && (curVer.working || curVer.editMethod === "review")) {
      // Jejak peninjau menumpuk di satu versi tinjauan; siapa mengubah apa tercatat di dalam berkas.
      curVer.file = file;
      curVer.updatedAt = new Date().toISOString();
      curVer.updatedBy = claims.reviewer || "Peninjau";
      contract.currentDocument = file;
      contract.updatedAt = curVer.updatedAt;
    } else {
      const actor = { user: { id: claims.userId, name: claims.reviewer || "Peninjau", role: claims.userId === "external" ? "External" : "User" }, ip: req.ip, query: { tenantId: claims.tenantId }, body: {} } as unknown as AuthedRequest;
      pushDocumentVersion(db, actor, contract, file, { comment: "Tinjauan (Track Changes)", basedOnVersion: base.version, editMethod: "review" });
    }
    pushAudit(db, { user: { id: claims.userId, name: claims.reviewer || "Peninjau", role: claims.userId === "external" ? "External" : "User" }, ip: req.ip, query: { tenantId: claims.tenantId }, body: {} } as unknown as AuthedRequest, {
      contractId: contract.id, contractNumber: contract.contractNumber, action: "Review Track Changes",
      details: `${claims.reviewer || "Peninjau"} menyimpan perubahan tinjauan (Track Changes) · SHA-256 ${file.sha256.slice(0, 16)}…`,
    });
    // Tracklog: perubahan baru (dibanding berkas sebelum disimpan) dicatat terpisah dari markup di berkas.
    await recordTracklogFromDocx(db, contract, base.buf, buf, { source: "editor", side: "internal", documentVersion: base.version });
    saveDB(db);
    // SSE: lihat catatan di /api/onlyoffice/callback/:id — hanya terkirim kalau isi benar-benar berubah
    // (early-return sha256 sama di atas) dan sudah tersimpan. Tidak membawa isi dokumen/markup.
    emitReviewEvent(contract.id, "document-saved", { by: claims.reviewer || "Peninjau", version: base.version });
    clearEditorPending(contract.id, "", ...editorUsers);
    res.json({ error: 0 });
  } catch (err: any) {
    logger.error({ err, contractId: claims.contractId }, "ONLYOFFICE: gagal menyimpan hasil tinjauan");
    fail(err?.message || "Gagal menyimpan");
  }
});

// Viewer READ-ONLY utk VERSI ARSIP (mis. V.1 setelah Translate membuat V.2) — dua mode:
// "final" = acceptAllChanges (hasil akhir tanpa coretan), "marked" = markup Track Changes ASLI apa
// adanya, dibaca langsung dari file versi itu sendiri (bukan rekonstruksi dari Tracklog — dua sumber
// informasi berbeda, lihat catatan di handler /translate). File versi arsip tidak PERNAH ditulis ulang
// oleh viewer ini (permissions.edit selalu false; callback-nya no-op).
app.get("/api/contracts/:id/document-versions/:version/view-config", requireAuth, async (req: AuthedRequest, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.json({ enabled: false });
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const versions = uploadedDocumentVersions(db, contract);
  const target = versions.find((v) => v.version === Number(req.params.version));
  if (!target?.file || target.file.format !== "docx") return res.json({ enabled: false });
  const mode: "final" | "marked" = req.query.mode === "marked" ? "marked" : "final";
  const claims = { contractId: contract.id, version: target.version, mode, userId: req.user!.id, tenantId: contract.tenantId, session: randomUUID() };
  const fileUrl = `${oo.appUrl}/api/onlyoffice/version-file/${contract.id}?t=${encodeURIComponent(signLink(oo, { ...claims, kind: "tfile" }, OO_FILE_TTL))}`;
  const callbackUrl = `${oo.appUrl}/api/onlyoffice/version-callback/${contract.id}?t=${encodeURIComponent(signLink(oo, { ...claims, kind: "tcallback" }, OO_FILE_TTL))}`;
  // keyVariant unik per versi+mode supaya sesi ONLYOFFICE-nya TERPISAH dari ruang co-editing dokumen aktif
  // (dan dari viewer versi/mode lain) — tidak akan pernah tergabung/collide satu sama lain.
  const config = buildEditorConfig(oo, {
    contractId: contract.id, fileName: target.file.fileName, version: target.version, sha256: target.file.sha256,
    canEdit: false, keyVariant: `arch-${target.version}-${mode}`, user: { id: req.user!.id, name: req.user!.name }, fileUrl, callbackUrl,
  });
  const curNum = currentDocumentVersionNumber(contract, versions);
  res.json({
    enabled: true, documentServerUrl: oo.publicUrl, config, mode,
    versionInfo: {
      version: target.version, comment: target.comment, updatedAt: target.updatedAt, updatedBy: target.updatedBy,
      documentLanguage: target.documentLanguage, bilingualLayout: target.bilingualLayout,
      translatedFromVersion: target.translatedFromVersion, isArchived: target.version !== curNum,
    },
  });
});

app.get("/api/onlyoffice/version-file/:id", async (req, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.status(404).end();
  const claims = verifyLink(oo, req.query.t, "tfile", req.params.id);
  if (!claims) return res.status(401).json({ error: "Tautan tidak valid atau kedaluwarsa." });
  const db = loadDB();
  const contract = (db.contracts as Contract[]).find((c) => c.id === claims.contractId && c.tenantId === claims.tenantId);
  if (!contract) return res.status(404).end();
  const target = uploadedDocumentVersions(db, contract).find((v) => v.version === claims.version);
  if (!target?.file) return res.status(404).end();
  try {
    let buf = await readStoredDocument(target.file, uploadDir);
    // "final" = Track Changes dianggap diterima utk TAMPILAN ini saja (file versi arsipnya sendiri tidak
    // pernah ditulis ulang). "marked" = apa adanya — ONLYOFFICE merender w:ins/w:del native dari docx.
    if (claims.mode !== "marked" && (await hasTrackedChanges(buf))) buf = await acceptAllChanges(buf);
    res.setHeader("Content-Type", DOCX_MIME);
    res.setHeader("Content-Length", buf.length);
    res.setHeader("Cache-Control", "private, no-store");
    res.send(buf);
  } catch (err) {
    logger.error({ err, contractId: contract.id }, "ONLYOFFICE: gagal membaca versi arsip");
    res.status(500).end();
  }
});

// Hanya-baca: viewer arsip TIDAK PERNAH menyimpan balik ke versi lama (permissions.edit selalu false di
// config di atas), tapi DS tetap mengirim callback status 4 (editor ditutup) — balas sukses tanpa
// melakukan apa pun, apa pun isinya, supaya file arsip terjamin tidak pernah berubah lewat jalur ini.
app.post("/api/onlyoffice/version-callback/:id", async (req, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.json({ error: 1 });
  const claims = verifyLink(oo, req.query.t, "tcallback", req.params.id);
  if (!claims) return res.status(401).json({ error: 1 });
  res.json({ error: 0 });
});

async function changeHistoryOf(contract: Contract) {
  const db = loadDB();
  const base = await reviewBaseBuffer(db, contract);
  if (!base) return { hasReview: false, changes: [], comments: [] };
  const hist = await readChangeHistory(base.buf);
  return { hasReview: hist.changes.length + hist.comments.length > 0, updatedAt: base.file.uploadedAt, ...hist };
}

// Riwayat perubahan (siapa mengubah apa, kapan) — dibaca dari dokumen utama.
app.get("/api/contracts/:id/review-changes", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  try { res.json(await changeHistoryOf(contract)); }
  catch (err: any) { res.status(500).json({ error: err?.message || "Gagal membaca riwayat perubahan." }); }
});

// Unduh: marked = berkas apa adanya (penuh coretan), clean = salinan dengan semua perubahan diterima.
app.get("/api/contracts/:id/review-doc/file", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  try {
    const base = await reviewBaseBuffer(db, contract);
    if (!base) return res.status(404).json({ error: "Dokumen Word tidak ditemukan." });
    const clean = req.query.kind === "clean";
    const buf = clean ? await acceptAllChanges(base.buf) : base.buf;
    const name = base.file.fileName.replace(/\.docx$/i, "") + (clean ? " (versi bersih).docx" : " (versi coretan).docx");
    res.setHeader("Content-Type", DOCX_MIME);
    res.setHeader("Content-Disposition", contentDisposition("attachment", name));
    res.send(buf);
  } catch (err: any) {
    res.status(500).json({ error: err?.message || "Gagal membuka berkas." });
  }
});

// Jadikan draf kerja sebagai versi permanen (user yang memutuskan kapan).
app.post("/api/contracts/:id/document-versions/commit", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (contract.status !== "Draft") return res.status(400).json({ error: "Dokumen hanya bisa diubah selagi kontrak berstatus Draft." });
  const versions = uploadedDocumentVersions(db, contract);
  const cur = currentDocumentVersionNumber(contract, versions);
  const ver = versions.find((v) => v.version === cur);
  if (!ver?.working) return res.status(400).json({ error: "Belum ada perubahan baru untuk disimpan sebagai versi." });
  const note = String(req.body?.comment || "").trim().slice(0, 300);
  ver.working = false;
  ver.comment = note || "Disimpan sebagai versi";
  ver.updatedBy = req.user!.name;
  ver.updatedAt = new Date().toISOString();
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber, action: "Save Document Version",
    details: `Menyimpan dokumen sebagai versi ${ver.version}${note ? `: "${note}"` : ""}.`,
  });
  saveDB(db);
  res.json({ success: true, contract, version: ver });
});

// Buang draf kerja: kembali ke versi permanen terakhir.
app.post("/api/contracts/:id/document-versions/discard-working", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (contract.status !== "Draft") return res.status(400).json({ error: "Dokumen hanya bisa diubah selagi kontrak berstatus Draft." });
  const versions = uploadedDocumentVersions(db, contract);
  const cur = currentDocumentVersionNumber(contract, versions);
  const ver = versions.find((v) => v.version === cur);
  if (!ver?.working) return res.status(400).json({ error: "Tidak ada perubahan yang bisa dibuang." });
  const prev = [...versions].filter((v) => v.version < cur && v.file).sort((a, b) => b.version - a.version)[0];
  if (!prev?.file) return res.status(400).json({ error: "Tidak ada versi sebelumnya." });
  db.versions = (db.versions as ContractVersion[]).filter((v) => v.id !== ver.id);
  contract.currentDocument = prev.file;
  contract.currentDocumentVersion = prev.version;
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber, action: "Discard Document Draft",
    details: `Membuang perubahan yang belum disimpan; kembali ke versi ${prev.version}.`,
  });
  saveDB(db);
  res.json({ success: true, contract });
});

app.post("/api/contracts/:id/document-versions/:version/restore", requireAuth, requirePerm("contract.edit"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  if (resolveDocumentSource(contract) !== "upload") return res.status(409).json({ error: "Versi dokumen hanya untuk kontrak hasil Upload Dokumen." });
  if (contract.status !== "Draft") return res.status(400).json({ error: "Dokumen hanya bisa diubah selagi kontrak berstatus Draft." });
  const versions = uploadedDocumentVersions(db, contract);
  const target = versions.find((v) => v.version === Number(req.params.version));
  if (!target?.file) return res.status(404).json({ error: "Versi tidak ditemukan." });
  const current = currentDocumentVersionNumber(contract, versions);
  if (target.version === current) return res.status(400).json({ error: "Versi ini sudah menjadi versi aktif." });
  const ver = pushDocumentVersion(db, req, contract, target.file, {
    comment: `Dikembalikan ke isi versi ${target.version}${target.isOriginal ? " (original)" : ""}`,
    basedOnVersion: current,
    editMethod: "revision-upload",
  });
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Restore Document Version",
    details: `Mengembalikan dokumen ke isi versi ${target.version} sebagai versi baru ${ver.version}.`,
  });
  saveDB(db);
  res.json({ success: true, contract, version: ver });
});

// 8. SMART RENEWAL ENGINE (klik perpanjang, AI atau sistem buat perpanjangan otomatis tahun berikutnya)
// Fitur "Perpanjang Kontrak" (POST /api/contracts/:id/renew) DIHAPUS. Kontrak yang perlu berlanjut dibuat
// sebagai dokumen baru atau Addendum. Field lama `renewedFromId` / `isAutoRenew` pada data kontrak dibiarkan
// (tidak dibaca lagi) supaya data historis tetap utuh — tidak ada tabel/kolom yang dihapus.


// 9. AUDIT TRAILS & NOTIFICATIONS
// Audit & notifikasi yang menyangkut kontrak hanya tampil bila kontraknya
// boleh dilihat pengguna (batas divisi / kontrak karyawan); yang tidak
// terkait kontrak tetap tampil seperti biasa.
function contractVisibilityFilter(db: any, req: AuthedRequest) {
  const viewer = viewerOf(db, req);
  const byId = new Map(scoped(db.contracts as Contract[], tenantOf(req)).map((c) => [c.id, c] as const));
  return (contractId?: string) => {
    if (!contractId) return true;
    const c = byId.get(contractId);
    return !c || canViewContract(viewer, c);
  };
}

app.get("/api/audits", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const ok = contractVisibilityFilter(db, req);
  const privileged = ["super_admin", "admin", "legal", "manajemen", "it_system"].includes(req.user!.role);
  res.json(scoped(db.audits as AuditTrail[], tenantOf(req)).filter((a) => ok(a.contractId) && (privileged || a.contractId || a.userId === req.user!.id)));
});

app.get("/api/notifications", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  // targetUserIds kosong/tidak ada = notifikasi seluruh tenant (perilaku lama,
  // sengaja tidak diubah). Kalau diisi, hanya orang yang disebut yang melihat —
  // dipakai eskalasi SLA supaya teguran keterlambatan tidak jadi pengumuman
  // sekantor.
  const ok = contractVisibilityFilter(db, req);
  const uid = req.user!.id;
  const mine = scoped(db.notifications as SystemNotification[], tenantOf(req))
    .filter((n) => !n.targetUserIds?.length || n.targetUserIds.includes(uid))
    .filter((n) => ok(n.contractId))
    // Status baca PER ORANG (readBy). Notifikasi lama tanpa readBy memakai
    // `read` global seperti dulu.
    .map((n) => ({ ...n, read: n.readBy ? !!n.readBy[uid] : !!n.read, readBy: undefined }));
  res.json(mine);
});

app.post("/api/notifications/read-all", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const uid = req.user!.id;
  const now = new Date().toISOString();
  (db.notifications as SystemNotification[]).forEach((n) => {
    // Hanya notifikasi yang memang terlihat oleh user ini, dan hanya untuk
    // DIA (readBy) — bukan menandai terbaca untuk seluruh perusahaan.
    // Catatan: ini TIDAK dihitung "membuka" pengumuman rilis — untuk itu
    // penerima harus mengklik notifikasinya (lihat /:id/open).
    if (n.tenantId === tid && (!n.targetUserIds?.length || n.targetUserIds.includes(uid))) {
      n.readBy = { ...(n.readBy || {}), [uid]: n.readBy?.[uid] || now };
    }
  });
  saveDB(db);
  res.json({ success: true });
});

// Penerima MEMBUKA (mengklik) satu notifikasi: tandai terbaca untuk dia. Bila
// notifikasinya pengumuman rilis internal, catat di pengumuman (openedBy) dan
// — kalau SEMUA penerima sudah membuka — naikkan kontrak Distribusi → Aktif.
app.post("/api/notifications/:id/open", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const uid = req.user!.id;
  const n = (db.notifications as SystemNotification[]).find((x) => x.id === req.params.id && x.tenantId === tid);
  if (!n || (n.targetUserIds?.length && !n.targetUserIds.includes(uid))) return res.status(404).json({ error: "Notifikasi tidak ditemukan" });
  const now = new Date().toISOString();
  n.readBy = { ...(n.readBy || {}), [uid]: n.readBy?.[uid] || now };
  let contractActivated = false;
  if (n.releaseAnnouncementId && n.contractId) {
    const c = (db.contracts as Contract[]).find((x) => x.id === n.contractId && x.tenantId === tid);
    const ann = c?.releaseAnnouncements?.find((a) => a.id === n.releaseAnnouncementId);
    if (c && ann && ann.userIds.includes(uid) && !ann.openedBy?.[uid]) {
      ann.openedBy = { ...(ann.openedBy || {}), [uid]: now };
      c.updatedAt = now;
      if (c.status === "Distribusi" && releaseAllOpened(c)) {
        c.status = "Aktif";
        contractActivated = true;
        const actor = { ...req, user: { ...req.user!, name: "Sistem" } } as AuthedRequest;
        pushAudit(db, req, {
          contractId: c.id, contractNumber: c.contractNumber,
          action: "Contract Active",
          details: `Semua penerima pengumuman rilis sudah membuka notifikasinya — kontrak "${c.title}" kini Aktif.`,
        });
        pushLinkedJobTimeline(db, c, actor, "Status → Aktif", "Semua penerima pengumuman rilis sudah membuka notifikasinya");
        const announcers = Array.from(new Set((c.releaseAnnouncements || []).map((a) => a.byId)));
        pushNotif(db, tid, {
          title: "Kontrak Aktif",
          message: `Semua penerima pengumuman rilis kontrak "${c.title}" (${c.contractNumber}) sudah membuka notifikasinya — status kini Aktif.`,
          type: "success", contractId: c.id, targetUserIds: announcers,
          legalJobId: ((db.legalJobs || []) as LegalJob[]).find((j) => j.linkedContractId === c.id && j.tenantId === tid)?.id,
        });
      }
    }
  }
  saveDB(db);
  res.json({ success: true, contractActivated });
});

// Manual trigger for the proactive expiry-reminder sweep (normally runs on
// its own 6h timer). Scoped to super_admin since the sweep evaluates
// contracts across every tenant, not just the caller's.
app.post("/api/reminders/run-check", requireAuth, requireRole("super_admin"), async (req: AuthedRequest, res) => {
  await runReminderCheck();
  res.json({ success: true });
});

// Database + uploads backup snapshots (local disk). super_admin-scoped since
// this touches the whole system's data, not just one tenant.
app.get("/api/admin/backups", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  res.json(listBackups());
});

app.post("/api/admin/backups/run", requireAuth, requireRole("super_admin"), async (req: AuthedRequest, res) => {
  try {
    const result = await runBackup();
    res.json({ success: true, ...result });
  } catch (err: any) {
    res.status(500).json({ error: err?.message || "Backup gagal" });
  }
});

// SMTP status + connection test. Credentials live in .env (infra-level,
// shared across tenants), so there's nothing tenant-specific to configure
// here — just whether the server-wide relay is reachable.
app.get("/api/admin/email/status", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  res.json({ configured: isEmailConfigured() });
});

app.post("/api/admin/email/test-connection", requireAuth, requireRole("super_admin"), async (req: AuthedRequest, res) => {
  const result = await testEmailConnection();
  res.json(result);
});

// Storage status: cloud (S3-compatible) vs local disk fallback. Same
// infra-level, cross-tenant scope as SMTP status above.
app.get("/api/admin/storage/status", requireAuth, requireRole("super_admin"), (req: AuthedRequest, res) => {
  res.json({ cloudConfigured: isStorageCloudBacked() });
});


// 10. AI ENDPOINTS (GEMINI INTEGRATION)

// AI 1: Suggest suitable template based on text prompt
app.post("/api/ai/suggest-template", requireAuth, async (req, res) => {
  const prompt = req.body.prompt;
  if (!prompt) {
    return res.status(400).json({ error: "Prompt is required" });
  }

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Rekomendasikan kategori kontrak dan sebutkan 3-5 pasal penting yang wajib dimasukkan untuk permintaan bisnis ini: "${prompt}". 
      Tanggapi dalam bentuk format JSON yang rapi dengan struktur:
      {
        "category": "Employment" | "Vendor" | "Customer" | "Legalitas Perusahaan" | "NDA" | "MOU" | "Rental" | "Services" | "Other",
        "recommendedTitle": "Judul Kontrak yang Disarankan",
        "reason": "Alasan penentuan kategori ini",
        "mandatoryClauses": [
          {"title": "Nama Pasal", "reason": "Penjelasan mengapa pasal ini wajib"}
        ],
        "variablesToAsk": ["Nama variabel yang harus ditanyakan ke pengguna"]
      }`,
      config: {
        responseMimeType: "application/json",
      }
    });

    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI template recommendation failed");
    aiErrorResponse(res, err, "AI failed to process. Please check GEMINI_API_KEY.");
  }
});

// AI 2: Compare text/clauses with current Indonesian Laws & Regulations (UU Ketenagakerjaan, UU Cipta Kerja, dll.)
app.post("/api/ai/compliance-check", requireAuth, async (req, res) => {
  const { title, clauses, category } = req.body;
  if (!clauses || !Array.isArray(clauses)) {
    return res.status(400).json({ error: "Clauses are required and must be an array" });
  }

  const contractFullText = clauses.map(c => `Pasal: ${c.title}\nIsi: ${c.content}`).join("\n\n");

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda adalah pakar hukum korporasi dan ketenagakerjaan di Indonesia. Tinjau dokumen draf kontrak atau pasal-pasal berikut (Kategori: ${category || 'Umum'}):
      
      === MULAI KONTRAK ===
      Judul: ${title || "Draf Agreement"}
      
      ${contractFullText}
      === AKHIR KONTRAK ===

      Analisislah draf di atas berdasarkan Undang-Undang dan Peraturan Republik Indonesia yang berlaku saat ini (seperti UU Ketenagakerjaan, UU Cipta Kerja No. 6 Tahun 2023, KUHPerdata, PP tentang PKWT, dll.). 
      Sebutkan apakah ada pasal yang TIDAK SESUAI, BERISIKO TINGGI, atau melanggar peraturan perundang-undangan saat ini.
      Berikan masukan berupa 'suggest' (saran perbaikan redaksional/pasal tambahan) dan highlight risiko hukumnya.
      
      Tanggapi dalam bentuk JSON dengan format berikut:
      {
        "isCompliant": boolean (true jika tidak ada pelanggaran hukum fatal, false jika ada resiko fatal),
        "overallSummary": "Ringkasan kepatuhan hukum kontrak ini",
        "violations": [
          {
            "clauseTitle": "Nama Pasal yang diperiksa",
            "issue": "Detail ketidaksesuaian dengan regulasi UU saat ini",
            "severity": "High" | "Medium" | "Low",
            "regulatoryReference": "Pasal atau UU rujukan (misal: Pasal 59 UU No 13/2003 jo UU Cipta Kerja)",
            "correctionSuggest": "Redaksional saran perbaikan pasal yang sah"
          }
        ],
        "missingEssentialClauses": [
          {
            "title": "Nama pasal esensial yang hilang dari draf",
            "suggestedText": "Teks standar klausa tersebut untuk dimasukkan",
            "importance": "Mengapa ini penting dimasukkan"
          }
        ]
      }`,
      config: {
        responseMimeType: "application/json",
      }
    });

    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI compliance checker failed");
    aiErrorResponse(res, err, "AI Compliance check failed. Please make sure GEMINI_API_KEY is configured.");
  }
});

// AI 3: Summarize and Extract variables automatically from raw text
app.post("/api/ai/extract-details", requireAuth, async (req, res) => {
  const { rawText } = req.body;
  if (!rawText) {
    return res.status(400).json({ error: "Raw contract text is required" });
  }

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Analisislah draf teks kontrak acak berikut dan ekstrak ringkasan penting serta nilai-nilai variabel yang terkandung di dalamnya.
      
      === TEKS DOKUMEN ===
      ${rawText}
      === AKHIR TEKS ===

      Tanggapi dalam format JSON sebagai berikut:
      {
        "title": "Judul kontrak yang diidentifikasi",
        "summaryPoints": ["Poin penting ringkasan isi kontrak..."],
        "variables": {
          "CompanyName": "Nama perusahaan pihak kesatu jika ditemukan",
          "VendorName": "Nama vendor/karyawan pihak kedua jika ditemukan",
          "EmployeeName": "Nama karyawan jika ini PKWT",
          "Position": "Jabatan jika PKWT",
          "Salary": "Gaji dalam bentuk angka atau null",
          "StartDate": "Tanggal mulai YYYY-MM-DD atau null",
          "EndDate": "Tanggal berakhir YYYY-MM-DD atau null",
          "ContractValue": "Nilai nominal total kontrak dalam bentuk angka atau null",
          "Currency": "Mata uang (misal: IDR, USD)"
        },
        "riskLevel": "Low" | "Medium" | "High",
        "riskAnalysis": "Analisis resiko draf teks ini"
      }`,
      config: {
        responseMimeType: "application/json",
      }
    });

    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI details extraction failed");
    aiErrorResponse(res, err, "AI failed to extract details.");
  }
});

// OCR form pendaftaran: baca PDF/scan yang BELUM didaftarkan dan ekstrak
// field-field Form Pendaftaran Dokumen langsung dari isinya, supaya user
// tinggal koreksi alih-alih mengetik semuanya manual. Nilai docType /
// party2Type / kategori dipilihkan dari daftar dinamis milik tenant (bukan
// nilai bebas) agar hasilnya langsung cocok dengan opsi dropdown form.
app.post("/api/ai/extract-registration", requireAuth, upload.single("file"), async (req: AuthedRequest, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded" });
  const db = loadDB();
  const tid = tenantOf(req);
  const md = withSettingsDefaults(rawSettingsFor(db, tid)).masterData;
  const categories = catsFor(db, tid);
  const docTypeNames = (md.docTypes || []).map((d: any) => (typeof d === "string" ? d : d.name));
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: [
        { inlineData: { mimeType: req.file.mimetype, data: req.file.buffer.toString("base64") } },
        {
          text: `Anda adalah asisten arsip legal. Baca dokumen kontrak/perjanjian ini (OCR bila hasil scan), lalu ekstrak data untuk form pendaftaran arsip.

Pilih nilai dari daftar berikut PERSIS seperti tertulis (jangan mengarang nilai di luar daftar; jika tidak yakin pilih yang paling mendekati):
- category (folder arsip): ${JSON.stringify(categories)}
- docType (jenis dokumen): ${JSON.stringify(docTypeNames)}
- party2Type (tipe pihak kedua): ${JSON.stringify(md.partyTypes || [])}
- currency: ${JSON.stringify(md.currencies || ["IDR"])}

Balas JSON:
{
  "title": "judul/nama dokumen sesuai isi",
  "category": "salah satu dari daftar category",
  "docType": "salah satu dari daftar docType",
  "party1Name": "nama pihak pertama atau null",
  "party2Name": "nama pihak kedua atau null",
  "party2Type": "salah satu dari daftar party2Type",
  "startDate": "YYYY-MM-DD atau null",
  "endDate": "YYYY-MM-DD atau null",
  "contractValue": 0,
  "currency": "salah satu dari daftar currency",
  "hasMaterai": true/false (apakah terlihat ada meterai/e-meterai pada dokumen),
  "notes": "ringkasan 1-2 kalimat isi dokumen"
}`,
        },
      ],
      config: { responseMimeType: "application/json" },
    });
    res.json(parseAiJson(response.text));
  } catch (err: any) {
    logger.error({ err }, "AI registration extraction failed");
    if (String(err?.message || "").includes("no pages")) {
      return res.status(400).json({ error: "Berkas PDF tidak valid / kosong — pastikan file PDF berisi halaman." });
    }
    aiErrorResponse(res, err, "Gagal membaca dokumen via OCR AI.");
  }
});

// DCS analogue of extract-registration above: OCR-autofill for the "Unggah
// Dokumen Jadi" path of the document-control creation wizard. Same
// inline-base64-to-Gemini shape, but constrains docTypeCode to this tenant's
// REAL Smart DCS document classes (not the contract module's masterData) so
// the suggestion is always something the wizard's dropdown can actually
// select — never a hallucinated code.
app.post("/api/ai/extract-dcs-metadata", requireAuth, upload.single("file"), async (req: AuthedRequest, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded" });
  const tid = tenantOf(req);
  try {
    const docTypes = await listDcsDocTypes(dcsPool, tid);
    const docTypeCodes = docTypes.map((d) => d.code);
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: [
        { inlineData: { mimeType: req.file.mimetype, data: req.file.buffer.toString("base64") } },
        {
          text: `Anda adalah asisten Document Control ISO 9001. Baca dokumen ini (OCR bila hasil scan), lalu usulkan data untuk mendaftarkannya sebagai dokumen terkontrol.

Pilih docTypeCode dari daftar berikut PERSIS seperti tertulis (jangan mengarang kode di luar daftar; jika tidak yakin pilih yang paling mendekati jenis dokumennya):
- docTypeCode: ${JSON.stringify(docTypeCodes)}

Balas JSON:
{
  "title": "judul dokumen sesuai isi",
  "docTypeCode": "salah satu dari daftar docTypeCode",
  "department": "nama departemen/divisi pemilik dokumen jika terlihat, atau null"
}`,
        },
      ],
      config: { responseMimeType: "application/json" },
    });
    const result = parseAiJson(response.text);
    // Defense in depth beyond the prompt constraint: never hand the wizard a
    // docTypeCode that doesn't actually exist for this tenant.
    if (result.docTypeCode && !docTypeCodes.includes(result.docTypeCode)) delete result.docTypeCode;
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI DCS metadata extraction failed");
    if (String(err?.message || "").includes("no pages")) {
      return res.status(400).json({ error: "Berkas PDF tidak valid / kosong — pastikan file PDF berisi halaman." });
    }
    aiErrorResponse(res, err, "Gagal membaca dokumen via OCR AI.");
  }
});



// Migrasi satu kali (idempoten) data kontrak era TTD/approval ke siklus hidup
// baru. Status legacy dipetakan: yang sudah selesai/disetujui → Aktif, yang
// masih di tengah proses → Draft; properti data TTD/approval yang tersisa di
// JSONB ikut dibersihkan. WAJIB jalan sebelum request pertama — /renew
// men-spread kontrak sumber, jadi properti lama bisa "bangkit" ke kontrak
// baru kalau belum disapu.
function migrateLegacyContracts() {
  const db = loadDB();
  const statusMap: Record<string, string> = {
    Request: "Draft", Review: "Draft", Approval: "Draft",
    Signed: "Aktif", Approved: "Aktif", Signature: "Aktif",
    Completed: "Archived",
  };
  const validStatuses = ["Draft", "OnReview", "ApprovedInternal", "ReviewEksternal", "FinalReview", "FullyApproved", "Arsip", "Distribusi", "Aktif", "TidakAktif", "Archived", "Terminated"];
  const staleProps = ["signToken", "externalSignFor", "externalSignEmail", "useEMeterai", "signatures", "approvalWorkflow", "currentApprovalStep"];
  let migrated = 0;
  for (const contract of db.contracts as any[]) {
    let changed = false;
    if (statusMap[contract.status]) { contract.status = statusMap[contract.status]; changed = true; }
    else if (!validStatuses.includes(contract.status)) { contract.status = "Draft"; changed = true; } // string tak dikenal → Draft (aman: bisa diedit, tidak terkunci palsu)
    for (const prop of staleProps) {
      if (prop in contract) { delete contract[prop]; changed = true; }
    }
    for (const party of contract.parties || []) {
      for (const p of ["signed", "signedAt", "signer"]) {
        if (p in party) { delete party[p]; changed = true; }
      }
    }
    if (changed) migrated++;
  }
  if (migrated > 0) {
    saveDB(db);
    logger.info({ migrated }, "Migrated legacy contracts to new Draft/Aktif lifecycle");
  }
}

// Struktur arsip eksternal standar (PT → Platform → Kategori → Jenis).
// Ditambahkan SEKALI per tenant, hanya MENAMBAH yang belum ada (tidak pernah
// menghapus/mengganti isian tenant). "Lainnya" tidak di-seed sebagai item:
// form selalu menyediakan pilihan "Lainnya" (isi manual) dengan sendirinya.
const EXTERNAL_CATEGORIES_SEED = [
  "PKS (Perjanjian Kerjasama)", "Perjanjian Layanan", "Perjanjian Integrasi Sistem",
  "Perjanjian Vendor/Pengadaan", "Perjanjian Kerahasiaan", "Perjanjian Sewa", "Perjanjian Promosi",
];
const EXTERNAL_DOCTYPES_SEED: { name: string; code: string }[] = [
  { name: "PKS", code: "PKS" }, { name: "MOU (Nota Kesepahaman)", code: "MOU" },
  { name: "Addendum", code: "ADD" }, { name: "NDA (Kerahasiaan)", code: "NDA" },
  { name: "DAK", code: "DAK" }, { name: "CI Surat Konfirmasi", code: "CI" },
  { name: "Surat Penawaran", code: "SPN" }, { name: "Surat Pernyataan", code: "SPY" },
  { name: "Surat Pemberitahuan", code: "SPB" }, { name: "Surat Teguran", code: "STG" },
  { name: "Surat Pengakhiran/Pemutusan", code: "SPP" }, { name: "Berita Acara", code: "BA" },
];
const COMPANY_PLATFORM_SEED: { match: RegExp; code: string; platforms: string[] }[] = [
  { match: /trans\s+berjaya\s+khatulistiwa/i, code: "TBK", platforms: ["Tiketux", "ASMaT", "H2H", "PP (Program Promosi)", "PAY", "PG", "REMEDIS", "BANK"] },
  { match: /garuda\s+kreasi\s+mahendra/i, code: "GKM", platforms: ["PAY", "PG", "Kuy MedEx", "ELOG", "GPS CCTV", "BANK"] },
];
// Jenis dokumen khusus KONTRAK KARYAWAN (appliesTo "employee").
const EMPLOYEE_DOCTYPES_SEED: { name: string; code: string }[] = [
  { name: "Surat Penawaran Kerja (Offering Letter)", code: "OL" },
  { name: "Perjanjian Magang", code: "PMG" },
  { name: "NDA / Perjanjian Kerahasiaan Karyawan", code: "NDK" },
  { name: "Perjanjian Ikatan Dinas", code: "PID" },
  { name: "Addendum / Perpanjangan PKWT", code: "APK" },
  { name: "Surat Pengangkatan Karyawan Tetap", code: "SPKT" },
  { name: "SK Mutasi / Promosi / Rotasi", code: "SKM" },
  { name: "Surat Peringatan (SP)", code: "SP" },
  { name: "Surat Pengunduran Diri", code: "SPD" },
  { name: "Surat PHK", code: "PHK" },
  { name: "Perjanjian Bersama (PB)", code: "PB" },
  { name: "Surat Keterangan Kerja (Paklaring)", code: "SKK" },
];
// Pisahkan modul: jenis yang masih "both" (belum pernah diatur) dibagi —
// yang kategorinya hanya Employment → Karyawan, sisanya → Eksternal; lalu
// tambahkan jenis khusus karyawan. Sekali per tenant (flag), hanya
// menambah/menandai, tidak menghapus.
function seedEmployeeTaxonomy() {
  const db = loadDB();
  let changed = false;
  for (const t of (db.tenants || []) as any[]) {
    const settings = rawSettingsFor(db, t.id);
    if (settings.employeeTaxonomySeedV1) continue;
    const md = withSettingsDefaults(settings).masterData;
    const docTypes = (md.docTypes || []).map((d: any) => {
      if (d.appliesTo === "external" || d.appliesTo === "employee") return d;
      const empOnly = Array.isArray(d.categories) && d.categories.length > 0 && d.categories.every((c: string) => c === "Employment");
      return { ...d, appliesTo: empOnly ? "employee" : "external" };
    });
    for (const e of EMPLOYEE_DOCTYPES_SEED) {
      if (docTypes.some((x: any) => String(x.name).toLowerCase() === e.name.toLowerCase())) continue;
      docTypes.push({ id: "dt-emp-" + e.code.toLowerCase() + "-" + Date.now().toString(36), name: e.name, code: e.code, extraCodes: [], categories: [], defaultTemplateId: "", numberMask: "", appliesTo: "employee" });
    }
    setSettingsFor(db, t.id, { ...settings, masterData: { ...(settings.masterData || {}), docTypes }, employeeTaxonomySeedV1: true });
    changed = true;
  }
  if (changed) {
    saveDB(db);
    logger.info("Seeded employee contract taxonomy (jenis dokumen karyawan, pemisahan modul)");
  }
}

function seedExternalTaxonomy() {
  const db = loadDB();
  let changed = false;
  for (const t of (db.tenants || []) as any[]) {
    // Platform per PT (hanya PT yang namanya cocok).
    const rule = COMPANY_PLATFORM_SEED.find((r) => r.match.test(String(t.name || "")) || sanitizeCompanyCode(t.code) === r.code);
    if (rule && !t.platformSeedV1) {
      const cur = platformsForTenant(db, t.id);
      const merged = normalizePlatformList([...cur, ...rule.platforms]);
      t.platforms = merged;
      if (!sanitizeCompanyCode(t.code)) t.code = rule.code;
      t.platformSeedV1 = true;
      changed = true;
    }
    const settings = rawSettingsFor(db, t.id);
    if (settings.externalTaxonomySeedV1) continue;
    const cats = catsFor(db, t.id).slice();
    for (const c of EXTERNAL_CATEGORIES_SEED) if (!cats.some((x) => x.toLowerCase() === c.toLowerCase())) cats.push(c);
    setCatsFor(db, t.id, cats);
    const md = withSettingsDefaults(settings).masterData;
    const docTypes = (md.docTypes || []).slice();
    for (const d of EXTERNAL_DOCTYPES_SEED) {
      // Lewati bila nama sama ATAU kode sama sudah ada (mis. "Perjanjian
      // Kerjasama" ber-kode PKS, "Addendum / Amandemen" ber-kode ADD) —
      // supaya tidak muncul dua folder untuk jenis yang sama.
      const exists = docTypes.some((x: any) => String(x.name).toLowerCase() === d.name.toLowerCase()
        || String(x.code || "").toUpperCase() === d.code);
      if (exists) continue;
      docTypes.push({ id: "dt-" + d.code.toLowerCase() + "-" + Date.now().toString(36), name: d.name, code: d.code, extraCodes: [], categories: [], defaultTemplateId: "", numberMask: "" });
    }
    setSettingsFor(db, t.id, { ...settings, masterData: { ...(settings.masterData || {}), docTypes }, externalTaxonomySeedV1: true });
    changed = true;
  }
  if (changed) {
    saveDB(db);
    logger.info("Seeded external archive taxonomy (kategori, jenis dokumen, platform PT)");
  }
}

async function startServer() {
  preambleComposer = composeContractPreambleText;
  await initFirebaseDB();
  migrateLegacyContracts();
  seedExternalTaxonomy();
  seedEmployeeTaxonomy();

  // Smart DCS (Document Control System): normalized module on the same Postgres
  // pool, mounted under /api/dcs. Schema init is idempotent. Kept separate from
  // the JSONB-blob store because its ISO invariants need real DB constraints.
  await initDcs(dcsPool);
  app.use("/api/dcs", createDcsRouter(dcsPool));
  // setInterval-based schedulers only make sense on a long-lived process.
  // On Vercel each invocation is a fresh/frozen function instance, so an
  // interval started here has no reliable way to keep firing — instead the
  // /api/cron/* endpoints below are wired to Vercel Cron (see vercel.json).
  if (!process.env.VERCEL) {
    startReminderScheduler();
    startDcsReminderScheduler(dcsPool);
    startBackupScheduler();
  }

  // Vercel Cron equivalents of the setInterval schedulers above. Vercel signs
  // its own cron requests with an `Authorization: Bearer $CRON_SECRET` header
  // when CRON_SECRET is set as an env var — this rejects anyone else from
  // triggering these for free (e.g. running an extra unscheduled backup).
  app.post("/api/cron/reminders", async (req, res) => {
    if (process.env.CRON_SECRET && req.headers.authorization !== `Bearer ${process.env.CRON_SECRET}`) {
      return res.status(401).json({ error: "Unauthorized" });
    }
    try {
      await runReminderCheck();
      await runDcsReminderCheck(dcsPool);
      res.json({ success: true });
    } catch (err: any) {
      logger.error({ err }, "Cron reminder check failed");
      res.status(500).json({ error: err?.message || "Reminder check failed" });
    }
  });
  app.post("/api/cron/backup", async (req, res) => {
    if (process.env.CRON_SECRET && req.headers.authorization !== `Bearer ${process.env.CRON_SECRET}`) {
      return res.status(401).json({ error: "Unauthorized" });
    }
    try {
      const result = await runBackup();
      res.json({ success: true, ...result });
    } catch (err: any) {
      logger.error({ err }, "Cron backup failed");
      res.status(500).json({ error: err?.message || "Backup failed" });
    }
  });

  // AI 4: AI Clause Writer
app.post("/api/ai/write-clause", requireAuth, async (req, res) => {
  const { prompt } = req.body;
  if (!prompt) return res.status(400).json({ error: "Prompt is required" });
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda adalah Senior Legal Drafter di Indonesia. Pengguna meminta: "${prompt}".
      Tuliskan satu buah klausul hukum (Legal Clause) yang formal, tegas, dan sesuai dengan hukum Indonesia (seperti KUHPerdata, UU Ketenagakerjaan, dll). 
      Format balasan dalam JSON:
      {
        "title": "Judul Pasal yang Sesuai",
        "content": "Isi pasal formal hukum",
        "tags": ["tag1", "tag2"],
        "reasoning": "Alasan penulisan pasal ini"
      }`,
      config: { responseMimeType: "application/json" }
    });
    res.json(parseAiJson(response.text));
  } catch (err: any) {
    logger.error({ err }, "AI write-clause failed");
    aiErrorResponse(res, err, "Gagal membuat klausul.");
  }
});

// AI 5: AI Risk Analysis & Legal Review (Inconsistencies, missing clauses, Risk Score)
app.post("/api/ai/analyze-risk", requireAuth, async (req, res) => {
  const { title, clauses, variables } = req.body;
  if (!Array.isArray(clauses)) {
    return res.status(400).json({ error: "clauses wajib berupa array pasal." });
  }
  const fullText = clauses.map((c: any) => `[${c.title}]\n${c.content}`).join("\n\n");
  
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Lakukan AI Risk Analysis komprehensif pada dokumen kontrak ini:
      Judul: ${title}
      Variabel: ${JSON.stringify(variables)}
      
      Isi Kontrak:
      ${fullText}
      
      Tugas:
      1. Berikan Risk Score (0-100, 100 berarti sangat berisiko).
      2. Temukan Inkonsistensi (misal di pasal 1 disebut 30 hari, di pasal 2 disebut 45 hari).
      3. Cek apakah ada variabel kosong atau belum terisi.
      4. Identifikasi Missing Essential Clauses (seperti SLA, Penalti, Force Majeure, Data Privacy).
      
      Format balasan JSON:
      {
        "riskScore": 85,
        "riskLevel": "High" | "Medium" | "Low",
        "inconsistencies": ["Inkonsistensi 1", "Inkonsistensi 2"],
        "missingClauses": ["SLA", "Penalti"],
        "emptyVariables": ["VendorName"],
        "summary": "Ringkasan analisis risiko"
      }`,
      config: { responseMimeType: "application/json" }
    });
    res.json(parseAiJson(response.text));
  } catch (err: any) {
    logger.error({ err }, "AI analyze-risk failed");
    aiErrorResponse(res, err, "Gagal menganalisis risiko.");
  }
});

// AI 6: Compare Versions & AI Change Summary
app.post("/api/ai/compare-versions", requireAuth, async (req, res) => {
  const { oldVersion, newVersion } = req.body;
  // Divalidasi eksplisit: tanpa ini `.map` melempar di luar try dan (sebelum
  // wrapAsyncHandler dipasang) mematikan proses server.
  if (!Array.isArray(oldVersion) || !Array.isArray(newVersion)) {
    return res.status(400).json({ error: "oldVersion dan newVersion wajib berupa array pasal." });
  }
  const oldText = oldVersion.map((c: any) => `[${c.title}]: ${c.content}`).join("\n");
  const newText = newVersion.map((c: any) => `[${c.title}]: ${c.content}`).join("\n");
  
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Bandingkan versi Lama dan versi Baru dari kontrak ini.
      Versi Lama:
      ${oldText}
      
      Versi Baru:
      ${newText}
      
      Tugas:
      1. Buat AI Change Summary.
      2. Tentukan Legal Impact (High/Medium/Low).
      3. Buat draft Addendum (Perjanjian Tambahan) otomatis jika ada perubahan signifikan.
      
      Format balasan JSON:
      {
        "summary": ["3 Clause Changed", "1 Clause Added"],
        "legalImpact": "Medium",
        "changes": [
          {"clause": "Judul Pasal", "status": "Added" | "Modified" | "Deleted", "detail": "Penjelasan perubahan"}
        ],
        "addendumDraft": "Draf teks Addendum yang sah secara hukum Indonesia berdasarkan perubahan ini."
      }`,
      config: { responseMimeType: "application/json" }
    });
    res.json(parseAiJson(response.text));
  } catch (err: any) {
    logger.error({ err }, "AI compare-versions failed");
    aiErrorResponse(res, err, "Gagal membandingkan versi.");
  }
});

// AI: Compare two ARBITRARY documents (e.g. a vendor's proposed draft vs our
// standard template, or two external documents pasted/OCR'd in) — distinct
// from compare-versions above, which only diffs our own internal version
// history (structured clause arrays already in our data model). This one
// takes raw free-text on both sides, so it also works for documents that
// never went through our template system at all.
app.post("/api/ai/compare-documents", requireAuth, async (req, res) => {
  const { documentA, documentB, labelA, labelB } = req.body;
  if (!documentA || !documentB) {
    return res.status(400).json({ error: "Dua dokumen (documentA dan documentB) wajib diisi untuk dibandingkan." });
  }
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda adalah pakar legal drafter internasional yang menguasai hukum kontrak Indonesia maupun praktik kontrak internasional. Bandingkan dua dokumen berikut secara menyeluruh, pasal per pasal jika memungkinkan.

      === DOKUMEN A: "${labelA || 'Dokumen A'}" ===
      ${documentA}
      === AKHIR DOKUMEN A ===

      === DOKUMEN B: "${labelB || 'Dokumen B'}" ===
      ${documentB}
      === AKHIR DOKUMEN B ===

      Tugas:
      1. Identifikasi perbedaan substantif (bukan cuma perbedaan kata, tapi perbedaan yang mengubah hak/kewajiban/risiko para pihak).
      2. Untuk tiap perbedaan, jelaskan pihak mana yang lebih diuntungkan/dirugikan oleh versi tersebut.
      3. Identifikasi klausul yang ada di salah satu dokumen tapi tidak ada di dokumen lainnya.
      4. Berikan rekomendasi: dokumen mana yang lebih aman secara hukum Indonesia, dan poin spesifik apa yang perlu dinegosiasikan ulang.
      5. Berikan overall risk delta (apakah Dokumen B secara keseluruhan menaikkan atau menurunkan risiko dibanding Dokumen A).

      Format balasan JSON:
      {
        "overallAssessment": "Ringkasan umum perbandingan kedua dokumen",
        "riskDelta": "Higher" | "Lower" | "Similar",
        "differences": [
          {
            "topic": "Topik/pasal yang berbeda",
            "documentAPosition": "Isi/posisi di Dokumen A",
            "documentBPosition": "Isi/posisi di Dokumen B",
            "favors": "Dokumen A" | "Dokumen B" | "Netral",
            "riskNote": "Catatan risiko atas perbedaan ini"
          }
        ],
        "onlyInA": ["Klausul yang cuma ada di Dokumen A"],
        "onlyInB": ["Klausul yang cuma ada di Dokumen B"],
        "negotiationPoints": ["Poin spesifik yang direkomendasikan untuk dinegosiasikan ulang"],
        "recommendation": "Rekomendasi akhir: dokumen mana yang sebaiknya dipakai sebagai basis, dan mengapa"
      }`,
      config: { responseMimeType: "application/json" }
    });
    res.json(parseAiJson(response.text));
  } catch (err: any) {
    logger.error({ err }, "AI compare-documents failed");
    aiErrorResponse(res, err, "Gagal membandingkan dokumen.");
  }
});

// AI: Generate a full contract draft (title + ordered clauses + suggested
// variables) from a plain-language business requirement — "create dokumen
// AI". Distinct from write-clause (single clause) and the template system
// (pre-authored clauses only) — this drafts original clause text from
// scratch based on the prompt, in Indonesian or English per `language`.
app.post("/api/ai/generate-contract-draft", requireAuth, async (req, res) => {
  const { prompt, category, language } = req.body;
  if (!prompt || !String(prompt).trim()) {
    return res.status(400).json({ error: "Deskripsikan kebutuhan kontrak yang ingin dibuat." });
  }
  const lang = language === "en" ? "en" : "id";
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda adalah Senior Legal Drafter internasional yang menguasai hukum kontrak Indonesia (KUHPerdata, UU Cipta Kerja, UU PDP, UU ITE) sekaligus praktik penyusunan kontrak berbahasa Inggris standar internasional. Susunlah draft kontrak LENGKAP berdasarkan kebutuhan berikut.

      Kategori kontrak: ${category || "Umum"}
      Bahasa keluaran: ${lang === "en" ? "Bahasa Inggris (English), gaya kontrak internasional formal" : "Bahasa Indonesia, gaya hukum formal sesuai konvensi kontrak Indonesia"}
      Kebutuhan bisnis (dari pengguna): ${prompt}

      Tugas:
      1. Susun judul kontrak yang sesuai.
      2. Susun pasal-pasal (clauses) LENGKAP dan runtut mulai dari Definisi, Ruang Lingkup, Hak & Kewajiban, Nilai & Pembayaran, Jangka Waktu, Force Majeure, Kerahasiaan, Penyelesaian Sengketa, hingga Penutup — sesuaikan dengan kategori & kebutuhan spesifik yang diminta. Isi tiap pasal harus teks hukum yang benar-benar bisa dipakai, bukan placeholder kosong.
      3. Sertakan variabel yang masih perlu diisi pengguna (nama pihak, nominal, tanggal, dst) memakai format {{NamaVariabel}} di dalam teks pasal, lalu daftar semua variabel itu terpisah.
      4. Tandai tingkat kehati-hatian (risk flags) untuk pasal-pasal yang biasanya jadi sumber sengketa pada jenis kontrak ini.

      Format balasan JSON:
      {
        "title": "Judul kontrak yang disusun",
        "clauses": [
          {"title": "Judul Pasal", "content": "Isi lengkap pasal, memakai {{Variabel}} untuk bagian yang perlu diisi"}
        ],
        "suggestedVariables": [
          {"key": "NamaVariabel", "label": "Label yang mudah dipahami", "type": "string" | "number" | "date"}
        ],
        "riskFlags": [
          {"clauseTitle": "Judul pasal terkait", "note": "Kenapa pasal ini butuh perhatian ekstra saat negosiasi/review"}
        ]
      }`,
      config: { responseMimeType: "application/json" }
    });
    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI generate-contract-draft failed");
    aiErrorResponse(res, err, "Gagal membuat draft kontrak.");
  }
});

// Catatan implikasi untuk Matriks Sandingan (bandingkan dua dokumen). Hanya baris yang berubah dikirim.
app.post("/api/ai/compare-matrix-notes", requireAuth, async (req, res) => {
  const rows = Array.isArray(req.body?.rows) ? req.body.rows.slice(0, 40) : [];
  if (rows.length === 0) return res.json({ notes: {} });
  try {
    const list = rows.map((r: any, i: number) => `#${i}\nStatus: ${r.status}\nLAMA: ${String(r.oldText || "-").slice(0, 900)}\nBARU: ${String(r.newText || "-").slice(0, 900)}`).join("\n\n");
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda membantu staf legal memahami perubahan narasi kontrak (Bahasa Indonesia). Untuk tiap narasi di bawah, tulis SATU kalimat tentang potensi konsekuensi perubahan terhadap hak, kewajiban, atau ketentuan para pihak. Status "pindah"/"tetap" berarti isinya sama — jangan menganggapnya perubahan substansi. Tulis sebagai analisis informatif ("dapat", "berpotensi"), BUKAN nasihat hukum atau keputusan; jangan mengarang dasar hukum/pasal undang-undang. Balas JSON: {"notes":[{"i":0,"note":"..."}]}.\n\n${list}`,
      config: { responseMimeType: "application/json" },
    });
    const out: any = parseAiJson(response.text);
    const notes: Record<string, string> = {};
    for (const n of Array.isArray(out?.notes) ? out.notes : []) { const r = rows[Number(n?.i)]; if (r?.key && n?.note) notes[String(r.key)] = String(n.note); }
    res.json({ notes });
  } catch (err: any) {
    logger.error({ err }, "AI compare-matrix-notes failed");
    aiErrorResponse(res, err, "Gagal membuat catatan implikasi.");
  }
});

// AI 7: AI Legal Copilot Chat — real multi-turn memory. Previously this
// only ever sent the latest question, so follow-ups like "jelaskan lebih
// detail soal itu" had nothing to refer back to from the AI's side (the
// frontend showed history, but the model never saw it). Now the prior
// Q&A turns are sent as proper role-tagged `contents` so the model has
// actual conversational context, capped to the last 10 turns to keep
// prompt size bounded.
app.post("/api/ai/copilot", requireAuth, async (req, res) => {
  const { question, context, history } = req.body;
  if (!question || !String(question).trim()) {
    return res.status(400).json({ error: "Pertanyaan tidak boleh kosong." });
  }
  const priorTurns: { q: string; a: string }[] = Array.isArray(history) ? history.slice(-10) : [];
  const contents: { role: string; parts: { text: string }[] }[] = [];
  for (const turn of priorTurns) {
    if (!turn?.q || !turn?.a) continue;
    contents.push({ role: "user", parts: [{ text: turn.q }] });
    contents.push({ role: "model", parts: [{ text: turn.a }] });
  }
  contents.push({ role: "user", parts: [{ text: question }] });

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents,
      config: {
        systemInstruction: `Anda adalah AI Legal Copilot — pakar legalitas dokumen kontrak yang menguasai hukum Indonesia (KUHPerdata, UU Cipta Kerja, UU PDP, UU ITE) sekaligus praktik kontrak internasional, dan bisa menjawab dalam Bahasa Indonesia maupun Inggris sesuai bahasa pertanyaan pengguna.
        Konteks Kontrak Saat Ini: ${context || 'Tidak ada kontrak yang sedang dibuka.'}
        Jawab profesional, solutif, ringkas, konsisten dengan apa yang sudah dibahas di percakapan sebelumnya (kalau ada). Jika pertanyaan di luar konteks hukum/kontrak, tolak dengan sopan.`,
      },
    });
    res.json({ answer: response.text });
  } catch (err: any) {
    logger.error({ err }, "AI copilot failed");
    aiErrorResponse(res, err, "Copilot gagal merespon.");
  }
});

// AI 8: Asisten Hukum (editor). Tiga sumber, semuanya opsional kecuali Gemini:
//  - Metodologi review kontrak ala ai-legal-claude (review/risks/missing/negotiate/plain)
//    → dipetakan ke prompt berbahasa Indonesia di LAWYER_ACTIONS.
//  - Model hukum Indonesia lokal (Azzindani/Deepseek_ID_Legal_Preview_GGUF) lewat server
//    OpenAI-compatible (llama.cpp / Ollama): set LEGAL_LLM_URL (+ LEGAL_LLM_MODEL).
//  - Basis pengetahuan peraturan (peraturan.go.id, tidak punya API publik): jalankan
//    pembungkus kecil di atas `customkb query` lalu set REGULATION_KB_URL — server
//    akan POST {query, top_k} dan mengharapkan {chunks:[{text, source}]}.
//    Tanpa itu, jawaban memakai daftar regulasi bawaan aplikasi.
const LAWYER_ACTIONS: Record<string, string> = {
  review: "Lakukan REVIEW KONTRAK menyeluruh. Beri Skor Keamanan Kontrak 0-100 beserta grade huruf, dengan bobot: Analisis Klausul 20%, Penilaian Risiko 25%, Kepatuhan Hukum Indonesia 20%, Pemetaan Istilah/Definisi 15%, Rekomendasi 20%. Tampilkan skor tiap aspek, jumlah klausul risiko tinggi/sedang/rendah, lalu 5 tindakan prioritas.",
  risks: "Lakukan ANALISIS RISIKO per klausul: beri tingkat keparahan (Tinggi/Sedang/Rendah) tiap klausul yang bermasalah, alasan singkat, dan perkiraan eksposur finansial/hukum bila ada.",
  missing: "Identifikasi PERLINDUNGAN YANG HILANG: klausul yang lazim ada pada jenis kontrak ini menurut praktik hukum Indonesia tetapi belum ada. Beri usulan judul pasal dan inti isinya.",
  negotiate: "Susun USULAN NEGOSIASI: untuk tiap klausul yang merugikan pihak kita, beri kalimat pengganti (counter-proposal) yang siap ditempel.",
  plain: "Terjemahkan tiap pasal ke BAHASA AWAM yang mudah dipahami non-hukum, singkat per pasal.",
  // Aksi pada TEKS TERPILIH (klik kanan di editor) — fokus hanya pada kutipan terpilih.
  sel_ask: "Jelaskan arti hukum dan implikasi dari TEKS TERPILIH berikut dalam konteks dokumen ini.",
  sel_rewrite: "Tulis ulang TEKS TERPILIH agar lebih jelas, tegas, dan formal tanpa mengubah maksud hukumnya. Keluarkan HANYA teks pengganti tanpa pengantar atau penjelasan.",
  sel_simplify: "Sederhanakan TEKS TERPILIH ke bahasa awam yang mudah dipahami, tetap akurat.",
  sel_risk: "Analisis risiko TEKS TERPILIH bagi pihak kita: tingkat risiko, alasan, dan usulan perbaikan kalimat.",
  sel_en: "Terjemahkan TEKS TERPILIH ke Bahasa Inggris hukum yang formal. Keluarkan HANYA terjemahannya.",
  sel_law: "Sebutkan dasar hukum Indonesia yang relevan dengan TEKS TERPILIH dan apakah isinya sejalan dengan ketentuan tersebut.",
};
const LAWYER_SYSTEM = `Anda adalah Asisten Lawyer untuk tim legal perusahaan di Indonesia. Dasarkan jawaban pada hukum Indonesia (KUHPerdata, UU Cipta Kerja, UU PDP, UU ITE, dan peraturan turunannya). Jawab dalam Bahasa Indonesia yang jelas, terstruktur, ringkas. Sebut dasar hukum (pasal/peraturan) hanya bila Anda yakin; bila ragu katakan perlu diverifikasi. Jangan mengarang nomor peraturan. Akhiri dengan pengingat singkat bahwa keputusan akhir perlu ditinjau lawyer berwenang.

RUANG LINGKUP: Anda HANYA membahas hal yang berkaitan dengan hukum, kontrak, perizinan, kepatuhan/regulasi, dan pekerjaan tim legal. Pengguna boleh bertanya bebas (tidak harus memakai tombol cepat) selama masih seputar hukum/legal. Bila pertanyaan di luar itu (mis. resep, coding, hiburan, urusan pribadi non-hukum), tolak dengan sopan dalam 1-2 kalimat dan arahkan kembali ke topik hukum.
TEKS TERPILIH: bila ada blok "TEKS TERPILIH", jawab HANYA tentang teks itu; isi dokumen lainnya hanya latar belakang, jangan dianalisis ulang atau diringkas kecuali diminta.`;

async function lawyerKbLookup(query: string): Promise<{ text: string; source: string }[]> {
  const url = process.env.REGULATION_KB_URL;
  if (url) {
    try {
      const r = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ query, top_k: 8 }), signal: AbortSignal.timeout(15000) });
      if (r.ok) {
        const j: any = await r.json();
        if (Array.isArray(j?.chunks)) return j.chunks.slice(0, 8).map((c: any) => ({ text: String(c.text || "").slice(0, 1200), source: String(c.source || "peraturan.go.id") }));
      }
    } catch (err) { logger.warn({ err }, "REGULATION_KB_URL gagal — memakai regulasi bawaan"); }
  }
  const q = query.toLowerCase();
  return defaultRegulations
    .filter((r) => [r.title, r.category, r.summary].join(" ").toLowerCase().split(/\W+/).some((w) => w.length > 4 && q.includes(w)) || r.id === "reg-4")
    .slice(0, 4)
    .map((r) => ({ text: `${r.title}. ${r.summary} ${r.obligations.join(" ")}`, source: "Regulasi bawaan aplikasi" }));
}

app.get("/api/ai/lawyer-assistant/status", requireAuth, (_req, res) => {
  res.json({ gemini: isGeminiConfigured(), local: !!process.env.LEGAL_LLM_URL, kb: !!process.env.REGULATION_KB_URL, actions: Object.keys(LAWYER_ACTIONS) });
});

app.post("/api/ai/lawyer-assistant", requireAuth, async (req, res) => {
  const { question, action, context, history, engine, selection } = req.body || {};
  const selText = String(selection || "").trim().slice(0, 6000);
  const instruction = LAWYER_ACTIONS[String(action || "")] || "";
  const q = String(question || "").trim() || instruction;
  if (!q) return res.status(400).json({ error: "Pertanyaan tidak boleh kosong." });
  const useLocal = engine === "local" && !!process.env.LEGAL_LLM_URL;
  if (!useLocal && !isGeminiConfigured()) return res.status(503).json({ error: "Asisten belum tersedia — GEMINI_API_KEY belum dikonfigurasi (atau set LEGAL_LLM_URL untuk model lokal)." });
  const kb = await lawyerKbLookup(`${q} ${String(context || "").slice(0, 300)}`);
  const kbText = kb.length ? `\n\nRujukan peraturan (gunakan bila relevan):\n${kb.map((c, i) => `[${i + 1}] (${c.source}) ${c.text}`).join("\n")}` : "";
  const system = `${LAWYER_SYSTEM}\n\nKonteks dokumen yang sedang dibuka:\n${String(context || "(tidak ada)").slice(0, 24000)}${kbText}`;
  const selBlock = selText ? `\n\nTEKS TERPILIH:\n"""\n${selText}\n"""` : "";
  const userMsg = (instruction && String(question || "").trim() ? `${instruction}\n\nCatatan tambahan: ${question}` : q) + selBlock;
  const prior: { q: string; a: string }[] = Array.isArray(history) ? history.slice(-8) : [];
  try {
    let answer = "";
    if (useLocal) {
      const msgs: any[] = [{ role: "system", content: system }];
      for (const t of prior) { if (t?.q && t?.a) { msgs.push({ role: "user", content: t.q }, { role: "assistant", content: t.a }); } }
      msgs.push({ role: "user", content: userMsg });
      const r = await fetch(String(process.env.LEGAL_LLM_URL).replace(/\/$/, "") + "/chat/completions", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ model: process.env.LEGAL_LLM_MODEL || "legal", messages: msgs, temperature: 0.3 }), signal: AbortSignal.timeout(120000) });
      if (!r.ok) throw new Error(`Model lokal menjawab ${r.status}`);
      const j: any = await r.json();
      answer = String(j?.choices?.[0]?.message?.content || "").replace(/<think>[\s\S]*?<\/think>/g, "").trim();
    } else {
      const contents: { role: string; parts: { text: string }[] }[] = [];
      for (const t of prior) { if (t?.q && t?.a) { contents.push({ role: "user", parts: [{ text: t.q }] }, { role: "model", parts: [{ text: t.a }] }); } }
      contents.push({ role: "user", parts: [{ text: userMsg }] });
      const response = await ai.models.generateContent({ model: "gemini-3.5-flash", contents, config: { systemInstruction: system } });
      answer = String(response.text || "").trim();
    }
    res.json({ answer, engine: useLocal ? "local" : "gemini", sources: kb.map((c) => c.source).filter((v, i, a) => a.indexOf(v) === i) });
  } catch (err: any) {
    logger.error({ err }, "AI lawyer-assistant failed");
    if (useLocal) return res.status(502).json({ error: "Model lokal tidak merespon. Pastikan server llama.cpp/Ollama berjalan di LEGAL_LLM_URL." });
    aiErrorResponse(res, err, "Asisten Hukum gagal merespon.");
  }
});

// Seeded Indonesian Regulations
const defaultRegulations = [
  {
    id: "reg-1",
    title: "UU No. 6 Tahun 2023 tentang Penetapan Perppu Cipta Kerja",
    category: "Ketenagakerjaan",
    enactedDate: "2023-03-21",
    status: "Aktif",
    summary: "Mengatur ketentuan PKWT (Perjanjian Kerja Waktu Tertentu), outsourcing, jam kerja, upah minimum, pesangon, dan pemutusan hubungan kerja (PHK) di Indonesia.",
    obligations: [
      "PKWT dilarang mensyaratkan masa percobaan (probation). Jika disyaratkan, batal demi hukum.",
      "Uang kompensasi PKWT wajib diberikan kepada pekerja saat berakhirnya jangka waktu kontrak kerja.",
      "PKWT dapat diperpanjang dengan jangka waktu keseluruhan maksimal 5 tahun."
    ]
  },
  {
    id: "reg-2",
    title: "UU No. 27 Tahun 2022 tentang Pelindungan Data Pribadi (PDP)",
    category: "Data Privacy",
    enactedDate: "2022-10-17",
    status: "Aktif",
    summary: "Mengatur kewajiban Pengendali Data Pribadi dan Prosesor Data Pribadi dalam memproses data karyawan, pelanggan, dan pihak ketiga secara sah, transparan, dan aman.",
    obligations: [
      "Wajib memperoleh persetujuan tertulis eksplisit (consent) untuk pemrosesan data pribadi.",
      "Wajib mencantumkan klausul perlindungan data pribadi dan penanganan kebocoran data dalam kontrak kerja sama.",
      "Adanya denda administratif hingga 2% dari pendapatan tahunan untuk pelanggaran data pribadi."
    ]
  },
  {
    id: "reg-3",
    title: "PP No. 35 Tahun 2021 tentang PKWT, Alih Daya, Waktu Kerja, dan PHK",
    category: "Ketenagakerjaan",
    enactedDate: "2021-02-02",
    status: "Aktif",
    summary: "Aturan turunan UU Cipta Kerja yang merinci perhitungan uang kompensasi PKWT, durasi maksimal PKWT, dan prosedur PHK secara operasional.",
    obligations: [
      "Kompensasi PKWT diberikan kepada pekerja yang memiliki masa kerja minimal 1 bulan secara terus menerus.",
      "Rumus uang kompensasi PKWT: (Masa Kerja / 12) x 1 Bulan Upah.",
      "Pemutusan PKWT sebelum waktunya mewajibkan pihak yang mengakhiri membayar ganti rugi sisa gaji."
    ]
  },
  {
    id: "reg-4",
    title: "Kitab Undang-Undang Hukum Perdata (KUHPerdata) Buku III",
    category: "Umum / Perikatan",
    enactedDate: "1847-04-30",
    status: "Aktif",
    summary: "Hukum dasar yang mengatur sahnya perjanjian (Pasal 1320), asas kebebasan berkontrak (Pasal 1338), dan wanprestasi (Pasal 1243) di Indonesia.",
    obligations: [
      "Syarat sah perjanjian: Kesepakatan, kecakapan, suatu hal tertentu, dan sebab yang halal (Pasal 1320).",
      "Perjanjian mengikat sebagai undang-undang bagi para pihak (Pasal 1338).",
      "Kewajiban ganti rugi wanprestasi timbul sejak debitur dinyatakan lalai (Pasal 1243)."
    ]
  },
  {
    id: "reg-5",
    title: "UU No. 1 Tahun 2024 tentang Perubahan Kedua UU ITE",
    category: "Teknologi / E-Commerce",
    enactedDate: "2024-01-02",
    status: "Aktif",
    summary: "Mengatur legalitas informasi elektronik, tanda tangan elektronik tersertifikasi (e-sign), dan transaksi elektronik secara nasional.",
    obligations: [
      "Tanda tangan elektronik memiliki kekuatan hukum setara tanda tangan basah jika memenuhi syarat keandalan (Pasal 11).",
      "Kewajiban penggunaan tanda tangan tersertifikasi untuk transaksi penting korporasi.",
      "Penyelenggaraan transaksi elektronik wajib aman, andal, dan bertanggung jawab."
    ]
  }
];

// GET: Regulations List
app.get("/api/regulations", requireAuth, (req, res) => {
  res.json(defaultRegulations);
});

// POST: AI Regulation Impact Analysis
app.post("/api/ai/analyze-regulation-impact", requireAuth, async (req: AuthedRequest, res) => {
  const { regulationId } = req.body;
  const db = loadDB();
  // Kritis: batasi ke portofolio kontrak milik tenant pemanggil saja — jangan
  // pernah kirim data kontrak perusahaan lain ke prompt AI.
  const contractsList = visibleContracts(db, req);
  const regulation = defaultRegulations.find(r => r.id === regulationId);

  if (!regulation) {
    return res.status(404).json({ error: "Regulation not found" });
  }

  const contractsBrief = contractsList.map((c: any) => ({
    id: c.id,
    number: c.contractNumber,
    title: c.title,
    category: c.category,
    party2: c.party2Name,
    value: c.contractValue,
    clauses: c.clauses.map((cl: any) => ({ title: cl.title, content: cl.content }))
  }));

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda adalah pakar hukum Indonesia.
      Tinjau regulasi baru berikut:
      Judul Regulasi: ${regulation.title}
      Kategori: ${regulation.category}
      Ringkasan Regulasi: ${regulation.summary}
      Kewajiban Utama: ${JSON.stringify(regulation.obligations)}

      Analisislah dampaknya terhadap portofolio kontrak aktif kami berikut:
      ${JSON.stringify(contractsBrief)}

      Tugas:
      1. Identifikasi kontrak mana saja yang terdampak oleh regulasi ini.
      2. Berikan analisis risiko spesifik untuk setiap kontrak yang terdampak (misalnya: klausul perlindungan data pribadi dsb).
      3. Berikan Risk Level (High, Medium, Low) untuk masing-masing kontrak.
      4. Buatkan draf pasal addendum yang sesuai untuk memperbaiki klausul tersebut agar patuh hukum.

      Tanggapi dalam format JSON sebagai berikut:
      {
        "impactSummary": "Ringkasan umum mengenai dampak regulasi terhadap seluruh portofolio kontrak.",
        "affectedContractsCount": number,
        "results": [
          {
            "contractId": "ID kontrak yang terdampak",
            "contractNumber": "Nomor kontrak",
            "contractTitle": "Judul kontrak",
            "impactLevel": "High" | "Medium" | "Low",
            "reason": "Penjelasan mengapa kontrak ini terpengaruh dan apa risikonya berdasarkan hukum Indonesia.",
            "actionRequired": "Tindakan perbaikan yang direkomendasikan",
            "addendumClauseDraft": "Draf pasal addendum yang disarankan untuk ditambahkan/diubah agar patuh hukum."
          }
        ]
      }`,
      config: { responseMimeType: "application/json" }
    });

    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI regulation impact analysis failed");
    aiErrorResponse(res, err, "Gagal menganalisis dampak regulasi.");
  }
});

// POST: AI Court Decision Analyzer (Putusan Pengadilan)
app.post("/api/ai/analyze-court-decision", requireAuth, async (req, res) => {
  const { decisionText } = req.body;
  if (!decisionText) {
    return res.status(400).json({ error: "Decision text is required" });
  }

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Analisislah teks putusan pengadilan Indonesia berikut secara mendalam:
      
      === TEKS PUTUSAN ===
      ${decisionText}
      === AKHIR TEKS ===

      Tugas:
      1. Ekstrak informasi formal: Nomor Putusan, Pengadilan, Tanggal Putusan, Para Pihak.
      2. Ringkas Kasus Posisi (Latar belakang sengketa).
      3. Jelaskan Pertimbangan Hukum Hakim (Rasio Decidendi).
      4. Tuliskan Amar Putusan (Ruling).
      5. Berikan Analisis Dampak & Rekomendasi Bisnis untuk kontrak serupa milik perusahaan kita.

      Tanggapi dalam format JSON:
      {
        "decisionNumber": "Nomor Putusan lengkap",
        "court": "Nama Instansi Pengadilan",
        "parties": "Pihak Kesatu vs Pihak Kedua",
        "date": "Tanggal Putusan",
        "caseSummary": "Latar belakang duduk perkara secara ringkas",
        "ratioDecidendi": "Pertimbangan hukum utama hakim dalam menjatuhkan putusan",
        "ruling": "Isi singkat dari amar putusan",
        "businessImplications": ["Implikasi bisnis 1", "Implikasi bisnis 2"],
        "recommendations": ["Rekomendasi klausul pencegahan kontrak untuk tim Legal kami"]
      }`,
      config: { responseMimeType: "application/json" }
    });

    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI court decision analyzer failed");
    aiErrorResponse(res, err, "Gagal menganalisis putusan pengadilan.");
  }
});

// POST: AI Legal Opinion Generator (Opini Hukum)
app.post("/api/ai/generate-legal-opinion", requireAuth, async (req, res) => {
  const { kasusPosisi, pertanyaanHukum, dasarHukum } = req.body;
  if (!kasusPosisi || !pertanyaanHukum) {
    return res.status(400).json({ error: "Kasus posisi dan pertanyaan hukum wajib diisi" });
  }

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda adalah Corporate Legal Counsel senior di Indonesia. Buatkan Legal Opinion (Opini Hukum) resmi dan terstruktur berdasarkan masukan berikut:
      
      Kasus Posisi (Fakta Kasus):
      ${kasusPosisi}

      Pertanyaan Hukum (Legal Issues):
      ${pertanyaanHukum}

      Dasar Hukum Referensi (Opsional):
      ${dasarHukum || "Gunakan UU Cipta Kerja, KUHPerdata, dan aturan terkait yang relevan secara otomatis."}

      Format output Legal Opinion harus lengkap, formal, dan objektif dalam format JSON:
      {
        "title": "MEMORANDUM HUKUM / LEGAL OPINION",
        "executiveSummary": "Ringkasan eksekutif dari kesimpulan hukum.",
        "factsAnalysis": "Analisis kronologi dan rekonstruksi fakta kasus.",
        "legalFramework": [
          {"regulation": "Nama UU / Pasal rujukan", "relevance": "Keterkaitan pasal tersebut dengan isu hukum di atas"}
        ],
        "legalDiscussion": "Diskusi dan analisis hukum mendalam yang menghubungkan fakta dengan dasar hukum secara teoritis dan normatif.",
        "conclusions": ["Kesimpulan hukum 1", "Kesimpulan hukum 2"],
        "businessRecommendations": ["Rekomendasi langkah strategis / mitigasi risiko bisnis"]
      }`,
      config: { responseMimeType: "application/json" }
    });

    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI legal opinion generator failed");
    aiErrorResponse(res, err, "Gagal menghasilkan opini hukum.");
  }
});

// POST: AI Legal Translation (Terjemah Dokumen)
app.post("/api/ai/translate-legal", requireAuth, async (req, res) => {
  const { text, sourceLang, targetLang } = req.body;
  if (!text) {
    return res.status(400).json({ error: "Text is required" });
  }

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Anda adalah Penerjemah Tersumpah (Sworn Translator) spesialis dokumen hukum kontrak dari Indonesia ke Inggris dan sebaliknya.
      Terjemahkan teks hukum berikut dari ${sourceLang || 'Bahasa Indonesia'} ke ${targetLang || 'Bahasa Inggris'}:
      
      === TEKS DOKUMEN ===
      ${text}
      === AKHIR TEKS ===

      Terjemahkan secara formal dan presisi. Ekstrak juga beberapa istilah khusus (legal glossary) yang diterjemahkan beserta alasannya.

      Format output JSON:
      {
        "translatedText": "Hasil terjemahan formal dokumen hukum",
        "glossary": [
          {
            "original": "Istilah hukum asli",
            "translated": "Hasil terjemahan istilah",
            "explanation": "Penjelasan mengapa istilah ini digunakan dalam konteks hukum."
          }
        ]
      }`,
      config: { responseMimeType: "application/json" }
    });

    const result = parseAiJson(response.text);
    res.json(result);
  } catch (err: any) {
    logger.error({ err }, "AI legal translation failed");
    aiErrorResponse(res, err, "Gagal menerjemahkan dokumen.");
  }
});

// ===== ANALYTICS LANJUTAN =====
// GET /api/analytics — data nyata dari kontrak tenant: tren per bulan, breakdown kategori, nilai
app.get("/api/analytics", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const categoryFilter = typeof req.query.category === "string" ? req.query.category : "";
  const monthsParam = parseInt(String(req.query.months || "12"), 10);
  const monthsWindow = [3, 6, 12, 24].includes(monthsParam) ? monthsParam : 12;
  const allContracts = visibleContracts(db, req).filter(
    (c) => !categoryFilter || categoryFilter === "Semua" || c.category === categoryFilter,
  );

  // Tren kontrak per bulan (jendela waktu dapat diperbesar/perkecil via ?months=3|6|12|24)
  const now = new Date();
  const monthlyTrend: { month: string; label: string; created: number; activated: number; value: number }[] = [];
  for (let i = monthsWindow - 1; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
    const label = d.toLocaleDateString("id-ID", { month: "short", year: "2-digit" });
    const inMonth = allContracts.filter((c) => c.createdAt?.startsWith(key));
    const activatedInMonth = allContracts.filter((c) => isInForce(c.status) && (c.updatedAt || c.createdAt)?.startsWith(key));
    monthlyTrend.push({
      month: key, label,
      created: inMonth.length,
      activated: activatedInMonth.length,
      value: inMonth.reduce((s, c) => s + (c.contractValue || 0), 0),
    });
  }

  // Breakdown per kategori
  const categoryMap: Record<string, { count: number; value: number }> = {};
  for (const c of allContracts) {
    const cat = c.category || "Other";
    if (!categoryMap[cat]) categoryMap[cat] = { count: 0, value: 0 };
    categoryMap[cat].count++;
    categoryMap[cat].value += c.contractValue || 0;
  }
  const byCategory = Object.entries(categoryMap)
    .map(([name, d]) => ({ name, count: d.count, value: d.value }))
    .sort((a, b) => b.count - a.count);

  // Breakdown per vendor/pihak
  const vendorMap: Record<string, { count: number; value: number }> = {};
  for (const c of allContracts) {
    const v = c.party2Name || "Unknown";
    if (!vendorMap[v]) vendorMap[v] = { count: 0, value: 0 };
    vendorMap[v].count++;
    vendorMap[v].value += c.contractValue || 0;
  }
  const byVendor = Object.entries(vendorMap)
    .map(([name, d]) => ({ name, count: d.count, value: d.value }))
    .sort((a, b) => b.value - a.value)
    .slice(0, 10);

  // Breakdown per status
  const statusMap: Record<string, number> = {};
  for (const c of allContracts) {
    statusMap[c.status] = (statusMap[c.status] || 0) + 1;
  }
  const byStatus = Object.entries(statusMap).map(([status, count]) => ({ status, count }));

  // Kontrak akan berakhir per bulan ke depan (6 bulan)
  const expiryForecast: { month: string; label: string; count: number }[] = [];
  for (let i = 0; i < 6; i++) {
    const d = new Date(now.getFullYear(), now.getMonth() + i, 1);
    const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
    const label = d.toLocaleDateString("id-ID", { month: "short", year: "2-digit" });
    const count = allContracts.filter((c) => c.endDate?.startsWith(key) && c.status !== "Terminated" && c.status !== "Archived").length;
    expiryForecast.push({ month: key, label, count });
  }

  // Summary totals
  const totalValue = allContracts.reduce((s, c) => s + (c.contractValue || 0), 0);
  const activeValue = allContracts.filter((c) => isInForce(c.status)).reduce((s, c) => s + (c.contractValue || 0), 0);
  const expiringSoon = allContracts.filter((c) => {
    if (!c.endDate || c.status === "Terminated" || c.status === "Archived") return false;
    const diff = (new Date(c.endDate).getTime() - Date.now()) / 86400000;
    return diff >= 0 && diff <= 30;
  }).length;

  res.json({
    summary: {
      total: allContracts.length,
      aktif: allContracts.filter((c) => isInForce(c.status)).length,
      draft: allContracts.filter((c) => c.status === "Draft").length,
      expiringSoon,
      totalValue,
      activeValue,
    },
    monthlyTrend,
    byCategory,
    byVendor,
    byStatus,
    expiryForecast,
  });
});

// ===== KOMENTAR PER KLAUSUL =====
// GET /api/contracts/:id/comments — ambil semua komentar dalam 1 kontrak
app.get("/api/contracts/:id/comments", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  if (!findOwnedContract(db, req, req.params.id)) return res.status(404).json({ error: "Contract not found" });
  const comments = (db.clauseComments as ClauseComment[] || [])
    .filter((c) => c.tenantId === tid && c.contractId === req.params.id)
    .sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  res.json(comments);
});

// Markup dokumen upload (Track Changes ala Word): kind comment|strike|replace,
// teks pengganti, dan indeks paragraf XML. Dipakai POST internal & eksternal.
function parseMarkupFields(body: any): { kind: "comment" | "strike" | "replace"; replacement?: string; docAnchor?: { paraIndex: number }; status?: "pending"; error?: string } {
  const rawKind = body?.kind;
  const kind: "comment" | "strike" | "replace" = rawKind === "replace" ? "replace" : rawKind === "strike" ? "strike" : "comment";
  const pi = body?.docAnchor?.paraIndex;
  const docAnchor = Number.isInteger(pi) && pi >= 0 ? { paraIndex: pi as number } : undefined;
  // Markup pada PASAL kontrak template (bukan berkas upload): tanpa docAnchor,
  // tetapi wajib membawa kutipan sorotan. Komentar coret lama (tanpa flag ini)
  // tetap berupa sorotan biasa tanpa status, jadi data lama tidak berubah.
  const clauseMarkup = !docAnchor && body?.clauseMarkup === true && String(body?.anchor?.quote ?? "").trim().length > 0;
  if (kind === "replace") {
    const replacement = String(body?.replacement ?? "").slice(0, 2000);
    if (!replacement.trim()) return { kind, error: "Teks pengganti wajib diisi untuk usulan ganti." };
    if (!docAnchor && !clauseMarkup) return { kind, error: "Usulan ganti hanya untuk teks yang dipilih pada dokumen." };
    return { kind, replacement, ...(docAnchor ? { docAnchor } : {}), status: "pending" };
  }
  if (kind === "strike" && clauseMarkup) return { kind, status: "pending" };
  return { kind, ...(docAnchor ? { docAnchor, ...(kind === "strike" ? { status: "pending" as const } : {}) } : {}) };
}

// POST /api/contracts/:id/comments — tambah komentar baru
app.post("/api/contracts/:id/comments", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  // Komentar / coret / ganti hanya untuk Legal, Admin & Super Admin, atau orang
  // yang ditunjuk Legal sebagai reviewer pada dokumen ini.
  if (!canReviewContract(viewerOf(db, req), contract, actionOverridesFor(db, tid))) {
    return res.status(403).json({ error: "Anda tidak punya akses untuk meninjau dokumen ini. Mode Tinjau hanya untuk role yang diizinkan di Hak Akses atau reviewer yang ditunjuk Legal." });
  }

  const { clauseId, clauseTitle, text, parentId, mentions, anchor } = req.body;
  if (!clauseId || !text?.trim()) return res.status(400).json({ error: "clauseId dan text wajib diisi" });
  const markup = parseMarkupFields(req.body);
  if (markup.error) return res.status(400).json({ error: markup.error });

  const u = req.user!;
  // Default AMAN: komentar internal hanya untuk tim internal. Supaya terlihat
  // pihak eksternal, klien harus eksplisit mengirim visibility "eksternal".
  const reqVis = req.body.visibility;
  const visibility: "internal" | "eksternal" = reqVis === "eksternal" ? "eksternal" : "internal";
  const normAnchor = (anchor && typeof anchor.start === "number" && typeof anchor.end === "number")
    ? { start: anchor.start, end: anchor.end, quote: String(anchor.quote || "").slice(0, 500) } : undefined;
  // PARALLEL REVIEW: cek konflik SEBELUM menyimpan (reviewer lain mengusulkan perubahan di rentang yang
  // sama pada klausul yang sama) — lihat overlappingMarkupConflicts di atas.
  const conflicts = (markup.kind === "strike" || markup.kind === "replace")
    ? overlappingMarkupConflicts(db, req.params.id, clauseId, normAnchor, u.id)
    : [];
  const comment: ClauseComment = {
    id: "cmt-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: tid,
    contractId: req.params.id,
    visibility,
    clauseId,
    clauseTitle: clauseTitle || clauseId,
    userId: u.id,
    userName: u.name,
    userRole: u.role,
    text: text.trim(),
    resolved: false,
    mentions: Array.isArray(mentions) ? mentions : [],
    createdAt: new Date().toISOString(),
    parentId: parentId || undefined,
    ...(normAnchor ? { anchor: normAnchor } : {}),
    kind: markup.kind,
    ...(markup.replacement !== undefined ? { replacement: markup.replacement } : {}),
    ...(markup.docAnchor ? { docAnchor: markup.docAnchor } : {}),
    ...(markup.status ? { status: markup.status } : {}),
    ...(conflicts.length ? { conflictsWith: conflicts.map((c) => c.id) } : {}),
  };

  if (!db.clauseComments) db.clauseComments = [];
  db.clauseComments.unshift(comment);
  // Tandai juga di sisi yang SUDAH ADA (dua arah), dan beri tahu pembuatnya — supaya ia tahu ada usulan
  // reviewer lain yang tumpang tindih, bukan diam-diam ada dua usulan berbeda tanpa sepengetahuannya.
  for (const other of conflicts) {
    other.conflictsWith = Array.from(new Set([...(other.conflictsWith || []), comment.id]));
    pushNotif(db, tid, {
      title: "Usulan Bentrok dengan Reviewer Lain",
      message: `${u.name} mengusulkan perubahan yang tumpang tindih dengan usulan Anda pada klausul "${clauseTitle || clauseId}" — kontrak "${contract.title}". Keduanya tersimpan; salah satu perlu diselesaikan dulu sebelum diterima.`,
      type: "warning", contractId: req.params.id, targetUserIds: [other.userId],
    });
  }

  // Notifikasi ke pengguna yang di-mention (in-app + push browser real-time)
  if (Array.isArray(mentions) && mentions.length > 0) {
    for (const mentionedUserId of mentions) {
      const mentionedUser = (db.users as User[]).find((usr) => usr.id === mentionedUserId && usr.tenantId === tid);
      if (mentionedUser) {
        pushNotif(db, tid, {
          title: "Disebutkan dalam komentar",
          message: `${u.name} menyebut Anda dalam komentar pada kontrak "${contract.title}" (klausul: ${clauseTitle || clauseId})`,
          type: "info",
          contractId: req.params.id,
        });
        sendPushToUser(mentionedUserId, {
          title: `${u.name} menyebut Anda`,
          body: `Pada klausul "${clauseTitle || clauseId}" di kontrak ${contract.contractNumber}: "${text.trim().slice(0, 100)}"`,
          url: `/?contract=${req.params.id}`,
          tag: `mention-${comment.id}`,
        }).catch((err) => logger.warn({ err }, "Push for mention failed"));
      }
    }
  }

  // Notifikasi pemilik kontrak jika ada komentar baru
  pushNotif(db, tid, {
    title: "Komentar Baru pada Kontrak",
    message: `${u.name} menambahkan komentar pada klausul "${clauseTitle || clauseId}" di kontrak "${contract.title}"`,
    type: "info",
    contractId: req.params.id,
  });

  pushAudit(db, req, {
    contractId: contract.id,
    contractNumber: contract.contractNumber,
    action: "Add Comment",
    details: `Menambahkan komentar pada klausul "${clauseTitle || clauseId}": "${text.trim().slice(0, 80)}..."`,
  });

  saveDB(db);
  emitReviewEvent(req.params.id, "comment", { by: u.name, clauseId, conflict: conflicts.length > 0 });
  res.json({ success: true, comment });
});

// PUT /api/contracts/:id/comments/:cid — edit komentar (hanya pemilik)
app.put("/api/contracts/:id/comments/:cid", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const comment = (db.clauseComments as ClauseComment[] || []).find(
    (c) => c.id === req.params.cid && c.tenantId === tid && c.contractId === req.params.id
  );
  if (!comment) return res.status(404).json({ error: "Komentar tidak ditemukan" });

  const isOwnerOrPrivileged = comment.userId === req.user!.id || ["admin", "legal", "super_admin"].includes(req.user!.role);

  // Editing the actual comment text stays owner/admin/legal-only, but
  // resolving a thread is a collaborative action (Google-Docs style: anyone
  // who addressed the feedback should be able to mark it resolved, not just
  // whoever originally wrote it) — gating both the same way blocked that.
  if (req.body.text !== undefined) {
    if (!isOwnerOrPrivileged) return res.status(403).json({ error: "Tidak dapat mengedit teks komentar orang lain" });
    comment.text = req.body.text.trim();
  }
  if (typeof req.body.resolved === "boolean") {
    comment.resolved = req.body.resolved;
  }
  // Ubah siapa yang boleh melihat (internal saja ↔ ikut terlihat eksternal).
  // Komentar tamu eksternal selalu terlihat eksternal.
  if (req.body.visibility !== undefined) {
    if (!["internal", "eksternal"].includes(req.body.visibility)) return res.status(400).json({ error: "Visibilitas tidak valid." });
    if (comment.external) return res.status(400).json({ error: "Komentar pihak eksternal selalu terlihat pihak eksternal." });
    if (!isOwnerOrPrivileged) return res.status(403).json({ error: "Hanya penulis komentar atau admin/legal yang bisa mengubah visibilitas." });
    comment.visibility = req.body.visibility;
  }
  // Status usulan markup dokumen upload: terima/tolak mengubah dokumen (versi
  // baru), jadi dibatasi ke peran yang boleh mengubah dokumen kontrak.
  if (req.body.status !== undefined) {
    if (!["pending", "accepted", "rejected"].includes(req.body.status)) return res.status(400).json({ error: "Status tidak valid." });
    if (!hasPerm(req, "review.markup_decide")) return res.status(403).json({ error: "Anda tidak berwenang menerima/menolak usulan." });
    const parent = (db.contracts as Contract[]).find((c) => c.id === comment.contractId && c.tenantId === tid);
    if (parent && !isDocumentOwnerSide(parent, req.user!)) {
      return res.status(403).json({ error: `Usulan diterima/ditolak oleh pembuat dokumen (${parent.approvalSubmittedByName || parent.createdByName || "pengaju"}).` });
    }
    if (comment.kind !== "strike" && comment.kind !== "replace") return res.status(400).json({ error: "Hanya usulan coret/ganti yang punya status." });
    // PARALLEL REVIEW: TOLAK menerima usulan ini selama masih ada usulan LAIN yang tumpang tindih (reviewer
    // berbeda) dan belum diputuskan — mencegah "Terima" diam-diam menimpa usulan reviewer lain pada bagian
    // yang sama. Menolak boleh kapan saja (tidak menimpa apa pun). Legal harus memutuskan konfliknya dulu
    // (tolak salah satu, atau edit sorotannya supaya tidak lagi tumpang tindih).
    if (req.body.status === "accepted") {
      const stillConflicting = (comment.conflictsWith || [])
        .map((cid) => (db.clauseComments as ClauseComment[]).find((c) => c.id === cid))
        .filter((c): c is ClauseComment => !!c && c.contractId === comment.contractId && c.status !== "rejected" && c.status !== "accepted");
      if (stillConflicting.length) {
        return res.status(409).json({
          error: `Usulan ini bentrok dengan usulan lain yang masih terbuka (${stillConflicting.map((c) => c.userName).join(", ")}) pada bagian teks yang sama. Selesaikan konfliknya dulu (tolak salah satu) sebelum menerima.`,
          code: "MARKUP_CONFLICT",
          conflictsWith: stillConflicting.map((c) => ({ id: c.id, userName: c.userName, text: c.text })),
        });
      }
    }
    const prevStatus = comment.status;
    comment.status = req.body.status;
    comment.resolved = req.body.status !== "pending";
    if (parent && req.body.status !== prevStatus && req.body.status !== "pending") {
      pushTracklog(db, {
        tenantId: parent.tenantId, contractId: parent.id, kind: comment.kind === "replace" ? "replace" : "delete",
        before: comment.anchor?.quote || "", after: comment.kind === "replace" ? comment.replacement || "" : "",
        author: comment.userName, authorSide: comment.external ? "external" : "internal", at: new Date().toISOString(),
        location: { clauseId: comment.clauseId, section: comment.clauseTitle, paragraphIndex: comment.docAnchor?.paraIndex },
        language: parent.sourceLanguage === "en" ? "en" : "id", source: "suggestion",
        note: `Usulan ${req.body.status === "accepted" ? "DITERIMA" : "DITOLAK"} oleh ${req.user!.name}.`,
      });
    }
  }
  // Ubah sorotan/highlight komentar (mis. penulis salah menyorot kalimat
  // saat pertama membuat) — sama seperti edit teks, hanya pemilik/admin/legal.
  if (req.body.anchor !== undefined) {
    if (!isOwnerOrPrivileged) return res.status(403).json({ error: "Tidak dapat mengubah sorotan komentar orang lain" });
    const a = req.body.anchor;
    if (a === null) {
      delete comment.anchor; // lepas sorotan sepenuhnya (komentar jadi umum, tak menempel kalimat)
    } else if (a && typeof a.start === "number" && typeof a.end === "number" && a.end > a.start) {
      comment.anchor = { start: a.start, end: a.end, quote: String(a.quote || "").slice(0, 500) };
    } else {
      return res.status(400).json({ error: "Format sorotan tidak valid." });
    }
  }
  comment.updatedAt = new Date().toISOString();
  saveDB(db);
  emitReviewEvent(req.params.id, "comment-updated", { by: req.user!.name, status: comment.status, resolved: comment.resolved });
  res.json({ success: true, comment });
});

// DELETE /api/contracts/:id/comments/:cid — hapus komentar
app.delete("/api/contracts/:id/comments/:cid", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const idx = (db.clauseComments as ClauseComment[] || []).findIndex(
    (c) => c.id === req.params.cid && c.tenantId === tid && c.contractId === req.params.id
  );
  if (idx === -1) return res.status(404).json({ error: "Komentar tidak ditemukan" });
  const comment = db.clauseComments[idx];
  if (comment.userId !== req.user!.id && !["admin", "legal", "super_admin"].includes(req.user!.role)) {
    return res.status(403).json({ error: "Tidak dapat menghapus komentar orang lain" });
  }
  db.clauseComments.splice(idx, 1);
  saveDB(db);
  res.json({ success: true });
});

// ===== REVIEW EKSTERNAL VIA TOKEN LINK (pihak kedua tanpa akun) =====
// Alur: sebelum matriks approval, pembuat membagikan link ber-token ke pihak
// kedua. Tamu eksternal membuka link (tanpa login), melihat pratinjau klausul,
// bisa menyorot & mengomentari/mencoret klausul yang belum sesuai, atau klik
// "OK/Setuju". Semua endpoint publik di bawah ini di-scope KETAT oleh token
// (bukan tenant/akun) dan hanya membuka data klausul + komentar — tidak ada
// field kontrak sensitif lain yang dibocorkan.

// Aktifkan/putar token review eksternal (authed). Hanya sebelum FullyApproved.
/** Usulan coret/ganti internal yang belum diputuskan (kontrak template) — harus selesai sebelum dokumen dilihat pihak eksternal. */
function openInternalSuggestions(db: any, contract: Contract): ClauseComment[] {
  return ((db.clauseComments as ClauseComment[]) || []).filter((c) => c.contractId === contract.id
    && !c.parentId && !c.external && !c.resolved && (c.kind === "strike" || c.kind === "replace") && (!c.status || c.status === "pending"));
}

function enableExternalReview(req: AuthedRequest, res: express.Response) {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  // Alur baru: review eksternal baru boleh dibuka SETELAH acc internal
  // (ApprovedInternal), atau saat sudah dalam Review Eksternal (ambil ulang
  // link). Draft/Review Internal/Revisi belum boleh — dokumen harus disetujui
  // internal dulu sebelum diperlihatkan ke pihak eksternal.
  if (contract.status !== "ApprovedInternal" && contract.status !== "ReviewEksternal") {
    return res.status(409).json({ error: contract.status === "Draft" || contract.status === "OnReview"
      ? "Review eksternal baru bisa dibuka setelah dokumen disetujui internal. Ajukan persetujuan internal dulu."
      : "Review eksternal hanya untuk kontrak yang sudah disetujui internal dan belum masuk proses TTD." });
  }
  // Surat Pengakhiran TIDAK punya review/approval eksternal — pihak eksternal hanya menerima pemberitahuan.
  if (contract.terminatesContractId) {
    return res.status(409).json({ code: "TERMINATION_NO_EXTERNAL_REVIEW", error: "Surat Pengakhiran tidak melalui review eksternal. Setelah disetujui internal, surat langsung masuk proses TTD dan pihak eksternal menerima pemberitahuan." });
  }
  const openingNewRound = contract.status === "ApprovedInternal";
  // Gerbang kirim: hasil revisi internal harus sudah DITERAPKAN ke isi dokumen sebelum dilihat pihak eksternal.
  //  - Dokumen Word: salinan eksternal otomatis menerima semua Track Changes (hasil akhir terlihat, markup tidak).
  //  - Dokumen template: usulan coret/ganti internal yang masih menunggu belum mengubah isi pasal — kalau dikirim
  //    sekarang pihak eksternal akan melihat teks SEBELUM revisi. Jadi usulan itu wajib diterima/ditolak dulu.
  //  Komentar diskusi biasa tidak menghalangi (tetap internal, tidak pernah dikirim).
  if (openingNewRound && resolveDocumentSource(contract) !== "upload") {
    const pendingInternal = openInternalSuggestions(db, contract);
    if (pendingInternal.length) {
      return res.status(409).json({
        code: "OPEN_INTERNAL_REVIEW",
        error: `Masih ada ${pendingInternal.length} usulan coret/ganti internal yang belum diterima/ditolak. Putuskan dulu supaya pihak eksternal melihat hasil revisi terbaru.`,
      });
    }
  }
  // Link yang masih berlaku dipakai ulang (jangan diputar tiap klik) supaya link
  // yang sudah dikirim ke pihak eksternal tidak mati. Putar token = disable dulu.
  const tokenStillValid = !!contract.externalReviewToken
    && !(contract.externalReviewExpiresAt && new Date(contract.externalReviewExpiresAt) < new Date());
  if (!tokenStillValid) {
    contract.externalReviewToken = randomBytes(24).toString("hex");
    contract.externalReviewLocked = false;
  }
  const days = Number(req.body?.expiresInDays);
  contract.externalReviewExpiresAt = Number.isFinite(days) && days > 0
    ? new Date(Date.now() + days * 86400000).toISOString() : null;
  // Kode akses: ronde baru → kode baru (diinput atau otomatis 6 digit). Ambil ulang link
  // di ronde yang sama → kode lama dipertahankan kecuali kode baru dikirim.
  // Kode SELALU dibuat otomatis oleh server (input manual diabaikan).
  if (openingNewRound || !contract.externalAccessCode) {
    contract.externalAccessCode = String(randomInt(100000, 1000000));
  }
  const codeDays = Number(req.body?.codeExpiresInDays);
  contract.externalCodeExpiresAt = Number.isFinite(codeDays) && codeDays > 0 ? new Date(Date.now() + codeDays * 86400000).toISOString() : null;
  if (openingNewRound) {
    // Ronde eksternal baru (pertama kali, atau setelah revisi eksternal yang
    // sudah lolos review internal): status → Review Eksternal dan akses tamu
    // dibuka lagi lewat link yang sama.
    contract.status = "ReviewEksternal";
    contract.externalReviewLocked = false;
    contract.externalRoundCount = (contract.externalRoundCount || 0) + 1;
    // Snapshot isi yang akan dilihat pihak eksternal di ronde ini — ronde
    // berikutnya menampilkan REDLINE terhadap snapshot ini (yang berubah
    // terlihat, tanpa membuka diskusi internal di baliknya).
    const shown = externalReviewContent(db, contract);
    if (!contract.externalRounds) contract.externalRounds = [];
    contract.externalRounds.push({
      round: contract.externalRoundCount,
      sentAt: new Date().toISOString(),
      sentByName: req.user!.name,
      note: String(req.body?.note || "").trim().slice(0, 2000) || undefined,
      clauses: shown.clauses,
      documentVersion: shown.documentVersion,
      documentName: shown.documentName,
      accessCode: contract.externalAccessCode,
      accessCodeExpiresAt: contract.externalCodeExpiresAt || null,
    } as any);
  }
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: openingNewRound ? "Kirim ke Review Pihak Kedua" : "Enable External Review", details: `${openingNewRound ? `Membuka Review Pihak Kedua ronde ${contract.externalRoundCount}` : "Membuat link review pihak kedua"}${contract.externalReviewExpiresAt ? ` (kadaluarsa ${new Date(contract.externalReviewExpiresAt).toLocaleDateString("id-ID")})` : ""}.` });
  saveDB(db);
  if (openingNewRound) void ensureExternalBaseline(contract.id);
  res.json({ success: true, token: contract.externalReviewToken, expiresAt: contract.externalReviewExpiresAt, accessCode: contract.externalAccessCode, codeExpiresAt: contract.externalCodeExpiresAt || null, url: `${shareBaseUrl(req)}/?reviewToken=${contract.externalReviewToken}`, contract });
}
app.post("/api/contracts/:id/external-review/enable", requireAuth, requirePerm("review.send_external"), enableExternalReview);

// Hasil revisi atas permintaan pihak eksternal biasanya WAJIB lewat Review Internal dulu (tombol "Ajukan Ulang ke Review Internal").
// Jalur ini MELEWATI review internal dan langsung membuka ronde Review Pihak Kedua berikutnya (mis. perubahan kecil/redaksional).
// Dibatasi izin yang sama dgn kirim/lewati review eksternal, WAJIB alasan, dan tercatat di audit + riwayat revisi.
// Atomik: penutupan revisi, perpindahan status, dan pembukaan ronde terjadi dalam satu permintaan; semua pemeriksaan
// yang bisa menolak dilakukan SEBELUM ada data yang diubah.
app.post("/api/contracts/:id/external-review/resubmit", requireAuth, requirePerm("review.send_external"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  if (contract.status !== "Draft" || contract.revisionStage !== "eksternal") {
    return res.status(409).json({ error: "Jalur ini hanya untuk dokumen yang sedang direvisi atas permintaan pihak eksternal." });
  }
  if (contract.terminatesContractId) {
    return res.status(409).json({ code: "TERMINATION_NO_EXTERNAL_REVIEW", error: "Surat Pengakhiran tidak melalui review eksternal." });
  }
  const reason = String(req.body?.reason || "").trim();
  if (!reason) return res.status(400).json({ error: "Alasan wajib diisi untuk melewati review internal." });
  if (resolveDocumentSource(contract) !== "upload") {
    const pendingInternal = openInternalSuggestions(db, contract);
    if (pendingInternal.length) {
      return res.status(409).json({
        code: "OPEN_INTERNAL_REVIEW",
        error: `Masih ada ${pendingInternal.length} usulan coret/ganti internal yang belum diterima/ditolak. Putuskan dulu supaya pihak eksternal melihat hasil revisi terbaru.`,
      });
    }
  }
  const now = new Date().toISOString();
  const open = (contract.revisionHistory || []).slice().reverse().find((r) => !r.resubmittedAt);
  if (open) { open.resubmittedAt = now; open.resubmittedBy = req.user!.name; open.internalReviewSkipped = { reason: reason.slice(0, 500), by: req.user!.name }; }
  contract.revisionStage = null;
  contract.status = "ApprovedInternal"; // titik yang sama dgn setelah persetujuan internal; langsung dilanjutkan membuka ronde di bawah
  contract.updatedAt = now;
  pushAudit(db, req, {
    contractId: contract.id, contractNumber: contract.contractNumber,
    action: "Lewati Review Internal (Revisi Eksternal)",
    details: `${req.user!.name} melewati review internal untuk hasil revisi eksternal dan mengajukannya kembali ke pihak kedua: ${reason.slice(0, 500)}`,
  });
  saveDB(db);
  return enableExternalReview(req, res);
});

// Kedaluwarsakan kode akses sekarang (link tetap, tapi tamu tidak bisa masuk sampai kode baru dibuat).
app.post("/api/contracts/:id/external-review/code/expire", requireAuth, requirePerm("review.send_external"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  if (!contract.externalAccessCode) return res.status(409).json({ error: "Kontrak ini belum punya kode akses." });
  contract.externalCodeExpiresAt = new Date().toISOString();
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Expire External Review Code", details: "Kode akses review pihak kedua dikedaluwarsakan manual." });
  saveDB(db);
  res.json({ success: true, contract });
});

// Tandai Review Eksternal butuh REVISI (dipicu staf internal, mis. revisi
// dikirim pihak eksternal lewat email/telepon). Dokumen kembali ke Draft
// dengan revisionStage "eksternal" dan akses tamu DIJEDA: hasil revisi harus
// lolos Review Internal dulu sebelum diperlihatkan lagi ke pihak eksternal.
function startExternalRevision(db: any, contract: Contract, note: string, by: string) {
  const fromStatus = contract.status;
  contract.status = "Draft";
  contract.revisionStage = "eksternal";
  contract.externalReviewLocked = true;
  if (!contract.revisionHistory) contract.revisionHistory = [];
  contract.revisionHistory.push({
    id: "rev-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    stage: "eksternal", note, requestedBy: by, requestedAt: new Date().toISOString(),
    fromStatus, commentIds: openReviewCommentIds(db, contract.id, isExternallyVisibleComment),
  });
  contract.updatedAt = new Date().toISOString();
  pushNotif(db, contract.tenantId, {
    title: "Kontrak Perlu Revisi (Eksternal)",
    message: `Pihak eksternal (${by}) meminta revisi kontrak "${contract.title}"${note ? `: ${note}` : ""}. Revisi lalu ajukan ulang ke review internal sebelum dikirim kembali.`,
    type: "warning", contractId: contract.id,
  });
}

// CATATAN: persetujuan & permintaan revisi pihak eksternal HANYA dilakukan
// pihak eksternal sendiri lewat link review publik (endpoint /api/external-review/
// :token/approve dan /request-revision di bawah). Staf internal tidak boleh
// "mewakili" — dulu ada endpoint pencatatan manual (Ada Revisi Eksternal /
// Disetujui Eksternal) yang sengaja dihapus.

// Lewati Review Eksternal (mis. dokumen tidak perlu ditinjau pihak kedua).
// Dibatasi admin/legal/manager & wajib alasan — tercatat jelas di audit.
app.post("/api/contracts/:id/skip-external-review", requireAuth, requirePerm("review.send_external"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  if (contract.status !== "ApprovedInternal") {
    return res.status(409).json({ error: "Review eksternal hanya bisa dilewati saat kontrak berstatus Disetujui Internal." });
  }
  // Surat Pengakhiran memang tidak punya review eksternal (data lama yang terlanjur berhenti di Disetujui
  // Internal dilanjutkan tanpa alasan tambahan).
  const reason = String(req.body?.reason || "").trim()
    || (contract.terminatesContractId ? "Surat Pengakhiran tidak melalui review eksternal" : "");
  if (!reason) return res.status(400).json({ error: "Alasan wajib diisi untuk melewati review pihak kedua." });
  contract.status = "FullyApproved";
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Lewati Review Pihak Kedua", details: `${req.user!.name} melewati review pihak kedua: ${reason.slice(0, 500)}` });
  saveDB(db);
  res.json({ success: true, contract });
});

// Matikan token (link lama langsung tidak berlaku).
app.post("/api/contracts/:id/external-review/disable", requireAuth, requirePerm("review.send_external"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  contract.externalReviewToken = undefined;
  contract.externalReviewExpiresAt = null;
  contract.externalReviewLocked = false;
  contract.updatedAt = new Date().toISOString();
  saveDB(db);
  res.json({ success: true });
});

// Buka kembali akses komentar/setuju setelah tamu eksternal mengunci sesinya
// (klik Setuju/OK) — TIDAK memutar ulang token, link yang sama tetap berlaku.
app.post("/api/contracts/:id/external-review/unlock", requireAuth, requirePerm("review.send_external"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Kontrak tidak ditemukan" });
  if (!contract.externalReviewToken) return res.status(409).json({ error: "Belum ada link review pihak kedua aktif untuk kontrak ini." });
  contract.externalReviewLocked = false;
  contract.updatedAt = new Date().toISOString();
  pushAudit(db, req, { contractId: contract.id, contractNumber: contract.contractNumber, action: "Unlock External Review", details: "Membuka kembali akses komentar/persetujuan eksternal (link tidak diganti)." });
  saveDB(db);
  res.json({ success: true });
});

// Resolusi token → kontrak (helper). Mengembalikan null kalau token tak ada/kadaluarsa.
function resolveExternalReview(token: string): Contract | null {
  if (!token) return null;
  const db = loadDB();
  const contract = (db.contracts as Contract[]).find((c) => c.externalReviewToken === token);
  if (!contract) return null;
  // Surat Pengakhiran tidak pernah punya antrean review eksternal (token lama dari data sebelum perbaikan ikut mati).
  if (contract.terminatesContractId) return null;
  if (contract.externalReviewExpiresAt && new Date(contract.externalReviewExpiresAt) < new Date()) return null;
  return contract;
}
// Alur baru: selama dokumen direvisi / ditinjau ulang internal (setelah
// pernah dibuka ke eksternal), tamu TIDAK boleh melihat dokumen — akses baru
// diberikan lagi saat staf membuka Review Eksternal ronde berikutnya.
function externalReviewPaused(contract: Contract): boolean {
  if (!contract.externalRoundCount) return false; // kontrak alur lama
  return contract.status === "Draft" || contract.status === "OnReview" || contract.status === "ApprovedInternal";
}
const EXTERNAL_PAUSED_MSG = "Dokumen sedang direvisi dan ditinjau ulang secara internal. Akses akan dibuka kembali lewat link yang sama setelah revisi disetujui.";

// Isi dokumen yang ditampilkan ke pihak eksternal (dipakai halaman review
// DAN snapshot per ronde, supaya redline membandingkan hal yang sama persis).
function externalReviewContent(db: any, contract: Contract): { clauses: { id: string; title: string; content: string }[]; documentVersion: number | null; documentName?: string } {
  if (resolveDocumentSource(contract) === "upload") {
    const f = currentUploadedFileForReview(db, contract);
    return { clauses: [], documentVersion: f?.version ?? null, documentName: f?.ref.fileName };
  }
  const preamble = { id: "__preamble__", title: "Narasi Pembuka & Para Pihak", content: composeContractPreambleText(db, contract) };
  const real = (contract.clauses || []).slice().sort((a, b) => a.order - b.order)
    .map((c, i) => ({ id: String(c.id || i), title: c.title, content: String(c.content || "") }));
  return { clauses: [preamble, ...real], documentVersion: null };
}

// PUBLIK (tanpa auth) — pratinjau klausul + komentar. Rate-limited via apiLimiter.
// Sama PERSIS dengan DEFAULT_PREAMBLE_TEMPLATE di src/App.tsx (renderPreambleParagraphs)
// — kalau salah satu diubah, ubah juga yang satunya supaya pratinjau internal
// dan halaman review eksternal selalu menampilkan narasi bawaan yang sama.
const DEFAULT_PREAMBLE_TEMPLATE_SERVER =
  "Pada hari ini, tanggal **{{StartDate}}**, kami yang bertandatangan di bawah ini:\n\n" +
  "**PIHAK PERTAMA:** {{Party1Name}}, berkedudukan di {{Party1Address}}, dalam hal ini diwakili oleh {{Party1Representative}} selaku {{Party1RepTitle}}, selanjutnya disebut sebagai **Pihak Pertama**.\n\n" +
  "**PIHAK KEDUA:** {{Party2Name}}, berdomisili di {{Party2Address}}, selanjutnya disebut sebagai **Pihak Kedua**.";

// Menyusun teks polos narasi pembuka sebuah kontrak (rantai fallback SAMA
// dengan getPreambleTemplateAndTokens di frontend: override per-kontrak >
// Template.openingParagraph > narasi kategori > bawaan sistem), lalu tambahkan
// baris Jabatan/No. Identitas otomatis kalau field-nya terisi. Dipakai untuk
// menyisipkan "pseudo-klausul" narasi pembuka ke halaman review eksternal —
// mengirim TEKS SUDAH JADI (bukan field mentah appSettings/party) supaya
// permukaan data yang diekspos ke publik tetap sekecil mungkin.
// Tanggal panjang bahasa Indonesia ("Rabu, 21 Oktober 2026") dari YYYY-MM-DD.
// timeZone UTC: tanggal tanpa jam diparse sebagai UTC, jadi tanpa ini hasilnya
// bisa mundur sehari di server berzona waktu negatif.
function formatLongDateId(iso?: string): string {
  if (!iso) return "";
  const d = new Date(iso);
  if (isNaN(d.getTime())) return iso;
  return d.toLocaleDateString("id-ID", { weekday: "long", day: "numeric", month: "long", year: "numeric", timeZone: "UTC" });
}
function composeContractPreambleText(db: any, contract: Contract): string {
  const settings = withSettingsDefaults(rawSettingsFor(db, contract.tenantId));
  // Potret template didahulukan dari template hidup: redaksi yang dipakai
  // kontrak ini harus tetap seperti saat dibuat, walau templatenya sudah
  // diubah orang lain belakangan. Kontrak lama (tanpa potret) jatuh kembali
  // ke template hidup, persis perilaku sebelumnya.
  const template =
    contract.customOpeningParagraph ||
    contract.templateSnapshot?.openingParagraph ||
    (db.templates as Template[]).find((t) => t.id === contract.templateId)?.openingParagraph ||
    settings.masterData?.categoryOpeningParagraphs?.[contract.category] ||
    DEFAULT_PREAMBLE_TEMPLATE_SERVER;
  const tokens: Record<string, string> = {
    ...(contract.variables || {}),
    // Sama dengan frontend: tanggal ditulis panjang (Rabu, 21 Oktober 2026),
    // bukan mentah YYYY-MM-DD.
    StartDate: formatLongDateId(contract.startDate),
    // Placeholder untuk field yang belum diisi WAJIB berkurung siku — harus
    // sama persis dengan getPreambleTemplateAndTokens() di src/App.tsx. Dulu
    // tanpa kurung ("Alamat Perusahaan Anda"), sehingga di halaman review
    // eksternal kalimatnya terbaca seolah itu data sungguhan — justru di
    // permukaan yang dilihat pihak luar (vendor/mitra).
    Party1Name: settings.companyName || "[Nama perusahaan belum diisi]",
    Party1Address: contract.party1Address || settings.companyAddress || "[Alamat perusahaan belum diisi]",
    Party1Representative: settings.companyRepresentative || "[Nama perwakilan belum diisi]",
    Party1RepTitle: settings.companyRepresentativeTitle || "[Jabatan perwakilan belum diisi]",
    Party2Name: contract.party2Name,
    Party2Address: contract.party2Address || contract.variables?.Address || "[Alamat belum diisi]",
  };
  const substituted = template.replace(/\{\{([^}]+)\}\}/g, (_m: string, k: string) => tokens[k] ?? `{{${k}}}`);
  // Narasi bisa berupa HTML kaya (editor WYSIWYG) atau markdown lama. Review
  // eksternal = teks polos, jadi buang tag HTML + marker **tebal**. <br>/<p>/
  // <li> jadi baris; entitas dasar didecode.
  const plain = substituted
    .replace(/<\s*(br|\/p|\/div|\/li|\/h[1-6])\s*\/?>/gi, "\n")
    .replace(/<li[^>]*>/gi, "• ")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/gi, " ").replace(/&amp;/gi, "&").replace(/&lt;/gi, "<").replace(/&gt;/gi, ">")
    .replace(/\*\*([^*]+)\*\*/g, "$1");
  const trailers: string[] = [];
  if (contract.party1Position || contract.party1IdNumber) {
    trailers.push(
      [
        contract.party1Position ? `Jabatan Pihak Pertama: ${contract.party1Position}.` : "",
        contract.party1IdNumber ? `${contract.party1IdLabel || "No. Identitas"} Pihak Pertama: ${contract.party1IdNumber}.` : "",
      ].filter(Boolean).join(" "),
    );
  }
  if (contract.party2Position || contract.party2IdNumber) {
    trailers.push(
      [
        contract.party2Position ? `Jabatan Pihak Kedua: ${contract.party2Position}.` : "",
        contract.party2IdNumber ? `${contract.party2IdLabel || "No. Identitas"} Pihak Kedua: ${contract.party2IdNumber}.` : "",
      ].filter(Boolean).join(" "),
    );
  }
  return [plain, ...trailers].join("\n\n");
}

// Sama seperti composeContractPreambleText, TAPI khusus dipakai sebagai
// *sumber* untuk AI penerjemah (bukan untuk halaman review eksternal):
// - Tanggal diformat jadi kalimat (bukan ISO mentah "2026-07-01") supaya AI
//   ikut menerjemahkan/melokalkan tanggalnya, bukan sekadar menyalin digitnya
//   apa adanya (dulu ini yang bikin sisi Inggris tampil "2026-07-01").
// - Markup **tebal** DIPERTAHANKAN (bukan dilucuti) supaya hasil terjemahan
//   masih bisa dirender tebal oleh renderPreambleParagraphs di frontend —
//   dulu ini yang bikin sisi Inggris kehilangan bold sama sekali.
function composeContractPreambleForTranslation(db: any, contract: Contract, sourceLang: "id" | "en"): string {
  const settings = withSettingsDefaults(rawSettingsFor(db, contract.tenantId));
  const template =
    contract.customOpeningParagraph ||
    contract.templateSnapshot?.openingParagraph ||
    (db.templates as Template[]).find((t) => t.id === contract.templateId)?.openingParagraph ||
    settings.masterData?.categoryOpeningParagraphs?.[contract.category] ||
    DEFAULT_PREAMBLE_TEMPLATE_SERVER;
  const formattedStartDate = contract.startDate
    ? new Date(contract.startDate).toLocaleDateString(sourceLang === "en" ? "en-US" : "id-ID", { weekday: "long", day: "numeric", month: "long", year: "numeric", timeZone: "UTC" })
    : contract.startDate;
  const tokens: Record<string, string> = {
    ...(contract.variables || {}),
    StartDate: formattedStartDate,
    Party1Name: settings.companyName || "[Nama perusahaan belum diisi]",
    Party1Address: contract.party1Address || settings.companyAddress || "[Alamat perusahaan belum diisi]",
    Party1Representative: settings.companyRepresentative || "[Nama perwakilan belum diisi]",
    Party1RepTitle: settings.companyRepresentativeTitle || "[Jabatan perwakilan belum diisi]",
    Party2Name: contract.party2Name,
    Party2Address: contract.party2Address || contract.variables?.Address || "[Alamat belum diisi]",
  };
  const substituted = template.replace(/\{\{([^}]+)\}\}/g, (_m: string, k: string) => tokens[k] ?? `{{${k}}}`);
  // Rich HTML (editor WYSIWYG) → markdown: <br>/</p>/</li>/</h*> jadi baris
  // baru rangkap (paragraf tetap terpisah), <strong>/<b> jadi **bold** (bukan
  // dibuang) supaya penanda tebalnya ikut terbawa ke teks yang dikirim ke AI.
  const plain = substituted
    .replace(/<\s*br\s*\/?>/gi, "\n")
    .replace(/<\s*\/(p|div|li|h[1-6])\s*>/gi, "\n\n")
    .replace(/<\s*(p|div|h[1-6])(\s[^>]*)?>/gi, "")
    .replace(/<li[^>]*>/gi, "• ")
    .replace(/<\s*(strong|b)(\s[^>]*)?>/gi, "**").replace(/<\s*\/(strong|b)\s*>/gi, "**")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/gi, " ").replace(/&amp;/gi, "&").replace(/&lt;/gi, "<").replace(/&gt;/gi, ">")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
  const trailers: string[] = [];
  if (contract.party1Position || contract.party1IdNumber) {
    trailers.push(
      [
        contract.party1Position ? `Jabatan Pihak Pertama: ${contract.party1Position}.` : "",
        contract.party1IdNumber ? `${contract.party1IdLabel || "No. Identitas"} Pihak Pertama: ${contract.party1IdNumber}.` : "",
      ].filter(Boolean).join(" "),
    );
  }
  if (contract.party2Position || contract.party2IdNumber) {
    trailers.push(
      [
        contract.party2Position ? `Jabatan Pihak Kedua: ${contract.party2Position}.` : "",
        contract.party2IdNumber ? `${contract.party2IdLabel || "No. Identitas"} Pihak Kedua: ${contract.party2IdNumber}.` : "",
      ].filter(Boolean).join(" "),
    );
  }
  return [plain, ...trailers].join("\n\n");
}

// Pengaman deterministik: gemini-3.5-flash kadang membiarkan label baku
// "PIHAK PERTAMA"/"PIHAK KEDUA" (dan padanan Inggrisnya) tidak ikut
// diterjemahkan sama sekali — kemungkinan besar karena prompt sebelumnya
// memakai frasa PERSIS ini sebagai contoh "pertahankan tanda **", yang lalu
// disalahartikan modelnya sebagai "pertahankan frasa ini apa adanya" (bukan
// cuma tanda bintangnya). Dipaksa benar di sini, terlepas dari perilaku
// model, karena frasa ini SELALU berasal dari template baku (bukan input
// bebas pengguna) sehingga aman dipetakan langsung tanpa AI.
// Teks sumber utk terjemahan paragraf RECITAL addendum ("Bahwa PARA PIHAK
// telah membuat dan menandatangani ... Nomor ... tanggal ..., yang telah
// diubah terakhir kali melalui Addendum ... (selanjutnya disebut
// "Perjanjian")..."). undefined kalau kontrak ini BUKAN addendum (tidak ada
// yang perlu diterjemahkan). Beda dari closing paragraph di bawah: token
// ParentDocType/ParentNumber/dll di sini DIBEKUKAN (disubstitusi nilai
// asli) di sini — sama seperti composeContractPreambleForTranslation
// membekukan StartDate/Party1Name dst — karena nilainya berasal dari
// kontrak INDUK/SEBELUMNYA (bukan dari selectedContract.variables), fakta
// historis yang jarang berubah setelah addendum ini final, jadi hasil
// terjemahannya aman disimpan sebagai teks jadi (frontend render dgn tokens
// kosong, persis preambleEn — lihat addendumRecitalEn di src/App.tsx).
function composeAddendumRecitalForTranslation(db: any, contract: Contract, sourceLang: "id" | "en"): string | undefined {
  if (!contract.amendsContractId) return undefined;
  const info = getAddendumInfoServer(db, contract);
  if (!info) return undefined;
  const template =
    contract.templateSnapshot?.addendumRecitalParagraph ||
    (db.templates as Template[]).find((t) => t.id === contract.templateId)?.addendumRecitalParagraph;
  const previousOrdinal = info.previous ? (getAddendumInfoServer(db, info.previous)?.ordinal || "") : "";
  // Sama seperti composeContractPreambleForTranslation: format tanggal jadi
  // kalimat panjang (bukan ISO mentah "2026-07-01") SEBELUM dikirim ke AI,
  // supaya AI ikut menerjemahkan/melokalkan tanggalnya juga — kalau dikirim
  // mentah, prompt yang minta AI "mempertahankan tanggal apa adanya" bikin
  // tanggalnya nyangkut ISO di kedua bahasa (baik ID maupun EN).
  const fmtDate = (d?: string) =>
    d ? new Date(d).toLocaleDateString(sourceLang === "en" ? "en-US" : "id-ID", { day: "numeric", month: "long", year: "numeric" }) : "";
  if (template) {
    const tokens: Record<string, string> = {
      ParentDocType: info.parent?.docType || info.parent?.category || "Perjanjian",
      ParentNumber: info.parent?.contractNumber || "",
      ParentDate: fmtDate(info.parent?.startDate),
      ParentEndDate: fmtDate(info.parent?.endDate),
      PreviousOrdinal: previousOrdinal,
      PreviousNumber: info.previous?.contractNumber || "",
      PreviousDate: fmtDate(info.previous?.startDate),
    };
    return template.replace(/\{\{([^}]+)\}\}/g, (_m: string, k: string) => tokens[k] ?? `{{${k}}}`);
  }
  // Sama persis dgn default JSX di src/App.tsx (blok selectedContractAddendumInfo)
  // — kalau JSX itu diubah, sinkronkan juga di sini.
  const parentLabel = info.parent?.docType || info.parent?.category || "Perjanjian";
  const previousClause = info.previous
    ? `, yang telah diubah terakhir kali melalui Addendum ${previousOrdinal} Nomor **${info.previous.contractNumber}** tanggal **${fmtDate(info.previous.startDate)}**`
    : "";
  return `Bahwa PARA PIHAK telah membuat dan menandatangani ${parentLabel} Nomor **${info.parent?.contractNumber || ""}** tanggal **${fmtDate(info.parent?.startDate)}**${previousClause} (selanjutnya disebut "Perjanjian"). Bahwa Perjanjian tersebut akan berakhir pada tanggal **${fmtDate(info.parent?.endDate)}**. Sehubungan dengan hal tersebut, PARA PIHAK sepakat untuk mengubah ketentuan Perjanjian sebagaimana diatur dalam pasal-pasal berikut:`;
}

// Teks sumber utk terjemahan paragraf PENUTUP addendum ("Demikian Addendum
// ini dibuat dan ditandatangani..."). undefined kalau bukan addendum. Beda
// dari recital di atas: token {{Variabel}} di sini (kalau ada, dari
// template kustom) TIDAK dibekukan — dikirim mentah ke AI (sama seperti
// clause.content) supaya tetap sinkron kalau selectedContract.variables
// diedit belakangan; frontend mensubstitusinya ulang saat render (lihat
// closingParagraphEn di src/App.tsx), bukan dibekukan sekali di sini.
function composeAddendumClosingForTranslation(db: any, contract: Contract): string | undefined {
  if (!contract.amendsContractId) return undefined;
  const template =
    contract.templateSnapshot?.closingParagraph ||
    (db.templates as Template[]).find((t) => t.id === contract.templateId)?.closingParagraph;
  if (template) return template;
  return 'Demikian Addendum ini dibuat dan ditandatangani oleh PARA PIHAK, addendum ini menjadi bagian yang tidak terpisahkan dari Perjanjian tersebut di atas.';
}

function fixFixedPartyLabels(text: string | undefined, targetLang: "id" | "en"): string | undefined {
  if (!text) return text;
  const pairs: [RegExp, string][] =
    targetLang === "en"
      ? [
          [/PIHAK PERTAMA/g, "FIRST PARTY"],
          [/Pihak Pertama/g, "First Party"],
          [/PIHAK KEDUA/g, "SECOND PARTY"],
          [/Pihak Kedua/g, "Second Party"],
        ]
      : [
          [/FIRST PARTY/g, "PIHAK PERTAMA"],
          [/First Party/g, "Pihak Pertama"],
          [/SECOND PARTY/g, "PIHAK KEDUA"],
          [/Second Party/g, "Pihak Kedua"],
        ];
  let out = text;
  for (const [re, rep] of pairs) out = out.replace(re, rep);
  return out;
}

// Terjemahkan isi kontrak (narasi pembuka + seluruh pasal) ke bahasa lawan,
// untuk mode dokumen "en" dan "bilingual". Hasilnya disimpan di field terpisah
// (titleEn/contentEn/preambleEn) — teks sumber TIDAK PERNAH ditimpa, sehingga
// terjemahan bisa dibuat ulang kapan saja tanpa kehilangan naskah asli, dan
// arah terjemahan bisa dibalik (kontrak yang aslinya berbahasa Inggris
// diterjemahkan ke Indonesia).
// Batas pemakaian fitur translate PER DOKUMEN — dicek di backend (bukan cuma tombol dimatikan di frontend),
// jadi tidak bisa dilewati lewat panggilan API langsung. Hanya "Legal" dan Admin yang boleh memakainya —
// lihat perm contract.translate. Satu kuota yang sama dipakai baik untuk kontrak berbasis klausul/template
// MAUPUN dokumen upload (.docx) — lihat cabang `isUpload` di bawah — supaya tidak ada dua sistem kuota
// terpisah untuk dokumen yang sama.
//
// Kuota dijaga ATOMIK terhadap request bersamaan lewat pola reservasi (translate-quota.ts): slot
// direservasi SINKRON (sebelum `await` proses AI dimulai), dikonfirmasi kalau berhasil, dilepas kalau
// gagal. Lihat komentar di translate-quota.ts untuk penjelasan race condition yang diperbaiki.
/** Kumpulkan data yang dibutuhkan translate-gate.ts (hanya membaca berkas bila status OnReview). */
async function translateGateFor(db: any, contract: Contract): Promise<TranslateGateResult> {
  if (!isTranslateReviewStatus(contract.status)) return translateGate({ status: contract.status });
  const versions = uploadedDocumentVersions(db, contract);
  const curVer = versions.find((v) => v.version === currentDocumentVersionNumber(contract, versions));
  const hasDocx = curVer?.file?.format === "docx";
  let trackedChanges = false;
  if (hasDocx) {
    try { trackedChanges = await hasTrackedChanges(await readStoredDocument(curVer!.file!, uploadDir)); }
    catch { /* berkas tak terbaca: biarkan alur translate sendiri yang melaporkan errornya (kuota otomatis dilepas) */ }
  }
  return translateGate({ status: contract.status, pendingSuggestions: pendingSuggestionsOf(db, contract, "internal").length, trackedChanges, hasDocx });
}

// Info untuk UI/plugin: sisa kuota + apakah Translate boleh dipakai SEKARANG (beserta alasannya bila tidak).
app.get("/api/contracts/:id/translate-info", requireAuth, requirePerm("contract.translate"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const used = effectiveTranslateUsage(contract);
  const remaining = Math.max(0, TRANSLATE_MAX_USES - used);
  const gate = await translateGateFor(db, contract);
  const reason = !gate.ok ? gate.message : remaining <= 0 ? `Kuota translate untuk dokumen ini sudah habis (${used} dari ${TRANSLATE_MAX_USES} kali).` : null;
  res.json({ used, max: TRANSLATE_MAX_USES, remaining, allowed: reason === null, reason, status: contract.status, sourceLanguage: contract.sourceLanguage === "en" ? "en" : "id" });
});

app.post("/api/contracts/:id/translate", requireAuth, requirePerm("contract.translate"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const contract = findOwnedContract(db, req, req.params.id);
  if (!contract) return res.status(404).json({ error: "Contract not found" });
  const isTemplate = resolveDocumentSource(contract) === "template";
  if (isTemplate && (!contract.clauses || contract.clauses.length === 0)) {
    return res.status(400).json({ error: "Kontrak ini belum punya pasal untuk diterjemahkan." });
  }
  // Hasil Translate SELALU menjadi VERSI DOKUMEN BARU (V.2) yang aktif & bisa diedit lewat ONLYOFFICE — baik utk
  // kontrak Template maupun Upload. Status yang boleh: Draft/revisi, Review Internal, dan Finalisasi (dgn syarat tak ada usulan
  // yang belum diputuskan); Review Eksternal & tahap setelah persetujuan ditolak. Aturan lengkap: translate-gate.ts.
  const gate = await translateGateFor(db, contract);
  if (!gate.ok) return res.status(409).json({ error: gate.message, code: gate.code });
  // Mode hasil terjemahan — lihat template-docx.ts (DocLanguage/BilingualLayoutMode), dipakai juga oleh
  // fitur "Bahasa Dokumen Word" yang sudah berjalan. "en" = English Only. "bilingual-side" = dwibahasa
  // berdampingan (kolom kiri-kanan). "bilingual-stacked" = dwibahasa berurutan (ID lalu EN di bawahnya).
  const modeParam: "en" | "bilingual-side" | "bilingual-stacked" =
    req.body?.mode === "bilingual-side" || req.body?.mode === "bilingual-stacked" ? req.body.mode : "en";

  const who = { id: req.user!.id, name: req.user!.name };
  // Id reservasi: kalau klien mengirim ulang permintaan yang SAMA (retry krn jaringan terputus, dsb) dengan
  // id yang sama, jangan dihitung sebagai percobaan baru (lihat DUPLICATE_REQUEST di translate-quota.ts).
  const reservationId = typeof req.body?.reservationId === "string" && req.body.reservationId.trim() ? req.body.reservationId.trim().slice(0, 100) : randomUUID();
  const reserve = reserveTranslateSlot(contract, who, reservationId);
  if (!reserve.ok) {
    saveDB(db); // reserveTranslateSlot bisa membuang reservasi kedaluwarsa (pruneReservations) — simpan perubahan itu
    if (reserve.reason === "DUPLICATE_REQUEST") {
      return res.status(409).json({ error: "Permintaan translate ini masih diproses — tunggu sebentar sebelum mencoba lagi.", code: "TRANSLATE_IN_PROGRESS" });
    }
    return res.status(429).json({ error: `Fitur translate sudah dipakai ${reserve.used}x untuk dokumen ini (batas maksimal ${TRANSLATE_MAX_USES}x).`, usedCount: reserve.used, maxUses: TRANSLATE_MAX_USES });
  }
  // Reservasi tersimpan SEBELUM proses AI (await) dimulai — ini yang menutup celah race condition-nya.
  saveDB(db);

  if (!isGeminiConfigured()) {
    releaseTranslateSlot(contract, reservationId);
    saveDB(db);
    return res.status(503).json({ error: "Terjemahan otomatis butuh GEMINI_API_KEY yang aktif. Isi API key di .env lalu coba lagi." });
  }

  const sourceLang: "id" | "en" = req.body?.sourceLanguage === "en" ? "en" : (contract.sourceLanguage === "en" ? "en" : "id");
  const from = sourceLang === "en" ? "Bahasa Inggris" : "Bahasa Indonesia";
  const to = sourceLang === "en" ? "Bahasa Indonesia" : "Bahasa Inggris";

  // --- SATU alur docx utk KEDUA jenis dokumen (Template maupun Upload) — tidak ada dua sistem
  // versioning/translate terpisah. Dokumen sumber (V.1) TIDAK PERNAH ditimpa — `buf` yang diproses di
  // bawah hanya dipakai utk membangun V.2, tidak pernah ditulis balik ke V.1. Struktur dokumen (tabel,
  // penomoran, format, header/footer, gambar/tanda tangan) dipertahankan dgn memakai ulang mesin
  // penerjemah paragraf yang sudah ada & teruji (listTranslatable/applyTranslations/setLanguageMode di
  // template-docx.ts, dipakai juga fitur "Bahasa Dokumen Word") — bukan membangun ulang parser docx baru.
  try {
    let versions = uploadedDocumentVersions(db, contract);
    let curNum = currentDocumentVersionNumber(contract, versions);
    let curVer = versions.find((v) => v.version === curNum);
    // Kontrak Template yang belum pernah dikonversi ke Word: materialisasi dulu jadi versi docx PERTAMA
    // (V.1), via fungsi yang sama persis dgn /convert-to-word (buildTemplateDocx) — bukan jalur baru.
    if (isTemplate && (!curVer?.file || curVer.file.format !== "docx")) {
      const materialized = await materializeTemplateAsDocxVersion(db, req, contract);
      curVer = materialized.version;
      curNum = materialized.version.version;
    }
    if (!curVer?.file || curVer.file.format !== "docx") throw new Error("Dokumen ini bukan berkas Word (.docx) yang bisa diterjemahkan.");
    const v1Version = curNum;
    let buf = await readStoredDocument(curVer.file, uploadDir);
    // Terjemahkan dari tampilan FINAL V.1 (Track Changes dianggap diterima pada SALINAN kerja ini saja) —
    // markup & Tracklog ASLI V.1 tidak tersentuh sama sekali krn file V.1 sendiri tidak pernah ditulis ulang.
    if (await hasTrackedChanges(buf)) buf = await acceptAllChanges(buf);
    const src = await listTranslatable(buf);
    if (!src.length) throw new Error("Tidak ada teks yang bisa diterjemahkan di dokumen ini.");
    const vals = desiredWordValues(db, contract);
    const translatedParas = await translateParagraphs(src, sourceLang === "en" ? "Bahasa Indonesia" : "English");
    const bilingualBuf = await applyTranslations(buf, translatedParas, { values: vals });
    const targetLayout: BilingualLayoutMode = modeParam === "bilingual-stacked" ? "stacked" : "side";
    const targetDocLang: DocLanguage = modeParam === "en" ? (sourceLang === "en" ? "id" : "en") : "bilingual";
    const { docx: modeBuf } = await setLanguageMode(bilingualBuf, targetDocLang, targetLayout, {}, vals);
    const finalBuf = await refreshTailExact(modeBuf);
    const safeId = contract.id.replace(/[^\w-]/g, "");
    const stored = await storeFile(finalBuf, `contractdoc-translated-${safeId}-${Date.now()}-${Math.round(Math.random() * 1e9)}.docx`, DOCX_MIME);
    const file = buildDocumentRef(finalBuf, stored, curVer.file.fileName, "docx", req.user!.name);
    const modeLabel = { en: "English Only", "bilingual-side": "Dwibahasa Berdampingan", "bilingual-stacked": "Dwibahasa Berurutan" }[modeParam];
    const ver = pushDocumentVersion(db, req, contract, file, {
      comment: `Hasil Translate (${modeLabel}, ${from} → ${to}) — Versi ${v1Version} diarsipkan sbg sumber, tidak diubah.`,
      basedOnVersion: v1Version, editMethod: "translate", forceNew: true,
    });
    // Metadata bahasa PER VERSI (bukan cuma level kontrak) — supaya V.1 lama & versi lain yg sudah
    // diarsipkan tetap tahu persis bahasa/layout masing-masing (lihat ContractVersion.documentLanguage).
    ver.documentLanguage = targetDocLang;
    ver.bilingualLayout = targetLayout;
    ver.translatedFromVersion = v1Version;
    contract.documentLanguage = targetDocLang;
    contract.bilingualLayout = targetLayout;
    const now = new Date().toISOString();
    contract.updatedAt = now;
    contract.translationSimulated = false;
    confirmTranslateSlot(contract, reservationId, who, now);
    pushAudit(db, req, {
      contractId: contract.id, contractNumber: contract.contractNumber,
      action: "Terjemahkan Kontrak (Versi Baru)",
      details: `${req.user!.name} menerjemahkan dokumen (${modeLabel}, ${from} → ${to}): Versi ${v1Version} diarsipkan, Versi ${ver.version} jadi versi aktif (pemakaian ke-${contract.translateUsageCount}/${TRANSLATE_MAX_USES}).`,
    });
    tracklogEvent(db, contract, req.user!.name, "translate", `Translate (${modeLabel}, ${from} → ${to}): Versi ${v1Version} diarsipkan (Track Changes & Tracklog aslinya tetap tersedia di versi itu), Versi ${ver.version} jadi versi aktif & bisa diedit lebih lanjut.`, ver.version);
    // Translate saat tahap review (Review Internal / Finalisasi): isi dokumen berubah, jadi baseline reviewer yang BELUM memutuskan diambil ulang
    // dari versi baru (kalau tidak, tombol "Disetujui" mereka terkunci CONTENT_CHANGED tanpa jalan keluar).
    // Persetujuan yang sudah diberikan tidak diubah.
    const duringReview = isTranslateReviewStatus(contract.status);
    if (duringReview) for (const st of contract.approvalSteps || []) if (st.decision === "pending") st.baseline = undefined;
    saveDB(db);
    if (duringReview) {
      await ensureStepBaseline(contract.id);
      emitReviewEvent(contract.id, "document-saved", { by: req.user!.name, translated: true });
    }
    return res.json({ success: true, contract, version: ver, archivedVersion: v1Version });
  } catch (err) {
    // Kegagalan apa pun (AI, parsing, I/O, dsb) → reservasi DILEPAS, tidak pernah terhitung sebagai
    // pemakaian, dan V.1 (dokumen sumber) tetap utuh krn belum pernah ditulis balik di titik mana pun di atas.
    releaseTranslateSlot(contract, reservationId);
    saveDB(db);
    logger.error({ err, contractId: contract.id }, "Contract translate (document version) failed");
    return aiErrorResponse(res, err, (err as any)?.message || "Gagal menerjemahkan dokumen.");
  }
});


// ===== Kode akses review pihak kedua =====
// Tiap ronde revisi eksternal punya kode (diinput/otomatis) + masa berlaku sendiri.
// Pihak eksternal memasukkan kode sekali; server memberi cookie bukti (HMAC), lalu
// semua endpoint /api/external-review/:token/* (termasuk unduhan dokumen) dijaga.
const reviewCookieName = (token: string) => `rvc_${String(token).slice(0, 12)}`;
function reviewCodeState(contract: Contract): "none" | "active" | "expired" {
  if (!contract.externalAccessCode) return "none";
  if (contract.externalCodeExpiresAt && new Date(contract.externalCodeExpiresAt) < new Date()) return "expired";
  return "active";
}
app.use("/api/external-review/:token", (req, res, next) => {
  if (req.path === "/unlock") return next();
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return next(); // route yang bersangkutan menjawab 404
  const st = reviewCodeState(contract);
  if (st === "none") return res.status(403).json({ error: "Kode akses belum diterbitkan. Minta tim kami mengirim ulang link review.", codeExpired: true });
  if (st === "expired") return res.status(403).json({ error: "Kode akses sudah kedaluwarsa. Minta kode baru ke tim kami.", codeExpired: true });
  const got = String((req as any).cookies?.[reviewCookieName(req.params.token)] || "");
  const want = reviewCodeProof(req.params.token, contract.externalAccessCode!);
  if (got.length === want.length && timingSafeEqual(Buffer.from(got), Buffer.from(want))) return next();
  return res.status(401).json({ error: "Masukkan kode akses untuk membuka dokumen.", codeRequired: true });
});
app.post("/api/external-review/:token/unlock", rateLimit({ windowMs: 10 * 60 * 1000, max: 20, standardHeaders: true, legacyHeaders: false, message: { error: "Terlalu banyak percobaan kode. Coba lagi beberapa menit lagi." } }), (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  const st = reviewCodeState(contract);
  if (st === "expired") return res.status(403).json({ error: "Kode akses sudah kedaluwarsa. Minta kode baru ke tim kami.", codeExpired: true });
  if (st === "none") return res.status(403).json({ error: "Kode akses belum diterbitkan. Minta tim kami mengirim ulang link review.", codeExpired: true });
  const given = String(req.body?.code || "").trim();
  const a = Buffer.from(given.toLowerCase()), b = Buffer.from(String(contract.externalAccessCode).toLowerCase());
  if (a.length !== b.length || !timingSafeEqual(a, b)) return res.status(401).json({ error: "Kode salah." });
  const maxAge = contract.externalCodeExpiresAt ? Math.max(1000, new Date(contract.externalCodeExpiresAt).getTime() - Date.now()) : 30 * 86400000;
  res.cookie(reviewCookieName(req.params.token), reviewCodeProof(req.params.token, contract.externalAccessCode!), { httpOnly: true, sameSite: "lax", secure: req.secure, maxAge, path: `/api/external-review/${req.params.token}` });
  res.json({ success: true });
});

app.get("/api/external-review/:token", apiLimiter, (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  const db = loadDB();
  // HANYA komentar yang memang untuk pihak eksternal: komentar tamu sendiri
  // + komentar internal yang ditandai "eksternal". Diskusi internal (user ↔
  // approver) tidak pernah dikirim ke halaman publik ini. Balasan internal
  // pada thread eksternal juga ikut aturan visibilitasnya masing-masing.
  const visibleExt = (db.clauseComments as ClauseComment[] || [])
    .filter((c) => c.contractId === contract.id && isExternallyVisibleComment(c));
  const visibleIds = new Set(visibleExt.map((c) => c.id));
  const comments = visibleExt
    .filter((c) => !c.parentId || visibleIds.has(c.parentId))
    .map((c) => (c.external ? c : { ...c, userRole: "Pihak Pertama", userId: "internal", mentions: [] }))
    .sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  // Narasi pembuka disisipkan sbg "pseudo-klausul" __preamble__ di urutan
  // PALING AWAL — supaya pihak eksternal juga bisa menyorot & mengomentarinya
  // lewat mekanisme yang SAMA dengan klausul biasa (tak perlu UI terpisah).
  const preambleClause = { id: "__preamble__", title: "Narasi Pembuka & Para Pihak", order: -1, content: composeContractPreambleText(db, contract) };
  // Kontrak upload: yang direview adalah BERKAS aslinya (lihat endpoint
  // /document di bawah), jadi tidak ada narasi/pasal template di sini.
  const isUpload = resolveDocumentSource(contract) === "upload";
  const uploadedFile = isUpload ? currentUploadedFileForReview(loadDB(), contract) : null;
  // Hanya paparkan yang perlu untuk review — bukan seluruh objek kontrak.
  res.json({
    contract: {
      title: contract.title, contractNumber: contract.contractNumber,
      party1Name: contract.party1Name, party2Name: contract.party2Name,
      documentSource: isUpload ? "upload" : "template",
      documentFormat: uploadedFile?.viewFormat,
      // Markup per-teks hanya utk .docx ASLI (bukan .doc hasil konversi): usulan yg diterima harus bisa ditulis ke berkasnya.
      documentMarkup: uploadedFile ? uploadedFile.ref.format === "docx" : false,
      documentName: uploadedFile?.ref.fileName,
      documentVersion: uploadedFile?.version,
      documentMime: uploadedFile ? (uploadedFile.asDocx ? "application/vnd.openxmlformats-officedocument.wordprocessingml.document" : uploadedFile.ref.mimeType) : undefined,
      clauses: isUpload ? [] : [preambleClause, ...(contract.clauses || []).slice().sort((a, b) => a.order - b.order)],
    },
    comments,
    alreadyApproved: (contract.externalApprovals || []).length > 0,
    locked: !!contract.externalReviewLocked,
    // Alur baru: tamu boleh "Ajukan Revisi" (bukan cuma komentar) selama
    // Review Eksternal berjalan.
    canRequestRevision: contract.status === "ReviewEksternal" && !contract.externalReviewLocked,
    round: contract.externalRoundCount || 0,
    // Ronde ini (catatan pengantar) + snapshot ronde SEBELUMNYA untuk redline.
    // Diskusi internal tidak pernah ikut — hanya hasil perubahan dokumennya.
    ...(() => {
      const rounds = contract.externalRounds || [];
      const cur = rounds.find((r) => r.round === contract.externalRoundCount);
      const prev = rounds.slice().reverse().find((r) => r.round < (contract.externalRoundCount || 0));
      return {
        currentRound: cur ? { round: cur.round, sentAt: cur.sentAt, sentByName: cur.sentByName, note: cur.note || null } : null,
        previousRound: prev ? { round: prev.round, sentAt: prev.sentAt, clauses: prev.clauses || [], documentVersion: prev.documentVersion ?? null, documentName: prev.documentName } : null,
      };
    })(),
  });
});

// PUBLIK — tamu eksternal menambah komentar (dengan sorotan/coret opsional).
// Terkunci (setelah klik Setuju/OK) sampai pemilik dokumen buka akses lagi.
app.post("/api/external-review/:token/comments", apiLimiter, (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  if (contract.externalReviewLocked) {
    return res.status(403).json({ error: "Review ini sudah terkunci sejak Anda menyetujui (Setuju/OK). Hubungi pemilik dokumen untuk membuka akses kembali." });
  }
  const { clauseId, clauseTitle, text, anchor, name } = req.body || {};
  if (!clauseId || !text?.trim() || !String(name || "").trim()) {
    return res.status(400).json({ error: "Nama, klausul, dan komentar wajib diisi." });
  }
  const markup = parseMarkupFields(req.body);
  if (markup.error) return res.status(400).json({ error: markup.error });
  const db = loadDB();
  const comment: ClauseComment = {
    id: "cmt-ext-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: contract.tenantId, contractId: contract.id,
    clauseId, clauseTitle: clauseTitle || clauseId,
    userId: "external", userName: String(name).trim().slice(0, 80), userRole: "Pihak Eksternal",
    text: String(text).trim(), resolved: false, mentions: [], createdAt: new Date().toISOString(),
    external: true, externalName: String(name).trim().slice(0, 80), visibility: "eksternal",
    ...(anchor && typeof anchor.start === "number" && typeof anchor.end === "number"
      ? { anchor: { start: anchor.start, end: anchor.end, quote: String(anchor.quote || "").slice(0, 500) } } : {}),
    kind: markup.kind,
    ...(markup.replacement !== undefined ? { replacement: markup.replacement } : {}),
    ...(markup.docAnchor ? { docAnchor: markup.docAnchor } : {}),
    ...(markup.status ? { status: markup.status } : {}),
  };
  if (!db.clauseComments) db.clauseComments = [];
  db.clauseComments.unshift(comment);
  pushNotif(db, contract.tenantId, {
    title: "Komentar Review Pihak Kedua",
    message: `${comment.userName} (pihak eksternal) mengomentari klausul "${comment.clauseTitle}" di kontrak "${contract.title}".`,
    type: "warning", contractId: contract.id,
  });
  saveDB(db);
  res.json({ success: true, comment });
});

// PUBLIK (tanpa auth, dijaga token) — berkas kontrak upload untuk direview tamu.
// Hanya melayani versi AKTIF, inline & baca-saja (tanpa unduhan).
app.get("/api/external-review/:token/document", apiLimiter, async (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  if (resolveDocumentSource(contract) !== "upload") {
    return res.status(409).json({ error: "Kontrak ini dibuat dari template — tidak punya berkas dokumen upload." });
  }
  const db = loadDB();
  const info = currentUploadedFileForReview(db, contract);
  if (!info) return res.status(404).json({ error: "Berkas dokumen belum tersedia." });
  if (info.viewFormat === "unsupported") {
    return res.status(415).json({ error: "Format berkas ini belum bisa dipratinjau di halaman review." });
  }
  try {
    let buf = await readStoredDocument(info.ref, uploadDir);
    let mime = info.ref.mimeType || "application/octet-stream";
    if (info.asDocx) {
      buf = await convertedDocxFor(buf);
      mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    }
    // Fail-closed: berkas Word untuk tamu selalu salinan bersih (hasil revisi internal sudah diterapkan, tanpa
    // markup/komentar/penulis internal), bukan master.
    if (/wordprocessingml/i.test(mime)) buf = await externalSafeDocx(contract, buf);
    res.setHeader("Content-Type", mime);
    res.setHeader("Content-Length", buf.length);
    res.setHeader("Cache-Control", "private, no-store");
    res.setHeader("Content-Disposition", contentDisposition("inline", info.ref.fileName));
    res.send(buf);
  } catch (err: any) {
    logger.error({ err, contractId: contract.id }, "Gagal menyajikan berkas untuk review pihak kedua");
    res.status(err?.status || 500).json({ error: err?.message || "Gagal membuka berkas dokumen." });
  }
});

app.get("/api/external-review/:token/review-doc/config", apiLimiter, async (req, res) => {
  const oo = onlyOfficeSettings();
  if (!oo.enabled) return res.json({ enabled: false });
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  if (contract.externalReviewLocked || contract.status !== "ReviewEksternal") return res.status(403).json({ error: "Review eksternal sedang tidak dibuka." });
  const name = String(req.query.name || "").replace(/[<>"]/g, "").trim().slice(0, 60);
  if (!name) return res.status(400).json({ error: "Isi nama Anda dulu supaya perubahan Anda tercatat." });
  const copy = await ensureExternalCopy(contract);
  if (!copy) return res.json({ enabled: false });
  const config = reviewEditorConfig(oo, contract, { file: copy.workFile, version: copy.masterVersion }, { id: "external", name: `${name} (Pihak Eksternal)` }, "rx");
  res.json({ enabled: true, documentServerUrl: oo.publicUrl, config });
});

app.get("/api/external-review/:token/review-changes", apiLimiter, async (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  try {
    // Riwayat yang dilihat tamu dibaca dari SALINAN eksternal (hanya markup eksternal ronde ini), bukan dari master.
    const copy = contract.status === "ReviewEksternal" ? await ensureExternalCopy(contract)
      : contract.externalReviewCopy?.round === (contract.externalRoundCount || 0) ? contract.externalReviewCopy : null;
    if (!copy) return res.json({ hasReview: false, changes: [], comments: [] });
    const hist = await readChangeHistory(await readStoredDocument(copy.workFile, uploadDir));
    res.json({ hasReview: hist.changes.length + hist.comments.length > 0, updatedAt: copy.workFile.uploadedAt, ...hist });
  } catch (err: any) { res.status(500).json({ error: err?.message || "Gagal membaca riwayat perubahan." }); }
});

// PUBLIK (dijaga token) — keadaan tombol Setuju/OK tamu: konten salinan eksternal vs baseline ronde ini.
app.get("/api/external-review/:token/review-session", apiLimiter, async (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  if (contract.status !== "ReviewEksternal") return res.json({ active: false });
  try {
    const baseline = await ensureExternalBaseline(contract.id);
    const fresh = (loadDB().contracts as Contract[]).find((c) => c.id === contract.id)!;
    const snap = await contentSnapshotOf(loadDB(), fresh, "external");
    const gate = evaluateApprovalGate(baseline || undefined, snap, { editorUnsaved: editorPendingFor(fresh, "external", externalSessionKey(fresh)) });
    const p = gatePayload(snap, gate, baseline);
    res.json({ active: true, canApprove: p.canApprove, reason: p.reason, message: p.message, changedSections: p.changedSections, baseline: p.baseline ? { capturedAt: p.baseline.capturedAt } : null });
  } catch (err: any) { res.status(500).json({ error: err?.message || "Gagal memeriksa sesi review." }); }
});
app.post("/api/external-review/:token/review-session/activity", apiLimiter, (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  if (contract.status !== "ReviewEksternal" || contract.externalReviewLocked) return res.json({ recorded: false });
  const db = loadDB();
  const live = (db.contracts as Contract[]).find((c) => c.id === contract.id)!;
  setEditorPending(db, live, "external", externalSessionKey(live), req.body?.dirty !== false);
  saveDB(db);
  res.json({ recorded: true });
});

// PUBLIK — tamu eksternal klik "OK / Setuju" (klausul sudah sesuai). Sekali
// disetujui, sesi ini TERKUNCI (tak bisa komentar/setuju lagi lewat token yang
// sama) sampai pemilik dokumen membuka akses kembali (endpoint /unlock di atas).
app.post("/api/external-review/:token/approve", apiLimiter, async (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  if (contract.externalReviewLocked) {
    return res.status(403).json({ error: "Review ini sudah terkunci. Hubungi pemilik dokumen untuk membuka akses kembali." });
  }
  const name = String(req.body?.name || "").trim();
  if (!name) return res.status(400).json({ error: "Nama wajib diisi." });
  // Setuju/OK hanya bila konten salinan eksternal sama persis dengan yang dikirim di ronde ini.
  if (contract.status === "ReviewEksternal") {
    const baseline = await ensureExternalBaseline(contract.id);
    const cur = (loadDB().contracts as Contract[]).find((c) => c.id === contract.id)!;
    const snap = await contentSnapshotOf(loadDB(), cur, "external");
    const gate = evaluateApprovalGate(baseline || undefined, snap, { editorUnsaved: editorPendingFor(cur, "external", externalSessionKey(cur)) });
    if (!gate.canApprove) {
      const p = gatePayload(snap, gate, baseline);
      return res.status(409).json({ code: gate.reason === "editor_unsaved" ? "EDITOR_UNSAVED" : "CONTENT_CHANGED", error: gate.reason === "editor_unsaved" ? "Masih ada perubahan di editor yang belum tersimpan. Tutup editor dulu, lalu coba lagi." : "Anda mengubah isi dokumen pada ronde ini. Gunakan \"Ajukan Revisi\", atau kembalikan isinya persis seperti semula.", canApprove: false, reason: gate.reason, changedSections: p.changedSections });
    }
  }
  const db = loadDB();
  const live = (db.contracts as Contract[]).find((c) => c.id === contract.id)!;
  if (!live.externalApprovals) live.externalApprovals = [];
  live.externalApprovals.push({ name: name.slice(0, 80), approvedAt: new Date().toISOString(), note: String(req.body?.note || "").slice(0, 300) || undefined });
  live.externalReviewLocked = true;
  // Alur baru: persetujuan eksternal di tahap Review Eksternal = tahap
  // review terakhir selesai → Proses TTD.
  // Alur baru: persetujuan eksternal → Review Final Internal (pihak
  // internal mengonfirmasi dulu sebelum Proses TTD).
  const finalStage = live.status === "ReviewEksternal";
  live.updatedAt = new Date().toISOString();
  pushNotif(db, contract.tenantId, {
    title: "Pihak Eksternal Menyetujui",
    message: finalStage
      ? `${name} menyetujui kontrak "${contract.title}" via review pihak kedua — menunggu Review Final Internal.`
      : `${name} menyetujui (OK) isi klausul kontrak "${contract.title}" via review pihak kedua.`,
    type: "success", contractId: contract.id,
  });
  if (finalStage) startFinalInternalReview(db, live);
  saveDB(db);
  if (finalStage) await ensureStepBaseline(live.id);
  res.json({ success: true });
});

// PUBLIK — tamu eksternal mengajukan REVISI (setelah memberi komentar/usulan).
// Dokumen kembali ke Draft (Revisi Eksternal) & akses tamu dijeda sampai
// hasil revisinya lolos Review Internal dan dibuka lagi oleh pemilik dokumen.
app.post("/api/external-review/:token/request-revision", apiLimiter, (req, res) => {
  const contract = resolveExternalReview(req.params.token);
  if (!contract) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (externalReviewPaused(contract)) return res.status(423).json({ error: EXTERNAL_PAUSED_MSG, paused: true });
  if (contract.status !== "ReviewEksternal") {
    return res.status(409).json({ error: "Pengajuan revisi hanya tersedia selama dokumen dalam tahap review pihak kedua." });
  }
  if (contract.externalReviewLocked) {
    return res.status(403).json({ error: "Review ini sudah terkunci. Hubungi pemilik dokumen untuk membuka akses kembali." });
  }
  const name = String(req.body?.name || "").trim().slice(0, 80);
  if (!name) return res.status(400).json({ error: "Nama wajib diisi." });
  const note = String(req.body?.note || "").trim().slice(0, 1000);
  const db = loadDB();
  const live = (db.contracts as Contract[]).find((c) => c.id === contract.id)!;
  startExternalRevision(db, live, note, name);
  saveDB(db);
  res.json({ success: true });
});

// ===== DCS REVIEW EKSTERNAL VIA TOKEN — mirror persis pola di atas, untuk
// dokumen internal (SOP/IK/Memo/Kebijakan). Auditor/pihak eksternal tanpa
// akun bisa pratinjau bagian dokumen, menyorot untuk berkomentar, atau klik
// Setuju/OK — sebelum approval-matrix internal menyelesaikan approve-nya.
// Disimpan di dcs_document_versions.metadata->'externalReview' (lihat dcs/repo.ts).
function sanitizeDcsAnchor(raw: any): DcsReviewCommentAnchor {
  if (!raw || typeof raw !== "object") return { field: "general" };
  const field = ["purpose", "scope", "section", "flow", "general"].includes(raw.field) ? raw.field : "general";
  const a: DcsReviewCommentAnchor = { field };
  if (field === "section" && Number.isInteger(Number(raw.sectionIndex))) a.sectionIndex = Number(raw.sectionIndex);
  if (typeof raw.sectionHeading === "string") a.sectionHeading = raw.sectionHeading.slice(0, 200);
  if (typeof raw.quote === "string" && raw.quote.trim()) a.quote = raw.quote.slice(0, 500);
  return a;
}

app.post("/api/dcs/versions/:vid/external-review/enable", requireAuth, requirePerm("dcs.edit"), async (req: AuthedRequest, res) => {
  try {
    const tid = tenantOf(req);
    const token = randomBytes(24).toString("hex");
    const days = Number(req.body?.expiresInDays);
    const expiresAt = Number.isFinite(days) && days > 0 ? new Date(Date.now() + days * 86400000).toISOString() : null;
    await enableDcsExternalReview(dcsPool, { tenantId: tid, versionId: req.params.vid, token, expiresAt });
    res.json({ success: true, token, expiresAt, url: `${shareBaseUrl(req)}/?dcsReviewToken=${token}` });
  } catch (err: any) {
    res.status(409).json({ error: String(err?.message || "Gagal mengaktifkan review eksternal.") });
  }
});

app.post("/api/dcs/versions/:vid/external-review/disable", requireAuth, requirePerm("dcs.edit"), async (req: AuthedRequest, res) => {
  await disableDcsExternalReview(dcsPool, { tenantId: tenantOf(req), versionId: req.params.vid });
  res.json({ success: true });
});

app.post("/api/dcs/versions/:vid/external-review/unlock", requireAuth, requirePerm("dcs.edit"), async (req: AuthedRequest, res) => {
  const tid = tenantOf(req);
  // Guard yang sama seperti sisi Kontrak (/api/contracts/:id/external-review/unlock):
  // tanpa ini, versi yang belum pernah punya link review eksternal balas 200
  // sukses padahal tidak ada apa pun yang berubah — jsonb_set nested gagal
  // senyap saat parent key 'externalReview' belum ada. Dibuktikan lewat
  // pengujian nyata sebelum diperbaiki.
  if (!(await hasDcsExternalReviewToken(dcsPool, tid, req.params.vid))) {
    return res.status(409).json({ error: "Belum ada link review eksternal aktif untuk dokumen ini." });
  }
  await setDcsExternalReviewLock(dcsPool, { tenantId: tid, versionId: req.params.vid, locked: false });
  res.json({ success: true });
});

// PUBLIK (tanpa auth) — pratinjau bagian dokumen (dari metadata->'compose')
// + komentar. Kalau versi ini bukan hasil compose (upload PDF langsung),
// `sections` kosong — halaman publik cuma menampilkan komentar umum + OK.
app.get("/api/dcs-external-review/:token", apiLimiter, async (req, res) => {
  const resolved = await resolveDcsExternalReview(dcsPool, req.params.token);
  if (!resolved) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  const compose = await getDcsComposeMetadata(dcsPool, resolved.tenantId, resolved.versionId) as any;
  const comments = await listDcsReviewComments(dcsPool, resolved.tenantId, resolved.versionId);
  res.json({
    document: {
      title: resolved.title, documentNumber: resolved.documentNumber, docTypeCode: resolved.docTypeCode,
      major: resolved.major, minor: resolved.minor,
      purpose: compose?.purpose || "", scope: compose?.scope || "",
      sections: Array.isArray(compose?.sections) ? compose.sections : [],
    },
    comments,
    locked: !!resolved.state.locked,
  });
});

// PUBLIK — tamu eksternal menambah komentar (anchor: purpose/scope/section/flow/general).
app.post("/api/dcs-external-review/:token/comments", apiLimiter, async (req, res) => {
  const resolved = await resolveDcsExternalReview(dcsPool, req.params.token);
  if (!resolved) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (resolved.state.locked) {
    return res.status(403).json({ error: "Review ini sudah terkunci sejak Anda menyetujui (Setuju/OK). Hubungi pemilik dokumen untuk membuka akses kembali." });
  }
  const name = String(req.body?.name || "").trim();
  const body = String(req.body?.body || "").trim();
  if (!name || !body) return res.status(400).json({ error: "Nama dan komentar wajib diisi." });
  try {
    const round = await getDcsVersionReviewRound(dcsPool, resolved.tenantId, resolved.versionId);
    const comment = await addDcsReviewComment(dcsPool, {
      tenantId: resolved.tenantId, versionId: resolved.versionId,
      authorUserId: "external", authorName: name.slice(0, 80), authorRole: "Pihak Eksternal",
      anchor: sanitizeDcsAnchor(req.body?.anchor), body: body.slice(0, 4000), reviewRound: round,
    });
    const db = loadDB();
    pushNotif(db, resolved.tenantId, {
      title: "Komentar Review Eksternal (DCS)",
      message: `${name} (pihak eksternal) mengomentari "${resolved.title}" (${resolved.documentNumber}).`,
      type: "warning", dcsDocumentId: resolved.documentId,
    });
    saveDB(db);
    res.json({ success: true, comment });
  } catch (err: any) {
    res.status(500).json({ error: String(err?.message || "Gagal menambah komentar.") });
  }
});

// PUBLIK — tamu eksternal klik "OK / Setuju". Mengunci sesi (sama seperti
// Kontrak) — BUKAN langkah approval-matrix resmi, cuma catatan sign-off tamu.
app.post("/api/dcs-external-review/:token/approve", apiLimiter, async (req, res) => {
  const resolved = await resolveDcsExternalReview(dcsPool, req.params.token);
  if (!resolved) return res.status(404).json({ error: "Link review tidak valid atau sudah kadaluarsa." });
  if (resolved.state.locked) {
    return res.status(403).json({ error: "Review ini sudah terkunci. Hubungi pemilik dokumen untuk membuka akses kembali." });
  }
  const name = String(req.body?.name || "").trim();
  if (!name) return res.status(400).json({ error: "Nama wajib diisi." });
  await addDcsExternalApproval(dcsPool, {
    tenantId: resolved.tenantId, versionId: resolved.versionId,
    approval: { name: name.slice(0, 80), approvedAt: new Date().toISOString(), note: String(req.body?.note || "").slice(0, 300) || undefined },
  });
  await setDcsExternalReviewLock(dcsPool, { tenantId: resolved.tenantId, versionId: resolved.versionId, locked: true });
  const db = loadDB();
  pushNotif(db, resolved.tenantId, {
    title: "Pihak Eksternal Menyetujui (DCS)",
    message: `${name} menyetujui (OK) isi dokumen "${resolved.title}" (${resolved.documentNumber}) via review eksternal.`,
    type: "success", dcsDocumentId: resolved.documentId,
  });
  saveDB(db);
  res.json({ success: true });
});

// ===== PEKERJAAN LEGAL (Dashboard Legal & Pekerjaan Legal) =====
// Alur: Staff Legal generate/bagikan link formulir eksternal → pihak luar
// mengisi tanpa akun → masuk sbg status "menunggu_persetujuan" → Staff Legal
// Setujui (pilih Prioritas) → "draft" lalu lanjut alur kerja, ATAU Tidak
// Disetujui (wajib alasan) → "ditolak". Satu entitas LegalJob dgn field
// `status` mencakup seluruh siklus — lihat catatan desain di src/types.ts.
// (Helper murni legalJobTenantList/findLegalJob/pushLegalTimeline/
// withLinkedContract dipindah ke top-level module, dekat catsFor/rawSettingsFor
// — lihat komentar di sana perihal kenapa.)


// ----- Authed: kelola Pekerjaan Legal -----

// Pekerjaan Legal yang boleh dilihat pengguna: Legal/Admin/Manajemen semua;
// divisi bisnis hanya permintaan divisinya (termasuk data lama yang PIC-nya
// nama divisi tsb); peran lain tidak melihat antrian Legal.
const DIVISION_PIC_LABEL: Record<string, string> = {
  marketing: "Marketing", business_partnership: "Business Partnership",
  account_executive: "Account Executive", operasional: "Operasional",
};
function canViewLegalJob(user: { id: string; role: string }, job: LegalJob): boolean {
  if (["super_admin", "admin", "legal", "manajemen"].includes(user.role)) return true;
  if (job.requesterId === user.id) return true;
  if (isDivisionRole(user.role)) return job.requestingDivision === user.role || job.picName === DIVISION_PIC_LABEL[user.role];
  return false;
}
function findVisibleLegalJob(db: any, req: AuthedRequest, id: string): LegalJob | undefined {
  const job = findLegalJob(db, tenantOf(req), id);
  return job && canViewLegalJob(req.user!, job) ? job : undefined;
}

app.get("/api/legal-jobs", requireAuth, (req: AuthedRequest, res) => {
  if (!isFullAccessRole(req.user!.role)) return res.json([]); // Pekerjaan Legal: hanya Legal/Admin/Super Admin
  const db = loadDB();
  const list = legalJobTenantList(db, tenantOf(req)).filter((j) => canViewLegalJob(req.user!, j)).slice().sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""));
  res.json(list.map((j) => withLinkedContract(db, j)));
});

// Daftar Pekerjaan Legal yang boleh ditautkan ke Kontrak baru — sudah lolos
// approval (bukan menunggu_persetujuan/ditolak) dan belum ditautkan ke
// kontrak lain. Dipakai dropdown "Pilih Judul Pekerjaan Legal" di form buat
// Kontrak Eksternal.
app.get("/api/legal-jobs/available-for-contract", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const list = legalJobTenantList(db, tenantOf(req))
    .filter((j) => j.status !== "menunggu_persetujuan" && j.status !== "ditolak" && !j.linkedContractId)
    .sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""))
    .map((j) => ({ id: j.id, title: j.title, partnerName: j.partnerName, docType: j.docType, status: j.status }));
  res.json(list);
});

app.get("/api/legal-jobs/:id", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const job = findVisibleLegalJob(db, req, req.params.id);
  if (!job) return res.status(404).json({ error: "Pekerjaan legal tidak ditemukan." });
  res.json(withLinkedContract(db, job));
});

// Staff Legal menginput pekerjaan langsung (PIC pemberi tidak sempat/mau mengisi
// formulir). Karena yang menginput sudah Legal, tahap "Menunggu Persetujuan"
// dilewati: pekerjaan langsung masuk alur kerja utama (Draft) dengan prioritas
// yang ditentukan penginput, sumbernya "internal".
// Divisi bisnis (Marketing / BP / AE / Operasional) memakai endpoint yang
// sama untuk PERMINTAAN KONTRAK: masuk "Menunggu Persetujuan" Legal, PIC =
// divisinya, tanpa prioritas (prioritas ditentukan Legal saat menyetujui).
app.post("/api/legal-jobs", requireAuth, requirePerm("legaljob.request"), uploadLegalDoc.single("file"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const b = req.body || {};
  const isDivisionRequest = isDivisionRole(req.user!.role);
  const title = String(b.title || "").trim();
  const partnerName = String(b.partnerName || "").trim();
  const docType = String(b.docType || "").trim();
  const picName = isDivisionRequest ? DIVISION_PIC_LABEL[req.user!.role] : normalizeLegalPic(b.picName);
  const deadline = String(b.deadline || "").trim();
  const priority = String(b.priority || "") as LegalJobPriority;
  const missing = [
    !title && "Judul Pekerjaan", !partnerName && "Partner/Pihak", !docType && "Jenis Dokumen",
    !picName && "PIC Pemberi Pekerjaan (pilih dari daftar; jika Lainnya, isi nama divisinya)", !deadline && "Deadline",
    !isDivisionRequest && !["Tinggi", "Sedang", "Rendah"].includes(priority) && "Prioritas",
  ].filter(Boolean);
  if (missing.length) return res.status(400).json({ error: `Field wajib belum diisi: ${missing.join(", ")}.` });
  const docLink = parseLegalDocLink(b.documentLink);
  if (docLink.error) return res.status(400).json({ error: docLink.error });

  const now = new Date().toISOString();
  const documents: LegalJobDocument[] = [];
  if (docLink.link) documents.push(legalDocFromLink(docLink.link, req.user!.name, now));
  if (req.file) {
    try {
      const key = uploadFileKey(req.file.originalname);
      const stored = await storeFile(req.file.buffer, key, req.file.mimetype);
      documents.push({
        id: "ljd-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
        name: req.file.originalname, url: stored.url, key: stored.key, mimeType: req.file.mimetype,
        size: req.file.size, uploadedAt: now, uploadedBy: req.user!.name,
      });
    } catch (err) {
      logger.error({ err }, "Gagal mengunggah lampiran Pekerjaan Legal (input Staff Legal)");
      return res.status(500).json({ error: "Gagal mengunggah lampiran. Coba lagi atau simpan tanpa lampiran." });
    }
  }
  if (isDivisionRequest) {
    const job: LegalJob = {
      id: "lj-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
      tenantId: tid, title, partnerName, docType, picName: picName!, deadline,
      description: String(b.description || "").trim() || undefined, documents,
      status: "menunggu_persetujuan", source: "divisi",
      submitterName: req.user!.name, submitterEmail: req.user!.email,
      requesterId: req.user!.id, requesterName: req.user!.name, requestingDivision: req.user!.role,
      notes: [], timeline: [
        { id: "ljt-0", label: `Permintaan Kontrak dari ${picName}`, actor: req.user!.name, at: now, detail: "Menunggu persetujuan Legal." },
      ],
      createdAt: now, updatedAt: now,
    };
    if (!db.legalJobs) db.legalJobs = [];
    db.legalJobs.push(job);
    pushNotif(db, tid, {
      title: "Permintaan Kontrak Baru",
      message: `${req.user!.name} (${picName}) meminta: "${title}" — ${partnerName}, deadline ${deadline}.`,
      type: "info", legalJobId: job.id,
      targetUserIds: ((db.users as User[]) || []).filter((u) => u.tenantId === tid && u.active && (u.role === "legal" || u.role === "admin")).map((u) => u.id),
    });
    pushAudit(db, req, { action: "Permintaan Kontrak", details: `${picName} meminta "${title}" (${partnerName}).` });
    saveDB(db);
    return res.json(withLinkedContract(db, job));
  }
  const requester = String(b.submitterName || "").trim();
  // Badan hukum wajib untuk input Staff Legal — supaya sejak awal jelas
  // dokumen diproses atas nama perusahaan (PT) yang mana.
  const company = resolveNumberCompany(db, b.companyId);
  if (!company) return res.status(400).json({ error: "Badan Hukum / Entitas Perusahaan wajib dipilih." });
  const job: LegalJob = {
    id: "lj-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: tid, title, partnerName, docType, picName: picName!, deadline,
    companyId: company.id, companyName: company.name, companyCode: company.code,
    description: String(b.description || "").trim() || undefined, documents,
    status: "draft", priority, source: "internal",
    submitterName: requester || undefined,
    approvedByName: req.user!.name, approvedAt: now,
    notes: [], timeline: [
      { id: "ljt-0", label: "Diinput langsung oleh Staff Legal", actor: req.user!.name, at: now, detail: `${company.name}${company.code ? ` (PT ${company.code})` : ""} · ${requester ? `Atas permintaan ${requester} (${picName}).` : `PIC pemberi pekerjaan: ${picName}.`}` },
      { id: "ljt-1", label: `Masuk alur kerja utama — Prioritas ${priority}`, actor: req.user!.name, at: now, detail: "Tahap persetujuan dilewati karena diinput Staff Legal." },
    ],
    createdAt: now, updatedAt: now,
  };
  if (!db.legalJobs) db.legalJobs = [];
  db.legalJobs.push(job);
  pushAudit(db, req, { action: "Input Pekerjaan Legal", details: `Menginput langsung "${title}" (${partnerName}), PIC ${picName}, prioritas ${priority}.` });
  saveDB(db);
  res.json(withLinkedContract(db, job));
});

// Setujui pekerjaan masuk → tentukan prioritas → pindah ke alur kerja utama (status: draft).
app.patch("/api/legal-jobs/:id/approve", requireAuth, requirePerm("legaljob.process"), (req: AuthedRequest, res) => {
  const db = loadDB();
  const job = findLegalJob(db, tenantOf(req), req.params.id);
  if (!job) return res.status(404).json({ error: "Pekerjaan legal tidak ditemukan." });
  if (job.status !== "menunggu_persetujuan") return res.status(409).json({ error: "Pekerjaan ini sudah diproses sebelumnya." });
  const priority = String(req.body?.priority || "") as LegalJobPriority;
  if (!["Tinggi", "Sedang", "Rendah"].includes(priority)) return res.status(400).json({ error: "Prioritas wajib dipilih (Tinggi/Sedang/Rendah)." });
  job.status = "draft";
  job.priority = priority;
  job.approvedByName = req.user!.name;
  job.approvedAt = new Date().toISOString();
  job.updatedAt = job.approvedAt;
  pushLegalTimeline(job, { label: `Disetujui — Prioritas ${priority}`, actor: req.user!.name, detail: "Masuk ke alur kerja utama (status: Draft)." }, job.approvedAt);
  pushAudit(db, req, { action: "Approve Pekerjaan Legal", details: `Menyetujui "${job.title}" (${job.partnerName}), prioritas ${priority}.` });
  if (job.requesterId) {
    pushNotif(db, tenantOf(req), {
      title: "Permintaan Kontrak Disetujui Legal",
      message: `"${job.title}" disetujui ${req.user!.name} (prioritas ${priority}) dan sedang disiapkan Legal.`,
      type: "success", targetUserIds: [job.requesterId], legalJobId: job.id,
    });
  }
  saveDB(db);
  res.json(job);
});

// Tolak pekerjaan masuk → wajib alasan → arsip penolakan (status: ditolak), TIDAK masuk alur kerja utama.
app.patch("/api/legal-jobs/:id/reject", requireAuth, requirePerm("legaljob.process"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const job = findLegalJob(db, tenantOf(req), req.params.id);
  if (!job) return res.status(404).json({ error: "Pekerjaan legal tidak ditemukan." });
  if (job.status !== "menunggu_persetujuan") return res.status(409).json({ error: "Pekerjaan ini sudah diproses sebelumnya." });
  const reason = String(req.body?.reason || "").trim();
  if (!reason) return res.status(400).json({ error: "Keterangan/alasan penolakan wajib diisi." });
  job.status = "ditolak";
  job.rejectionReason = reason;
  job.rejectedByName = req.user!.name;
  job.rejectedAt = new Date().toISOString();
  job.updatedAt = job.rejectedAt;
  pushLegalTimeline(job, { label: "Tidak Disetujui", actor: req.user!.name, detail: reason }, job.rejectedAt);
  pushAudit(db, req, { action: "Tolak Pekerjaan Legal", details: `Menolak "${job.title}" (${job.partnerName}). Alasan: ${reason}` });
  if (job.requesterId) {
    pushNotif(db, tenantOf(req), {
      title: "Permintaan Kontrak Ditolak Legal",
      message: `"${job.title}" tidak disetujui ${req.user!.name}. Alasan: ${reason}`,
      type: "warning", targetUserIds: [job.requesterId], legalJobId: job.id,
    });
  }
  saveDB(db);
  // Notifikasi email opsional ke pengisi form — honest-degradation seperti fitur email lain (no-op kalau SMTP belum dikonfigurasi).
  if (job.submitterEmail && isEmailConfigured()) {
    try {
      await sendEmail({
        to: job.submitterEmail,
        subject: `Permintaan Pekerjaan Legal Ditolak — ${job.title}`,
        html: emailTemplate({
          title: "Permintaan Pekerjaan Legal Tidak Disetujui",
          bodyHtml: `<p>Permintaan Anda <b>"${job.title}"</b> (Partner: ${job.partnerName}) tidak disetujui oleh Tim Legal.</p><p><b>Alasan:</b> ${reason}</p>`,
        }),
      });
    } catch (err) { logger.warn({ err }, "Gagal mengirim email penolakan Pekerjaan Legal"); }
  }
  res.json(job);
});

// Endpoint ini SENGAJA dinonaktifkan (bukan dihapus, supaya jelas kenapa kalau
// ada yang cari) — status Pekerjaan Legal sekarang murni tampilan (read-only),
// tidak pernah diubah manual lewat tombol "lanjut tahap" lagi. Satu-satunya
// cara status berubah adalah mengikuti Contract.status setelah ditautkan
// lewat form Buat Kontrak Eksternal (lihat withLinkedContract & POST
// /api/contracts). Ini menjamin tabel Pekerjaan Legal & Monitoring Kontrak
// tidak pernah bisa berbeda karena keduanya baca sumber yang sama.
app.patch("/api/legal-jobs/:id/status", requireAuth, (req: AuthedRequest, res) => {
  res.status(410).json({ error: "Status Pekerjaan Legal tidak lagi bisa diubah manual — status mengikuti Kontrak yang ditautkan secara otomatis." });
});

app.post("/api/legal-jobs/:id/notes", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const job = findVisibleLegalJob(db, req, req.params.id);
  if (!job) return res.status(404).json({ error: "Pekerjaan legal tidak ditemukan." });
  const text = String(req.body?.text || "").trim();
  if (!text) return res.status(400).json({ error: "Catatan tidak boleh kosong." });
  const note: LegalJobNote = { id: "ljn-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6), text, authorName: req.user!.name, createdAt: new Date().toISOString() };
  job.notes.push(note);
  job.updatedAt = note.createdAt;
  pushLegalTimeline(job, { label: "Catatan ditambahkan", actor: req.user!.name, detail: text.slice(0, 120) }, note.createdAt);
  saveDB(db);
  res.json(job);
});

app.post("/api/legal-jobs/:id/documents", requireAuth, uploadLegalDoc.single("file"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const job = findVisibleLegalJob(db, req, req.params.id);
  if (!job) return res.status(404).json({ error: "Pekerjaan legal tidak ditemukan." });
  // Tambah LINK dokumen (tanpa berkas).
  if (!req.file && req.body?.documentLink !== undefined) {
    const docLink = parseLegalDocLink(req.body.documentLink);
    if (docLink.error || !docLink.link) return res.status(400).json({ error: docLink.error || "Link dokumen wajib diisi." });
    const doc = legalDocFromLink(docLink.link, req.user!.name, new Date().toISOString());
    job.documents.push(doc);
    job.updatedAt = doc.uploadedAt;
    pushLegalTimeline(job, { label: "Link dokumen ditambahkan", actor: req.user!.name, detail: docLink.link }, doc.uploadedAt);
    saveDB(db);
    return res.json(job);
  }
  if (!req.file) return res.status(400).json({ error: "Berkas wajib diunggah." });
  try {
    const key = uploadFileKey(req.file.originalname);
    const stored = await storeFile(req.file.buffer, key, req.file.mimetype);
    const doc: LegalJobDocument = {
      id: "ljd-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
      name: req.file.originalname, url: stored.url, key: stored.key, mimeType: req.file.mimetype,
      size: req.file.size, uploadedAt: new Date().toISOString(), uploadedBy: req.user!.name,
    };
    job.documents.push(doc);
    job.updatedAt = doc.uploadedAt;
    pushLegalTimeline(job, { label: `Dokumen diunggah: ${doc.name}`, actor: req.user!.name }, doc.uploadedAt);
    saveDB(db);
    res.json(job);
  } catch (err: any) {
    logger.error({ err }, "Gagal mengunggah dokumen Pekerjaan Legal");
    res.status(500).json({ error: err?.message || "Gagal mengunggah berkas." });
  }
});

// Buka / unduh berkas lampiran Pekerjaan Legal lewat server (bukan href mentah
// ke /uploads): terautentikasi + tenant-scoped, jalan untuk disk lokal MAUPUN
// cloud storage privat, dan kalau berkas hilang jawabannya JSON error yang
// jelas (bukan halaman aplikasi). ?download=1 -> attachment, default inline.
app.get("/api/legal-jobs/:id/documents/:docId/file", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const job = findVisibleLegalJob(db, req, req.params.id);
  if (!job) return res.status(404).json({ error: "Pekerjaan legal tidak ditemukan." });
  const doc = (job.documents || []).find((d) => d.id === req.params.docId);
  if (!doc) return res.status(404).json({ error: "Dokumen tidak ditemukan." });
  if (doc.linkUrl) return res.redirect(doc.linkUrl);
  try {
    const buf = await readStoredDocument({ key: doc.key, url: doc.url } as StoredDocumentRef, uploadDir);
    res.setHeader("Content-Type", doc.mimeType || "application/octet-stream");
    res.setHeader("Content-Length", buf.length);
    res.setHeader("Cache-Control", "private, no-store");
    res.setHeader("Content-Disposition", contentDisposition(req.query.download === "1" ? "attachment" : "inline", doc.name));
    res.send(buf);
  } catch (err: any) {
    logger.error({ err, jobId: job.id, docId: doc.id }, "Gagal membuka berkas Pekerjaan Legal");
    res.status(err?.status || 500).json({ error: err?.message || "Gagal membuka berkas." });
  }
});

// ----- Link formulir eksternal (Bagikan Link Formulir) -----

function legalFormLinkFor(db: any, tid: string): LegalFormLink {
  if (!db.legalFormLinks) db.legalFormLinks = [];
  let link = (db.legalFormLinks as LegalFormLink[]).find((l) => l.tenantId === tid);
  if (!link) {
    link = { tenantId: tid, token: randomBytes(20).toString("hex"), active: true, createdAt: new Date().toISOString() };
    db.legalFormLinks.push(link);
  }
  return link;
}

app.get("/api/legal-form-link", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const link = legalFormLinkFor(db, tenantOf(req));
  saveDB(db);
  const url = `${shareBaseUrl(req)}/?legalFormToken=${link.token}`;
  const qrDataUrl = await QRCode.toDataURL(url, { width: 240, margin: 1 });
  res.json({ token: link.token, url, qrDataUrl, active: link.active });
});

// Reset/nonaktifkan link lama — token baru diterbitkan, link lama langsung tidak berlaku.
app.post("/api/legal-form-link/regenerate", requireAuth, requirePerm("legaljob.process"), async (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  if (!db.legalFormLinks) db.legalFormLinks = [];
  let link = (db.legalFormLinks as LegalFormLink[]).find((l) => l.tenantId === tid);
  const now = new Date().toISOString();
  if (!link) { link = { tenantId: tid, token: "", active: true, createdAt: now }; db.legalFormLinks.push(link); }
  link.token = randomBytes(20).toString("hex");
  link.regeneratedAt = now;
  link.active = true;
  pushAudit(db, req, { action: "Generate Ulang Link Formulir Pekerjaan Legal", details: "Link lama langsung tidak berlaku." });
  saveDB(db);
  const url = `${shareBaseUrl(req)}/?legalFormToken=${link.token}`;
  const qrDataUrl = await QRCode.toDataURL(url, { width: 240, margin: 1 });
  res.json({ token: link.token, url, qrDataUrl, active: link.active });
});

// ----- PUBLIK (tanpa akun) — Formulir Eksternal Pekerjaan Legal -----
// Sama pola dgn /api/external-review/:token: di-scope ketat oleh token,
// rate-limited, dan hanya membuka data seperlunya (bukan seluruh tenant).

function resolveLegalFormLink(db: any, token: string): LegalFormLink | null {
  if (!token || !db.legalFormLinks) return null;
  const link = (db.legalFormLinks as LegalFormLink[]).find((l) => l.token === token);
  if (!link || !link.active) return null;
  return link;
}

app.get("/api/legal-form/:token", apiLimiter, (req, res) => {
  const db = loadDB();
  const link = resolveLegalFormLink(db, req.params.token);
  if (!link) return res.status(404).json({ error: "Link formulir tidak valid atau sudah tidak berlaku." });
  const tenant = (db.tenants as any[]).find((t) => t.id === link.tenantId);
  const jobs = legalJobTenantList(db, link.tenantId);
  // Jenis Dokumen di form ini teks bebas & TERPISAH dari master data Jenis
  // Dokumen Kontrak (hanya untuk penamaan pekerjaan) — tidak ada relasi.
  const uniq = (arr: (string | undefined)[]) => Array.from(new Set(arr.filter(Boolean))) as string[];
  res.json({
    tenantName: tenant?.name || "Perusahaan",
    partnerSuggestions: uniq(jobs.map((j) => j.partnerName)),
    picOptions: LEGAL_PIC_OPTIONS,
    // Pilihan Badan Hukum / Entitas Perusahaan (perusahaan aktif) — hanya
    // id, nama & kode (tidak ada data sensitif) untuk dropdown formulir publik.
    companies: ((db.tenants || []) as any[]).filter((t) => t.active !== false)
      .map((t) => ({ id: t.id, name: t.name, code: companyCodeOf(t) })),
  });
});

app.post("/api/legal-form/:token/submit", apiLimiter, uploadLegalDoc.single("file"), async (req, res) => {
  const db = loadDB();
  const link = resolveLegalFormLink(db, req.params.token);
  if (!link) return res.status(404).json({ error: "Link formulir tidak valid atau sudah tidak berlaku." });

  const title = String(req.body?.title || "").trim();
  const partnerName = String(req.body?.partnerName || "").trim();
  const docType = String(req.body?.docType || "").trim();
  const picName = normalizeLegalPic(req.body?.picName) || "";
  const deadline = String(req.body?.deadline || "").trim();
  const description = String(req.body?.description || "").trim();
  const submitterName = String(req.body?.submitterName || "").trim();
  const submitterEmail = String(req.body?.submitterEmail || "").trim();
  const missing = [
    !title && "Judul Pekerjaan", !partnerName && "Partner/Pihak", !docType && "Jenis Dokumen",
    !picName && "PIC Pemberi Pekerjaan", !deadline && "Deadline",
  ].filter(Boolean);
  if (missing.length) return res.status(400).json({ error: `Field wajib belum diisi: ${missing.join(", ")}.` });
  const company = resolveNumberCompany(db, req.body?.companyId);
  if (!company) return res.status(400).json({ error: "Badan Hukum / Entitas Perusahaan wajib dipilih." });
  const docLink = parseLegalDocLink(req.body?.documentLink);
  if (docLink.error) return res.status(400).json({ error: docLink.error });

  const now = new Date().toISOString();
  const documents: LegalJobDocument[] = [];
  if (docLink.link) documents.push(legalDocFromLink(docLink.link, "Eksternal (form)", now));
  if (req.file) {
    try {
      const key = uploadFileKey(req.file.originalname);
      const stored = await storeFile(req.file.buffer, key, req.file.mimetype);
      documents.push({
        id: "ljd-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
        name: req.file.originalname, url: stored.url, key: stored.key, mimeType: req.file.mimetype,
        size: req.file.size, uploadedAt: now, uploadedBy: "Eksternal (form)",
      });
    } catch (err) {
      logger.error({ err }, "Gagal mengunggah lampiran formulir Pekerjaan Legal eksternal");
      return res.status(500).json({ error: "Gagal mengunggah lampiran. Coba lagi atau kirim tanpa lampiran." });
    }
  }

  const job: LegalJob = {
    id: "lj-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    tenantId: link.tenantId, title, partnerName, docType, picName, deadline,
    companyId: company.id, companyName: company.name, companyCode: company.code,
    description: description || undefined, documents, status: "menunggu_persetujuan",
    source: "eksternal", submitterName: submitterName || undefined, submitterEmail: submitterEmail || undefined,
    notes: [], timeline: [{ id: "ljt-0", label: "Request Masuk (via Formulir Eksternal)", actor: submitterName || "Eksternal", at: now }],
    createdAt: now, updatedAt: now,
  };
  if (!db.legalJobs) db.legalJobs = [];
  db.legalJobs.push(job);
  pushNotif(db, link.tenantId, {
    title: "Pekerjaan Legal Baru Menunggu Persetujuan",
    message: `"${title}" dari ${partnerName} (via formulir eksternal) menunggu persetujuan Staff Legal.`,
    type: "info", legalJobId: job.id,
  });
  saveDB(db);
  res.json({ success: true, message: "Terima kasih, permintaan Anda sudah kami terima dan akan diproses oleh tim Legal." });
});

// ----- Dashboard Legal: agregasi ringkasan real-time -----

app.get("/api/legal-dashboard", requireAuth, (req: AuthedRequest, res) => {
  if (!isFullAccessRole(req.user!.role)) return res.status(403).json({ error: "Dashboard Legal hanya untuk tim Legal, Admin, dan Super Admin." });
  const db = loadDB();
  const tid = tenantOf(req);
  const jobs = legalJobTenantList(db, tid);
  const contracts = visibleContracts(db, req);
  const now = Date.now();

  // Hitungan per TAHAP alur (src/workflow.ts) — pekerjaan yang sudah punya
  // kontrak mengikuti status kontraknya (dulu memakai job.status mentah yang
  // berhenti di "draft" begitu kontrak dibuat, sehingga angkanya basi).
  const contractById = new Map((db.contracts as Contract[]).filter((c) => c.tenantId === tid).map((c) => [c.id, c]));
  const stageOf = (j: LegalJob) => jobStage(j, j.linkedContractId ? contractById.get(j.linkedContractId) : null);
  const statusCounts: Record<string, number> = {};
  for (const j of jobs) { const st = stageOf(j); statusCounts[st] = (statusCounts[st] || 0) + 1; }

  const dayDiff = (dateStr?: string) => (dateStr ? (new Date(dateStr).getTime() - now) / 86400000 : Infinity);
  const monitoringKontrak = {
    // Masa berlaku dipantau sejak Arsip (TTD basah diunggah) — isInForce.
    aktif: contracts.filter((c) => isInForce(c.status)).length,
    akanBerakhir30: contracts.filter((c) => isInForce(c.status) && dayDiff(c.endDate) >= 0 && dayDiff(c.endDate) <= 30).length,
    akanBerakhir60: contracts.filter((c) => isInForce(c.status) && dayDiff(c.endDate) > 30 && dayDiff(c.endDate) <= 60).length,
    akanBerakhir90: contracts.filter((c) => isInForce(c.status) && dayDiff(c.endDate) > 60 && dayDiff(c.endDate) <= 90).length,
    expired: contracts.filter((c) => isInForce(c.status) && dayDiff(c.endDate) < 0).length,
  };

  // Modul Surat-Menyurat belum dibangun di iterasi ini (di luar cakupan 2
  // halaman yang diminta) — dikembalikan sbg "belum tersedia" apa adanya,
  // BUKAN angka nol yang dipalsukan seolah-olah datanya nyata.
  const suratMenyurat = { available: false };

  // Pekerjaan yang masih berjalan = belum sampai Aktif & bukan status akhir.
  const activeJobs = jobs.filter((j) => !["Aktif", "Ditolak", "TidakAktif", "Archived", "Terminated"].includes(stageOf(j)));
  const needsFollowUp = activeJobs
    .slice()
    .sort((a, b) => dayDiff(a.deadline) - dayDiff(b.deadline))
    .slice(0, 8)
    .map((j) => ({ id: j.id, title: j.title, status: stageOf(j), priority: j.priority, deadline: j.deadline, partnerName: j.partnerName }));

  const deadlineThisWeek = activeJobs
    .filter((j) => dayDiff(j.deadline) >= 0 && dayDiff(j.deadline) <= 7)
    .sort((a, b) => dayDiff(a.deadline) - dayDiff(b.deadline))
    .map((j) => ({ id: j.id, title: j.title, docType: j.docType, status: stageOf(j), deadline: j.deadline }));

  const recentActivity = jobs
    .flatMap((j) => j.timeline.map((t) => ({ ...t, jobId: j.id, jobTitle: j.title })))
    .sort((a, b) => (b.at || "").localeCompare(a.at || ""))
    .slice(0, 12);

  const inForce = contracts.filter((c) => isInForce(c.status) && c.endDate && dayDiff(c.endDate) >= 0);
  const expiringList = inForce
    .slice().sort((a, b) => dayDiff(a.endDate) - dayDiff(b.endDate)).slice(0, 6)
    .map((c) => ({ id: c.id, title: c.title, partner: c.party2Name || "", days: Math.ceil(dayDiff(c.endDate)) }));
  const weekBuckets = [[0, 7], [7, 14], [14, 21], [21, 28]];
  const weeklyExpiry = weekBuckets.map(([a, b]) => inForce.filter((c) => dayDiff(c.endDate) >= a && dayDiff(c.endDate) < b).length);

  res.json({
    expiringList,
    weeklyExpiry,
    statusCounts,
    totalJobs: jobs.length,
    monitoringKontrak,
    suratMenyurat,
    needsFollowUp,
    deadlineThisWeek,
    recentActivity,
    chartByStatus: LEGAL_STAGES.map((s) => ({ status: s, count: statusCounts[s] || 0 })),
  });
});

// ===== WEB PUSH NOTIFICATION =====
// GET /api/push/vapid-public-key — kirim public key ke client untuk subscribe
app.get("/api/push/vapid-public-key", requireAuth, (_req, res) => {
  const key = process.env.VAPID_PUBLIC_KEY;
  if (!key) return res.status(503).json({ error: "Push notification belum dikonfigurasi (VAPID_PUBLIC_KEY tidak diset)" });
  res.json({ publicKey: key });
});

// POST /api/push/subscribe — simpan subscription browser pengguna
app.post("/api/push/subscribe", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const tid = tenantOf(req);
  const u = req.user!;
  const { endpoint, keys } = req.body;
  if (!endpoint || !keys?.p256dh || !keys?.auth) {
    return res.status(400).json({ error: "Data subscription tidak lengkap" });
  }

  if (!db.pushSubscriptions) db.pushSubscriptions = [];
  // Hapus subscription lama dari endpoint yang sama
  db.pushSubscriptions = (db.pushSubscriptions as PushSub[]).filter((s) => s.endpoint !== endpoint);

  const sub: PushSub = {
    id: "psub-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6),
    userId: u.id,
    tenantId: tid,
    endpoint,
    keys,
    createdAt: new Date().toISOString(),
  };
  db.pushSubscriptions.push(sub);
  saveDB(db);
  res.json({ success: true });
});

// DELETE /api/push/unsubscribe — hapus subscription
app.delete("/api/push/unsubscribe", requireAuth, (req: AuthedRequest, res) => {
  const db = loadDB();
  const u = req.user!;
  const { endpoint } = req.body;
  if (!db.pushSubscriptions) return res.json({ success: true });
  db.pushSubscriptions = (db.pushSubscriptions as PushSub[]).filter(
    (s) => !(s.userId === u.id && s.endpoint === endpoint)
  );
  saveDB(db);
  res.json({ success: true });
});

// POST /api/push/test — kirim test push nyata ke pengguna yang sedang login
app.post("/api/push/test", requireAuth, async (req: AuthedRequest, res) => {
  const db = loadDB();
  const u = req.user!;
  const subs = (db.pushSubscriptions as PushSub[] || []).filter((s) => s.userId === u.id);
  if (subs.length === 0) return res.status(404).json({ error: "Tidak ada subscription aktif untuk akun ini" });

  if (!isPushConfigured()) {
    return res.status(503).json({ error: "Push notification belum dikonfigurasi (VAPID_PUBLIC_KEY/VAPID_PRIVATE_KEY tidak diset di .env)" });
  }

  const result = await sendPushToUser(u.id, {
    title: "Test Notifikasi",
    body: "Jika Anda melihat ini, push notification berfungsi dengan baik.",
    tag: "test-push",
  });

  if (result.sent === 0 && result.failed > 0) {
    return res.status(502).json({ error: `Gagal mengirim ke semua ${result.failed} perangkat terdaftar.` });
  }
  res.json({ success: true, sent: result.sent, failed: result.failed });
});

// Turns multer upload failures (oversized file, disallowed type) into a
// clean JSON 400, and logs+responds JSON for any other unexpected error
// instead of Express's default HTML error page. Must be registered after
// all routes — Express only reaches error middleware declared later than
// the route that called next(err).
app.use((err: any, req: express.Request, res: express.Response, next: express.NextFunction) => {
  if (err instanceof multer.MulterError) {
    if (err.code === "LIMIT_FILE_SIZE") {
      return res.status(400).json({ error: `Berkas terlalu besar. Maksimal ${Math.round(MAX_UPLOAD_BYTES / (1024 * 1024))}MB.` });
    }
    return res.status(400).json({ error: err.message });
  }
  if (err?.message?.includes("Tipe berkas tidak didukung")) {
    return res.status(400).json({ error: err.message });
  }
  (req.log || logger).error({ err }, "Unhandled request error");
  res.status(500).json({ error: "Terjadi kesalahan pada server." });
});

// Vite middleware for development / Production static serving. Skipped
// entirely on Vercel: the frontend build is served straight from Vercel's
// own static CDN (see vercel.json's outputDirectory), and this function
// only ever receives requests rewritten from /api/* — process.cwd() inside
// a Vercel function is also not the project root, so a dist/ lookup here
// would fail anyway.
  if (!process.env.VERCEL) {
    if (process.env.NODE_ENV !== "production") {
      // Dynamic import so `vite` (a devDependency, pulls in esbuild/rollup)
      // never gets bundled into the Vercel serverless function — that branch
      // never runs there, but a static top-level import would still drag the
      // whole package into the function bundle.
      const { createServer: createViteServer } = await import("vite");
      const vite = await createViteServer({
        server: { middlewareMode: true },
        appType: "spa",
      });
      app.use(vite.middlewares);
    } else {
      const distPath = path.join(process.cwd(), "dist");
      app.use(express.static(distPath));
      app.get("*all", (req, res) => {
        res.sendFile(path.join(distPath, "index.html"));
      });
    }

    app.listen(PORT, "0.0.0.0", () => {
      logger.info({ port: PORT }, "Smart Contract Lifecycle Management Server running");
    });
  }
}

// Last line of defense: log crashes with full context before the process
// dies, instead of an unstructured stack trace on stderr that's easy to miss
// in aggregated log output.
// Koneksi Postgres yang IDLE terputus (provider serverless seperti Neon
// menutup koneksi idle secara agresif, termasuk saat compute auto-suspend)
// TIDAK menaikkan event 'error' di level Pool (yang sudah ditangani di
// db.ts) kalau kejadiannya persis saat sebuah query SEDANG berjalan —
// dalam kasus itu node-postgres me-reject PROMISE QUERY itu sendiri.
// Query di dalam handler rute Express aman (wrapAsyncHandler menangkapnya),
// tapi ini tetap bisa lolos sebagai unhandledRejection dari jalur lain
// (mis. jeda antara acquire client dan query pertama).
//
// DIBUKTIKAN nyata, bukan teori: server ini mati sendiri (process.exit)
// dengan "Connection terminated unexpectedly" dari node_modules/pg setelah
// dibiarkan idle beberapa menit — padahal tidak ada bug logika aplikasi.
// Untuk provider serverless, kegagalan koneksi transient seperti ini NORMAL
// dan SERING, sehingga mematikan seluruh server karenanya (me-restart semua
// pengguna) jauh lebih berbahaya daripada sekadar mencatatnya — pool pg akan
// membuat koneksi baru dengan sendirinya pada acquire berikutnya.
//
// unhandledRejection/uncaughtException LAIN (bukan kegagalan koneksi
// Postgres yang dikenal transient) TETAP mematikan proses seperti semula —
// state yang mungkin sudah korup lebih aman di-restart bersih daripada
// dibiarkan jalan terus dengan asumsi yang mungkin salah.
function isTransientPgConnectionError(err: unknown): boolean {
  if (!(err instanceof Error)) return false;
  if (/connection terminated|terminating connection|econnreset|timeout expired|connection.*closed/i.test(err.message)) {
    return true;
  }
  // Penanda tambahan: error berasal dari dalam library pg itu sendiri
  // (bukan dari kode aplikasi kita) — pola pesan baru dari provider yang
  // belum tercantum di atas tetap tertangkap selama stack-nya menunjuk pg.
  return /[\\/]node_modules[\\/]pg[\\/]/.test(err.stack || "");
}
process.on("uncaughtException", (err) => {
  if (isTransientPgConnectionError(err)) {
    logger.error({ err }, "Transient Postgres connection error (uncaught) — logged, process stays up");
    return;
  }
  logger.fatal({ err }, "Uncaught exception — process will exit");
  process.exit(1);
});
process.on("unhandledRejection", (reason) => {
  if (isTransientPgConnectionError(reason)) {
    logger.error({ err: reason }, "Transient Postgres connection error (unhandled rejection) — logged, process stays up");
    return;
  }
  logger.fatal({ err: reason }, "Unhandled promise rejection — process will exit");
  process.exit(1);
});

// Mati dengan rapi (docker stop / Ctrl+C / restart): saveDB() menulis ke Postgres di latar belakang, jadi tanpa ini
// perubahan terakhir yang masih antre hilang begitu proses dihentikan. Batas 10 detik supaya tidak menggantung.
let shuttingDown = false;
for (const sig of ["SIGTERM", "SIGINT"] as const) {
  process.on(sig, () => {
    if (shuttingDown) return;
    shuttingDown = true;
    logger.info({ sig }, "Shutdown: menyelesaikan penulisan database yang tertunda…");
    setTimeout(() => process.exit(1), 10_000).unref();
    flushForShutdown().catch(() => false).finally(() => process.exit(0));
  });
}

// Exported so api/index.ts (Vercel serverless entrypoint) can await full
// route registration + DB hydration before handling the first request,
// instead of re-running this on every invocation.
export const readyPromise = startServer();
