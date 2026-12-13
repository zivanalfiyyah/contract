# Changelog & Panduan Migrasi

## [Unreleased #40] — Perbaikan: status kontrak "kembali ke Draft" setelah server restart

### Masalah
Kontrak yang sudah Arsip/Aktif (mis. setelah TTD digital) bisa kembali ke status lama (Draft) setelah server di-restart. Penyebab di `db.ts`: `saveDB()` menulis ke Postgres di latar belakang, dan daftar "baris yang sudah tersimpan" (`rowCache`, `categoriesSnapshot`, `settingsSnapshot`) diperbarui SEBELUM `COMMIT`. Bila transaksi gagal/rollback di tengah jalan (mis. koneksi Neon terputus, "Connection terminated unexpectedly"), baris yang batal tersimpan tetap dianggap sudah tersimpan, tidak pernah ditulis ulang, dan di database tetap versi lama — memori tampak benar sampai server restart. Tidak ada flush saat server dimatikan, dan karakter NUL (`\u0000`) dari teks PDF/OCR membuat transaksi gagal berulang.

### Perubahan
- Daftar "sudah tersimpan" kini diperbarui hanya SETELAH `COMMIT` berhasil; penulisan berikutnya yang berhasil otomatis ikut menyimpan perubahan yang tertunda.
- Penulisan yang gagal dicoba ulang otomatis (jeda 5 dtk, bertambah, maks. 12 kali) memakai data terbaru; log menyebut tahap/tabel yang gagal.
- Karakter NUL dibuang saat menyimpan (JSONB Postgres menolaknya).
- Saat server dimatikan (SIGTERM/SIGINT: `docker stop`, Ctrl+C, restart) antrean penulisan diselesaikan dulu (maks. 10 dtk).
- Uji: `TEST_DATABASE_URL=postgresql://… npx tsx scripts/db-persistence-test.ts` (memakai database uji KOSONG — skrip ini menghapus tabelnya).
- Perbaikan ini mencegah kehilangan berikutnya; data yang sudah telanjur tidak tersimpan tidak bisa dipulihkan oleh kode.

## [Unreleased #40] — Pengaman: kontrak bertanda tangan tidak boleh kembali ke Draft

### Perubahan
- **`status-guard.ts` + `db.saveDB`**: sebelum data disimpan, kontrak yang statusnya turun dari "sudah bertanda tangan" (Arsip, Distribusi, Aktif, TidakAktif, Archived, Terminated) ke "sebelum tanda tangan" (Draft, OnReview, ApprovedInternal, ReviewEksternal, FinalReview, FullyApproved) dikembalikan ke status sebelumnya, dan kejadiannya dicatat di log (`PENGAMAN STATUS: …`) lengkap dengan jejak pemanggil (stack) untuk melacak penyebabnya. Alur maju yang sah tidak terpengaruh. Uji: `npx tsx scripts/status-guard-test.ts`.
- **`scripts/repair-signed-status.ts`**: memulihkan kontrak yang sudah terlanjur kembali ke Draft padahal sudah bertanda tangan (DRY-RUN bawaan; pemulihan satu kontrak lewat `--id <nomor> --apply`, tercatat di audit trail).

## [Unreleased #39] — Bandingkan dengan Dokumen: pembanding wajib Aktif, teks dari berkas bertanda tangan

### Perubahan
- **Pembanding wajib berstatus Aktif.** Daftar pilihan "Bandingkan dengan Dokumen…" hanya berisi dokumen sejenis yang Aktif; dokumen yang sedang dibuka boleh status apa saja (mis. Draft dibandingkan dengan kontrak Aktif). Server menolak pembanding non-Aktif (409 `COMPARE_TARGET_NOT_ACTIVE`). Berkas `.docx` unggahan pembanding tidak berubah.
- **Kontrak Aktif dibandingkan memakai isi berkas BERTANDA TANGAN** (`masterPdfUrl`: scan TTD basah / PDF final TTD digital), bukan draft di sistem — berlaku untuk dokumen template maupun upload. Dokumen yang belum Aktif tetap memakai draft kerjanya.
- **Teks dibaca otomatis** di latar belakang saat TTD basah diunggah dan saat TTD digital diterbitkan: PDF digital dibaca langsung dari teks PDF (tanpa AI); scan dibaca OCR (Gemini). Hasil disimpan sebagai `.txt` di penyimpanan, kontrak hanya menyimpan rujukannya (`contract.signedText`). Pasal, `ocrText`, status, dan berkas bertanda tangan tidak diubah.
- Kontrak Aktif yang belum dibaca (mis. kontrak lama) diberi label "Belum di-OCR" dan tombol **Jalankan OCR** langsung di daftar pilihan (juga di Matriks Sandingan bila perlu) — `POST /api/contracts/:id/signed-text`. OCR biasa (`POST /api/contracts/:id/ocr`) yang membaca berkas bertanda tangan kini ikut mengisi teks ini, jadi kontrak yang sudah di-OCR tidak tertulis "Belum di-OCR". Hasil baca terikat ke berkasnya: bila berkas bertanda tangan diganti, hasil lama otomatis tidak dipakai.
- **Aktif vs Aktif**: kolom kiri otomatis kontrak yang lebih lama (tanggal mulai), judul kolom "Kontrak Lama" / "Kontrak Baru".
- Kaki Matriks Sandingan menyebut sumber teks tiap kolom, dengan peringatan bila teks berasal dari OCR.
- **Matriks hanya berisi Pasal** (gaya JDIH): pembukaan/identitas dokumen, komparisi para pihak, judul Bab, dan blok tanda tangan setelah kalimat "Demikian …" tidak lagi masuk matriks. Label lokasi dirinci sampai ayat/angka/huruf ("Pasal 2 ayat (1)", "Pasal 1 angka 4", "Pasal 2 ayat (2) huruf a"); penanda nomornya dipindah dari teks ke label. Dokumen yang judul Pasal-nya tidak terdeteksi tetap ditampilkan utuh dengan peringatan. Uji: `npx tsx scripts/narrative-pasal-test.ts`.
- **Deteksi Pasal untuk dokumen tanpa tulisan "Pasal N"**: dokumen buatan sistem hanya mencetak judul pasal, dan dokumen Word sering memakai penomoran otomatis. Untuk matriks, `.docx` kini dibaca seperti tampilannya (`docx-compare-text.ts`: penomoran otomatis dirender, content control pasal sistem → "Pasal N", kop/pembukaan/tanda tangan di luar pasal tidak diambil). Teks PDF bertanda tangan tanpa "Pasal N" memakai judul pasal kontrak di sistem sebagai penanda (`anchorClauseTitles`). Blok tanda tangan ("PIHAK PERTAMA PIHAK KEDUA" dan baris pendek sesudahnya) tidak masuk matriks. Uji: `npx tsx scripts/docx-compare-text-test.ts`.
- **Draft hasil konversi PDF → Word** (tanpa content control & tanpa "Pasal N"): judul pasal dikenali dari gaya judul Word (Heading N yang paling sering dipakai); teks di kotak teks/watermark ("CONTROLLED COPY") tidak terbaca; keterangan "Rangkap 1 dari 2"/"METERAI" dan kolom tanda tangan tidak masuk matriks.
- **Blok tanda tangan tidak lagi menempel ke pasal terakhir.** Teks PDF sering menyambung kolom tanda tangan ke paragraf pasal terakhir ("Rangkap tunggal — bermeterai … PIHAK PERTAMA PIHAK KEDUA METERAI Rp10.000 ( BP ) ( … )"). Berlaku untuk dokumen template maupun upload: teks dipotong di penanda tanda tangan (pola ketat — huruf kapital/pola khusus, sehingga kalimat seperti "bea meterai ditanggung …" tetap utuh). Untuk kontrak yang punya daftar pasal di sistem, paragraf sesudah pasal terakhir yang tidak berbagi kata dengan isi pasal itu dan tidak berbentuk kalimat juga dibuang.
- **Bahasa berbeda**: bahasa tiap kolom dideteksi. Bila draft sudah diterjemahkan oleh sistem (pasal punya `titleEn`/`contentEn`) dan bahasanya beda dengan kontrak pembanding, kolom kanan memakai teks pasal di sistem dalam bahasa pembanding (keterangan sumber menyebutnya). Bila tidak bisa, matriks menampilkan peringatan bahasa berbeda.

### Data & migrasi
- Field opsional baru `contract.signedText`. Tidak perlu migrasi. Uji: `npx tsx scripts/signed-text-test.ts`.

## [Unreleased #38] — Matriks Sandingan gaya JDIH: Identitas Dokumen, "Diubah" satu baris, implikasi spesifik

### Perubahan
- **Identitas Dokumen satu baris**: paragraf Pembukaan (judul, nomor, nama pihak, alamat, telepon) digabung menjadi satu baris; tidak lagi puluhan baris pendek berlabel "Pembukaan". Dua blok identitas selalu dipasangkan (Diubah/Tetap), tidak pernah "Dihapus + Baru". Dokumen tanpa Pasal tidak digabung.
- **Ketentuan ditulis ulang = satu baris "Diubah"**: narasi yang tersisa di celah yang sama antara dua pasangan yang urutannya terjaga kini dipasangkan dengan ambang lebih longgar (judul pasal sama ≥ 0,12; nomor pasal sama ≥ 0,22; lainnya ≥ 0,25). Pasangan tidak bersilangan, jadi tidak menimbulkan status "Pindah" palsu. Isi tak berhubungan dengan judul berbeda tetap "Dihapus + Klausul Baru".
- **Implikasi spesifik**: nominal (Rp), tanggal, jangka waktu/tenggat, dan nama pihak (PT/CV/dll.) yang berubah disebut apa adanya (mis. "Nominal berubah: rp 10.000.000 → rp 12.500.000"). Angka umum hanya dipakai bila tidak ada yang spesifik.
- **Perbaikan keterbacaan**: tabel diberi kelas `plain-table` (sebelumnya CSS tabel global membuat header transparan dan teks pucat) dan memakai palet asli `rs-*`. Palet `slate-*` aplikasi ini terbalik (slate-900 = putih, slate-700/800 = abu pucat), itu sebabnya teks kolom Pasal tidak terlihat.
- **Identitas Dokumen lebih tahan**: bila tidak ada Pasal yang terdeteksi (semua berlabel Pembukaan), baris pendek di awal dokumen tetap digabung; paragraf isi pertama menghentikan penggabungan.
- **Implikasi**: nomor dokumen (mis. 173/PKS-… → 174/PKS-…) dan versi (— → v2) disebut spesifik.
- **Tampilan**: lima kolom (Pasal/Ayat Pembanding, Teks Pembanding, Pasal/Ayat Dokumen Ini, Teks Dokumen Ini, **Status & Implikasi** digabung); baris putih dengan teks jelas; "Sembunyikan yang tetap" aktif secara bawaan; label "Narasi Baru" → "Klausul Baru", "Pindah Urutan" → "Pindah".

### Teknis
- `src/narrative-compare.ts`: `mergePreamble`, pass 2b (identitas) dan 2c (celah), `ruleImplications(..., identity)`. Respons API `POST /api/compare/narrative` tidak berubah bentuk.
- `src/NarrativeCompareModal.tsx`: tabel 5 kolom.
- Uji: `npx tsx scripts/narrative-compare-test.ts` (tambah 15 kasus baru).

## [Unreleased #37] — Penggabungan markup eksternal tahan beda spasi + "Coba gabung lagi"

### Perbaikan
- Kasus nyata: ONLYOFFICE menambah spasi saat menyimpan (isian kosong "Pada hari ini, , kami" menjadi 5 spasi), sehingga seluruh markup eksternal gagal digabung ("teks berubah di luar Track Changes"). Paragraf yang hanya beda spasi kini dianggap selaras; posisi markup dipetakan ulang ke master dan spasi master dipertahankan. Beda selain spasi tetap ditolak.
- Alasan gagal-gabung menyebut nomor paragraf & potongan teks yang berbeda.

### Baru
- Banner di halaman kontrak bila ada markup eksternal yang belum masuk dokumen, dengan tombol **Coba gabung lagi** (`POST /api/contracts/:id/external-unmerged/retry`, butuh `contract.edit`; digabung ke master saat ini dan divalidasi ulang, hasilnya versi dokumen baru) dan **Unduh berkas eksternal** (`GET /api/contracts/:id/external-unmerged/file`).
- `scripts/diagnose-ext-merge.ts` (hanya baca) untuk mendiagnosis gagal-gabung pada data nyata.

### Uji
- `review-isolation-test.ts` + kasus spasi nyata; `word-e2e.ts` 48/48; `it-scenarios.mjs` 46/46; `audit-carryover.mjs` 12/12.

## [Unreleased #36] — Approval internal mandiri (tanpa cakupan pasal)

### Perubahan
- Ajukan ulang hasil **revisi internal**: reviewer yang sudah menyetujui **tetap disetujui**, apa pun yang berubah. Hanya peminta revisi (dan reviewer yang belum memutuskan / baru) yang meninjau. Contoh: tektok dengan BP selesai & BP setuju → AE minta revisi → dokumen langsung ke AE, tidak balik ke BP.
- Reviewer yang approval-nya dibawa dan isinya berubah sejak ia setuju mendapat notifikasi "Ada Perubahan Setelah Anda Menyetujui" (cek di Tracklog).
- Baru: **Tarik approval** (`POST /api/contracts/:id/approval-revoke`, tombol di panel Approval Matrix). Hanya pemilik approval, hanya selama review internal berjalan; langkahnya kembali Menunggu dan giliran kembali ke reviewer pending dengan urutan terkecil. Tercatat di audit.
- Revisi dari **pihak eksternal**: semua reviewer internal meninjau ulang (perubahan eksternal belum pernah dilihat internal).
- Dihapus: pemilih "Cakupan review" per reviewer (`ReviewScopePicker`) dan endpoint `GET /review-sections`. Data `scope` lama di langkah approval diabaikan.
- Tidak berubah: tombol Disetujui tetap berbasis konten per sesi (perubahan isi di tengah giliran tetap memblokir Disetujui).

### Uji
- `audit-carryover.mjs` ditulis ulang untuk aturan baru (12/12, termasuk kasus BP/AE), `it-scenarios.mjs` 46/46, `word-e2e.ts` 46/46, `content-baseline-test.ts` lulus.

## [Unreleased #35] — Validasi alur approval: perbaikan hasil audit

### Perbaikan
- **Carry-over reviewer seluruh dokumen**: approval tidak lagi dibatalkan bila yang berubah hanya nomor/posisi pasal (isi tiap pasal sama). Dinilai per bagian, bukan dari sidik seluruh teks. Tombol Disetujui tetap ketat (perubahan posisi tetap = perubahan konten sesi).
- **Usulan coret/ganti tertunda pada dokumen Word (mode tanpa editor, `docAnchor`)** kini dihitung di pasal tempat teksnya berada. Sebelumnya dikumpulkan di satu bagian terpisah yang tidak termasuk cakupan reviewer, sehingga approval bercakupan bisa terbawa walau ada usulan (mis. dari pihak eksternal) di pasalnya. Lokasi yang tidak bisa dipastikan dianggap mengenai semua cakupan.
- **Master dikunci selama Review Eksternal juga di editor utama**: editor dibuka hanya-baca dan callback simpan ditolak. Sebelumnya simpanan Legal/Admin lewat editor utama bisa menimpa master dan menghapus markup tamu yang baru digabung.
- **Tracklog mencatat edit langsung (tanpa Track Changes) di editor utama**, dihitung dari selisih tampilan final per pasal. Menerima perubahan terlacak tidak menggandakan entri.

### Uji
- `scripts/integration/audit-carryover.mjs` (10 skenario carry-over, termasuk revisi eksternal diterima/ditolak/tertunda).
- `scripts/integration/word-e2e.ts` (alur penuh dokumen Word lewat jalur callback ONLYOFFICE dengan Document Server tiruan).
- Jalankan: `IT_SCRIPT=<berkas> bash scripts/integration/run-it.sh`.

### Data
- Tidak ada perubahan skema. Approval lama yang disimpan saat ada usulan `docAnchor` tertunda bisa diminta ditinjau ulang sekali (arah aman).

## [Unreleased #34] — Disetujui berbasis konten, reviewer dinamis, isolasi eksternal dipulihkan, Tracklog, perbandingan narasi

### Ringkasan
- **Dashboard**: tombol di kotak "Yang Perlu Saya Setujui" kini **Review** (sebelumnya "Putuskan").
- **Disetujui berbasis konten (menggantikan aturan #33)**: tombol Disetujui (internal) dan Setuju/OK (eksternal) ditentukan oleh **isi dokumen** dibanding *baseline* sesi reviewer — bukan jumlah/keberadaan markup, komentar, atau status Track Changes.
  - Isi = teks akhir (semua perubahan diterima + usulan coret/ganti yang masih tertunda). Satu spasi atau tanda baca pun dihitung perubahan; dikembalikan persis → tombol aktif lagi.
  - Baseline per pengguna & per sesi (`int:<ronde>:<stepId>` / `ext:<ronde>`), diambil saat giliran dimulai. Setelah revisi, ronde baru = baseline baru → tombol aktif walau markup lama masih ada.
  - Perubahan editor Word yang belum tersimpan dilaporkan (`review-session/activity`) dan menahan persetujuan sampai berkas diterima server.
  - Server menolak dengan **409** `CONTENT_CHANGED` / `EDITOR_UNSAVED`; tampilan hanya mencerminkan.
  - Modul: `content-baseline.ts`, `src/review-gate.ts`.
- **Reviewer internal dinamis & approval independen**: 1..8 reviewer pilihan (tanpa nama/peran yang di-hardcode) dengan **cakupan opsional per reviewer** (bagian/pasal). Saat revisi diajukan ulang, approval reviewer yang cakupannya **tidak berubah** sejak ia menyetujui **tetap berlaku** (`carriedOver`); hanya reviewer yang terdampak (atau yang meminta revisi) mengulang. Keabsahan dihitung dari hash isi per bagian (nomor pasal diabaikan sehingga penomoran ulang tidak membatalkan approval).
  - Endpoint baru: `GET /api/contracts/:id/review-sections` (daftar bagian + pratinjau approval yang tetap berlaku). `submit-review` menerima `scopes`.
- **Isolasi internal ↔ eksternal dipulihkan**: commit `2d77cff` melepas sambungan `review-isolation.ts` sehingga pihak eksternal kembali menerima berkas master berisi markup internal (kebocoran data). Kini semua jalur eksternal (editor, `/document`, `/review-changes`, unduhan TTD publik, tautan rilis) membaca **salinan bersih**; markup tamu digabung ke master; master tetap menyimpan seluruh riwayat.
- **Surat pemutusan** tidak masuk review/revisi/persetujuan eksternal: setelah approval internal terakhir langsung **Proses TTD**; membuka review eksternal untuk surat ditolak (409 `TERMINATION_NO_EXTERNAL_REVIEW`). Tampilan menyembunyikan tombol kirim ke pihak kedua dan menampilkan "Lanjutkan ke Proses TTD" untuk surat lama yang tertahan di Disetujui Internal.
- **Perpanjang Kontrak dihapus**: menu, tombol, modal, checkbox perpanjangan otomatis, teks penjelas, dan endpoint `POST /api/contracts/:id/renew`. Field `renewedFromId` / `isAutoRenew` dibiarkan di data (ditandai *deprecated*) agar riwayat kontrak lama tetap terbaca; `isAutoRenew` tidak bisa diaktifkan lagi.
- **Perbandingan berbasis narasi** (`src/narrative-compare.ts`, `POST /api/compare/narrative`): narasi dipasangkan menurut kemiripan isi (nomor pasal hanya pendukung). Status *tetap / pindah / diubah / baru / dihapus*, diff kata, kolom **Implikasi** (aturan otomatis + catatan AI opsional, berlabel informatif — bukan nasihat hukum). Bisa membandingkan dengan berkas `.docx` unggahan (tidak disimpan). Menggantikan Matriks Sandingan lama yang mencocokkan berdasarkan judul/posisi.
- **Tracklog** (`tracklog.ts`, tabel `tracklog_entries`, `GET /api/contracts/:id/tracklog`, khusus internal): riwayat perubahan *append-only* terpisah dari markup editor — id unik, teks sebelum/sesudah, pengguna, waktu, versi, bagian, paragraf, konteks. Dicatat dari simpan editor Word, penggabungan revisi eksternal, edit pasal, terima/tolak usulan, terjemahan, dan ganti bahasa dokumen (markup lama disalin dulu sebelum "terima semua"). Tidak pernah dihapus oleh terjemahan/ganti versi.
  - Panel Tracklog: klik entri → dokumen template: pasal digulir & teks disorot; dokumen Word: plugin sistem baru `onlyoffice-plugin/tracklog-nav` memilih teks di editor (fallback paragraf). Garis putus-putus + panah menunjuk sumber → tujuan.

### Keterbatasan yang diketahui
- Di editor Word, "sorot" = **seleksi** teks (memberi warna lewat API akan tercatat sebagai perubahan format di dokumen hukum). Editor berada di iframe lintas asal, jadi garis penunjuk hanya mengarah ke area editor, bukan tepat ke kata.
- Fungsi `Search` / `GetAllParagraphs` pada API plugin bergantung versi Document Server; bila tidak ada, plugin jatuh ke paragraf.
- Document Server menyimpan berkas setelah editor ditutup (atau force-save), sehingga perubahan di Word baru terhitung "konten" setelah tersimpan — sebelum itu ditahan lewat status *editor belum tersimpan*.
- Penggabungan markup eksternal yang belum didukung (perubahan format, struktur tabel) tetap masuk `externalUnmerged` untuk digabung manual (lihat #32).

### Data & migrasi
- Tabel baru `tracklog_entries` dibuat otomatis (`CREATE TABLE IF NOT EXISTS`) saat server mulai; tidak menyentuh tabel lain.
- Field opsional baru: kontrak `externalBaseline`, `reviewEditorPending`; langkah approval `baseline`, `scope`, `approvedSnapshot`, `carriedOver`. Data lama tetap valid: approval lama tanpa snapshot dianggap perlu ditinjau ulang (aman).
- Markup yang sudah ada di dokumen sebelum rilis ini disalin ke Tracklog saat panel pertama kali dibuka.
- Uji: `npx tsx scripts/content-baseline-test.ts`, `scripts/tracklog-test.ts`, `scripts/narrative-compare-test.ts`, `scripts/review-isolation-test.ts`; uji integrasi API (Postgres uji terpisah, dihapus & dibuat ulang): `bash scripts/integration/run-it.sh`.

## [Unreleased #33] — Aturan sesi review dipasang di server & tampilan (Setujui dikunci bila ada markup)

### Ringkasan
- Reviewer **internal** (Review Internal & Review Final) dan **eksternal** hanya bisa **Setujui / Setuju-OK** bila pada **sesi review yang sedang berjalan** ia tidak menambah komentar/balasan, mengedit atau menghapus komentar, membuat usulan coret/ganti, maupun Track Changes di berkas Word. Ada satu saja → Setujui ditolak server (**409**, `code: "REVIEW_ACTIVITY_DETECTED"`) dan tombolnya nonaktif di tampilan; **Minta/Ajukan Revisi tetap bisa**. Hanya membuka/membaca dokumen **bukan** aktivitas.
- **Sesi** = satu putaran review. Internal: mulai saat dokumen diajukan (giliran langkah pertama). Eksternal: mulai saat ronde dibuka. Pengajuan ulang / ronde baru = sesi baru. Aktivitas dihitung **per reviewer**.
- Markup yang dibatalkan sendiri (mis. komentar dihapus) **tetap mengunci** — jejaknya tercatat, jadi aturan tidak bisa dilewati dengan "tambah lalu hapus".
- Server: `POST /api/contracts/:id/approval-decision` dan `POST /api/external-review/:token/approve` memeriksa aktivitas sebelum menyetujui. Endpoint baru: `GET /api/contracts/:id/review-session`, `POST /api/contracts/:id/review-session/activity`, `GET /api/external-review/:token/review-session`, `POST /api/external-review/:token/review-session/activity`.
- Komentar yang diubah/dihapus kini meninggalkan jejak audit (**Edit Comment** berisi isi sebelum & sesudah, **Delete Comment** berisi isi yang dihapus); berkas tinjauan yang tersimpan dengan perubahan baru dicatat per penulis (**Review Changes Saved**), dengan penjaga editor lama (token `iat` harus setelah sesi mulai).
- Pemeriksaan hanya **membaca** komentar & jejak audit; tidak ada riwayat yang dihapus/diubah. Bila pemeriksaan gagal secara teknis, persetujuan **tidak** diblokir (dicatat di log).
- Tampilan: hook `src/review-activity.ts` (segar tiap 10 dtk & saat komentar berubah). Tombol Setujui internal (panel samping & toolbar) dan tombol Setuju/OK halaman eksternal nonaktif + keterangan aktivitas yang terdeteksi.
- Tidak ada perubahan skema data & tidak perlu migrasi. Uji: `npx tsx scripts/review-session-test.ts`.

## [Unreleased #32] — Pemisahan markup internal ↔ eksternal (satu master, riwayat utuh)

### Ringkasan
- **Master file** = berkas dokumen utama di server. Menyimpan SEMUA markup (Track Changes + komentar) internal dan eksternal dari awal sampai akhir. Hanya dibuka tim internal; pihak eksternal **tidak pernah** menerimanya.
- **Salinan eksternal** dibuat otomatis per ronde (`review-isolation.ts › buildExternalCopy`): semua perubahan diterima, komentar dibuang, dan bagian berkas yang menyimpan komentar/daftar penulis (`comments.xml`, `people.xml`, dst.) dihapus — karena komentar & Track Changes tersimpan DI DALAM `.docx`, menyembunyikannya di layar saja tidak cukup. Dibuat fail-closed: bila masih ada jejak internal, berkas tidak dikirim.
- Tamu eksternal mengerjakan salinan itu (editor ONLYOFFICE, `GET /api/external-review/:token/review-doc/config`, `/document`, `/review-changes` semuanya membaca salinan). Saat berkas tersimpan, markup tamu **digabung ke master** (`mergeExternalMarkup`): sisipan, coretan, komentar, dan paragraf baru, dengan nama pengubah "(Pihak Eksternal)". Markup internal di master tidak disentuh.
- Penggabungan **divalidasi**: "terima semua" hasil gabungan harus sama dengan berkas tamu, tampilan "Original" harus sama dengan master, dan markup internal tidak boleh berkurang. Bila gagal atau ada perubahan yang belum didukung (perubahan format, struktur tabel, paragraf dipecah/digabung, markup di header/footer), **master tidak diubah**; berkas tamu disimpan utuh di `contract.externalUnmerged`, tercatat di audit, dan Legal diberi notifikasi untuk menggabung manual.
- **Gerbang kirim**: membuka ronde review eksternal ditolak (409, `OPEN_INTERNAL_REVIEW`) selama masih ada komentar/usulan internal yang belum diselesaikan.
- **Master dikunci selama Review Eksternal**: simpan dari editor internal ditolak sampai ronde selesai (kalau tidak, perubahan internal tertimpa saat markup eksternal digabung).

### Data & migrasi
- Field baru opsional pada kontrak: `externalReviewCopy` ({ round, masterVersion, masterFile, baselineFile, workFile }) dan `externalUnmerged`. Tidak perlu migrasi.
- Kontrak yang SUDAH berstatus Review Eksternal saat rilis ini dipasang: salinan dibuat otomatis saat tamu membuka link berikutnya.
- Uji: `npx tsx scripts/review-isolation-test.ts`.

## [Unreleased #31] — Header tabel dibedakan dari isi

- Semua tabel ber-`<thead>` (kecuali `.plain-table`): header kolom kini berlatar biru-ungu pucat, teks aksen tebal 12px, dan garis aksen di bawahnya — terpisah jelas dari baris data (sebelumnya abu pucat nyaris sama dengan baris).

## [Unreleased #30] — Alur kerja Legal ringkas, filter PT, tombol Tidak Berlaku

- Dashboard Legal & Pekerjaan Legal: 12 kartu status diganti **alur kerja ringkas** — 4 fase berurutan (Masuk & siapkan › Review › Tanda tangan › Rilis) dengan panah, hitungan per tahap, tooltip penjelasan, dan klik tahap = filter. Jauh lebih pendek dari grid kartu sebelumnya.
- Dokumen Eksternal: filter PT tidak lagi memakai `tenantId` (salah bandingkan dengan id PT) — kini mencocokkan `companyId`/kode/nama PT, sehingga memilih PT GKM menampilkan dokumennya.
- Tombol "Tidak Berlaku" dihapus dari panel Status & Siklus Kontrak (tersisa Nonaktifkan dan Akhiri Kontrak).

## [Unreleased #29] — Proses pengakhiran kontrak + folder Tidak Aktif

- Tombol Nonaktifkan / Tidak Berlaku / Akhiri Kontrak tidak lagi mengubah status langsung. Klik → form (tanggal efektif, jenis alasan, keterangan) → untuk Tidak Berlaku/Diakhiri dibuat draf surat (.docx) yang disunting di editor ONLYOFFICE → approval Legal/Admin (bisa minta revisi) → ditandai terkirim → status final otomatis pada tanggal efektif (reminder berhenti). Tidak Aktif tanpa surat (langsung terjadwal). Proses bisa dibatalkan; semua langkah masuk Audit Trail.
- Server: endpoint `/api/contracts/:id/termination/*`, penerapan otomatis per jam + saat daftar kontrak dimuat. `PUT /api/contracts/:id` tidak lagi boleh menutup kontrak (harus lewat alur ini).
- Halaman pengakhiran: kartu **Tabel Pengakhiran** muncul tepat di bawah Tabel Addendum; klik Tinjau membuka halaman khusus (ringkasan, tahap, editor surat inline, approval/kirim/batal) seperti membuka addendum.
- Arsip Eksternal: folder ketiga **Tidak Aktif** di level Draft/Aktif (Tidak Aktif, Tidak Berlaku, Diakhiri); folder Aktif kini hanya kontrak yang masih berlaku.

## [Unreleased #28] — Mitra/Operator: input satu per satu dengan data detail

- Master Data → Mitra / Operator: daftar tidak lagi textarea satu-nama-per-baris. Tiap mitra ditambah lewat tombol **Tambah Mitra/Operator** (form seperti Vendor: nama, PIC, WhatsApp, email, NPWP, alamat, rekening, bank, cabang, PPh) dengan Edit/Hapus per baris; tersimpan langsung.
- Detail disimpan di `operatorGroups[].operatorDetails` (kunci = nama mitra); daftar nama `operators` tidak berubah, jadi pilihan form & folder Arsip Eksternal tetap sama. Data lama otomatis tampil dengan "Detail belum diisi".

## [Unreleased #27] — Popup keterangan saat membuka notifikasi rilis

- Klik notifikasi "Kontrak Telah Rilis" (Distribusi/Implementasi) kini membuka popup berisi keterangan dari pengirim (nama, waktu, catatan) dan tombol **Buka Berkas Resmi** (+ "Lihat detail kontrak"), tidak lagi langsung membuka PDF.
- Klik notifikasi tetap tercatat "sudah dibuka" sehingga kontrak otomatis Aktif saat semua penerima membuka.

## [Unreleased #26] — Aturan sesi review: Setujui hanya bila reviewer tidak mengubah apa pun

### Ringkasan
- **Reviewer internal (Review Internal & Review Final) dan pihak eksternal (link review)** hanya bisa **Setujui / Setuju-OK** bila pada **sesi review yang sedang berjalan** ia tidak menambah komentar (termasuk balasan), mengedit/mengubah komentar, menghapus komentar, membuat usulan coret/ganti, maupun Track Changes/komentar di berkas Word. Bila ada satu saja, tombol **Setujui** otomatis nonaktif dan hanya **Minta Revisi / Ajukan Revisi** yang bisa dipakai. Tanpa aktivitas, kedua tombol tetap aktif.
- **Sesi = satu putaran review**: mulai saat pembuat mengajukan ke Review Internal (atau Review Final) / membuka link Review Pihak Kedua ronde itu, selesai saat ada keputusan. Pengajuan ulang = sesi baru, jadi markup lama (sesi/ronde sebelumnya) tidak ikut mengunci. Aktivitas dihitung **per reviewer** (aktivitas reviewer lain tidak mengunci tombol Anda).
- **Divalidasi di server**: `POST /api/contracts/:id/approval-decision` (approved) dan `POST /api/external-review/:token/approve` menolak dengan **409** (`code: "REVIEW_ACTIVITY_DETECTED"`). Menghapus/membatalkan sendiri tidak membuka kunci kembali (riwayat tetap tercatat).
- **Minta Revisi** tidak lagi mewajibkan catatan/komentar terpisah bila reviewer sudah punya aktivitas di sesi ini (mis. hanya mengubah berkas Word dengan Track Changes).
- Tombol berubah otomatis: langsung saat editor Word melaporkan perubahan, setelah komentar dikirim, dan dicek berkala (10 dtk).
- **Perubahan yang masih terbuka di editor Word**: Document Server baru mengirim berkas ke server setelah editor ditutup, jadi perubahan reviewer tidak terlihat dari berkas selama editor terbuka. Editor kini melaporkan perubahan pertama lewat `POST /api/contracts/:id/review-session/activity` (internal) dan `POST /api/external-review/:token/review-session/activity` (eksternal, dijaga token); server mencatat penanda audit **Review Editor Activity** (satu per sesi per reviewer) sehingga Setujui langsung ditolak server. Audit **Review Track Changes** (berkas tinjauan tersimpan, apa pun isinya) sengaja **tidak** dihitung sebagai aktivitas sesi: Document Server menyimpan berkas setelah editor ditutup (bisa tertunda), sehingga perubahan ronde lama bisa tercatat tersimpan di ronde baru.
- **Tanggal di dalam berkas Word (w:date) tidak dipakai** untuk menilai sesi: ONLYOFFICE menulisnya dalam jam lokal pengguna berlabel UTC ("Z"), sehingga dibandingkan dengan jam server meleset sebesar selisih zona waktu (WIB: perubahan ronde lama tampak "baru" dan mengunci Setujui). Sebagai gantinya callback ONLYOFFICE membandingkan **isi** berkas yang baru disimpan dengan berkas sebelumnya (kunci = jenis + penulis + teks + konteks, tanpa tanggal/id) dan mencatat audit **Review Changes Saved** per penulis bila ada perubahan/komentar baru — hanya bila sesi editor itu dibuka (claim `iat`) setelah sesi review dimulai, supaya editor lama yang baru menyimpan di ronde berikutnya tidak dianggap aktivitas ronde ini.
- Saat Setujui dinonaktifkan, UI menampilkan apa yang terdeteksi (mis. "1 komentar/usulan, perubahan di editor Word").

### Riwayat tetap utuh
- Tidak ada komentar, Track Changes, atau jejak audit yang dihapus/di-reset; mekanisme penyimpanan Track Changes tidak berubah. Deteksi hanya **membaca**.
- Dua tambahan jejak audit supaya riwayat komentar tidak hilang: **Edit Comment** (isi sebelum & sesudah) dan **Delete Comment** (isi komentar yang dihapus) — sekaligus menjadi penanda aktivitas sesi.

### Endpoint
- Baru: `GET /api/contracts/:id/review-session` (aktivitas user yang login pada sesi internal berjalan) dan `GET /api/external-review/:token/review-session` (publik, dijaga token). Respons: `{ hasActivity, sessionStart, counts }`.
- Tidak ada perubahan skema data & tidak perlu migrasi. Logika murni di `review-session.ts`. Uji: `npx tsx scripts/review-session-test.ts`.

### Catatan
- Track Changes di berkas Word dikenali dari nama pengubah + `w:date`. Internal: nama user yang login; eksternal: nama berakhiran "(Pihak Eksternal)". Tanggal tanpa zona waktu dianggap UTC; tanggal tak terbaca dianggap bagian sesi (lebih aman mewajibkan revisi). Jam perangkat reviewer yang melenceng jauh dari server bisa menggeser batas sesi.
- Cakupan: dokumen kontrak. Review dokumen DCS tidak diubah.

## [Unreleased #25] — TTD Digital Pihak Pertama (opsional per dokumen)

### Ringkasan
- **Super Admin mengatur tanda tangan perusahaan** di Konfigurasi › Kelola Perusahaan (tombol **TTD Digital** di tiap baris perusahaan). Dua cara: **Unggah Foto** (foto tanda tangan di kertas → latar kertas dihapus otomatis, tepi meja/bayangan dibuang, dipotong rapat) atau **Gambar Langsung** (kotak putih seperti kertas, digores dengan mouse/jari/stylus; tombol **Hapus** untuk mengulang dan **Simpan**). Yang tersimpan satu PNG transparan per perusahaan; menyimpan lagi menggantikan yang lama, ada tombol hapus.
- **Tombol "TTD Digital: Nyala/Mati"** di toolbar dokumen (sebelah Format TTD), **mati secara bawaan** dan tersembunyi untuk dokumen model Upload. Mati = kolom TTD kosong persis seperti sebelumnya.
- Nyala = gambar tanda tangan otomatis rapi di kolom **Pihak Pertama** pada preview & PDF untuk SEMUA Format TTD: **1 Rangkap** (di dalam kotak TTD yang sudah ada, tinggi blok tidak berubah), **2 Rangkap + Meterai** (tiap rangkap; di rangkap 1 diletakkan di SEBELAH kotak meterai, tidak bertumpuk), dan **TTD Kolom Paraf** (gambar yang sama dikecilkan pas ke kotak paraf Pihak Pertama di setiap halaman).
- **Alur tidak berubah**: tetap **export dulu, lalu unggah bukti TTD** (Arsip), dengan atau tanpa TTD Digital. Ini hanya gambar tanda tangan, **bukan tanda tangan elektronik tersertifikasi** — berkas resmi yang mengikat tetap salinan bertanda tangan yang diunggah.

### Izin
- Tidak ada izin baru dan matriks Hak Akses tidak berubah. Mengubah tombol per dokumen = preferensi tampilan seperti Format TTD (`contract.edit`, boleh di status apa pun). Menyimpan/menghapus tanda tangan perusahaan khusus `super_admin`.

### Data / Endpoint
- `Contract.useDigitalSignature` (opsional, kosong = false). Tersimpan lewat `PUT /api/contracts/:id` seperti `showLetterhead`.
- Tanda tangan perusahaan disimpan di `settingsByTenant[tid].ttdDigital` (data URL PNG). `GET /api/settings` hanya mengirim info ringkas (`ttdDigital: { configured, source, updatedAt, updatedByName }`) — gambar TIDAK ikut, dan `PUT /api/settings` mengabaikan kunci ini sehingga tidak bisa menimpanya.
- Baru: `GET|PUT|DELETE /api/settings/digital-signature` (hanya `super_admin`, `?tenantId=` memilih perusahaan; PUT = multipart `file` PNG ≤ 400 KB, sisi ≤ 2000 px, dicek tanda tangan berkas PNG) dan `GET /api/contracts/:id/digital-signature` (siapa pun yang boleh melihat kontrak itu). `GET /api/tenants` menambah `ttdDigitalConfigured`.
- Tidak perlu migrasi. Uji pengolah gambar: `npx tsx scripts/signature-image-test.ts`.

## [Unreleased #24] — Badan Hukum di formulir publik & tabel, label tombol "Dokumen"

### Ringkasan
- **Formulir publik** (link pemberi pekerjaan): kolom wajib **Badan Hukum / Entitas Perusahaan** di paling atas, pilihan sama dengan form Staff Legal (perusahaan aktif di Kelola Perusahaan).
- **Pekerjaan Legal**: kolom **Badan Hukum** di tabel Pekerjaan Masuk & Daftar Pekerjaan Legal (kode singkat "PT TBK", nama lengkap di tooltip; pekerjaan lama tanpa badan hukum tampil "—"). Pencarian juga mencakup badan hukum.
- Tombol **"Request kontrak baru"** (Dashboard) → **"Request dokumen baru"**; tombol **"Buka Kontrak"** (Detail Pekerjaan Legal) → **"Buka Dokumen"**. Fungsinya tidak berubah.

### Endpoint
- `GET /api/legal-form/:token` menyertakan `companies` (id, nama, kode). `POST /api/legal-form/:token/submit` mewajibkan `companyId` perusahaan aktif → 400 bila kosong.

## [Unreleased #23] — Metode pembuatan dokumen & Badan Hukum di Input Pekerjaan

### Ringkasan
- Wizard Buat Kontrak › Metode Pembuatan: **"Buat Dokumen di Sistem"** (dulu "Buat dari Template (Pasal Otomatis)") — drafting langsung di sistem memakai template atau menyusun sendiri; **"Upload Dokumen yang Sudah Ada"** (dulu "Upload Dokumen (Hardcopy / Softcopy)") — dokumen yang sudah dibuat/di-drafting sendiri (mis. di Microsoft Word) lalu diunggah untuk melanjutkan proses Legal. Keterangan di bawahnya disesuaikan. Fungsinya tidak berubah.
- Form **Input Pekerjaan oleh Staff Legal**: kolom wajib baru **Badan Hukum / Entitas Perusahaan** di paling atas ("Pilih badan hukum..."), pilihan diambil dari daftar perusahaan (Kelola Perusahaan) — sama dengan dropdown Perusahaan (PT) di form kontrak, ditampilkan "Nama PT (PT KODE)". Badan hukum tampil di Detail Pekerjaan & timeline, dan otomatis terisi sebagai Perusahaan (PT) saat klik **Mulai Kerjakan**. Form Permintaan Kontrak divisi & formulir publik tidak berubah.

### Data / Endpoint
- `LegalJob.companyId`, `.companyName`, `.companyCode` (opsional; pekerjaan lama tidak terpengaruh). `POST /api/legal-jobs` (input Staff Legal) mewajibkan `companyId` perusahaan aktif → 400 bila kosong.

## [Unreleased #22] — Link Dokumen di Pekerjaan Legal & tombol "Mulai Kerjakan"

### Ringkasan
- Kolom **Link Dokumen** (opsional) di bawah Upload Dokumen pada: formulir publik untuk PIC, form Input Staff Legal, dan form Permintaan Kontrak divisi. Bisa diisi bersama atau tanpa unggah berkas (mis. link Google Drive / Canva). Di Detail Pekerjaan › Dokumen ada kolom "Tambah Link". Link tampil dengan ikon tautan dan dibuka langsung di tab baru.
- Tombol **"Buat Kontrak Eksternal"** di Detail Pekerjaan Legal diganti menjadi **"Mulai Kerjakan"** (pekerjaan Legal tidak hanya kontrak, juga surat konfirmasi & dokumen lain). Fungsinya tetap sama.

### Data / Endpoint
- `LegalJobDocument.linkUrl` (opsional). `POST /api/legal-jobs`, `POST /api/legal-form/:token/submit`, dan `POST /api/legal-jobs/:id/documents` menerima `documentLink` (hanya http/https). Tidak perlu migrasi.

## [Unreleased #21] — Alur 12 status pekerjaan legal, Arsip → Distribusi → Aktif, pencarian & notifikasi

### Ringkasan
- **Satu alur status di seluruh sistem** (`src/workflow.ts`, dipakai server & frontend): Pekerjaan Masuk → Belum Diproses → Draft → Review Internal → **Review Pihak Kedua** (dulu "Review Eksternal") → Revisi/Negosiasi → Finalisasi → Proses TTD → Dokumen Kembali → **Arsip** → **Distribusi/Implementasi** → **Aktif**. Label, urutan, badge, filter, dan grafik sama di Dashboard Legal, Pekerjaan Legal, Kontrak Eksternal, detail kontrak, dan pencarian. Status antara dipetakan: Disetujui Internal → Review Pihak Kedua; Revisi Internal/Eksternal → Revisi/Negosiasi; Review Final Internal → Finalisasi; Disetujui Penuh → Proses TTD.
- **Unggah TTD basah tidak lagi langsung Aktif** → status **Arsip**. "Umumkan Rilis untuk Internal" → **Distribusi/Implementasi**. Kontrak otomatis **Aktif** begitu SEMUA penerima pengumuman membuka (mengklik) notifikasinya; pengumum mendapat notifikasi "Kontrak Aktif". Kartu Pengumuman Rilis menampilkan siapa yang sudah/belum membuka.
- **Masa berlaku dipantau sejak Arsip**: pengingat "akan berakhir", kedaluwarsa otomatis → Tidak Aktif, monitoring Dashboard Legal, watermark CONTROLLED, perpanjangan & addendum berlaku untuk Arsip, Distribusi/Implementasi, dan Aktif (`isInForce`).
- Status lama **"Diarsipkan" (Archived) kini berlabel "Tidak Berlaku"** (tombol "Arsipkan" → "Tidak Berlaku") supaya tidak tertukar dengan Arsip yang baru.
- **Dashboard Legal**: 12 kartu status sesuai alur; angkanya dihitung dari status asli (pekerjaan yang sudah punya kontrak mengikuti status kontraknya — sebelumnya memakai status pekerjaan yang berhenti di "draft"). Grafik 12 batang; kotak "Aktif" di panel masa berlaku menjadi "Berlaku".
- **Pencarian**: kotak cari atas kini juga menampilkan Pekerjaan Legal (judul, mitra, jenis, nomor kontrak, status) dan kontrak bisa dicari lewat nama mitra, jenis, nomor, status/tahap (mis. "arsip", "review pihak kedua"); halaman Pekerjaan Legal punya kotak cari sendiri. Beberapa kata dicocokkan sekaligus.
- **Notifikasi**: status baca kini per orang; klik notifikasi membuka pekerjaan atau kontrak terkait di aplikasi. Baru: pengingat **deadline** Pekerjaan Legal (≤ 3 hari / terlewat, sekali sehari ke Legal/Admin + peminta), "Dokumen Kembali", "Kontrak Masuk Arsip", "Kontrak Aktif"; "Kontrak Disetujui Penuh" menjadi "Proses TTD: Kontrak Siap Ditandatangani".

### Endpoint baru / berubah
- `POST /api/notifications/:id/open` — tandai dibuka oleh user ini; untuk pengumuman rilis internal mencatat `openedBy` dan menaikkan kontrak Distribusi → Aktif bila semua penerima sudah membuka.
- `GET /api/notifications` mengembalikan `read` per user; `POST /api/notifications/read-all` menandai terbaca hanya untuk user tsb (tidak dihitung "membuka" pengumuman rilis).
- `POST /api/contracts/:id/activate` → status `Arsip`. `POST /api/contracts/:id/announce-release` → status `Distribusi` (boleh sejak Arsip).
- `GET /api/legal-jobs` & detail menyertakan `stage`; `GET /api/legal-dashboard` menghitung per tahap.

### Data / Migrasi
- `ContractStatus` baru: `Arsip`, `Distribusi`. `ReleaseAnnouncement.openedBy`, `.notificationId`; `SystemNotification.readBy`, `.legalJobId`, `.releaseAnnouncementId` — semuanya opsional.
- Tidak perlu migrasi. Kontrak yang sudah Aktif tetap Aktif. Pengumuman lama (tanpa `openedBy`) dianggap sudah dibuka. Notifikasi lama memakai status `read` lama sampai dibuka lagi.


## [Unreleased #20] — Preview dokumen template bergaya Word (per halaman A4)

### Ringkasan
- **Preview & Mode Edit kini tampil per lembar A4** seperti Microsoft Word: lembar putih tersusun ke bawah dengan margin dari Konfigurasi › Margin Halaman Kontrak, nomor halaman ("Halaman X dari Y") di kaki tiap lembar, dan tabel paraf di kaki tiap lembar untuk format TTD Kolom Paraf. Bila satu halaman penuh, isi otomatis pindah ke halaman berikutnya.
- **Layar = hasil Export PDF.** Export PDF tidak lagi menata ulang/memotong halaman sendiri — ia memotret lembar-lembar yang sama persis dengan yang tampil di preview (jumlah halaman, posisi potongan, nomor halaman, paraf). PDF tetap berupa gambar seperti sebelumnya.
- **Aturan pindah halaman** (`src/paper-pagination.ts`): dipotong per paragraf/butir (pasal panjang boleh bersambung ke halaman berikutnya, halaman terisi penuh); judul pasal tidak pernah tertinggal sendirian di dasar halaman; satu blok yang lebih tinggi dari satu halaman tidak dipotong (lembarnya dipanjangkan, saat export diperkecil agar muat) sehingga tidak ada teks yang hilang.
- **Mode Edit** juga per halaman; penyusunan ulang halaman berjalan ±0,4 detik setelah berhenti mengetik supaya kursor tidak meloncat. Penanda internal paginasi dibersihkan sebelum isi disimpan.
- **2 Rangkap + Meterai** kini juga terlihat di preview (dulu hanya muncul di PDF): rangkap ke-2 dst mulai di halaman baru dan mengulang utuh pasal yang bersambung ke halaman TTD.
- Elemen khusus layar dibuat tidak memakan tempat supaya tata letak identik dengan PDF: tombol Komentar / Sorot / Usulkan Coret melayang di atas pasal, penanda jumlah komentar pindah ke margin kanan, banner info (template berubah, belum ada pasal, terjemahan) pindah ke atas lembar, tombol "Tambah Kolom TTD / Pihak" pindah ke bawah lembar. Variabel kosong tampil sebagai `[NamaVariabel]` bersorot kuning (klik untuk Quick-Fix) — teks & lebarnya sama dengan di PDF.
- Lembar dirender selebar 210 mm asli lalu hanya diperkecil secara visual agar muat di panel, sehingga pemenggalan baris sama di semua ukuran layar.

### Catatan
- Tampilan preview kini selalu kertas putih (juga di mode gelap), sama dengan hasil cetak.
- Jarak antarbagian di layar mengikuti jarak versi cetak (sedikit lebih rapat dari preview lama).
- Mode Edit menampilkan kontrol edit (label narasi, kotak judul pasal, tombol tambah pasal), jadi jumlah halamannya bisa sedikit berbeda dari preview; preview (Mode Edit mati) adalah yang identik dengan PDF.


## [Unreleased #19] — Format TTD: 1 Rangkap / 2 Rangkap + Meterai / TTD Kolom Paraf

### Ringkasan
- Tombol **"Meterai: Nyala/Mati"** di preview dokumen template diganti satu tombol **"Format TTD"** dengan tiga pilihan (panel pilihan muncul di bawah toolbar):
  - **1 Rangkap** — kolom TTD sebaris, dicetak sekali tanpa meterai (sama dengan "Meterai: Mati" lama).
  - **2 Rangkap + Meterai** — halaman TTD dicetak per rangkap asli, kotak Meterai Rp10.000 bergantian di sisi tiap pihak (sama dengan "Meterai: Nyala" lama).
  - **TTD Kolom Paraf** (baru, seperti footer dokumen PKS) — tabel **"Paraf Pihak Pertama | Paraf Pihak Kedua"** di kaki **setiap halaman** PDF, sejajar "Halaman X dari Y". Blok TTD sebaris tidak dicetak, jadi tempat TTD tidak double. Di preview layar tabel paraf ditampilkan di akhir dokumen sebagai pratinjau. Dilewati otomatis bila margin bawah < ±23 mm; bila pihak > 2, nomor halaman dipindah ke kiri.
- **Nomor halaman** ("Halaman X dari Y") kini selalu dicetak di PDF hasil Export/Kirim PDF untuk semua format TTD, termasuk dokumen 1 halaman.

### Data
- `Contract.signatureFormat` (`"satu_rangkap" | "dua_rangkap" | "kolom_paraf"`) — opsional, preferensi tampilan: boleh diubah di status apa pun (seperti Kop Surat). `showMeteraiPlaceholder` tetap disimpan & disinkronkan (`true` hanya untuk `dua_rangkap`).

### Migrasi
- Tidak perlu migrasi. Kontrak lama tanpa `signatureFormat` dibaca dari `showMeteraiPlaceholder` (lihat `getSignatureFormat` di `src/types.ts`), jadi tampilannya tidak berubah.

## [Unreleased #18] — Peran baru, batas per divisi & Permintaan Kontrak

### Ringkasan
- Peran baru: **IT/System, Admin (per PT), Legal, Manajemen, Marketing, Business Partnership, Account Executive, Operasional, HR/GA** (+ Super Admin). Aturan tunggal di `src/roles.ts`, dipakai server & frontend.
- **Lihat dokumen**: Legal/Admin/Manajemen semua; divisi bisnis hanya dokumen divisinya (`requestingDivision`); HR/GA hanya kontrak karyawan; IT/System semua kecuali kontrak karyawan. Pembuat, pengaju & approver selalu bisa melihat dokumennya. Kontrak di luar jangkauan = 404. Audit & notifikasi ikut disaring.
- **Permintaan Kontrak**: divisi bisnis mengajukan lewat menu "Permintaan Kontrak" → masuk "Pekerjaan Masuk" Legal → Legal setujui (prioritas) & buat kontrak → kontrak otomatis ditandai divisi peminta. Peminta dapat notifikasi saat disetujui/ditolak.
- **Buat/ajukan kontrak**: Legal & Admin; HR/GA khusus kontrak karyawan. IT/System tidak punya hak bisnis tapi bisa kelola pengguna, Hak Akses & pengaturan. HR/GA bisa mengubah Kategori Kontrak Karyawan.
- Klasifikasi Arsip: Legal/Admin bisa menandai **Divisi Peminta** untuk dokumen lama.
- Menu default per peran (bisa diubah di Konfigurasi › Hak Akses).

### Migrasi
- Peran `manager` otomatis jadi `manajemen`. Peran `staff` lama tetap, hanya bisa melihat sampai diatur ulang di Kelola Pengguna.
- Dokumen lama tanpa divisi hanya terlihat Legal/Admin/Manajemen/Super Admin (dan orang yang terlibat).

## [Unreleased #17] — Terima usulan di semua teks & peran saat revisi

### Ringkasan
- **Terima** usulan coret/ganti kini bisa di semua teks dokumen template: Narasi Pembuka (sebelumnya selalu gagal "Pasal untuk usulan ini tidak ditemukan"), teks yang berasal dari `{{variabel}}` (variabel di bagian itu dibekukan jadi teks), dan kalimat yang terpotong format tebal/miring (dengan konfirmasi; format bagian itu jadi teks biasa). Narasi pembuka yang diubah tersimpan sebagai narasi pembuka khusus kontrak.
- Saat **Revisi**, hanya pembuat/pengaju dokumen (dan admin) yang melihat tombol Terima/Tolak dan **Ajukan Ulang ke Review Internal**. Peninjau yang meminta revisi melihat "Menunggu revisi oleh …" dan tetap bisa berkomentar/membalas.

### Endpoint berubah
- `PUT /api/contracts/:id/comments/:cid` (`status`) dan `POST /api/contracts/:id/submit-review` saat revisi: 403 bila bukan pengaju/pembuat dokumen atau admin.
- `POST /api/contracts` menyimpan `createdById` / `createdByName`.

## [Unreleased #16] — Tampilan login baru & pendaftaran mandiri lewat email

### Ringkasan

- **Layar masuk didesain ulang (Opsi A) mengikuti tema aplikasi**: tampilan penuh satu layar. Panel kiri bergradasi biru → peach dengan tepi bergelombang, berisi sapaan "Selamat datang kembali! / Senang melihat Anda lagi!", tiga fitur (Monitoring Kontrak, Keamanan Berlapis, Arsip Rapi) dan ilustrasi map dokumen (layar lebar); di halaman Daftar/kode OTP panel kiri berganti menjadi 3 langkah pendaftaran yang menyorot tahap saat ini. Panel kanan: ikon bulat + judul di tengah, input berikon, tombol utama bergradasi, pemisah "atau" dan tombol "Daftar dengan kode perusahaan". Panel kiri disembunyikan di HP; tombol ganti mode terang/gelap tetap ada. Halaman Lupa Kata Sandi, Kata Sandi Baru, dan Verifikasi 2FA ikut diseragamkan.
- **Halaman Daftar (Register) — tanpa persetujuan admin**: karyawan mendaftar sendiri dengan **kode pendaftaran** + nama + email kerja + kata sandi + **peran pilihan sendiri** (Staff / Legal / Manager / Viewer — Admin sengaja tidak bisa dipilih). Alurnya:
  1. Daftar → email berisi **kode OTP 6 angka** (berlaku 10 menit, maks. 5 kali salah, kirim ulang tiap 60 detik).
  2. Kode benar → akun **langsung aktif** dan pendaftar **langsung masuk**. Admin perusahaan hanya diberi tahu (notifikasi aplikasi + push "Pengguna Baru Bergabung").
  3. Pendaftar yang belum memasukkan kode tampil di Konfigurasi › Kelola Pengguna › **Belum Verifikasi Email** dengan tombol **Aktifkan** (jalan keluar bila email tidak sampai; tercatat di audit) dan **Hapus**. Pendaftaran yang tidak diverifikasi dihapus otomatis setelah 24 jam.
- **Kode pendaftaran terpisah dari kode perusahaan**: field baru `Tenant.registrationCode`, diatur admin di kotak "Kode pendaftaran karyawan baru" (Kelola Pengguna) — tombol ganti, "Acak", simpan. Tidak mengubah penomoran dokumen. Harus unik antarperusahaan; kode lama langsung tidak berlaku setelah diganti. Belum diatur = memakai kode perusahaan (perilaku awal). Halaman Daftar publik tetap tidak menampilkan daftar PT.
- **Keamanan**: respons pendaftaran selalu sama walau email sudah terdaftar (tidak bisa dipakai mengecek email orang); pendaftaran yang belum diverifikasi tidak bisa ditimpa orang lain (nama/sandi/peran tidak ikut diganti saat daftar ulang); OTP disimpan sebagai hash SHA-256 yang diikat ke id user dan dibandingkan dengan `timingSafeEqual`; status "belum verifikasi" baru diungkap setelah kata sandi benar; rate limit khusus pendaftaran (20/jam per IP). Pendaftar belum terverifikasi tetap `active: false`, jadi tidak muncul sebagai approver, penerima notifikasi, kolom TTD DCS, atau distribusi DCS.
- **Dashboard › kartu "Info Kontrak" = kontrak terbaru**: kotak kiri menampilkan SATU kontrak yang paling baru dibuat (status, judul, nomor, para pihak, tanggal dibuat); kotak kanan "Kontrak Terbaru" berisi 4 kontrak terbaru berikutnya (judul, status, tanggal); "Lihat semua" membuka modal berisi semua kontrak urut dari yang paling baru dengan kolom pencarian. Bar "% Kontrak Aktif · segera berakhir · Perpanjang" dihapus (sudah ada di kartu Status Kontrak & Peringatan Kadaluwarsa).
- **Template email** diganti ke palet aplikasi (putih/biru/peach) + tautan cadangan bila tombol tidak bisa diklik.
- **Tinggi layar masuk mengikuti zoom UI global** (`--ui-zoom`): di layar < 1517px aplikasi memakai `zoom`, sehingga `100vh` mentah hanya mengisi ±90% tinggi layar. Kini dikoreksi lewat `.auth-screen`.
- **Login**: email di-trim & alasan gagal login (`email_not_found` / `wrong_password`) dicatat di log server (pengguna tetap melihat pesan generik) — memudahkan melacak "sudah daftar tapi tidak bisa masuk".

### Endpoint baru / berubah

- `POST /api/auth/register` (`{ registrationCode, name, email, password, role }`), `POST /api/auth/verify-otp` (`{ email, code }` → akun aktif + cookie sesi), `POST /api/auth/resend-verification` (`{ email }`, jeda 60 detik → `429` + `retryAfter`) — publik.
- `POST /api/users/:id/approve-registration` (aktifkan manual pendaftar yang belum verifikasi), `POST /api/users/:id/reject-registration` (hapus pendaftaran) — admin.
- `PUT /api/registration-code` (`{ code }`, super_admin boleh `tenantId`) — admin, ganti kode pendaftaran.
- `POST /api/auth/login` membalas `403` + `code: "EMAIL_UNVERIFIED"` untuk pendaftar yang belum memasukkan kode.
- `GET /api/users` menyertakan pendaftar `registrationStatus: "pending_email"`; frontend menampilkannya terpisah.
- `GET /api/auth/me` dan `GET /api/tenants` menyertakan `registrationCodeEffective`.
- `PUT /api/users/:id` menolak mengubah akun yang belum verifikasi (harus lewat Aktifkan/Hapus).

### Konfigurasi

- **SMTP wajib di produksi** agar pendaftaran aktif (tanpa SMTP, `/api/auth/register` membalas 503). Di lokal/dev tanpa SMTP, kode OTP ditampilkan di layar & ditulis ke log server supaya bisa diuji.
- Pastikan `APP_URL` di-set agar tautan di email memakai domain publik.
- Atur **kode pendaftaran unik** per PT di Kelola Pengguna, dan bagikan hanya ke karyawan — kode ini satu-satunya "kunci masuk" pendaftaran.

### Migrasi

- Otomatis saat server mulai: pendaftar lama berstatus `pending_approval` (alur persetujuan admin sebelumnya) diaktifkan dengan peran yang tercatat.
- Field baru opsional: `User.registrationStatus`, `registeredAt`, `emailVerifiedAt`, `emailOtpHash`, `emailOtpExpiresAt`, `emailOtpAttempts`, `emailOtpSentAt`, `approvedById/Name/At`; `Tenant.registrationCode`. Akun lama tidak terpengaruh.

## [Unreleased #15] — Konfigurasi Kategori Kontrak Karyawan

- Tab Konfigurasi › Dokumen & Template › **Kategori Kontrak (Eksternal & Karyawan)** (dulu "Folder Dokumen") kini berisi dua bagian terpisah: **Kategori Kontrak Eksternal** dan **Kategori Kontrak Karyawan** (tambah / ubah nama / hapus, jumlah kontrak per kategori, tersimpan langsung).
- Kategori karyawan tidak lagi berada di daftar chip "Format Nomor Default & Dropdown".
- Kategori internal "Employment" (kunci template karyawan) disembunyikan dari daftar kategori eksternal.

## [Unreleased #14] — Pisahkan total Kontrak Karyawan (internal) dari Eksternal

### Ringkasan

- **Form Kontrak Karyawan**: PT (pemberi kerja) → Kategori Kontrak (PKWT, PKWTT, Magang / Internship, Harian Lepas, Freelance / Tenaga Ahli Lepas) → Jenis Dokumen karyawan → Divisi (opsional). Tanpa Platform. Semua punya pilihan "Lainnya" (isi manual). Berlaku di wizard (template & upload), Daftarkan Dokumen di Arsip Internal, dan Klasifikasi.
- **Daftar terpisah**: Kategori karyawan = master baru `employmentTypes` (Konfigurasi › Daftar Pilihan › Kategori Kontrak Karyawan). Jenis dokumen dipisah lewat modul di Konfigurasi › Jenis Kontrak (Eksternal / Karyawan) — form eksternal hanya menampilkan jenis Eksternal, form karyawan hanya jenis Karyawan.
- **Arsip Internal** punya dua tab: **Kontrak Karyawan** (PT › Jenis Dokumen › Draft/Aktif, plus Belum Diklasifikasi) dan **Dokumen DCS** (Departemen › Jenis DCS, dokumen yang sudah full sign). Arsip DCS tidak lagi memakai folder kategori kontrak eksternal; pilihan "Folder Arsip Tujuan" di form DCS dihapus.
- Tabel Kontrak Karyawan menampilkan Kategori Kontrak karyawan.

### Data

- Kontrak: field baru `employmentType` (kategori karyawan) & `division`. `category` kontrak karyawan tetap "Employment" (kunci template & klausul).
- `POST /api/contracts/:id/classify` menerima `internal: true` (PT/Kategori/Jenis/Divisi, tanpa platform).

### Migrasi (otomatis, sekali per perusahaan)

- Jenis dokumen yang masih "Keduanya" dibagi: yang kategorinya hanya Employment → Karyawan, sisanya → Eksternal.
- Ditambahkan jenis dokumen karyawan: Surat Penawaran Kerja (OL), Perjanjian Magang (PMG), NDA / Perjanjian Kerahasiaan Karyawan (NDK), Perjanjian Ikatan Dinas (PID), Addendum / Perpanjangan PKWT (APK), Surat Pengangkatan Karyawan Tetap (SPKT), SK Mutasi / Promosi / Rotasi (SKM), Surat Peringatan (SP), Surat Pengunduran Diri (SPD), Surat PHK (PHK), Perjanjian Bersama (PB), Surat Keterangan Kerja (Paklaring) (SKK).
- Kontrak karyawan lama (tanpa PT/Kategori) muncul di "Belum Diklasifikasi" Arsip Internal.

## [Unreleased #13] — Arsip Eksternal per PT › Platform › Jenis Dokumen

### Ringkasan

- **Form berurutan PT → Platform → Kategori → Jenis Dokumen** di Buat Kontrak (mode template & upload), Daftarkan Dokumen Upload, dan Klasifikasi Arsip. Platform mengikuti PT yang dipilih (platform milik PT di Kelola Perusahaan). Keempatnya wajib untuk dokumen eksternal. Form kontrak karyawan TIDAK berubah (tetap form lama).
- **Pilihan "Lainnya" (isi manual)** di Platform, Kategori, dan Jenis: nilai ketikan disimpan apa adanya, otomatis jadi folder arsip dan segmen nomor ({Platform}, {DocTypeCode}). Item master bernama "Lainnya" tidak pernah jadi folder.
- **Arsip Eksternal baru**: PT › Platform › Jenis Dokumen › Draft/Aktif (Kategori tetap diisi di form & tersimpan, tapi bukan level folder). Semua jenis dokumen tampil di setiap platform (walau kosong). Dokumen lama yang belum lengkap klasifikasinya dikumpulkan di "Belum Diklasifikasi" dengan tombol **Klasifikasikan** (nomor dokumen tidak berubah). Arsip Internal tidak berubah.
- **Kode platform di nomor** mengabaikan keterangan dalam kurung: "PP (Program Promosi)" → `PP`.

### Endpoint baru / berubah

- `GET /api/number-companies` kini menyertakan `platforms` per PT.
- `POST /api/contracts`: platform divalidasi terhadap PT terpilih; `platformCustom: true` untuk isian manual "Lainnya".
- `POST /api/contracts/:id/classify` — atur PT/Platform/Kategori/Jenis (filing, status apa pun).

### Migrasi (otomatis, sekali, hanya menambah)

- Kategori: PKS (Perjanjian Kerjasama), Perjanjian Layanan, Perjanjian Integrasi Sistem, Perjanjian Vendor/Pengadaan, Perjanjian Kerahasiaan, Perjanjian Sewa, Perjanjian Promosi.
- Jenis Dokumen: DAK (DAK), CI Surat Konfirmasi (CI), Surat Penawaran (SPN), Surat Pernyataan (SPY), Surat Pemberitahuan (SPB), Surat Teguran (STG), Surat Pengakhiran/Pemutusan (SPP), Berita Acara (BA). PKS/MOU/NDA/Addendum dilewati bila jenis berkode sama sudah ada.
- Platform PT yang namanya cocok: PT Trans Berjaya Khatulistiwa (TBK) dan PT Garuda Kreasi Mahendra (GKM), sesuai daftar platform masing-masing.
- Kategori/jenis lama TIDAK dihapus — hapus manual di Konfigurasi bila tidak dipakai.

## [Unreleased #12] — Dua jalur diskusi, redline & catatan pengantar untuk pihak eksternal

### Ringkasan

- **Mode Tinjau punya dua tab**: "💬 Diskusi Internal" (kamu ↔ approver, tidak pernah terlihat pihak eksternal) dan "🤝 Diskusi dengan Pihak Eksternal" (terlihat kedua pihak). Tab menentukan kartu yang tampil sekaligus visibilitas komentar/balasan baru — toggle 🔒/👁 terpisah dihapus. Tab awal otomatis "Eksternal" saat Review Eksternal / Revisi Eksternal. Ada tombol "Lihat sebagai pihak eksternal".
- **Redline untuk pihak eksternal**: tiap kali dokumen dibuka ke pihak eksternal, isi yang mereka lihat disimpan sebagai snapshot (`externalRounds`). Mulai ronde ke-2, halaman link menampilkan "Perubahan sejak review Anda sebelumnya" — coretan merah/tambahan hijau per pasal — jadi pihak eksternal tahu apa yang berubah (termasuk karena masukan internal) tanpa melihat diskusi internalnya. Dokumen upload menampilkan perubahan nomor versi berkas.
- **Catatan pengantar**: saat "Kirim ke Review Eksternal" ada kolom catatan opsional yang tampil di atas dokumen pada halaman link.

### Migrasi

- Tidak perlu migrasi. Kontrak yang sudah di Review Eksternal sebelum update ini tidak punya snapshot ronde lama, jadi redline baru muncul mulai ronde berikutnya setelah snapshot pertama tersimpan.

## [Unreleased #11] — Review lewat Mode Tinjau, Review Final Internal, komentar internal vs eksternal

### Ringkasan

- **Addendum tidak lagi tampil sebagai baris di tabel utama** (Kontrak Eksternal / Kontrak Karyawan) — hanya di Tabel Addendum milik kontrak induk. Baris induk menampilkan chip "N addendum"; mencari nomor/judul addendum tetap menemukan kontrak induknya.
- **Review internal memakai Mode Tinjau & Komentar**: approver menandai bagian yang perlu diubah (komentar / coret / ganti), lalu **Setujui** atau **Minta Revisi** langsung dari header Mode Tinjau (atau panel status). Komentar & usulan terbuka itulah daftar revisinya (`revisionHistory[].commentIds`); catatan teks kini opsional. Panel revisi menghitung berapa yang belum ditindaklanjuti, dan ada peringatan bila diajukan ulang sebelum tuntas.
- **Review Final Internal** (status baru `FinalReview`): setelah pihak eksternal Setuju/OK, approver acc internal terakhir otomatis diminta konfirmasi dulu sebelum Proses TTD. Minta Revisi di tahap ini → kembali ke awal (Revisi Internal).
- **Fix Terima/Tolak di Mode Tinjau**: dulu tombol Terima mati (disabled & pudar) di luar status Draft, padahal usulan biasanya masuk saat Review. Sekarang tombol selalu bisa diklik; bila belum bisa diterapkan, muncul penjelasan (usulan diterapkan saat tahap revisi). Warna tombol diperjelas.
- **Komentar internal vs eksternal**: tiap komentar punya `visibility` — `internal` (default, hanya tim internal) atau `eksternal` (ikut terlihat pihak eksternal). Header Mode Tinjau punya pilihan 🔒 Internal / 👁 Ke Eksternal untuk komentar baru, filter kartu, dan tombol per kartu untuk membagikan/menyembunyikan. Halaman review eksternal HANYA menerima komentar tamu + komentar internal yang dibagikan (berlabel "Pihak Pertama").

### Migrasi

- Tidak perlu migrasi data. Komentar internal lama (tanpa `visibility`) dianggap internal — sebelumnya ikut terlihat di halaman review eksternal.
- `POST /api/contracts/:id/approval-decision` (rejected) tidak lagi wajib `comment` bila sudah ada komentar internal terbuka.
- `POST /api/contracts/:id/submit-review` juga menerima status `FinalReview` tanpa approver tertunda (memilih approver Review Final manual).

## [Unreleased #10] — Pengumuman Rilis Internal & Eksternal

### Ringkasan

- Kartu **Pengumuman Rilis Kontrak** kini punya dua tombol: **Umumkan Rilis untuk Internal** (alur lama: pilih penerima per nama + keterangan) dan **Umumkan Rilis untuk Eksternal** (baru).
- **Rilis Eksternal** membuat **link publik tanpa login** (`/api/public/release/:token`) yang langsung menampilkan PDF resmi kontrak. Link bisa disalin, atau disalin bersama keterangan sebagai pesan siap tempel (WA/email). Token dipakai ulang (link lama tetap hidup) dan link otomatis tidak berlaku bila kontrak tidak lagi berstatus **Aktif**. Setiap pembukaan link dicatat di Audit Trail.
- Notifikasi **"Kontrak Telah Rilis"** (internal) kini membuka **PDF resmi kontrak** di tab baru saat diklik (field baru `linkUrl` di notifikasi).
- Riwayat pengumuman menampilkan label **Internal / Eksternal** (field baru `audience`; data lama dianggap Internal).
- Logika pengambilan berkas di `/view-pdf` diekstrak ke `loadContractFileForView()` dan dipakai bersama oleh link publik, sehingga dokumen yang dilihat internal & eksternal selalu sama.

### Migrasi

- Tidak perlu migrasi data. Field baru opsional: `Contract.releaseShareToken`, `ReleaseAnnouncement.audience`, `SystemNotification.linkUrl`.
- Pastikan `APP_URL` di-set di produksi agar link eksternal memakai domain publik, bukan `localhost`.

## [Unreleased #9] — Sidebar Eksternal/Internal, alur revisi kontrak, tabel addendum

### Ringkasan

- **Sidebar disusun ulang**: Menu Utama (Dashboard) → **Dokumen Eksternal** (Dashboard Legal, Pekerjaan Legal, **Kontrak Eksternal** — dulu "Monitoring Kontrak", Library Klausul & Template, **Arsip Eksternal**) → **Dokumen Internal** (Kontrak Karyawan, Dokumen DCS, **Arsip Internal**) → Daftar & Pengaturan.
- **Arsip per Folder dipecah dua**: Arsip Eksternal hanya kontrak vendor/mitra; Arsip Internal hanya kontrak karyawan + dokumen DCS full sign. Folder/sub-folder tetap satu master kategori. Hak akses keduanya tetap memakai id menu `arsip`.
- **Alur kontrak baru**: Draft → Review Internal → Disetujui Internal → **Review Eksternal** → Proses TTD → Aktif. Dulu acc internal langsung ke Proses TTD dan review eksternal hanya bisa dibuka saat Draft (bug).
  - Approver kini punya tombol **Minta Revisi** (pengganti "Tolak"): status otomatis **Revisi Internal**; begitu diajukan ulang otomatis kembali **Review Internal**.
  - Pihak eksternal bisa **Ajukan Revisi** dari halaman review (atau staf mencatat "Ada Revisi Eksternal"): status **Revisi Eksternal**, akses tamu **dijeda** (HTTP 423). Hasil revisi wajib lolos Review Internal dulu, baru dibuka lagi ke eksternal lewat **link yang sama**.
  - Tamu klik **Setuju/OK** (atau staf "Disetujui Eksternal") → Proses TTD. Admin/Legal/Manager bisa **Lewati Review Eksternal** dengan alasan (tercatat di audit).
  - Riwayat revisi per kontrak (`revisionHistory`) dan stepper alur di panel Status & Siklus Kontrak.
- **Tabel Addendum** di halaman tinjau kontrak (No., Addendum, Jenis, Dibuat, Mulai, Berakhir, Nilai, Status, Dokumen, Aksi). Tombol **Tinjau** membuka halaman tinjau yang sama untuk addendum; dari addendum ada tombol **Tinjau Kontrak Induk**.

### Endpoint baru / berubah

- `POST /api/contracts/:id/external-review/enable` — hanya untuk status `ApprovedInternal` (membuka ronde → `ReviewEksternal`) atau `ReviewEksternal` (ambil ulang link).
- `POST /api/contracts/:id/external-review/request-revision`, `.../external-review/mark-approved`, `POST /api/contracts/:id/skip-external-review`.
- `POST /api/external-review/:token/request-revision` (publik, berbasis token).

### Migrasi

- Status kontrak baru `ApprovedInternal` & `ReviewEksternal`; field baru `revisionStage`, `revisionHistory`, `externalRoundCount`. Tidak perlu migrasi data.
- Kontrak lama yang sudah disetujui pihak eksternal sebelum matriks (alur lama) tetap langsung ke Proses TTD setelah acc internal.

## [Unreleased #8] — "Edit seperti Word" untuk kontrak hasil Upload PDF

### Ringkasan

- **Tombol baru "Edit seperti Word"** di Document Workspace saat versi aktif berupa PDF (kontrak Draft). PDF diubah menjadi dokumen Word (.docx) sebagai **versi baru**, lalu langsung terbuka di editor Word yang sudah ada: teks otomatis turun baris saat mentok di margin kanan, Enter = paragraf baru, isi di bawahnya ikut bergeser.
- **PDF asli tidak pernah diubah** — tetap di riwayat versi & tercatat sebagai `sourceFile` versi hasil konversi.
- Konversi dilakukan di server **tanpa Python / layanan luar** (`pdf-to-docx.ts`): baris teks dibaca PDFium (yang sudah dipakai editor PDF), digabung jadi paragraf, lalu disusun jadi .docx dengan JSZip (sudah ada di dependensi). Yang dipertahankan: perataan (kiri/tengah/kanan/rata kiri-kanan), indentasi & daftar bernomor, jarak antarparagraf & jarak baris, tebal/miring/warna/ukuran huruf, kotak catatan berwarna, garis pemisah, tabel bergaris, gambar/logo, serta teks berulang di atas/bawah halaman (jadi header/footer, nomor halaman otomatis).
- Editor PDF per baris ("Edit Dokumen") **tetap ada** untuk koreksi kecil tanpa mengubah tata letak.

### Endpoint baru

- `POST /api/contracts/:id/document-versions/pdf-to-docx` — ubah versi aktif (PDF) ke Word sebagai versi baru (`editMethod: "pdf-to-docx"`). `GET .../document-versions` menambah `capabilities.pdfToWord`.

### Batasan

- PDF hasil scan (isinya gambar) ditolak dengan pesan jelas — tidak bisa jadi Word yang bisa diedit.
- Tabel tanpa garis tegak menjadi baris ber-tab; tata letak dua kolom/objek bertumpuk bisa bergeser. Periksa hasil konversi sebelum dipakai.
- Tidak perlu migrasi data & tidak ada dependency baru.

## [Unreleased #7] — Segmen Platform Kerjasama (Asmat / Tiketux) di nomor dokumen kontrak

### Ringkasan

- **Dropdown baru "Kerjasama Platform" (opsional)** di Wizard Kontrak, Langkah 1 — tampil untuk semua kategori, semua jenis dokumen, dan kedua metode (Buat dari Template & Upload Dokumen).
- **Token nomor baru `{Platform}`.** Format default sekarang `{Sequence:3}/{DocTypeCode}/{Platform}/{Codes}/{MonthRoman}/{Year}` → mis. `144/PKS/TIKETUX/IX/2026`. Platform tidak dipilih = segmen hilang otomatis → `144/PKS/IX/2026` (sama seperti sebelumnya).
- **Nomor urut tetap satu urutan** per jenis dokumen per tahun untuk semua platform (Asmat & Tiketux tidak punya urutan terpisah).
- **Daftar platform milik tiap perusahaan, dikelola di Konfigurasi > Kelola Perusahaan** (form Tambah/Edit Perusahaan, field `tenant.platforms`). Wizard hanya menampilkan platform perusahaan yang sedang login; perusahaan tanpa platform tidak melihat dropdown ini. Perusahaan bawaan (`t-01`) otomatis berisi Asmat & Tiketux, perusahaan lain mulai kosong.
- Endpoint baru `GET /api/tenant-platforms`; `POST/PUT /api/tenants` menerima `platforms: string[]`. Nama ditulis lengkap huruf besar di nomor; spasi diganti `-` (mis. "Bus Online" → `BUS-ONLINE`).
- Kontrak menyimpan field baru `platform`. Perpanjangan & Addendum mewarisi platform kontrak sumber/induknya.

### Migrasi

- Tidak perlu migrasi data. Nomor kontrak yang sudah terbit tidak diubah.
- Tenant yang masih memakai format default lama (`{Sequence:3}/{DocTypeCode}/{Codes}/{MonthRoman}/{Year}`) dan format Addendum bawaan lama (`ADD-{Sequence:3}/{Year}`) otomatis di-upgrade ke versi ber-`{Platform}`. Format yang sudah dikustom tenant tidak diubah di Konfigurasi, tetapi saat nomor diterbitkan segmen `{Platform}` otomatis disisipkan setelah kode jenis (`{DocTypeCode}`/`{Prefix}`) bila mask belum memuatnya — jadi platform tetap muncul di semua jenis dokumen.

## [Unreleased #6] — Editor lengkap Document Workspace: edit teks asli PDF, editor Word, dukungan .doc

### Ringkasan

- **PDF: semua teks asli bisa diedit langsung.** Klik teks mana pun di halaman lalu ketik. Server (PDFium WebAssembly, `@embedpdf/pdfium`, MIT — `pdf-text-edit.ts`) mengubah objek teks di dalam PDF itu sendiri: font asli dipakai bila huruf barunya tersedia di font tertanam, kalau tidak dipakai font standar PDF yang paling mirip (serif/sans/mono, tebal/miring, ukuran & warna sama). Objek sesudahnya di baris yang sama digeser; baris rata-tengah tetap di tengah. Hasilnya teks PDF sungguhan (bisa dicari/disalin), bukan gambar/overlay.
- **PDF "Hapus area" = redaksi sungguhan** (teks di area dihapus dari PDF), menggantikan "Tutup" lama yang hanya menutup tampilan. "Tambah teks" tetap ada.
- **Editor Word (.docx) lengkap:** Enter = paragraf baru (gaya paragraf ikut), Shift+Enter = baris baru, Backspace/Delete di tepi paragraf = gabung paragraf, tebal/miring/garis bawah, perataan kiri/tengah/kanan/rata, tambah/hapus baris tabel. Semua ditulis ke XML berkas .docx asli (`src/docx-patch.ts`, urutan elemen sesuai skema OOXML), part lain (header, footer, gambar, style) disalin apa adanya.
- **Word 97-2003 (.doc):** dikonversi ke .docx memakai LibreOffice di server (`office-convert.ts`). Saat kontrak dibuat dari .doc: Versi 0 = .doc asli, Versi 1 = .docx hasil konversi (aktif). Revisi .doc yang diunggah langsung dikonversi (berkas .doc-nya disimpan sbg `sourceFile` & tetap bisa diunduh). Versi .doc lama: dipratinjau via konversi; tombol "Edit Dokumen" membuat versi .docx lalu masuk mode edit.

### Endpoint baru

- `GET /api/contracts/:id/document/pdf-layout?version=` — baris-baris teks PDF (posisi, ukuran, gaya) untuk editor.
- `POST /api/contracts/:id/document-versions/pdf-edit` — `{ baseVersion, comment, edits[{lineId, oldText, newText}], addTexts[], covers[] }` → versi baru.
- `POST /api/contracts/:id/document-versions/convert` — konversi versi aktif .doc → .docx sebagai versi baru.
- `GET /api/contracts/:id/document?as=docx` (pratinjau .doc) & `?source=1` (unduh berkas asli dari versi hasil konversi).
- `GET /api/contracts/:id/document-versions` menambah `capabilities: { docConversion, pdfTextEdit }`.

### Kebutuhan server

- LibreOffice harus terpasang untuk .doc (`deploy/hostinger-vps-setup.sh` sudah memasangnya). Lokasi dicari dari `LIBREOFFICE_PATH`, PATH, lalu lokasi standar Windows/macOS/Linux. Tanpa LibreOffice, .doc tetap tersimpan & bisa diunduh, workspace menampilkan instruksi pemasangan.
- Dependency baru: `@embedpdf/pdfium` (MIT).

### Batasan yang tersisa

- PDF tidak punya aliran paragraf: teks yang jauh lebih panjang tetap satu baris (tidak turun otomatis). Halaman berotasi & teks miring dikunci.
- DOCX: header/footer (kop) belum bisa diedit dari workspace; paragraf berisi field/simbol khusus dikunci.

## [Unreleased #5] — Upload Dokumen sebagai Dokumen Kontrak Utama + Document Workspace

### Masalah

Kontrak hasil **Upload Dokumen** kehilangan layout (kop/header, logo, tabel, footer, page break, area TTD) dan tampil sebagai kumpulan paragraf. Akar masalahnya:

1. Wizard memanggil `/api/master-contracts/extract-text` saat file dipilih — PDF/DOCX diubah jadi teks polos lalu dipaksa ke struktur `preamble + clauses[] + closing` template.
2. Workspace merender kontrak upload dengan preview **template** (kop sistem, narasi, `clauses.map`, TTD sistem); file aslinya tidak pernah ditampilkan.
3. Auto-OCR setelah create mengisi `clauses` lagi bila ekstraksi gagal.
4. Multer `upload` hanya menerima PDF/JPG/PNG sehingga `.docx` diam-diam gagal diunggah dan kontrak lahir tanpa berkas.
5. Pointer file satu-satunya (`masterPdfUrl`) ditimpa bukti TTD saat aktivasi — original tidak terlindungi.

### Perubahan

- **`documentSource: "template" | "upload"`** di `Contract`. Data lama tanpa field ini diturunkan dari `creationMode`, jadi kontrak lama tetap berperilaku sama. `template` → editor template existing (tidak diubah); `upload` → `UploadedDocumentWorkspace`.
- **Original immutable**: `originalDocument` (key, url, nama, mime, format, ukuran, SHA-256) + versi dokumen 0. `currentDocument`/`currentDocumentVersion` menunjuk versi aktif.
- **Versioning**: `ContractVersion` (tabel `versions` yang sama) di-extend dengan `kind: "document"`, `isOriginal`, `file`, `basedOnVersion`, `editMethod`. Penomoran versi isi template tidak ikut menghitung versi dokumen.
- **Document Workspace** (`src/UploadedDocumentWorkspace.tsx`): Preview, Edit, Save (versi baru), Cancel, Download, Unggah Revisi, riwayat versi, lihat versi lama, "Jadikan Versi Aktif".
  - PDF: dirender pdf.js (build legacy) per halaman — identik dengan PDF asli. Edit = anotasi teks & penutup (whiteout) yang dibakar ke salinan via pdf-lib.
  - DOCX: dirender docx-preview (header/logo, tabel, footer, page break). Edit teks in-place; `src/docx-patch.ts` menerapkan diff karakter langsung ke `<w:t>` di `word/document.xml` berkas asli, semua part lain disalin apa adanya — format run/paragraf tetap.
  - DOC lama & gambar: pratinjau gambar / unduh; revisi via "Unggah Revisi".
- Wizard Upload tidak lagi mengekstrak teks/pasal maupun menjalankan auto-OCR; gagal unggah kini menghentikan pembuatan kontrak.
- `/view-pdf`, `export-share`, dan tombol Export untuk kontrak upload memakai berkas versi aktif (non-PDF disajikan dengan mime aslinya).
- Toggle khusus preview template (Kop Surat, Logo, Meterai, bahasa ID/EN, OCR, "Simpan Draft Baru") disembunyikan untuk kontrak upload.

### Endpoint

- `POST /api/master-contracts/upload` — kini menerima PDF, DOCX, DOC, JPG, PNG (isi diverifikasi magic bytes); respons menambah `document` (metadata lengkap). `url` tetap ada untuk alur lama.
- `POST /api/contracts` — `creationMode: "upload"` wajib menyertakan `uploadedDocument` (hasil endpoint di atas); server membaca ulang berkas dari storage untuk hash/ukuran/format. `clauses` diabaikan untuk upload.
- `GET /api/contracts/:id/document-versions` — daftar versi dokumen + versi aktif.
- `GET /api/contracts/:id/document?version=<n|original|current>&download=1` — berkas apa adanya. Unduh mengikuti kebijakan existing (hanya setelah FullyApproved) + watermark bila diaktifkan.
- `POST /api/contracts/:id/document-versions` — multipart `file`, `comment`, `baseVersion` (409 bila versi aktif sudah berubah), `editMethod`. Hanya saat Draft.
- `POST /api/contracts/:id/document-versions/:version/restore` — membuat versi baru yang menunjuk berkas versi lama.

### Batasan tahap awal

- DOCX: belum bisa menambah paragraf/baris tabel baru; header/footer diproteksi. Paragraf yang tidak bisa dipasangkan aman ke XML (mis. berisi simbol/field) dikunci. Perubahan struktur → "Unggah Revisi".
- PDF: "Tutup" hanya menutup tampilan; teks asli di bawahnya tetap ada di berkas. Penghapusan isi permanen → "Unggah Revisi".
- `.doc` (Word 97-2003) tidak dipratinjau di browser (tanpa konversi server).

## [Unreleased #4] — Fitur AI Gemini Baru: Bandingkan Dokumen, Buat Draft AI, Copilot Multi-Turn

### Ringkasan

Tiga penambahan/peningkatan fitur AI (Gemini Flash), plus satu perbaikan lintas semua endpoint AI sekaligus:

1. **Bandingkan Dokumen (AI)** — baru. Membandingkan dua dokumen bebas (bukan cuma riwayat versi internal) pasal-per-pasal, menilai pihak mana yang diuntungkan tiap perbedaan, dan memberi rekomendasi negosiasi.
2. **Buat Draft Kontrak dengan AI** — baru. Menyusun draft kontrak lengkap (judul, pasal-pasal, variabel, risk flags) dari deskripsi kebutuhan bisnis berbahasa natural, dalam Bahasa Indonesia atau Inggris, langsung bisa dimuat ke form Buat Kontrak.
3. **AI Legal Copilot** — ditingkatkan jadi chat agent sungguhan. Sebelumnya tiap pertanyaan dikirim terpisah tanpa konteks percakapan sebelumnya (riwayat cuma tampil di UI, tidak pernah dikirim ke model) — sekarang riwayat 10 giliran terakhir dikirim sebagai `contents` multi-turn beneran, jadi pertanyaan lanjutan ("jelaskan lebih detail soal itu") benar-benar dijawab dengan mengingat konteks sebelumnya.
4. **Perbaikan lintas semua endpoint `/api/ai/*`**: sebelumnya kalau `GEMINI_API_KEY` belum dikonfigurasi, tiap endpoint AI (10+ endpoint lama: analyze-risk, compliance-check, translate-legal, dst) gagal dengan error 500 generik dari SDK Gemini yang membingungkan. Sekarang ada middleware terpusat yang mengecek konfigurasi SEBELUM masuk ke handler manapun — semua endpoint AI (lama maupun baru) langsung menjawab 503 dengan pesan jelas "GEMINI_API_KEY belum dikonfigurasi" begitu ada permintaan, konsisten dengan pola *honest degradation* yang sudah dipakai di SMTP/Push/Storage.

Fitur risk analysis, translate dokumen (ID↔EN), dan review/audit dokumen tunggal SUDAH ada sebelumnya di sistem — tidak dibangun ulang, hanya ikut kena perbaikan poin 4 di atas.

### Endpoint baru

- `POST /api/ai/compare-documents` — `{ documentA, documentB, labelA?, labelB? }` → perbedaan substantif, klausul unik tiap dokumen, poin negosiasi, rekomendasi.
- `POST /api/ai/generate-contract-draft` — `{ prompt, category?, language? }` (`language`: `"id"` default atau `"en"`) → judul, pasal-pasal lengkap siap pakai, daftar variabel `{{Placeholder}}`, dan risk flags per pasal.

### Endpoint yang berubah

- `POST /api/ai/copilot` — sekarang menerima `history: {q, a}[]` (opsional) selain `question`/`context`, dan menggunakan `systemInstruction` + `contents` multi-turn alih-alih satu string prompt gabungan.

### Verifikasi

Karena `GEMINI_API_KEY` di lingkungan pengembangan ini masih placeholder (belum ada API key nyata), pengujian dilakukan sejauh yang jujur bisa diverifikasi tanpa kunci asli:
- Middleware honest-degradation diuji lewat 4 endpoint (2 lama, 2 baru) — semua konsisten menjawab 503 dengan pesan yang sama.
- UI kedua fitur baru diuji end-to-end di browser sungguhan (isi form, klik submit, request benar-benar terkirim ke server, response 503 tertangkap dan ditampilkan ke pengguna lewat toast — bukan crash atau silent fail).
- Type-check bersih di frontend & backend.
- **Belum bisa diverifikasi**: kualitas/akurasi hasil AI sungguhan (perbandingan dokumen, draft kontrak, jawaban copilot multi-turn) — itu baru bisa diuji nyata setelah `GEMINI_API_KEY` asli diisi di `.env`.

## [Unreleased #3] — Migrasi Database: SQLite → PostgreSQL

### Ringkasan

Persistence layer (`db.ts`) dipindah total dari SQLite (file lokal `app.db`) ke PostgreSQL, supaya aplikasi bisa jalan di lebih dari satu server instance dan tidak kehilangan data setiap kali platform hosting me-redeploy/restart container dengan disk yang di-reset (mis. Heroku, Cloud Run, Railway tanpa persistent volume).

**Ini BREAKING CHANGE untuk cara deploy** (env var baru wajib), tapi TIDAK mengubah satu pun perilaku fitur — setiap endpoint, setiap query, semua logic bisnis di `server.ts`/`auth.ts` sama sekali tidak disentuh. Ini murni penggantian mesin penyimpanan di bawahnya.

### Yang berubah

- **`db.ts` ditulis ulang** untuk PostgreSQL (pakai driver `pg`), tapi mempertahankan API publik yang identik (`loadDB()`, `saveDB()`, `initDB()`, `DEFAULT_TENANT_ID`, `makeDefaultUsers()`) — sehingga tidak ada satu baris pun yang perlu diubah di `server.ts` atau `auth.ts`.
- Model penyimpanan tetap sama: setiap "koleksi" (contracts, users, clauses, dst) adalah tabel `(id, data JSONB)` — desain dokumen-per-baris yang sama seperti sebelumnya di SQLite, hanya kolom `data TEXT` menjadi `data JSONB` (Postgres native, mendukung query/index di dalam JSON kalau nanti dibutuhkan).
- **`backup.ts` ditulis ulang**: sebelumnya memakai SQLite online-backup API (butuh file `app.db` lokal, tidak berlaku lagi). Sekarang backup harian adalah snapshot JSON lengkap (`data.json`) dari seluruh state aplikasi — format yang sama dengan `database.json` legacy yang sudah lama didukung untuk import, jadi backup ini portable dan tidak butuh tool database apa pun untuk dibaca/dipulihkan.
- **`better-sqlite3` tidak lagi dipakai runtime** — hanya tersisa sebagai dependency untuk `migrate-to-postgres.ts` (skrip migrasi satu kali).

### Karakteristik penting: penulisan async

SQLite lama bersifat sinkron (setiap `saveDB()` langsung commit ke disk sebelum function itu selesai). Postgres secara alami butuh network round-trip, jadi `saveDB()` sekarang:
1. Langsung meng-update cache di memori (baca setelah `saveDB()` dalam request yang sama tetap konsisten, sama seperti sebelumnya).
2. Menjadwalkan penulisan sungguhan ke Postgres di background lewat antrian promise berurutan (supaya urutan tulis tetap benar, dan satu penulisan gagal tidak merusak antrian berikutnya).

Konsekuensinya: ada jeda singkat (biasanya < 1 detik) antara response API terkirim dan data benar-benar ter-commit di Postgres. Kalau proses Node crash TEPAT di jeda itu, perubahan terakhir bisa hilang — risiko yang sangat kecil untuk skala pemakaian aplikasi ini, tapi dicatat di sini secara transparan. Setiap kegagalan penulisan dicatat lewat `logger.error(...)`, tidak pernah disembunyikan.

### Panduan Migrasi

**Wajib untuk deployment manapun** (baru maupun existing):

1. Siapkan database Postgres (Neon/Supabase tier gratis paling cepat — tidak perlu instalasi apa pun, atau instance Postgres sendiri).
2. Isi `DATABASE_URL` di `.env` (lihat `.env.example` untuk formatnya).
3. `npm install` — menarik `pg` + `@types/pg`.
4. **Kalau ini instalasi baru** (belum pernah punya `app.db`): langsung `npm run dev` — database Postgres akan di-seed otomatis dengan data awal & user default, persis seperti SQLite dulu.
5. **Kalau ini instalasi existing** (sudah punya `app.db` berisi data nyata): jalankan sekali:
   ```
   npx tsx migrate-to-postgres.ts
   ```
   Skrip ini membaca `app.db` (read-only, tidak pernah mengubahnya) dan menyalin semua baris ke Postgres. Aman dijalankan berkali-kali (idempotent — setiap run menimpa bersih dari awal). Setelah sukses, jalankan `npm run dev` seperti biasa; `app.db` sendiri boleh disimpan sebagai arsip/cadangan tapi tidak lagi dibaca oleh aplikasi.
6. Diverifikasi end-to-end: migrasi data asli (bukan data uji) dari SQLite ke Postgres — jumlah baris cocok persis di setiap tabel (tenants, users, contracts, audits, dst, total 17 tabel/koleksi), isi & urutan data diverifikasi sama; ditambah uji tulis baru (create/delete kontrak & sub folder) dibuktikan benar-benar ter-commit ke Postgres (dicek langsung query database, bukan cuma lewat API aplikasi), dan bertahan setelah proses server di-restart total (uji durability sungguhan, bukan cuma cache memori); serta smoke test lengkap di browser nyata (login, dashboard, monitoring, analytics, arsip dokumen) tanpa error.

## [Unreleased #2] — Kesiapan Komersial: Lupa Password, Cloud Storage

### Ringkasan

Dua langkah kesiapan komersial dari audit gap sebelumnya:

1. **Lupa Password / Reset Password** — user yang lupa password tidak lagi harus menunggu admin reset manual.
2. **Cloud Storage untuk file upload** — abstraksi penyimpanan berkas yang otomatis pakai S3-compatible object storage (AWS S3 / Cloudflare R2 / MinIO / GCS-interop) kalau dikonfigurasi, dengan fallback aman ke disk lokal kalau belum — mengikuti pola *honest degradation* yang sama dengan SMTP dan Push Notification.

Tidak ada breaking change. Instalasi yang sudah berjalan tetap memakai disk lokal seperti sebelumnya sampai variabel `STORAGE_*` diisi.

---

### 1. Lupa Password / Reset Password

- `POST /api/auth/forgot-password` — minta tautan reset. Balasan **selalu sama** baik email terdaftar maupun tidak (cegah enumerasi akun), KECUALI kalau SMTP memang belum dikonfigurasi sama sekali, di mana sistem jujur bilang fitur ini belum aktif (503) — dicek SEBELUM mencari user, jadi tetap tidak membocorkan keberadaan akun.
- `POST /api/auth/reset-password` — selesaikan reset pakai token dari email. Token: 32-byte random, di-hash SHA-256 sebelum disimpan (mirip pola password hashing lain di `auth.ts`), berlaku 1 jam, sekali pakai (dihapus setelah dipakai).
- UI login sekarang punya link "Lupa kata sandi?" → form minta email → form set password baru (dibuka otomatis kalau URL punya `?resetToken=...` dari tautan email, lalu token langsung dibersihkan dari address bar).
- Diverifikasi end-to-end: token salah ditolak (400), password < 8 karakter ditolak, token benar berhasil ganti password, password lama langsung tidak berlaku, token tidak bisa dipakai dua kali, dan UI browser sungguhan (navigasi form, pesan honest-degradation, capture token dari URL, validasi client-side) semua bekerja.
- Rate-limited pakai `loginLimiter` yang sudah ada (10 percobaan/15 menit) untuk cegah brute-force token.

### 2. Cloud Storage — `storage.ts`

Modul baru dengan pola *honest degradation* yang sama seperti `email.ts`/`push.ts`: kalau `STORAGE_*` belum dikonfigurasi, upload tetap jalan normal ke disk lokal (`uploads/`, seperti sebelumnya) — tidak ada perilaku yang berubah untuk instalasi yang belum di-setup.

**Environment variable baru (opsional):**

```
STORAGE_BUCKET=
STORAGE_ACCESS_KEY_ID=
STORAGE_SECRET_ACCESS_KEY=
STORAGE_REGION=auto
STORAGE_ENDPOINT=
STORAGE_PUBLIC_URL_BASE=
STORAGE_FORCE_PATH_STYLE=false
```

Lihat `.env.example` untuk penjelasan tiap variabel dan cara mengisi untuk AWS S3 vs Cloudflare R2 vs MinIO.

**Perilaku:**
- Kalau `STORAGE_BUCKET` + `STORAGE_ACCESS_KEY_ID` + `STORAGE_SECRET_ACCESS_KEY` terisi → upload disimpan ke object storage via `@aws-sdk/client-s3` (S3-compatible API, jadi juga jalan untuk R2/MinIO/GCS-interop).
- Kalau belum diisi, atau upload ke cloud gagal (mis. bucket sedang down) → otomatis fallback ke disk lokal, dicatat di log server (`logger.error`), request tetap berhasil (tidak hard-fail hanya karena bucket bermasalah sesaat).
- Status konfigurasi bisa dicek admin di Konfigurasi > Kelola Perusahaan (panel baru "Penyimpanan Berkas"), juga lewat `GET /api/admin/storage/status` (super_admin).
- Multer diganti dari `diskStorage` ke `memoryStorage` — file di-buffer di memori lalu diserahkan ke `storage.ts` yang memutuskan tujuan penyimpanan; batasan tipe file (PDF/JPG/PNG) dan ukuran (20MB) tidak berubah.
- Diverifikasi end-to-end: upload dengan storage belum dikonfigurasi (fallback lokal, file benar-benar tersimpan & bisa diakses via `/uploads/...`), dan upload dengan endpoint cloud yang sengaja tidak bisa dihubungi (membuktikan fallback-on-error benar-benar jalan, error tercatat di log, request tetap sukses alih-alih crash).

### Panduan Migrasi (update)

Untuk instalasi yang sudah berjalan:
1. `npm install` — menarik `@aws-sdk/client-s3`.
2. Tidak perlu migrasi data. User lama otomatis bisa pakai "Lupa kata sandi?" begitu SMTP dikonfigurasi (lihat bagian SMTP di changelog sebelumnya).
3. File upload lama di `uploads/` tetap terbaca seperti biasa — abstraksi storage baru hanya berlaku untuk upload BARU setelah `STORAGE_*` diisi. Tidak ada migrasi otomatis file lama ke cloud (kalau nanti mau pindah, salin manual folder `uploads/` ke bucket dengan nama key yang sama).

## [Unreleased] — Bug fixes + Analitik Lanjutan, Kolaborasi Komentar, Push Notification, Folder 3-Layer

### Ringkasan

Empat area perbaikan/fitur besar pada rilis ini:

1. Perbaikan bug yang dilaporkan (export PDF, duplikasi draft perpanjangan di Monitoring).
2. Pengiriman email nyata (SMTP) untuk kirim PDF & tautan tanda tangan eksternal.
3. Web Push Notification nyata (bukan simulasi) untuk reminder jatuh tempo, perubahan status, dan komentar baru.
4. Kolaborasi komentar per klausul: mention pengguna, riwayat, dan hak resolve untuk semua peserta diskusi (gaya Google Docs).
5. Folder arsip 3-layer (Kategori > Sub Folder > Sub-Sub Folder) terintegrasi ke alur pembuatan & pendaftaran kontrak.

Tidak ada breaking change pada data yang sudah ada — semua kontrak/data lama tetap berjalan tanpa perlu diisi field baru (field baru bersifat opsional).

---

### 1. Bug Fixes

- **Export PDF gagal total**: Tailwind v4 menghasilkan warna `oklch()` yang tidak didukung `html2canvas` versi lama, sehingga setiap export gagal senyap. Diganti dengan fork `html2canvas-pro` yang API-nya identik tapi mendukung `oklch`/`oklab`/`lab`/`lch`.
- **Duplikasi draft "Perpanjang" di Monitoring**: Klik "Perpanjang" berkali-kali pada kontrak yang sama dulu membuat banyak draft duplikat. Sekarang backend menolak (`409`) jika draft perpanjangan yang masih aktif sudah ada, dan frontend otomatis membuka draft tersebut alih-alih membuat yang baru.
- **`POST /api/push/test` berbohong**: endpoint ini dulu selalu menjawab "terkirim" walau tidak pernah benar-benar mengirim push. Sekarang memanggil layanan push sungguhan dan melaporkan hasil `sent`/`failed` yang jujur.
- **Komentar klausul: hanya pemilik boleh resolve**: melanggar semantik "diskusi bersama" — sekarang siapa pun peserta diskusi bisa menandai selesai/belum (edit isi teks tetap dibatasi pemilik/admin/legal).
- **Fitur mention tidak tersambung ke UI**: backend sudah mendukung `mentions`, tapi frontend selalu mengirim array kosong. Sekarang ada picker "@" untuk memilih pengguna yang di-mention.
- **Filter Status di Monitoring hardcode & tidak lengkap**: dropdown filter status hanya berisi 5 nilai tetap (Request/Review/Approval/Approved/Signed) sehingga kontrak dengan status lain (Draft, Signature, Archived, Terminated, atau nilai legacy seperti "Completed" pada data lama) tidak pernah bisa difilter — persis contoh "dropdown pada row belum bisa ditambahkan" yang dilaporkan. Sekarang daftar opsi dibangun otomatis dari status yang benar-benar ada di data (`Array.from(new Set(contracts.map(c => c.status)))`), jadi selalu lengkap tanpa perlu edit kode saat ada status baru.
- **Verifikasi ulang Export PDF & duplikasi Monitoring**: diuji ulang end-to-end dengan browser sungguhan — Export to PDF menghasilkan file PDF valid (`%PDF-1.3`, ~6MB) dan mengunduh dengan benar; percobaan "Perpanjang" dua kali pada kontrak yang sama sekarang benar-benar diblokir server (409) alih-alih membuat draft duplikat. Dua kontrak duplikat lama yang sempat lolos sebelum guard ini terpasang (dibuat 19 detik berselisih saat testing) sudah dibersihkan dari database produksi lokal.

### 1b. Dashboard Analitik Lanjutan — filter, zoom, drill-down real-time

Sebelumnya dashboard Analytics & Risk sudah menampilkan grafik nyata (tren bulanan, breakdown kategori, top vendor, forecast jatuh tempo) tapi tidak bisa difilter atau diperbesar — sekarang ditambahkan:

- **Filter kategori real-time**: dropdown kategori (diambil dinamis dari daftar folder/kategori yang ada) memfilter seluruh dashboard — KPI, tren bulanan, breakdown status, top vendor, forecast — langsung dari server (`GET /api/analytics?category=Vendor`), bukan filter sisi klien atas data yang sudah dipotong.
- **Zoom rentang waktu tren bulanan**: tombol 3/6/12/24 bulan mengatur jendela waktu grafik tren (`GET /api/analytics?months=6`), memperbesar/perkecil cakupan data secara real-time tanpa reload halaman.
- **Drill-down eksplorasi**: klik salah satu bar kategori atau vendor di grafik langsung membawa pengguna ke tab Monitoring dengan filter kategori/pencarian vendor yang sama otomatis diterapkan — menjadikannya benar-benar "dieksplorasi", bukan sekadar dilihat.

Endpoint `/api/analytics` menerima dua query param baru: `category` (opsional, default semua) dan `months` (3/6/12/24, default 12). Tidak ada breaking change — memanggil endpoint tanpa param tetap berperilaku seperti sebelumnya (semua kategori, 12 bulan).

### 2. SMTP (Email) — `email.ts`

Modul baru dengan pola *honest degradation*: kalau SMTP belum dikonfigurasi, aplikasi TIDAK berpura-pura berhasil — response akan melaporkan `emailSent: false` / status 503.

**Environment variable baru (opsional, isi hanya jika ingin kirim email sungguhan):**

```
SMTP_HOST=
SMTP_PORT=587
SMTP_SECURE=false
SMTP_USER=
SMTP_PASS=
SMTP_FROM_EMAIL=
SMTP_FROM_NAME=
```

Lihat `.env.example` untuk penjelasan tiap variabel. Selama variabel ini kosong, fitur "Kirim PDF via Email" akan menampilkan status "belum dikonfigurasi" — tidak error, tidak pura-pura terkirim.

**Cara pakai:** Konfigurasi > Kelola Perusahaan menampilkan status koneksi SMTP + tombol test koneksi (super admin). Tombol "Kirim PDF (Email/WA)" di workspace kontrak akan mengirim email sungguhan begitu SMTP dikonfigurasi.

### 3. Web Push Notification — `push.ts`

Modul baru berbasis VAPID + Web Push API (library `web-push`). Sama seperti email, memakai pola *honest degradation*.

**Environment variable baru:**

```
VAPID_PUBLIC_KEY=
VAPID_PRIVATE_KEY=
VAPID_EMAIL=mailto:admin@domainanda.co
```

Generate dengan: `npx web-push generate-vapid-keys`. Kunci contoh sudah diisi di `.env` untuk keperluan development/testing lokal — ganti dengan kunci milik Anda sendiri sebelum produksi.

**Cara pakai:** tombol "Aktifkan Notifikasi" di UI akan meminta izin browser lalu mendaftarkan subscription. Reminder jatuh tempo, perubahan status kontrak, dan komentar baru (termasuk saat di-mention) akan mengirim push notification nyata ke browser yang sudah subscribe — bahkan saat tab tidak aktif. Subscription yang sudah kadaluarsa (404/410 dari layanan push) otomatis dibersihkan dari database.

### 4. Kolaborasi Komentar per Klausul

- Endpoint baru: `GET /api/users/mentionable` — daftar pengguna aktif di tenant yang sama (untuk picker mention), tidak termasuk diri sendiri.
- `PUT /api/contracts/:id/comments/:cid` sekarang memisahkan izin: edit teks komentar (pemilik/admin/legal saja) vs toggle resolved (siapa saja peserta diskusi).
- Komentar yang menyertakan mention akan memicu push notification + notifikasi in-app ke pengguna yang di-mention.
- UI: tombol "@" di panel komentar membuka daftar centang pengguna, otomatis menyisipkan `@Nama` ke teks komentar.

### 5. Folder Arsip 3-Layer

Struktur baru: **Kategori (folder utama, sudah ada) > Sub Folder > Sub-Sub Folder** (maksimal 2 level di bawah kategori).

**Model data baru** (`src/types.ts`):

```ts
interface SubFolder {
  id: string;
  tenantId: string;
  category: string;      // folder utama (kategori) tempat sub folder ini berada
  parentId: string | null; // null = sub folder langsung di bawah kategori
  name: string;
  createdAt: string;
}
```

`Contract.subFolderId?: string` — opsional, menunjuk ke `SubFolder` tempat kontrak ini diarsipkan. Kontrak tanpa `subFolderId` tetap tampil di level kategori (root), persis seperti perilaku lama — **tidak ada migrasi data yang diperlukan**.

**Endpoint baru** (`server.ts`):

| Method | Path | Keterangan |
|---|---|---|
| GET | `/api/subfolders?category=X` | daftar sub folder milik tenant, bisa difilter per kategori |
| POST | `/api/subfolders` | buat sub/sub-sub folder baru (`category`, `parentId`, `name`); ditolak jika akan membuat level ke-3 |
| PUT | `/api/subfolders/:id` | ubah nama |
| DELETE | `/api/subfolders/:id` | hapus; ditolak jika masih punya sub folder anak, atau masih dipakai kontrak |

**Cara pakai:**
- **Arsip Dokumen**: buka folder kategori → breadcrumb drill-down, tombol "Sub Folder Baru" / "Sub-Sub Folder Baru" di tiap level, hover kartu folder untuk ubah nama/hapus.
- **Buat Kontrak Baru**: setelah memilih Kategori, muncul dropdown "Sub Folder" (opsional); jika sub folder itu punya anak, muncul dropdown kedua "Sub-Sub Folder". Mengganti Kategori akan mereset pilihan folder.
- **Daftarkan Dokumen Upload**: dropdown sub folder muncul otomatis begitu kategori yang dipilih sudah punya sub folder.

### Dependency baru

| Package | Alasan |
|---|---|
| `html2canvas-pro` (ganti `html2canvas`) | dukungan warna `oklch()` dari Tailwind v4 |
| `nodemailer` + `@types/nodemailer` | pengiriman email SMTP |
| `web-push` + `@types/web-push` | Web Push API (VAPID) |

### Panduan Migrasi

Untuk instalasi yang sudah berjalan (existing deployment):

1. `npm install` — menarik dependency baru di atas.
2. Tidak perlu migrasi data manual. Tabel `sub_folders` baru dibuat otomatis saat server pertama kali start (lihat `db.ts`, dijalankan lewat blok bootstrap SQL yang sudah defensif terhadap instalasi lama).
3. Isi variabel `.env` baru (SMTP_*, VAPID_*) hanya jika ingin mengaktifkan email/push sungguhan — jika dibiarkan kosong, fitur terkait akan melaporkan status "belum dikonfigurasi" dengan aman, tanpa memecahkan fitur lain.
4. Restart server. Kontrak lama otomatis muncul di level folder kategori (root) di menu Arsip Dokumen karena `subFolderId` mereka kosong — tidak perlu tindakan tambahan.
