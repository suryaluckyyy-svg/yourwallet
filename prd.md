# PRD: YOURWALLET — Personal Financial Management System

> **Status Dokumen:** Menunggu Persetujuan (`OKE TERAPKAN`)  
> **Arsitektur:** Google Apps Script Web App (Modular) + Google Sheets Database  
> **Target Perangkat:** Responsif Desktop & Mobile (Anti-AI Clean & Modern Slate/Navy)

---

## ZONA ATAS: SPESIFIKASI KEBUTUHAN PRODUK (BLUEPRINT AWAL)

### 1. Nama Projek & Problem Statement
- **Nama Aplikasi:** YOURWALLET — Personal Financial Management System
- **Masalah yang Diselesaikan:**
  Pengguna membutuhkan satu sistem terintegrasi untuk mengelola seluruh dompet/rekening (tunai, bank, e-wallet, investasi), mencatat pemasukan, pengeluaran, dan transfer antar-wallet secara akurat tanpa merusak laporan arus kas, memantau anggaran (*budget*), tagihan rutin (*bills*), utang/piutang (*debt*), tabungan (*savings*), investasi, target hidup (*goals*), kalender finansial, serta laporan & pengingat bulanan—yang seluruh datanya tersimpan aman di Google Sheets dan siap diintegrasikan dengan **n8n + Telegram**.

---

### 2. Peran Pengguna
Aplikasi mendukung **Multi-User dengan Isolasi Data Ketat (Server-Side RLS Equivalent)**:
1. **Owner / Registered User:**
   - Mendaftar dan masuk menggunakan Email + Password (password di-hash dengan salt di backend).
   - Hanya dapat mengakses, menambah, mengubah, dan menghapus data miliknya sendiri (difilter wajib berdasarkan `userId` di setiap fungsi backend).
   - Mengelola Wallet, Transaksi, Transfer, Budget, Bills, Debt, Savings, Investments, Goals, Laporan Bulanan, Export/Import Excel, serta Pengingat.
2. **Integrasi Eksternal (n8n / Telegram Bot via API Key):**
   - Mengakses endpoint `doPost(e)` menggunakan `API_KEY` yang disimpan di `Script Properties` (tidak di-hardcode) untuk mencatat transaksi atau mengambil pengingat tagihan secara otomatis tanpa mem-bypass validasi saldo.

---

### 3. Arsitektur & Lingkungan Kerja
Menggunakan **Arsitektur Modular Google Apps Script** agar mudah dirawat sepanjang 8 fase pengerjaan:

**Backend (`.gs`):**
- `setup.gs`: Inisialisasi sheet (*Safe Migration*, idempoten, tanpa menghapus data lama, tanpa karakter `_` pada nama tab).
- `code.gs`: Entry point `doGet(e)` (UI routing + session check), `doPost(e)` (Webhook API untuk n8n-Telegram), dan `include(filename)` untuk modular HTML.
- `auth.gs`: Registrasi, Login, Hash Password + Salt, Session Token Management (`CacheService` / sheet `Sessions`), dan helper `requireAuth(token)` untuk isolasi `userId`.
- `wallet.gs`: CRUD Wallet, Multi-Currency rate conversion, & atomic balance helper.
- `transaction.gs`: CRUD Transaksi (Income/Expense), Transfer antar-wallet (non-income/expense), Auto Balance Tracking dengan `LockService`, Penomoran Otomatis, & Audit Trail.
- `planning.gs`: Budget Planner, Bills, Debt, Savings, Investments, & Goals Tracker.
- `reports.gs`: Dashboard aktual, Reports, Analytics, Monthly Snapshot, Financial Calendar, Insights, & Import/Export Excel.
- `reminders.gs`: Pengingat tagihan (*Bills*), *Recurring Transactions*, Email Trigger GAS, dan endpoint data pengingat untuk n8n-Telegram.

**Frontend (`.html`):**
- `index.html`: Kerangka utama (Sidebar Desktop, Topbar, Bottom/Drawer Navigation Mobile, Modal Kustom, Toast Notification).
- `css.html`: Design system **Anti-AI Clean & Modern** (Palet Slate/Deep Navy `#0F172A`, aksen Emerald/Indigo lembut, grid responsif 2–3 kolom, fluid table typography).
- `js.html`: State management, Client-Side In-Memory Cache + Invalidasi Otomatis + Optimistic UI, Lazy Loading/Pagination, Safe Preview Mode (`typeof google !== 'undefined'`), dan pengikatan event aman (`data-id`, tanpa nested template literals).

---

### 4. Alur Kerja Aplikasi (User Flow)
1. **Autentikasi:** Pengguna membuka Web App -> tampil halaman Login/Register -> sistem memvalidasi kredensial di backend -> menerbitkan session token -> masuk ke Dashboard sesuai `userId`.
2. **Setup Wallet:** Pengguna membuat wallet (misal: BCA, GoPay, Tunai, USD Vault) beserta mata uang & saldo awal.
3. **Pencatatan Transaksi & Transfer:**
   - Pengguna memilih tipe: **Income**, **Expense**, atau **Transfer**.
   - Memilih Wallet sumber (dan Wallet tujuan jika Transfer), kategori, nominal, tanggal, catatan.
   - Backend mengunci antrean (`LockService`), memvalidasi kecukupan saldo (jika Expense/Transfer), memperbarui saldo wallet secara atomik, mencatat transaksi dengan nomor urut otomatis, menulis `AuditLogs`, dan `SpreadsheetApp.flush()`.
4. **Perencanaan & Pemantauan:** Pengguna mengatur Budget per kategori, Bills jatuh tempo, Debt, Savings, Investments, dan Goals.
5. **Laporan Bulanan & Pengingat:** Sistem menghasilkan ringkasan bulanan & *Monthly Snapshot*; *Time-driven trigger* / n8n-Telegram membaca tagihan jatuh tempo untuk mengirim pengingat.

---

### 5. Desain Basis Data (Google Sheets — Tanpa Karakter `_`)
Seluruh nama tab menggunakan **PascalCase** (bebas karakter `_`). Pengambilan data di backend wajib menggunakan **Index-Based Mapping (`COL` constant)** dan `getDisplayValues()`.

| Nama Sheet | Kolom Baku (Urutan Tetap) | Fungsi Utama |
| :--- | :--- | :--- |
| `Users` | `userId`, `name`, `email`, `passwordHash`, `salt`, `baseCurrency`, `createdAt`, `status` | Data akun & preferensi mata uang utama |
| `Sessions` | `token`, `userId`, `expiresAt`, `createdAt` | Token sesi aktif untuk validasi RLS server-side |
| `Wallets` | `walletId`, `userId`, `walletName`, `walletType`, `currency`, `exchangeRate`, `balance`, `isArchived`, `createdAt`, `updatedAt` | Daftar dompet/rekening & saldo aktual |
| `Categories` | `categoryId`, `userId`, `name`, `type`, `icon`, `color`, `isDefault` | Kategori Income/Expense |
| `Transactions` | `trxId`, `userId`, `walletId`, `toWalletId`, `type`, `categoryId`, `amount`, `currency`, `baseAmount`, `trxDate`, `note`, `referenceNo`, `createdAt`, `isDeleted` | Catatan Income, Expense, & Transfer (Transfer tidak dihitung sebagai Income/Expense) |
| `Budgets` | `budgetId`, `userId`, `categoryId`, `monthKey`, `limitAmount`, `createdAt` | Anggaran bulanan per kategori |
| `Bills` | `billId`, `userId`, `title`, `walletId`, `categoryId`, `amount`, `dueDate`, `frequency`, `status`, `lastPaidAt`, `remindDaysBefore` | Tagihan rutin & jadwal pengingat |
| `Debts` | `debtId`, `userId`, `personName`, `debtType`, `totalAmount`, `paidAmount`, `dueDate`, `walletId`, `status`, `note` | Utang (Payable) & Piutang (Receivable) |
| `Savings` | `savingId`, `userId`, `title`, `walletId`, `targetAmount`, `currentAmount`, `targetDate`, `status` | Kantong tabungan |
| `Investments` | `investId`, `userId`, `assetName`, `assetType`, `walletId`, `investedAmount`, `currentValue`, `currency`, `updatedAt` | Portofolio aset investasi |
| `Goals` | `goalId`, `userId`, `title`, `targetAmount`, `currentAmount`, `deadline`, `priority`, `status` | Target finansial jangka pendek/panjang |
| `RecurringRules` | `ruleId`, `userId`, `walletId`, `type`, `categoryId`, `amount`, `interval`, `nextRunDate`, `isActive`, `note` | Aturan transaksi berulang otomatis |
| `MonthlySnapshots` | `snapshotId`, `userId`, `monthKey`, `totalIncome`, `totalExpense`, `netCashflow`, `totalNetWorth`, `createdAt` | Arsip laporan bulanan & snapshot saldo |
| `AuditLogs` | `logId`, `userId`, `entity`, `entityId`, `action`, `beforeJson`, `afterJson`, `timestamp` | Jejak audit seluruh perubahan data & saldo |
| `Notifications` | `notifId`, `userId`, `title`, `message`, `type`, `isRead`, `createdAt` | Notifikasi in-app & log pengingat |

---

### 6. Aturan Validasi & Logika Khusus
1. **Keamanan & Isolasi Data (RLS Server-Side):** Setiap endpoint backend wajib menerima `token`, memverifikasi `userId`, dan menolak akses jika `row[COL.USER_ID] !== userId`. Kredensial rekening bank dilarang keras disimpan.
2. **Konsistensi Saldo Atomik:** Setiap mutasi saldo wajib menggunakan `LockService.getScriptLock()`, memvalidasi saldo cukup (kecuali diizinkan atau sesuai aturan), menghitung ulang saldo, menulis ke sheet, mencatat ke `AuditLogs`, dan diakhiri `SpreadsheetApp.flush()`.
3. **Transfer Antar-Wallet:** Wajib dicatat dengan `type = 'TRANSFER'`, mengurangi `walletId` asal dan menambah `toWalletId` tujuan (dengan konversi kurs jika beda mata uang). **Tidak pernah** dihitung dalam total Income maupun total Expense.
4. **Penomoran Otomatis Sekuensial:** Format `PREFIX-YYYYMM-XXX` (contoh: `TRX-202612-001`, `WLT-202612-001`) dihitung dari `MAX + 1` pada periode berjalan di dalam blok `LockService`.
5. **Integrasi n8n-Telegram:** `doPost(e)` menyediakan aksi terstruktur (`addTransaction`, `getSummary`, `getDueReminders`) dengan validasi `X-API-KEY` dari `Script Properties` agar pesan dari Telegram tetap melewati validasi saldo dan `AuditLogs`.
6. **Standar Data & UI:** Backend menggunakan `getDisplayValues()` dan `Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss')`. Frontend wajib memakai `event.preventDefault()`, `.withFailureHandler()`, tanpa dummy data, tanpa `alert()`/`confirm()`, dan tanpa nested template literals.

---

### 7. Rencana Antarmuka (UI/UX Anti-AI Clean & Modern)
- **Layout Utama:** Sidebar kiri elegan (Desktop) + Topbar ringkas (info user, filter bulan, tombol Refresh Data & Notifikasi) + Bottom Nav / Drawer Overflow Menu (Mobile).
- **Dashboard:** Grid 2–3 kolom untuk Kartu Metrik Aktual (Total Net Worth dalam IDR, Pemasukan Bulan Ini, Pengeluaran Bulan Ini, Arus Kas Bersih), Grafik Tren & Komposisi Pengeluaran, Daftar Wallet Aktif, dan Pengingat Tagihan Terdekat.
- **Halaman Modul:**
  - `My Wallets` (kelola dompet, mata uang, kurs, transfer cepat)
  - `Transactions` (pencarian, filter wallet/kategori/tipe, pagination backend)
  - `Budget & Bills` (progress bar anggaran + status jatuh tempo tagihan)
  - `Debt, Savings & Investments` (tab ringkas dalam 1 modul terpadu)
  - `Goals & Calendar` (target finansial & tampilan kalender arus kas)
  - `Reports & Insights` (laporan bulanan, snapshot, export/import Excel/CSV, insight rasio tabungan)
- **Estetika:** Palet Slate/Navy, ikon SVG inline minimalis, baris tabel rapi anti-terpotong, transisi hover halus.

---

### 8. Tahapan Pengerjaan & Kriteria Pengujian (8 Fase)
- **Phase 1:** Struktur project modular, Design System UI/UX, Sidebar, Topbar, Dashboard Layout, & Authentication (Register/Login/Session RLS). *Uji: Register, login, logout, akses tanpa token ditolak.*
- **Phase 2:** Database schema (`setup.gs` Safe Migration) & My Wallets (Multi-Currency). *Uji: Tambah/edit/arsip wallet, verifikasi tab sheet tanpa `_`.*
- **Phase 3:** Transaction Management (Income, Expense, Transfer) & Automatic Balance Tracking + AuditLogs. *Uji: Saldo bertambah/berkurang otomatis, Transfer tidak masuk Income/Expense.*
- **Phase 4:** Dashboard terhubung 100% ke data aktual backend. *Uji: Bandingkan angka Dashboard vs kalkulasi manual di Google Sheets.*
- **Phase 5:** Budget Planner, Bills, Debt, Savings, & Investments. *Uji: Pembayaran tagihan/utang memotong wallet yang dipilih.*
- **Phase 6:** Reports, Analytics, Financial Calendar, & Goals Tracker. *Uji: Laporan bulanan & kalender sesuai tanggal transaksi.*
- **Phase 7:** Import/Export Excel, Recurring Transactions, Notifications, Pengingat, Financial Insights, & Endpoint n8n-Telegram (`doPost`). *Uji: Simulasi payload n8n, export/import file, & trigger pengingat.*
- **Phase 8:** Testing menyeluruh, Audit Perhitungan Saldo, Validasi Keamanan, & Polishing UI/UX.

---

## ZONA BAWAH: MASTER CONTEXT & LOGIKA SISTEM TERKINI (LIVING CONTEXT)

- **Status Arsitektur & Lingkungan Aktif:**
  - *Status:* **Phase 8 Selesai — Siap Produksi** (Seluruh 8 Fase selesai, lolos audit keamanan RLS, audit perhitungan saldo, multi-currency, & siap integrasi n8n-Telegram).
  - *Platform:* Google Apps Script Web App (Modular) + Google Sheets + Integrasi n8n-Telegram (`doPost`).
- **Skema Kolom Database Terkini:**
  - Seluruh 15 Sheet PascalCase tanpa `_` aktif di `setup.gs`: `Users`, `Sessions`, `Wallets`, `Categories`, `Transactions`, `Budgets`, `Bills`, `Debts`, `Savings`, `Investments`, `Goals`, `RecurringRules`, `MonthlySnapshots`, `AuditLogs`, `Notifications`.
- **Logika Bisnis & Formula Hitung Berlaku:**
  - `Net Worth` = Sum(`Wallets.balance * Wallets.exchangeRate`) + Sum(`Investments.currentValue * exchangeRate`) - Sum(`Debts` tipe Payable yang belum lunas).
  - `Income` & `Expense` hanya menghitung `Transactions` dengan `type` = `INCOME` atau `EXPENSE` (`isDeleted = false`); `TRANSFER` dikecualikan dari metrik Income/Expense.
- **Log Pembaruan Resmi:**
  - `2026-12-28`: Penyusunan draf awal `prd.md` (YOURWALLET v1.0).
  - `2026-12-28`: **Phase 1 Selesai** — `setup.gs`, `auth.gs`, `code.gs`, `index.html`, `css.html`, `js.html` selesai dibuat & lolos uji sintaks.
  - `2026-12-28`: **Phase 2 Selesai** — Penambahan `wallet.gs`, 15-sheet schema di `setup.gs`, UI My Wallets + Modal di `index.html`/`css.html`/`js.html`, serta integrasi saldo aktual ke Dashboard di `code.gs`.
  - `2026-12-28`: **Phase 3 Selesai** — Penambahan `transaction.gs` (Auto Balance Tracking, Transfer lintas mata uang, Void/Rollback, Search/Filter/Pagination backend), UI Transactions di `index.html`/`css.html`/`js.html`, serta hitungan Income/Expense aktual di `code.gs`.
  - `2026-12-28`: **Phase 4 Selesai** — Dashboard Analitik Aktual di `code.gs`, `css.html`, dan `js.html` (pemilih bulan, 4 metrik utama, progress bar pengeluaran per kategori, daftar wallet aktif, dan 5 transaksi terakhir).
  - `2026-12-28`: **Phase 5 Selesai** — Penambahan `planning.gs` (Budget Planner, Bills, Debts, Savings, Investments) & UI lengkap di `index.html`/`js.html`, plus kalkulasi Net Worth di `code.gs`.
  - `2026-12-28`: **Phase 6 Selesai** — Penambahan `reports.gs` (Tren 6 Bulan, Financial Calendar, Monthly Snapshots, Goals Tracker + Edit Goals) & UI lengkap di `index.html`/`css.html`/`js.html`.
  - `2026-12-28`: **Phase 7 Selesai** — Penambahan `reminders.gs` (Recurring Transactions, Notifications, Financial Insights, Export/Import CSV, Rotate n8n API Key) & upgrade `doPost` di `code.gs` untuk integrasi n8n-Telegram.
  - `2026-12-28`: **Phase 8 Selesai** — Audit keamanan statis (RLS, `getDisplayValues`, tanpa `alert/confirm`, tanpa backtick) & simulasi end-to-end perhitungan saldo, transfer multi-currency, void/rollback, debt, goal, dan snapshot lulus 100%.
  - `2026-12-29`: **Revisi UI Mobile 360px & Deep Teal Clean UI** — Penyesuaian palet Deep Teal (`#115E59`), Topbar melengkung mobile, Bottom Nav *Active Pill* berbasis Flexbox Viewport Column (`position: static` agar tidak menutup konten & tanpa ruang putih bawah), dan container optimal `360px` di `css.html`.
  - `2026-12-29`: **Revisi Performa Anti-Lemot** — Auth Profile Caching (`auth.gs`), Versioned Server-Side Cache + Invalidasi Otomatis (`setup.gs`, `code.gs`, `wallet.gs`, `transaction.gs`, `planning.gs`, `reports.gs`, `reminders.gs`), eliminasi double-read `Transactions` di Dashboard, SWR `localStorage` Cache + Auto Lazy Loading (`IntersectionObserver`) di `js.html`.

