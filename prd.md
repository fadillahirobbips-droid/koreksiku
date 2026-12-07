# PRD — App KoreksiKu (WebApp Koreksi Pilihan Ganda & Essay)

---
## ZONA ATAS: SPESIFIKASI KEBUTUHAN PRODUK (BLUEPRINT AWAL)

### 1. Nama Projek & Problem Statement
- **Nama Aplikasi:** App KoreksiKu
- **Masalah yang Diselesaikan:**
  Guru dan pihak sekolah sering kesulitan mengoreksi ujian kombinasi **Pilihan Ganda (PG)** dan **Essay** secara cepat dari berbagai perangkat (Laptop maupun HP), terutama ketika jumlah soal, bobot per soal, dan kunci jawaban berbeda-beda di setiap ujian. Selain itu, memasukkan data puluhan hingga ratusan siswa, kelas, dan mata pelajaran satu per satu sangat memakan waktu.
- **Solusi:**
  Membangun WebApp berbasis **Google Apps Script + Google Sheets** yang responsif (Laptop & Mobile-Friendly) dengan desain modern mengacu pada layout referensi pengguna. Aplikasi ini mendukung login multi-user, pembuat instrumen penilaian fleksibel bernilai maksimal **100**, koreksi cepat (tap di HP/Laptop maupun paste massal dari Excel), impor data massal copy-paste Excel, analisis butir soal, serta ekspor CSV/Excel dan cetak rekap PDF.

---

### 2. Peran Pengguna & Matriks Hak Akses
1. **Admin**
   - Mengelola akun pengguna (`Users`): menambah user (Guru/Admin) tanpa batas, mengaktifkan/menonaktifkan akun, dan mereset password.
   - Mengelola penuh Master Data terpusat (`Kelas`, `Mapel`, `Siswa`) termasuk input satuan maupun paste massal dari Excel.
   - Memantau seluruh `Instrumen` ujian, `HasilKoreksi`, statistik dashboard, dan laporan dari semua Guru.
2. **User (Guru)**
   - Login menggunakan akun yang dibuat oleh Admin.
   - Mengakses dan ikut mengelola Master Data terpusat (`Kelas`, `Mapel`, `Siswa`) agar siap dipakai untuk ujian.
   - Membuat, mengedit, dan menggandakan `Instrumen` penilaian miliknya sendiri (jumlah soal PG & Essay kustom, opsi A–D / A–E, bobot per soal, kunci jawaban, dan KKM).
   - Melakukan koreksi siswa (mode tap cepat maupun paste massal Excel), melihat rekap nilai, analisis butir soal, ekspor CSV/Excel, dan cetak PDF untuk instrumen miliknya.

---

### 3. Arsitektur & Lingkungan Kerja
- **Platform Hosting & Backend:** Google Apps Script (Web App `doGet` dengan `HtmlService`).
- **Database:** Google Sheets (terhubung langsung di Spreadsheet projek).
- **Saran Arsitektur — Modular (5 Berkas Terstruktur):**
  Karena App KoreksiKu memiliki modul lengkap (Auth, Dashboard, Master Data Excel Paste, Builder Instrumen, Koreksi Cepat & Massal, Rekap & Analisis Butir Soal), direkomendasikan memakai struktur **Modular** agar kode bersih, tidak menumpuk dalam satu file, dan mudah dirawat:
  1. `setup.gs` — Inisialisasi tab sheet & migrasi aman (*Safe Migration* idempoten + seeding akun Admin awal).
  2. `code.gs` — Routing `doGet`, helper `include()`, API backend terproteksi `LockService`, autentikasi hash SHA-256, paginasi/filter backend, kalkulasi nilai, dan CRUD seluruh entitas.
  3. `index.html` — Struktur utama halaman responsif (Sidebar Desktop + Mobile Header/Bottom Nav & Overflow Drawer + seluruh tampilan menu).
  4. `css.html` — Sistem desain visual mengacu gambar referensi (latar krem hangat + gradasi amber lembut sudut kanan atas, sidebar pill hitam aktif, status bar, kartu metrik gradien pastel 2–3 kolom, tabel responsif fluid).
  5. `js.html` — Logika frontend, *in-memory caching* per menu (0ms pindah tab), parser copy-paste Excel (TSV), mode tap cepat PG & Essay, kalkulasi pratinjau nilai, export CSV, dan cetak PDF.

---

### 4. Alur Kerja Aplikasi (User Flow)
1. **Login:** Pengguna membuka URL WebApp → masuk ke halaman login → memasukkan `Username` & `Password` → sistem memverifikasi hash di sheet `Users` → mengarahkan ke **Dashboard Home**.
2. **Persiapan Master Data (Terpusat):** Admin atau Guru membuka menu **Siswa / Kelas / Mapel** → bisa tambah satuan atau klik **Tempel dari Excel (Massal)** → paste langsung kolom dari Excel → pratinjau tabel otomatis muncul → klik **Simpan Massal**.
3. **Buat Instrumen Penilaian:** Guru membuka menu **Instrumen Ujian** → klik **Buat Instrumen** → isi judul ujian, pilih Kelas, Mapel, dan KKM → tentukan jumlah soal PG, jumlah opsi (A–D atau A–E), jumlah soal Essay → atur bobot tiap soal (atau gunakan tombol bantu proporsi) dan kunci jawaban PG → sistem menampilkan indikator total bobot & jaminan skor maksimal **100** → Simpan.
4. **Proses Koreksi Siswa:** Guru memilih instrumen → klik **Mulai Koreksi**:
   - **Mode Tap Cepat (Laptop/HP):** Pilih siswa → ketuk tombol huruf jawaban PG (`A`/`B`/`C`/`D`/`E`) per nomor → isi skor poin tiap nomor Essay (`0` s.d. bobot maksimal nomor tsb) → nilai akhir 0–100 langsung terhitung otomatis → Simpan & Lanjut ke siswa berikutnya.
   - **Mode Paste Massal Excel:** Guru menempel data dari Excel (`NIS/Nama | Jawaban PG (mis. ABCDE...) | Skor Essay 1 | Skor Essay 2 ...`) → sistem mencocokkan ke daftar siswa di kelas tersebut dan menghitung seluruh nilai otomatis → Simpan Semua.
5. **Rekap, Analisis & Ekspor:** Guru/Admin membuka menu **Rekap & Analisis** → memantau rata-rata, nilai tertinggi/terendah, status **Tuntas / Belum Tuntas** berdasarkan KKM, serta grafik/tabel **Analisis Butir Soal** (persentase benar tiap nomor PG & rata-rata skor tiap nomor Essay) → klik **Export CSV/Excel** atau **Cetak PDF**.
6. **Manajemen User (Khusus Admin):** Admin membuka menu **Kelola User** → tambah akun Guru/Admin baru tanpa batas, ubah status aktif/nonaktif, atau reset password.

---

### 5. Desain Basis Data (Google Sheets)
> **Aturan Baku Penamaan Sheet:** Seluruh nama tab sheet DILARANG menggunakan karakter underscore (`_`). Pengambilan data di `code.gs` wajib menggunakan **Index-Based Mapping (`COL`)** (bukan nama string header).

1. **Tab `Users`**
   | Indeks | Nama Kolom | Tipe Data | Contoh Isi |
   |---|---|---|---|
   | `0` | IdUser | String (Unique ID) | `USR-202612-001` |
   | `1` | Username | String (Unique) | `admin` |
   | `2` | NamaLengkap | String | `Administrator Utama` |
   | `3` | PasswordHash | String (SHA-256) | `a665a45920...` |
   | `4` | Salt | String | `9f8b2c1a` |
   | `5` | Role | Enum (`ADMIN`, `USER`) | `ADMIN` |
   | `6` | Status | Enum (`AKTIF`, `NONAKTIF`) | `AKTIF` |
   | `7` | DibuatPada | ISO Datetime | `2026-12-02T21:00:00Z` |

2. **Tab `Kelas`**
   | Indeks | Nama Kolom | Tipe Data | Contoh Isi |
   |---|---|---|---|
   | `0` | IdKelas | String (Unique ID) | `KLS-202612-001` |
   | `1` | NamaKelas | String | `X IPA 1` |
   | `2` | Tingkat | String | `10` |
   | `3` | WaliKelas | String | `Budi Santoso, S.Pd` |
   | `4` | Status | Enum (`AKTIF`, `NONAKTIF`) | `AKTIF` |
   | `5` | DibuatPada | ISO Datetime | `2026-12-02T21:00:00Z` |

3. **Tab `Mapel`**
   | Indeks | Nama Kolom | Tipe Data | Contoh Isi |
   |---|---|---|---|
   | `0` | IdMapel | String (Unique ID) | `MPL-202612-001` |
   | `1` | KodeMapel | String | `MTK` |
   | `2` | NamaMapel | String | `Matematika Wajib` |
   | `3` | KkmDefault | Number (0–100) | `75` |
   | `4` | Status | Enum (`AKTIF`, `NONAKTIF`) | `AKTIF` |
   | `5` | DibuatPada | ISO Datetime | `2026-12-02T21:00:00Z` |

4. **Tab `Siswa`**
   | Indeks | Nama Kolom | Tipe Data | Contoh Isi |
   |---|---|---|---|
   | `0` | IdSiswa | String (Unique ID) | `SIS-202612-001` |
   | `1` | Nis | String | `2026001` |
   | `2` | NamaSiswa | String | `Aulia Rahman` |
   | `3` | IdKelas | String (FK `Kelas`) | `KLS-202612-001` |
   | `4` | NamaKelasSnap | String | `X IPA 1` |
   | `5` | JenisKelamin | Enum (`L`, `P`) | `L` |
   | `6` | Status | Enum (`AKTIF`, `NONAKTIF`) | `AKTIF` |
   | `7` | DibuatPada | ISO Datetime | `2026-12-02T21:00:00Z` |

5. **Tab `Instrumen`**
   | Indeks | Nama Kolom | Tipe Data | Contoh Isi |
   |---|---|---|---|
   | `0` | IdInstrumen | String (Unique ID) | `INS-202612-001` |
   | `1` | JudulUjian | String | `PTS Ganjil Matematika` |
   | `2` | IdMapel | String (FK `Mapel`) | `MPL-202612-001` |
   | `3` | IdKelas | String (FK `Kelas`) | `KLS-202612-001` |
   | `4` | IdGuru | String (FK `Users`) | `USR-202612-002` |
   | `5` | Kkm | Number (0–100) | `75` |
   | `6` | JumlahPg | Integer (>= 0) | `10` |
   | `7` | OpsiPg | Integer (`4` atau `5`) | `5` |
   | `8` | JumlahEssay | Integer (>= 0) | `3` |
   | `9` | KunciPgJson | JSON Array String | `["A","C","B",...]` |
   | `10` | BobotPgJson | JSON Array Number | `[1,1,2,...]` |
   | `11` | BobotEssayJson | JSON Array Number | `[10,15,15]` |
   | `12` | TotalBobotMentah | Number (> 0) | `50` |
   | `13` | Status | Enum (`AKTIF`, `ARSIP`) | `AKTIF` |
   | `14` | DibuatPada | ISO Datetime | `2026-12-02T21:00:00Z` |

6. **Tab `HasilKoreksi`**
   | Indeks | Nama Kolom | Tipe Data | Contoh Isi |
   |---|---|---|---|
   | `0` | IdHasil | String (Unique ID) | `KRS-202612-001` |
   | `1` | IdInstrumen | String (FK `Instrumen`) | `INS-202612-001` |
   | `2` | IdSiswa | String (FK `Siswa`) | `SIS-202612-001` |
   | `3` | IdGuru | String (FK `Users`) | `USR-202612-002` |
   | `4` | JawabanPgJson | JSON Array String | `["A","C","D",...]` |
   | `5` | SkorEssayJson | JSON Array Number | `[10,12,15]` |
   | `6` | BenarPg | Integer | `8` |
   | `7` | SkorPgMentah | Number | `10` |
   | `8` | SkorEssayMentah | Number | `37` |
   | `9` | NilaiAkhir | Number (0–100) | `94` |
   | `10` | StatusTuntas | Enum (`TUNTAS`, `BELUM`) | `TUNTAS` |
   | `11` | Catatan | String | `Bagus pada soal cerita` |
   | `12` | DikoreksiPada | ISO Datetime | `2026-12-02T21:15:00Z` |

---

### 6. Aturan Validasi & Logika Khusus
1. **Formula Nilai Maksimal 100 (Normalisasi Proporsional Otomatis):**
   - Setiap butir Pilihan Ganda ke-$i$ memiliki bobot mentah $w_i > 0$.
   - Setiap butir Essay ke-$j$ memiliki skor/bobot maksimal $e_j > 0$.
   - Total bobot maksimal instrumen: $W_{\max} = \sum w_i + \sum e_j$ (wajib $> 0$, minimal harus ada 1 soal PG atau 1 soal Essay).
   - Skor mentah siswa:
     $$S_{\text{raw}} = \sum_{i} \left(w_i \text{ jika } \text{jawab}_i = \text{kunci}_i\right) + \sum_{j} \min(\max(\text{skor}_j, 0), e_j)$$
   - **Nilai Akhir (Skala 0–100):**
     $$\text{NilaiAkhir} = \text{Math.round}\left(\left(\frac{S_{\text{raw}}}{W_{\max}} \times 100\right) \times 100\right) / 100$$
   - Dengan rumus ini, **berapa pun jumlah soal dan bobot kustom yang diatur user**, jika semua jawaban PG benar dan semua Essay mendapat skor maksimal ($S_{\text{raw}} = W_{\max}$), siswa **pasti mendapat nilai tepat 100**.
   - Tersedia pula tombol bantu **"Atur Bobot Massal"** & **"Bagi Rata ke Total 100"** bagi guru yang ingin jumlah bobot mentahnya langsung berjumlah 100.
2. **Keamanan & Autentikasi:**
   - Password tidak pernah disimpan sebagai teks polos (*plain text*), selalu di-hash menggunakan `SHA-256` + salt acak per user di backend.
   - Token sesi dibuat di server saat login dan divalidasi pada endpoint sensitif (terutama manajemen user khusus `ADMIN` dan pembatasan kepemilikan instrumen `USER`).
   - Akun awal otomatis dibuat saat `setup.gs` dijalankan pertama kali: username `admin`, password `admin123` (disarankan segera diganti di menu Pengaturan/User).
3. **Parser Copy-Paste Excel (Massal):**
   - Mendukung teks hasil *Copy* langsung dari Microsoft Excel / Google Sheets (*Tab-Separated Values* `\t` dan baris `\n`).
   - Mendeteksi otomatis apakah baris pertama merupakan header (mis. `NIS`, `Nama`, `Kelas`) agar bisa dilewati atau dipetakan dengan aman.
   - Untuk Siswa massal: jika nama kelas yang di-paste belum ada di sheet `Kelas`, tersedia opsi otomatis membuat kelas tersebut atau menandai peringatan sebelum disimpan.
   - Untuk Koreksi Massal: mendukung format deret PG seperti `ABCDE...` (atau dipisah koma/spasi) maupun per kolom, lalu menampilkan pratinjau nilai hasil hitungan sebelum dikirim ke server.
4. **Penomoran ID Otomatis & Anti-Tabrakan:**
   - Menggunakan pola `PREFIX-YYYYMM-XXX` (`MAX + 1` berdasarkan data yang ada, bukan `rowCount + 1`) dan dilindungi `LockService.getScriptLock()`.
5. **Pencarian, Filter, Paginasi Backend & Cache Memori:**
   - Seluruh daftar data (`Siswa`, `Kelas`, `Mapel`, `Instrumen`, `HasilKoreksi`, `Users`) mendukung filter/pencarian dan paginasi (`page`, `limit`) di `code.gs`.
   - Frontend menyimpan cache memori per menu agar perpindahan antar menu terasa instan (0ms), disertai tombol **Refresh Data**.

---

### 7. Rencana Antarmuka (Mengacu Gambar Referensi)
- **Palet & Atmosfer Visual:**
  - Latar utama terang bersih (`#F6F6F4`) dengan sentuhan gradasi ambient hangat krem-amber lembut di kanan atas area header (`#F7D9A4` memudar halus).
  - Sidebar kiri desktop (`#F1F1EE`) dengan logo SVG tajam `KoreksiKu`, menu aktif berbentuk pill hitam (`#111111`) teks putih + titik lime cerah (`#D9F94C`), dan ikon SVG outline seragam di sisi kiri.
  - **Mobile-Friendly First:** Pada layar HP (`< 768px`), sidebar berubah menjadi header ringkas di atas + bilah navigasi bawah berisi 4 menu utama + 1 tombol **"Lainnya"** di kanan yang membuka drawer menu lengkap (Kelola Kelas, Mapel, User, Analisis, Pengaturan).
- **Komponen Utama Dashboard (Sesuai Gambar Referensi):**
  1. **Search Pill Bar** di atas (`Cari siswa, instrumen, atau kelas...` dengan pintasan `Ctrl+K` / `/`).
  2. **Header Dua Nada** (teks tebal + teks tipis, mis. **Dashboard** *KoreksiKu*), metadata ringkas (Jumlah Guru, Kelas, Siswa, Instrumen), dan tombol pill filter di kanan (`Semua` / `Aktif`).
  3. **Status Strip Pill Bar** (`STATUS SISTEM • Live` diikuti indikator titik hijau/amber untuk status database Siswa, Kelas, Mapel, Instrumen).
  4. **6 Kartu Statistik Grid 2–3 Kolom Pastel Gradien** (sudut membulat `20px`, tombol panah diagonal melingkar `↗`, ilustrasi garis SVG minimalis, angka metrik tegas dengan `tabular-nums`, dan badge pil hijau/status):
     - Kartu 1 (Olive-Kuning Lembut): **Total Koreksi Masuk**
     - Kartu 2 (Lavender Lembut): **Persentase Tuntas KKM**
     - Kartu 3 (Coral-Peach Lembut): **Rata-rata Nilai**
     - Kartu 4 (Amber-Pasir Lembut): **Instrumen Aktif**
     - Kartu 5 (Pink-Rose Lembut): **Total Siswa Terdaftar**
     - Kartu 6 (Mint-Teal Lembut): **Kelas & Mapel Aktif**
- **Halaman/Menu Lengkap:**
  1. `Login` (Form bersih responsif dengan pilihan role otomatis terdeteksi dari akun).
  2. `Dashboard` (Tampilan persis layout gambar referensi + daftar koreksi terbaru).
  3. `Instrumen Ujian` (Daftar ujian, buat/edit/duplikat instrumen PG & Essay kustom bobot & kunci jawaban).
  4. `Koreksi Cepat` (Tap jawaban A–E & skor Essay per siswa dengan kalkulasi real-time + mode Paste Massal Excel).
  5. `Rekap & Analisis` (Tabel nilai responsif, filter kelas/ujian, status KKM, Analisis Butir Soal PG & Essay, Export CSV/Excel, Cetak PDF).
  6. `Data Master` (Tab **Siswa**, **Kelas**, **Mapel** — masing-masing punya tombol **Tambah** & **Copy-Paste Excel**).
  7. `Kelola User` (Khusus Admin: tambah user Guru/Admin tak terbatas, aktif/nonaktif, reset password).

---

### 8. Kriteria Pengujian (Checklist Verifikasi)
- [ ] Jalankan `setupDatabase()` di Google Apps Script berhasil membuat 6 tab (`Users`, `Kelas`, `Mapel`, `Siswa`, `Instrumen`, `HasilKoreksi`) tanpa error dan tanpa duplikasi saat dijalankan ulang.
- [ ] Login berhasil sebagai `admin` (`admin123`), dan Admin dapat menambahkan akun `USER` (Guru) baru lalu akun baru tersebut bisa login.
- [ ] Copy-paste data Kelas, Mapel, dan Siswa dari Excel berhasil diparsing dengan pratinjau yang akurat dan tersimpan ke Google Sheets.
- [ ] Pembuatan Instrumen dengan jumlah PG & Essay kustom serta bobot acak menghasilkan nilai tepat **100** saat seluruh PG benar dan seluruh Essay diberi skor maksimal.
- [ ] Koreksi via tap tombol HP/Laptop maupun via Paste Massal Excel menyimpan hasil dan menghitung status Tuntas/Belum Tuntas sesuai KKM.
- [ ] Export CSV/Excel mengunduh file yang terbaca rapi di Excel, dan Cetak PDF menampilkan rekap nilai & analisis butir soal yang siap cetak.
- [ ] Tampilan di Desktop memiliki sidebar + 6 kartu gradien pastel sesuai referensi, dan tampilan di HP tetap padat, tidak terpotong, dan mudah disentuh.

---
## ZONA BAWAH: MASTER CONTEXT & LOGIKA SISTEM TERKINI (LIVING CONTEXT)

### 1. Status Arsitektur & Lingkungan Aktif
- **Status:** Implementasi selesai & siap dual-runtime (Google Apps Script + Vercel Frontend).
- **Target Lingkungan:** Frontend Statis Vercel (`public/` dibuild via `scripts/build-vercel.js`) + Backend API Google Apps Script (`doPost` + `doGet`) + Google Sheets Database.
- **Struktur Berkas Aktif:** `setup.gs`, `code.gs`, `index.html`, `css.html`, `js.html`, `scripts/build-vercel.js`, `package.json`, `vercel.json`.

### 2. Skema Kolom Database Terkini
- `Users`: `[IdUser, Username, NamaLengkap, PasswordHash, Salt, Role, Status, DibuatPada]`
- `Kelas`: `[IdKelas, NamaKelas, Tingkat, WaliKelas, Status, DibuatPada]`
- `Mapel`: `[IdMapel, KodeMapel, NamaMapel, KkmDefault, Status, DibuatPada]`
- `Siswa`: `[IdSiswa, Nis, NamaSiswa, IdKelas, NamaKelasSnap, JenisKelamin (Legacy/Kosong), Status, DibuatPada]`
- `Instrumen`: `[IdInstrumen, JudulUjian, IdMapel, IdKelas, IdGuru, Kkm, JumlahPg, OpsiPg, JumlahEssay, KunciPgJson, BobotPgJson, BobotEssayJson, TotalBobotMentah, Status, DibuatPada]`
- `HasilKoreksi`: `[IdHasil, IdInstrumen, IdSiswa, IdGuru, JawabanPgJson, SkorEssayJson, BenarPg, SkorPgMentah, SkorEssayMentah, NilaiAkhir, StatusTuntas, Catatan, DikoreksiPada]`

### 3. Logika Bisnis & Formula Hitung Terkini
- **Normalisasi Nilai 100:** `NilaiAkhir = round((SkorMentahSiswa / TotalBobotMentahInstrumen) * 100, 2)`.
- **Ketuntasan KKM:** `StatusTuntas = (NilaiAkhir >= KkmInstrumen) ? 'TUNTAS' : 'BELUM'`.
- **Hak Akses:** `ADMIN` memantau semua & mengelola `Users`; `USER` mengelola `Instrumen` & `HasilKoreksi` miliknya sendiri; Master Data (`Kelas`, `Mapel`, `Siswa`) terpusat.

### 4. Log Pembaruan Resmi
- **2026-12-02:** Penyusunan Blueprint Awal `prd.md` untuk **App KoreksiKu**.
- **2026-12-02:** Implementasi penuh 5 berkas modular (`setup.gs`, `code.gs`, `index.html`, `css.html`, `js.html`) mencakup Login Admin/User, Builder Instrumen PG & Essay kustom (maksimal nilai 100), Koreksi Tap Cepat & Paste Massal Excel, Rekap & Analisis Butir Soal, Export CSV, Cetak PDF, serta UI responsif sesuai referensi desain.
- **2026-12-02 (Revisi 1):** Penambahan bilah **Input Sekali Isi (PG & Essay)** pada menu **Koreksi Nilai** (`#kor-quick-pg`, `#kor-quick-essay`, tombol `Maks Semua`, dan tombol `Kosongkan`) yang mengisi seluruh kotak PG & Essay secara real-time, mendukung tempelan 1 baris Excel ber-TAB, sinkron dua arah dengan klik manual, dan langsung menampilkan nilai akhir serta status KKM.
- **2026-12-02 (Revisi 2):** Penyederhanaan impor/ekspor data **Siswa, Kelas & Mapel**: menghapus input & tampilan Jenis Kelamin (`L/P`) dari UI/CSV (kolom indeks 5 pada sheet tetap dipertahankan non-destruktif), menambah opsi **Kelas Tujuan Default** (+ buat kelas baru cepat), mendukung paste fleksibel 1–3 kolom (`TAB`/`;`/`,`), serta menambah tombol **Download Template CSV**, **Upload File CSV**, dan **Export CSV** lengkap (`exportAll` di `code.gs`).
- **2026-12-02 (Revisi 3):** Akselerasi performa & motion halus: penambahan memoization per-eksekusi + `CacheService` di `code.gs` (dengan invalidasi otomatis saat simpan/impor), endpoint gabungan 1x trip `getBootstrapData` & payload `bootstrap` di `loginUser`, splash boot `#view-splash` anti-kedip login, top progress bar (`#top-progress-bar`), skeleton shimmer tabel, transisi halus antar menu, serta *background prefetch* menu inti.
- **2026-12-03 (Revisi 4):** Penambahan kolom & indikator **`No. PG Salah`** pada layar Koreksi Nilai (`#kor-wrong-pg-box`), pratinjau Paste Excel Massal (`#kor-excel-preview-tbody`), tabel Rekap Nilai (`#rek-tbody`), Cetak PDF, dan Export CSV; serta pembaruan penomoran soal Essay pada Koreksi Nilai dan Analisis Butir Soal agar meneruskan nomor terakhir PG (`jumlahPg + j + 1`).
- **2026-12-03 (Revisi 5):** Menyelaraskan penomoran Essay pada modal Builder Instrumen (`#dlg-instrumen` → `No. {jPg + j + 1} (Essay)`) agar otomatis melanjutkan nomor PG, serta memecah input **Deret Jawaban PG** pada menu Koreksi Nilai menjadi kotak input **per 5 nomor** (`1–5`, `6–10`, dst.) dengan auto-lompat, auto-backspace, smart paste, dan sinkronisasi dua arah.
- **2026-12-03 (Revisi 6):** Memperbarui **Deret Skor Essay** pada menu Koreksi Nilai (`#kor-quick-essay-chunks`) menjadi kotak input bernomor per soal (melanjutkan nomor PG + keterangan `/maks`), dengan `inputmode="decimal"`, auto-select saat fokus, **auto-lompat pintar** ke nomor berikutnya, auto-mundur `Backspace`, smart paste Excel, dan sinkronisasi dua arah dengan `#kor-essay-grid`.
- **2026-12-03 (Revisi 7):** Menambahkan fitur **Download File Excel (`.xlsx`)** pada menu **Rekap & Analisis** (`getRekapExcelByKelas` di `code.gs`, dialog `#dlg-rekap-excel` di `index.html`, serta `downloadRekapExcel` & `copyRekapScoresToClipboard` di `js.html`), mendukung unduhan per kelas maupun multi-sheet semua kelas dalam 1 file `.xlsx` (dengan fallback SpreadsheetML `.xls`), urutan **Abjad Nama A–Z** atau **Ranking Nilai**, menyertakan siswa yang belum dikoreksi agar siap *copy-paste* massal ke Excel, serta tombol **Salin Kolom Nilai**.
- **2026-12-04 (Revisi 8 - Dual-Runtime Vercel + GAS API):** Menambahkan `doPost(e)` dengan allowlist endpoint di `code.gs`, dual-mode `runServer()` (`google.script.run` / `fetch()` `text/plain` ke URL GAS) beserta pengaturan URL Backend GAS di `index.html` & `js.html`, serta konfigurasi build Vercel (`scripts/build-vercel.js`, `package.json`, `vercel.json`, `.gitignore`).
- **2026-12-04 (Revisi 9):** Menghapus teks kredensial awal `admin / admin123` dari kartu login, mengganti tombol teks `"Atur URL Backend Google Sheets"` menjadi ikon gerigi minimalis `.icon-gear-btn` di sudut kanan atas kartu login, serta menambahkan footer copyright `© 2026 FalovaDigitalWorks++. All Rights Reserved.` di bawah kartu login dan di bagian bawah area utama aplikasi.
- **2026-12-07 (Revisi 10):** Menambahkan tombol cepat `Maks Semua`, `Simpan Nilai`, dan `Simpan & Siswa Berikutnya` langsung di dalam kotak `Input Sekali Isi (PG & Essay)` (`#kor-quick-fill-bar`) pada menu Koreksi Nilai agar koreksi beruntun berjalan tanpa perlu scroll.
