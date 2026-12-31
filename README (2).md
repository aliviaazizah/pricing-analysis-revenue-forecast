# Analisis Harga dan Prediksi Pendapatan

Studi kasus Excel pada satu unit bisnis dengan 5 lini layanan: di mana diskon menggerus margin, bagaimana memantaunya, dan berapa pendapatan yang bisa diharapkan pada November dan Desember 2026.

> **Catatan data:** ini studi kasus Sucofindo dengan **data fiktif** (24 bulan, Nov 2024 – Okt 2026). Unit bisnis, lini layanan, dan semua angka adalah rekaan untuk keperluan studi kasus, bukan data atau kinerja Sucofindo yang sebenarnya. Semua angka dalam Rp juta kecuali disebutkan lain.

**Tools:** Microsoft Excel saja (rumus, *pivot table*, grafik, *data validation*, *conditional formatting*). Tanpa makro dan tanpa *add-in*.

🌐 **Halaman proyek:** https://aliviaazizah.github.io/pricing-analysis-revenue-forecast/

📊 **Workbook:** [`Analisis_Harga_dan_Prediksi_Pendapatan.xlsx`](Analisis_Harga_dan_Prediksi_Pendapatan.xlsx)

## Daftar Isi
1. [Pemahaman Bisnis](#1-pemahaman-bisnis)
2. [Sumber Data](#2-sumber-data)
3. [Struktur Workbook](#3-struktur-workbook)
4. [Persiapan Data dan Definisi](#4-persiapan-data-dan-definisi)
5. [Temuan Utama](#5-temuan-utama)
6. [Dasbor](#6-dasbor)
7. [Rekomendasi](#7-rekomendasi)
8. [Keterbatasan](#8-keterbatasan)

## 1. Pemahaman Bisnis

### 1.1 Tentang Sucofindo dan Studi Kasus Ini
**PT Superintending Company of Indonesia (Sucofindo)** adalah perusahaan BUMN yang bergerak di jasa pemeriksaan (inspeksi), pengujian, sertifikasi, verifikasi, dan konsultasi. Proyek ini berangkat dari brief studi kasus untuk posisi *Sales and Price Margin Monitoring Intern* di Sucofindo, yang meminta analisis harga dan prediksi penjualan untuk sebuah unit bisnis layanan pengujian, inspeksi, sertifikasi, dan konsultasi.

**Data fiktif:** "Unit Bisnis X", lini layanan, dan seluruh angka adalah data studi kasus yang bersifat fiktif. Semuanya bukan data atau kinerja Sucofindo yang sebenarnya, dan proyek ini tidak mewakili Sucofindo.

### 1.2 Latar Belakang
Unit bisnis fiktif ini menjual lima lini layanan: Pengujian Lab Batubara, Inspeksi Komoditas Ekspor, Sertifikasi ISO, Verifikasi TKDN, dan Konsultasi ESG. Pendapatan tumbuh, tetapi direksi curiga diskon menggerus keuntungan.

### 1.3 Masalah Bisnis
Direksi mengajukan tiga pertanyaan:

| # | Pertanyaan | Fokus analisis |
|---|------------|----------------|
| 1 | Lini mana yang paling menguntungkan? | *Gross margin* |
| 2 | Di mana harga bocor? | Diskon dan kebocoran harga |
| 3 | Berapa pendapatan yang diharapkan pada Nov–Des 2026? | Prediksi |

Kebutuhan keempat muncul saat pengerjaan: direksi ingin **memantau** diskon tiap bulan, bukan membaca laporan sekali jalan. Itu menjadi Dasbor 1.

## 2. Sumber Data

Satu tabel, 120 baris (5 lini × 24 bulan). Lihat [`data/penjualan_mentah.csv`](data/penjualan_mentah.csv).

| Kolom | Keterangan |
|-------|------------|
| Bulan, Lini, Model kontrak | Periode dan lini layanan |
| Jumlah order | Banyaknya order |
| Tarif list per order | Harga sebelum diskon |
| Diskon rata-rata | Diskon yang diberikan (%) |
| Pendapatan | Pendapatan terealisasi setelah diskon |
| Biaya labor, *consumables*, subkon | Biaya langsung |

Definisi periode: **12 bulan terakhir** = Nov 2025 – Okt 2026, **12 bulan sebelumnya** = Nov 2024 – Okt 2025. Tanggal awalnya adalah sel input, jadi periode bisa digeser.

## 3. Struktur Workbook

Data mentah di urutan pertama, dasbor di urutan terakhir.

| Sheet | Fungsi |
|-------|--------|
| Data | Data mentah dan kolom hitungan (biaya langsung, GM, potensial, kebocoran, periode) |
| Asumsi | Asumsi, keterbatasan, dan semua sel input (kuning, huruf biru), termasuk ambang pemantauan |
| Bulanan | Pendapatan bulanan per lini (`SUMIFS`) |
| Pivot | 4 *pivot table* dari sheet Data |
| Analisis | Margin, kebocoran, dan penguraian perubahan margin |
| Prediksi | Uji mundur dan prediksi |
| Skenario | Skenario batas diskon |
| Pantau | Hitungan di balik Dasbor 1 (mengikuti filternya) |
| Dashboard 1 | Pemantauan |
| Dashboard 2 | Margin, kebocoran, dan prediksi |

## 4. Persiapan Data dan Definisi

- **Biaya langsung** = labor + *consumables* + subkon
- ***Gross margin* (GM)** = pendapatan − biaya langsung
- **Pendapatan potensial** = order × tarif list (pendapatan jika tidak ada diskon)
- **Kebocoran harga** = pendapatan potensial − pendapatan terealisasi (nilai yang diberikan lewat diskon)
- **Diskon efektif** = 1 − pendapatan / pendapatan potensial
- **Margin potensial yang hilang** = kebocoran / (GM + kebocoran)

**Mengapa kebocoran disandingkan dengan persentase.** Kebocoran dalam rupiah menunjukkan besarnya diskon, bukan besarnya kerugian. Sebuah lini bisa punya kebocoran besar karena menjual banyak dengan diskon tetap yang memang direncanakan. Dua tampilan tambahan memisahkan keduanya:

1. Kebocoran dipecah menjadi bagian *tetap* (diskon lama) dan bagian *tambahan* (karena diskon naik).
2. Kebocoran dinyatakan sebagai porsi dari margin yang akan didapat lini itu tanpa diskon.

**Penguraian perubahan margin.** Perubahan GM dibanding 12 bulan sebelumnya dipecah menjadi tiga bagian:

- Volume = (order sekarang − order sebelumnya) × (harga bersih per order sebelumnya − biaya per order sebelumnya)
- Harga bersih = order sekarang × (harga bersih per order sekarang − harga bersih per order sebelumnya)
- Biaya per order = −order sekarang × (biaya per order sekarang − biaya per order sebelumnya)

Ketiganya berjumlah tepat sama dengan perubahan GM (kolom cek bernilai 0).

**Prediksi.** Dua cara dari brief kasus, diuji dengan uji mundur satu bulan ke depan pada Jul–Okt 2026:

- **Rata-rata bergerak 3 bulan**: rata-rata 3 bulan terakhir
- **Musiman naif × pertumbuhan**: bulan yang sama tahun lalu × (3 bulan terakhir / 3 bulan yang sama tahun lalu)

Cara dengan galat uji (MAPE) lebih kecil dipilih per lini. Jika galat sama, dipilih yang lebih sederhana. Rentang = total ± galat uji cara yang dipakai. Model sejenis ARIMA tidak dipakai karena 24 bulan terlalu pendek untuk diandalkan.

## 5. Temuan Utama

**Keseluruhan (12 bulan terakhir):** pendapatan Rp 67.148,5 juta (+16,8%), *gross margin* Rp 28.529,7 juta (42,5%), kebocoran harga Rp 3.250,5 juta (4,6% dari pendapatan potensial).

### Temuan 1: Konsultasi dan TKDN paling menguntungkan, tetapi hanya satu lini yang margin-nya turun
| Lini | GM % | Perubahan dibanding sebelumnya (poin) |
|------|------|---------------------------------------|
| Konsultasi ESG | 52,2% | +0,1 |
| Verifikasi TKDN | 49,2% | +0,2 |
| Sertifikasi ISO | 42,0% | +4,8 |
| Inspeksi Komoditas Ekspor | 36,7% | −0,1 |
| Pengujian Lab Batubara | 28,5% | −4,4 |

TKDN menghasilkan *gross margin* terbesar dalam rupiah (Rp 8.249 juta). Lab Batubara adalah satu-satunya lini yang margin-nya turun.

### Temuan 2: Kebocoran terkonsentrasi di Lab Batubara dan makin parah
| Lini | Kebocoran | Margin potensial hilang | Catatan |
|------|-----------|------------------------|---------|
| Lab Batubara | 1.306,5 | 28,6% | Diskon naik |
| ISO | 1.229,1 | 17,1% | Diskon tetap 8% |
| Inspeksi Ekspor | 372,6 | 7,8% | Tetap 3% |
| TKDN | 342,3 | 4,0% | Tetap 2% |
| ESG | 0 | 0% | Tanpa diskon |

- Diskon rata-rata Lab Batubara naik dari 5,0% menjadi 10,2% (12 bulan terakhir) dan mencapai **14,6% pada Oktober 2026**. Diskon melewati 10% sekitar Mei 2026.
- **Kebocoran tambahan** akibat diskon naik sebesar Rp 669 juta, seluruhnya dari Lab Batubara.
- ISO bocor hampir sebesar itu dalam rupiah, tetapi diskonnya adalah kebijakan harga yang stabil, jadi bukan masalah baru.

### Temuan 3: Margin Lab Batubara turun karena harga, bukan permintaan
Perubahan *gross margin* Lab Batubara: **−Rp 599,2 juta** = volume **+122,6** + harga bersih **−668,9** + biaya per order **−52,9**. Order tetap tumbuh, jadi permintaan tidak melemah. Diskonlah yang merusak margin.

ISO menunjukkan kasus sebaliknya: kenaikan tarif 10% pada Januari 2026 menambah Rp 1.379,5 juta pada margin (Rp 1.092,9 juta dari harga) dan order tidak turun. Ini satu kejadian, jadi belum membuktikan bagaimana pelanggan bereaksi terhadap harga secara umum.

### Temuan 4: Prediksi Nov–Des 2026 sebesar Rp 13.858 juta
Rentang Rp 13.136 juta – 14.580 juta. TKDN dan ESG berpola musiman (galat uji TKDN 6,5% dengan cara musiman dibanding 21,1% dengan rata-rata bergerak). Tiga lini lain cukup datar sehingga rata-rata bergerak dipakai.

### Temuan 5: Membatasi diskon Lab Batubara memulihkan margin
Tambahan margin per kuartal pada laju kuartal terakhir (Agu–Okt 2026):

| Batas diskon | Tambahan margin per kuartal |
|--------------|-----------------------------|
| 12% | Rp 58,5 juta |
| **10% (usulan)** | **Rp 123,6 juta** |
| 8% | Rp 188,6 juta |

Jika dirata-rata selama 12 bulan penuh, batas 10% bernilai Rp 41,9 juta per kuartal, karena diskon baru melewati 10% sekitar Mei. Skenario mengasumsikan order dan biaya tetap.

## 6. Dasbor

Dua halaman, keduanya dibuat di Excel. Idenya: halaman 1 menjawab "apakah ada yang salah sekarang?", halaman 2 menjawab "mengapa, seberapa besar, dan apa selanjutnya?".

### Dasbor 1: Pemantauan
![Dasbor 1 atas](images/d1_atas.png)
![Dasbor 1 bawah](images/d1_bawah.png)

- **Filter:** Lini (semua lini atau satu lini) dan Metrik (pendapatan, *gross margin*, GM %, diskon efektif, kebocoran, order). Grafik tren hanya menampilkan dua garis, 2026 dan 2025.
- **Kartu KPI** mengikuti filter dan membandingkan Jan–Okt 2026 dengan Jan–Okt 2025.
- **Tabel status** untuk semua lini, membandingkan 3 bulan terakhir dengan 12 bulan sebelumnya.
  - *Kritis*: diskon di atas 10% atau GM turun lebih dari 3 poin
  - *Waspada*: diskon naik lebih dari 1 poin atau GM turun lebih dari 1 poin
  - Ambangnya adalah sel input di sheet Asumsi.
- **Peringatan** ditulis oleh rumus, jadi berubah ketika data berubah.

Saat ini hanya Lab Batubara yang berstatus Kritis (diskon 13,8%, GM turun 6,3 poin). Empat lini lain Normal karena diskonnya tidak bergerak.

### Dasbor 2: Margin, kebocoran, dan prediksi
![Dasbor 2 kebocoran](images/d2_kebocoran.png)
![Dasbor 2 margin dan prediksi](images/d2_margin_prediksi.png)
![Dasbor 2 tabel prediksi](images/d2_tabel_rekomendasi.png)

- Kebocoran dipecah menjadi tetap dan tambahan, disandingkan dengan porsi margin potensial yang hilang
- Penguraian perubahan margin dan GM % per lini
- Prediksi per lini dengan **pilihan cara prediksi** (Otomatis, Rata-rata 3 bulan, atau Musiman naif) dan galat uji ditampilkan di samping cara yang dipakai
- Skenario batas diskon untuk lini mana pun

### Pilihan grafik
- **Tanpa donat.** Membandingkan lima irisan itu sulit, dan kebocoran ESG yang nol tidak akan terlihat. Dipakai batang horizontal terurut.
- **Tanpa sumbu ganda.** Setiap grafik memuat satu ukuran.
- Warna tiap lini konsisten di semua grafik.
- Metrik persentase digambar sebagai angka biasa agar filter bisa berpindah antara rupiah dan persen pada sumbu yang sama.

## 7. Rekomendasi

1. **Batasi diskon Lab Batubara maksimal 10%.** Lini ini sumber seluruh kebocoran tambahan dan diskonnya sudah di atas batas. Bernilai sekitar Rp 124 juta margin per kuartal.
2. **Pertahankan kenaikan tarif ISO** dan ukur respons pelanggan sebelum menaikkannya lagi.
3. **Siapkan kapasitas TKDN untuk awal 2027.** Pendapatan turun di Januari lalu naik terus.
4. **Tinjau diskon tiap bulan** lewat Dasbor 1. Lini yang berubah menjadi Waspada perlu diperiksa sebelum menjadi Kritis.

## 8. Keterbatasan

- Data fiktif dan hanya 24 bulan per lini, jadi model rumit tidak dipakai.
- Uji mundur hanya 4 bulan per lini, jadi pemilihan cara prediksi masih kasar.
- Kenaikan tarif ISO hanya satu kejadian. Ini menunjukkan hubungan, bukan elastisitas harga.
- Inspeksi Komoditas Ekspor punya lonjakan order satu kali pada Maret 2026 (265 order, biasanya sekitar 115).
- *Pivot table* dibuat di luar Excel. Jika Excel menawarkan perbaikan saat membuka file, setujui lalu *refresh* pivot-nya.
- Hasil skenario mengasumsikan order dan biaya tidak berubah saat diskon dibatasi. Pada kenyataannya batas diskon bisa ikut mengubah jumlah order.
