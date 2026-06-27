# DataMine Studio Pro v1

**DataMine Studio Pro v1** adalah platform data mining no-code berbasis **Next.js + Vercel + Supabase** untuk dataset tabular CSV/Excel. Sistem ini tidak lagi fokus ke olahraga; user dapat mengunggah dataset apa pun yang berbentuk tabel, memilih target prediksi, memilih fitur, menjalankan beberapa algoritma, menghitung metrik evaluasi, membuat prediksi, dan menyimpan workspace ke Supabase.

## Highlight Pro v1

### User Workspace
- Upload dataset `.csv`, `.xlsx`, `.xls`.
- Preview dataset dinamis sesuai file user.
- Deteksi kolom otomatis: numeric, categorical, text, date, identifier, empty.
- Deteksi kandidat target dan kandidat fitur.
- Data quality score.
- Insight otomatis dan warning kualitas data.
- Data cleaning wizard dasar: hapus missing rows, hapus duplikat, auto pilih fitur aman.
- Pilih target prediksi.
- Pilih fitur input.
- Pilih algoritma:
  - Decision Tree
  - Random Forest
  - Naive Bayes
  - Gradient Boosted Tree
  - Bandingkan semua model
- Metode evaluasi:
  - Split Validation 50:50, 70:30, 80:20, 90:10
  - 5-Fold Cross Validation
  - 10-Fold Cross Validation
  - Training Set Evaluation
- Akurasi realtime dari dataset aktif.
- Precision, recall, F1-score.
- Confusion matrix dinamis.
- Feature importance.
- Prediksi tunggal dengan form otomatis dari fitur dataset.
- Prediksi massal + download hasil CSV.
- Export dataset, metrics CSV, dan report JSON.
- AI-style summary untuk laporan.

### Cloud / Production Foundation
- Supabase Auth login/register/logout.
- Profile role foundation.
- Project workspace.
- Simpan dataset aktif ke Supabase:
  - `datasets`
  - `dataset_columns`
  - `dataset_rows`
- Simpan training sebagai `analysis_jobs`.
- Simpan hasil model ke `model_results`.
- Simpan riwayat prediksi ke `prediction_histories`.
- Audit log untuk aksi penting.
- Admin stats dari Supabase.
- RLS schema lengkap agar data user private.

### Admin Control Center
- Dashboard admin.
- User management concept.
- Dataset governance.
- Upload history.
- Training jobs.
- Model registry.
- Algorithm manager.
- Report manager.
- Security & governance.
- Monitoring system.
- Error logs foundation.
- Audit log foundation.
- Settings foundation.

## Stack

- Next.js 15
- React 18
- TypeScript
- Recharts
- XLSX parser
- Supabase JS v2
- Supabase Auth
- Supabase Postgres + RLS
- Vercel-ready config

## Struktur Folder

```txt
app/
  layout.tsx
  page.tsx
  globals.css

lib/
  generic-ml.ts      # engine data profiling, preprocessing, training, evaluation, prediction
  supabase.ts        # auth, project, dataset, job, result, prediction, audit helpers

database/
  supabase_schema.sql

public/templates/
  demo_kelulusan_siswa.csv
  template_klasifikasi_umum.csv
```

## Setup Local

```bash
npm install
npm run dev
```

Buka:

```txt
http://localhost:3000
```

## Setup Supabase

1. Buat project Supabase.
2. Buka **SQL Editor**.
3. Jalankan file:

```txt
database/supabase_schema.sql
```

4. Ambil env dari Supabase dashboard:

```env
NEXT_PUBLIC_SUPABASE_URL=https://your-project.supabase.co
NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY=sb_publishable_xxx
```

5. Masukkan ke `.env.local` untuk local development atau ke **Vercel Environment Variables** untuk production.

## Deploy Vercel

1. Push project ke GitHub.
2. Import repository di Vercel.
3. Tambahkan environment variables:

```env
NEXT_PUBLIC_SUPABASE_URL
NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY
```

4. Deploy.

## Catatan Production Penting

Pro v1 sudah production-oriented untuk Vercel + Supabase, tetapi training ML masih berjalan di browser/TypeScript agar deployment tetap sederhana. Untuk dataset sangat besar atau AutoML enterprise, tahap berikutnya disarankan menambah ML worker backend Python/scikit-learn.

Rekomendasi batas awal:

```txt
File: 10–25 MB
Rows: 10.000–50.000
Columns: maksimum 100
Jenis data: tabular CSV/Excel
Problem utama: klasifikasi target kategorikal
```

## Batasan yang Disengaja

- Tidak untuk image/audio/video/PDF analytics.
- Tidak untuk model deep learning besar.
- Tidak menyimpan file asli ke Supabase Storage secara otomatis dari UI v1; schema dan rekomendasi bucket sudah disiapkan.
- PDF report penuh belum diaktifkan; export JSON/CSV sudah tersedia.
- Admin Control Center sudah ada sebagai UI + connected stats foundation; CRUD admin penuh bisa dilanjutkan di Pro v2.

## Cara Pakai Cepat

1. Buka website.
2. Login atau daftar akun Supabase.
3. Upload dataset CSV/Excel.
4. Pilih target prediksi.
5. Pilih fitur input.
6. Pilih algoritma atau klik bandingkan semua.
7. Pilih metode evaluasi.
8. Klik **Mulai Analisis**.
9. Lihat akurasi, F1-score, confusion matrix, feature importance.
10. Simpan dataset/project/job ke Supabase jika login.
11. Prediksi data baru atau prediksi massal.
12. Export laporan.

## Nama Produk

**DataMine Studio Pro v1**  
Tagline: **Upload Dataset. Train Models. Explain Predictions.**


## Vercel Stable Install Fix

Versi ini memakai Node.js 22.x dan npm ci stabil. Recharts 2.x sengaja dipertahankan sementara karena versi ini sudah terbukti berhasil deploy; warning Recharts tidak menggagalkan deployment. Upgrade Recharts 3 dilakukan setelah deployment stabil.
