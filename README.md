# DAikii Timbang Ingot

Demo MVP sistem timbang ingot aluminium untuk PT. Aplikasi ini memakai React, TypeScript, Vite, Tailwind CSS, PWA, dan disiapkan untuk Supabase.

## Jalankan Demo

```bash
npm install
npm run dev
```

Demo default berjalan dengan local state di browser, jadi bisa langsung dicoba tanpa Supabase.

## Role Demo

- Admin: kelola akun demo, grup, PIC, dan melihat audit log.
- Operator: pilih grup/PIC, input nomor charging, tambah berat manual, edit/hapus item, submit ke shipping.
- Shipping: melihat antrian realtime demo, koreksi berat dengan catatan, konfirmasi charging.
- Chief: dashboard read-only, filter laporan, export PDF, export CSV, print.

## Supabase Free

1. Buat project Supabase Free.
2. Jalankan isi `supabase/schema.sql` di SQL Editor Supabase.
3. Salin `.env.example` menjadi `.env`.
4. Isi `VITE_SUPABASE_URL` dan `VITE_SUPABASE_ANON_KEY`.

Versi demo UI saat ini masih memakai local state agar presentasi bisa langsung jalan. Schema dan env sudah disiapkan supaya tahap berikutnya bisa mengganti local state menjadi Supabase query/realtime.

## Build

```bash
npm run build
```

Build menghasilkan PWA installable di folder `dist`. Untuk Windows, langkah berikutnya adalah menambahkan Tauri setelah alur web disetujui.
