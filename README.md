# Monitoring TLHP Dana Desa - Inspektorat Kab. Musi Banyuasin

Sistem Monitoring Dashboard Tindak Lanjut Hasil Pengawasan Pengelolaan Keuangan Dana Desa.

## Demo Login
- **Email:** admin@admin.com
- **Password:** admin

---

## CARA DEPLOY GRATIS (Vercel)

### Langkah 1: Buat Akun GitHub (gratis)
1. Buka https://github.com dan klik **Sign up**
2. Daftar dengan email

### Langkah 2: Upload Project ke GitHub
1. Login ke GitHub
2. Klik tombol **+** di kanan atas → **New repository**
3. Beri nama, contoh: `monitoring-dana-desa`
4. Pilih **Public**
5. Klik **Create repository**
6. Di halaman repository, klik **uploading an existing file**
7. Drag & drop SEMUA file/folder dari project ini
8. Klik **Commit changes**

### Langkah 3: Deploy ke Vercel (gratis)
1. Buka https://vercel.com dan klik **Sign Up**
2. Pilih **Continue with GitHub**
3. Setelah login, klik **Add New → Project**
4. Cari repository `monitoring-dana-desa` dan klik **Import**
5. Framework Preset: pilih **Vite**
6. Klik **Deploy**
7. Tunggu 1-2 menit, selesai!

Website Anda akan mendapat URL gratis seperti:
`https://monitoring-dana-desa.vercel.app`

---

## Alternatif: Deploy ke Netlify (gratis)

1. Buka https://netlify.com → Sign up
2. Klik **Add new site → Import an existing project**
3. Connect ke GitHub, pilih repository
4. Build command: `npm run build`
5. Publish directory: `dist`
6. Klik **Deploy site**

---

## Menjalankan di Komputer Lokal

```bash
# 1. Install Node.js dari https://nodejs.org

# 2. Buka terminal/cmd, masuk ke folder project
cd monitoring-app

# 3. Install dependencies
npm install

# 4. Jalankan
npm run dev

# 5. Buka browser: http://localhost:5173
```

---

## Catatan Penting
- Data disimpan di **localStorage** browser (per perangkat)
- Untuk database online (multi-user), perlu ditambahkan backend (Firebase/Supabase)
- Cocok untuk demo/prototype. Untuk produksi multi-user, hubungi developer.
