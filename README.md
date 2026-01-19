# Konfrensi Wanita Bijak Indonesia - Frontend

Web app sistem registrasi event (Frontend Only). Backend berjalan di Google Apps Script.

## Cara Deploy ke Vercel

1.  **Persiapan File**: Pastikan file `index.html` dan `vercel.json` ada di dalam satu folder.
2.  **Push ke GitHub**: Buat repository baru di GitHub dan upload file-file tersebut.
3.  **Setup Vercel**:
    *   Buka [Vercel](https://vercel.com).
    *   Klik **Add New Project**.
    *   Import repository GitHub yang baru Anda buat.
    *   Framework Preset: pilih **Other** (karena ini HTML statis).
    *   Klik **Deploy**.

## Konfigurasi Backend

Aplikasi ini terhubung ke backend Google Apps Script.
URL Backend saat ini di `index.html`:
`https://script.google.com/macros/s/AKfycbyGrW46tDa7SdYjo7zyT-hP_aSaxF5GcMATINHgOVRcMVNGrwIVRKNCT_QOPICNal-x/exec`

Jika Anda men-deploy ulang backend Apps Script, pastikan untuk mengupdate variabel `API_URL` di dalam `index.html`.
