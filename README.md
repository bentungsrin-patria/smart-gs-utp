# SMART-GS — Integrated General Services Portal (PT UTPE)

Portal operasional terpadu berbasis **Google Apps Script** dan **Google Sheets** untuk pengelolaan aktivitas General Services (CSGS) di PT United Tractors Pandu Engineering (PATRIA).

## Link Akses Web App
* **URL Deployment (`/exec`):** `https://script.google.com/macros/s/AKfycbzchGna8Pxtsc6Vr0UCzqk_SJB5mpaPimKpOWMYDMtScZ7YCwQk_jHzhv-kplhOhM4/exec`

## Modul & Fitur Utama
1. **Transport Management System (TMS):** P2H kendaraan operasional, log perjalanan, biaya BBM/tol/parkir, serta monitoring masa berlaku STNK, KIR, dan Asuransi.
2. **P2H Mesin Scrubber (Kärcher BD 90/160 R Classic):** Inspeksi harian unit scrubber area UCKR beserta instruksi kerja.
3. **Facility & SLA Daily Report:** Checklist harian & skor SLA untuk tim Cleaning Service, Office Boy (OB), Gardener (GDR), Pest Control, dan Gondola.
4. **Gate Security Control:** Validasi keluar-masuk kendaraan operasional oleh pos satpam (driver, penumpang, tujuan, jam, dan selisih odometer KM).
5. **Pengaturan & Master Dinamis:** Kustomisasi tema tampilan, ganti/reset PIN akses, serta pengelolaan master lokasi dan item checklist SLA secara dinamis.

## Struktur File Kode
* `TMS_Backend.gs` — Backend utama (Login, TMS, Scrubber, Facility, Approval, Executive Analytics, dan helper `include()`).
* `index.html` — Antarmuka utama portal, dashboard, dan form modul inti.
* `Addon_Backend.gs` — Backend tambahan untuk Pengaturan PIN, Master Lokasi/Activity dinamis, dan Gate Security.
* `Addon_UI.html` — Antarmuka tambahan untuk modul Setting, Master SLA, Gate Security, serta penanganan sesi logout.

## Pembagian Hak Akses (Role)
* **SUPER_ADMIN / ADMIN:** Akses penuh seluruh modul, approval, executive analytics, reset PIN user, dan kelola Master SLA.
* **SECURITY:** Akses khusus modul Gate Security / Satpam.
* **USER:** Akses input laporan sesuai divisi masing-masing (TMS / Facility).
