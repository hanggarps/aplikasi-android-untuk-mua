# Launcher Makeup Artist (MUA Jadwal)

Aplikasi Android untuk makeup artist (MUA): mencatat jadwal job di kalender, menyimpan database customer, membuat invoice, dan bisa sekaligus dipakai sebagai layar utama HP (launcher).

<p>
  <img src="docs/beranda.png" width="260" alt="Beranda launcher">
  <img src="docs/kalender.png" width="260" alt="Kalender job">
</p>

<sub>Screenshot memakai data contoh.</sub>

## Fitur

- **Beranda / launcher**: jam, sapaan, job hari ini, job berikutnya, tombol cepat, dock aplikasi favorit, dan laci semua aplikasi (tekan lama ikon untuk mengatur dock).
- **Kalender bulanan**: warna sesuai status pembayaran (belum bayar, DP, lunas, batal). Geser kiri/kanan untuk pindah bulan.
- **Job**: customer, jenis acara, tanggal, jam, lokasi, jumlah orang, paket layanan, transport, diskon, pembayaran, catatan. Total dihitung otomatis.
- **Database customer**: terhubung ke job, dengan riwayat dan total transaksi.
- **Invoice**: nomor otomatis, cetak atau simpan PDF, kirim lewat WhatsApp, atau salin teks.
- **Ringkasan bulanan**: total nilai job, uang masuk, sisa tagihan.
- **Backup Excel otomatis**: setiap ada perubahan, aplikasi menulis ulang
  `Documents/MUA Jadwal/Database_Customer.xlsx` dan
  `Documents/MUA Jadwal/Database_Jadwal.xlsx`.
  Data bisa dipulihkan lewat **Pengaturan → Pulihkan dari Excel**.

## Struktur

| Bagian | Lokasi |
| --- | --- |
| Tampilan & logika (HTML/JS) | `app/src/main/assets/index.html`, `app/src/main/assets/app.js` |
| Penyimpanan file, cetak, launcher (Java) | `app/src/main/java/id/muajadwal/MainActivity.java` |
| Pustaka Excel | `app/src/main/assets/xlsx.full.min.js` (SheetJS) |
| Font | Quicksand (`app/src/main/assets/*.woff2`, SIL Open Font License) |

Data utama tersimpan di `data.json` di penyimpanan internal aplikasi. File Excel adalah cadangannya.

## Build

Perlu JDK 17+ dan Android SDK (platform 35, build-tools 35.0.0).

```bash
echo "sdk.dir=/path/ke/android-sdk" > local.properties
./gradlew assembleRelease
```

Hasilnya ada di `app/build/outputs/apk/release/app-release.apk`.

### Kunci tanda tangan

Kunci tanda tangan **tidak** disimpan di repositori ini. Tanpa kunci, APK ditandatangani dengan kunci debug.
Supaya update bisa dipasang menimpa versi lama tanpa kehilangan data, letakkan kunci yang sama di root proyek beserta `keystore.properties`:

```
storeFile=../mua-jadwal.keystore
storePassword=...
keyAlias=muajadwal
keyPassword=...
```

## Memasang di HP

1. Salin APK ke HP lalu buka.
2. Izinkan pemasangan dari sumber ini, lalu ketuk **Instal**.
3. Agar jadi layar utama: ketuk **Atur** di beranda, lalu pilih **MUA Jadwal**.
   Untuk kembali ke launcher bawaan: **Setelan → Aplikasi → Aplikasi default → Aplikasi layar utama**.
