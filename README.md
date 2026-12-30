# Filee, versi sendiri

Converter file dari project terbuka [KnifeLemon/Filee](https://github.com/KnifeLemon/Filee) (lisensi MIT), ditambah mesin Microsoft Office dan update otomatis yang diurus Windows.

## Memakai

| Mau apa | Caranya |
|---|---|
| Membuka Filee | Klik dua kali `Jalankan.cmd`, atau cari **Filee** di menu Start |
| Convert | Tahan `Ctrl`, seret file, lepas di format yang muncul |
| PDF ke Word, hasil biasa berantakan | Klik kanan PDF, **Kirim ke**, **PDF ke Word (pakai Word)** |
| Cek update tanpa menunggu | Klik dua kali `Cek update sekarang.cmd` |
| Versi baru bermasalah | Klik dua kali `Kembali ke versi lama.cmd` |

Di Windows 11, **Kirim ke** ada di dalam **Tampilkan opsi lainnya**.

## Beda dengan Filee resmi

- Word, Excel, dan PowerPoint di PC ini mengerjakan dokumen Office, jadi tata letaknya sama dengan "Save as PDF". File lama (DOC, XLS, PPT) tidak butuh LibreOffice.
- Kalau Office menolak sebuah file, cara bawaan Filee yang mengerjakannya, dan Filee memberi tahu.
- Kompres PDF juga mencoba Ghostscript dan menyimpan yang terkecil. PDF berformulir dikecualikan.
- File asli tidak pernah diubah. Makro tidak dijalankan. Tautan dokumen ke internet diputus saat convert.

## Update otomatis

Task Scheduler menjalankan `alat\update.ps1` tiap hari pukul 12.30, atau begitu PC menyala kalau terlewat. Rilis baru dicek seminggu sekali.

1. Rilis resmi diambil. Tanda tangannya di GitHub harus sah.
2. Isi folder `tambahan` dipasang ke kodenya, lalu dirakit.
3. Diuji: mesin Office, uji resmi Filee, 16 contoh convert, dan membuka Filee.
4. Lolos semua: dipakai, dan Windows menampilkan notifikasi. Gagal: versi lama tetap jalan, dan notifikasinya menyebut sebabnya.

Tidak berjalan saat laptop memakai baterai. Satu versi sebelumnya selalu disimpan.

## Isi folder

| Folder | Isi |
|---|---|
| `tambahan` | Kode buatan kita. Ubah di sini, bukan di `kode` |
| `alat` | Skrip rakit, uji, update, ganti versi, dan pemasangan |
| `kode` | Kode resmi. Selalu ditimpa saat merakit |
| `versi` | Hasil rakitan. `aktif` menunjuk ke yang dipakai |
| `log` | Catatan. Mulai dari `update.txt` |

## Mengembangkan

```powershell
.\alat\rakit.ps1 -Tag v2.8.0     # rakit dan uji, hasilnya folder baru di versi
.\alat\ganti.ps1 -Nama 2.8.0-2   # pakai hasil rakitan itu
.\alat\pasang.ps1                # jadwal update, menu Start, dan Kirim ke. -Lepas untuk mencabut
```

Butuh .NET SDK 10 dan Git. Kalau folder project dipindah, jalankan `alat\ganti.ps1` ke versi yang ada dan `alat\pasang.ps1` lagi.
