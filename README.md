<div align="center">

<img src="docs/gambar/spanduk.jpg" alt="Filee Office. Converter file yang memakai Word, Excel, dan PowerPoint di PC sendiri." width="100%" />

<br/><br/>

![Windows](https://img.shields.io/badge/Windows-10_|_11-8D84EA?style=for-the-badge&labelColor=17162A)
![.NET](https://img.shields.io/badge/.NET-10-8D84EA?style=for-the-badge&logo=dotnet&logoColor=8D84EA&labelColor=17162A)
![C#](https://img.shields.io/badge/C%23-Mesin_convert-45C99A?style=for-the-badge&labelColor=17162A)
![PowerShell](https://img.shields.io/badge/PowerShell-Update_otomatis-45C99A?style=for-the-badge&labelColor=17162A)

**Tahan `Ctrl`, seret file, lepas di format yang dimau. Semuanya dikerjakan di PC sendiri.**

[Cara pakai](#cara-pakai) · [Kenapa dibuat](#kenapa-dibuat) · [Update otomatis](#update-otomatis) · [Cara kerja](#cara-kerja) · [Memasang](#memasang) · [Batasnya](#batasnya)

</div>

Filee Office adalah versi rakitan sendiri dari [Filee](https://github.com/KnifeLemon/Filee), converter terbuka buatan Myeonggu Kim (KnifeLemon) dan para kontributornya. Tambahan di repo ini: mesin Microsoft Office, kompres PDF yang lebih kuat, dan update otomatis yang menguji dirinya sebelum dipakai.

## Cara pakai

<div align="center">
<img src="docs/gambar/convert.webp" alt="Animasi: Proposal.docx diseret sambil menahan Ctrl, lingkaran pilihan format terbuka di kursor, file dilepas di PDF, dikerjakan Word, lalu Proposal.pdf muncul di sebelah file asli" width="100%" />
<br/><sub>Ilustrasi cara kerjanya</sub>
</div>

| Mau apa | Caranya |
|---|---|
| Convert file | Tahan `Ctrl`, seret file, lepas di format yang muncul |
| PDF ke Word, hasil biasa berantakan | Klik kanan PDF, **Kirim ke**, **PDF ke Word (pakai Word)** |
| Membuka Filee | `Jalankan.cmd`, atau cari **Filee** di menu Start |
| Cek update sekarang juga | `Cek update sekarang.cmd` |
| Versi baru bermasalah | `Kembali ke versi lama.cmd` |

Di Windows 11, **Kirim ke** ada di dalam **Tampilkan opsi lainnya**.

<div align="center">
<img src="docs/gambar/layar.jpg" alt="Jendela utama Filee dalam bahasa Indonesia, dengan tempat melepas file" width="88%" />
</div>

## Kenapa dibuat

Filee resmi membaca dokumen Office dengan mesinnya sendiri, supaya bisa dipakai di PC tanpa Office. Kalau Office sudah terpasang, Word dan Excel jauh lebih tahu bentuk dokumennya. Ini satu berkas Excel yang sama, diubah ke PDF dengan dua cara:

| Mesin bawaan Filee 2.8.0 | Lewat Excel, versi ini |
|:---:|:---:|
| <img src="docs/gambar/bawaan.png" alt="Hasil mesin bawaan: kolom gambar kosong, satu gambar terlepas ke bawah tabel" /> | <img src="docs/gambar/office.png" alt="Hasil lewat Excel: keempat gambar ada di barisnya masing-masing" /> |
| Gambar terlepas dari tabelnya | Sama seperti di Excel |

Pada dokumen Word 51 halaman, mesin bawaan menghasilkan 37 halaman. Lewat Word tetap 51.

Kompres PDF juga dibantu Ghostscript, lalu yang terkecil yang disimpan:

<img src="docs/gambar/kompres.svg" alt="Bagan ukuran lima PDF sesudah dikompres. Filee resmi: 100, 58, 76, 96, dan 97 persen. Versi ini: 39, 56, 70, 60, dan 72 persen." width="100%" />

## Update otomatis

<div align="center">
<img src="docs/gambar/update.webp" alt="Animasi: rilis Filee melewati pemeriksaan tanda tangan, pemasangan mesin Office, dan pengujian, lalu dipakai dan Windows menampilkan notifikasi" width="100%" />
</div>

Task Scheduler Windows yang menjalankannya, tanpa perlu dibuka atau diingat.

1. Rilis resmi dicek seminggu sekali. Tanda tangan pembuatnya harus sah.
2. Tambahan dari repo ini dipasang ke kode barunya, lalu dirakit.
3. Hasilnya diuji: mesin Office, sekitar 8.800 uji resmi Filee, 16 contoh convert, dan membuka aplikasinya.
4. Lolos semua: dipakai, dan Windows menampilkan notifikasi. Gagal satu saja: versi lama tetap jalan, dan notifikasinya menyebut sebabnya.

Update ditunda saat laptop memakai baterai, dan menunggu kalau Filee sedang bekerja.

## Cara kerja

```mermaid
flowchart LR
  A[File diseret] --> B{Dokumen Office?}
  B -->|Ya| C[Word, Excel, PowerPoint<br/>tanpa jendela]
  B -->|Bukan| D[Mesin Filee, FFmpeg,<br/>Ghostscript]
  C -->|Office menolak| D
  C --> E[Hasil di sebelah file asli]
  D --> E
```

Yang dijaga saat Office bekerja di balik layar:

- **File asli tidak pernah dibuka.** Office hanya menerima salinannya.
- **Makro dimatikan**, dan tautan dokumen ke internet atau komputer lain diputus.
- **Tidak macet.** Dialog tersembunyi ditutup, dan Office yang berhenti merespons dihentikan sesudah 5 menit.
- **Office yang sedang dipakai tidak ikut tertutup.**

| Folder | Isi |
|---|---|
| [`tambahan`](tambahan) | Kode tambahan: mesin Office, penjaga prosesnya, pemeriksa formulir PDF, dan ujinya |
| [`alat`](alat) | Merakit, menguji, memperbarui, berganti versi, dan memasang |
| [`docs/sumber`](docs/sumber) | Pembuat gambar dan animasi README ini |

Kode Filee sendiri tidak disalin ke sini. Skripnya mengambil langsung dari repo resmi, lalu hanya mengubah dua baris di dalamnya.

## Memasang

Butuh Windows 10 atau 11, [.NET SDK 10](https://dotnet.microsoft.com/download), Git, dan ruang sekitar 8 GB. Microsoft Office opsional: tanpa Office, mesin bawaan Filee yang dipakai. Untuk video dan audio, FFmpeg bisa diunduh dari halaman **Engine** di Filee.

Unduh repo ini, buka PowerShell di foldernya, lalu:

```powershell
Set-ExecutionPolicy -Scope Process Bypass
.\alat\siapkan.ps1               # mengambil kode resmi Filee
.\alat\rakit.ps1 -Tag v2.8.0     # merakit dan menguji, beberapa menit
.\alat\ganti.ps1 -Nama 2.8.0     # memakai hasil rakitannya
.\alat\pasang.ps1                # jadwal update, menu Start, dan Kirim ke
```

Jendela Filee memakai bahasa Indonesia. Untuk bahasa lain, misalnya Inggris: `.\alat\pasang.ps1 -Bahasa en`.

Untuk mencabutnya: `.\alat\pasang.ps1 -Lepas`, lalu hapus foldernya. Kalau foldernya dipindah, jalankan lagi `ganti.ps1` dan `pasang.ps1`.

**Mengubah kodenya:** ubah di `tambahan`, bukan di `kode`, karena `kode` ditimpa setiap merakit. Catatan prosesnya ada di `log\update.txt`.

## Batasnya

- PDF ke Word tidak bisa dijamin sama persis, dengan mesin apa pun.
- PDF berformulir tidak lewat Ghostscript, supaya kolom isiannya tidak hilang.
- Hasil rakitan sendiri tidak bertanda tangan digital, jadi Smart App Control di Windows bisa memblokirnya.
- Kalau Filee resmi mengubah bagian yang disentuh tambahan ini, update berhenti di versi lama sampai kodenya disesuaikan.

## Lisensi dan kredit

Kode di repo ini berlisensi [MIT](LICENSE), © 2026 Ridho Arifandi.

[Filee](https://github.com/KnifeLemon/Filee) © 2026 Myeonggu Kim (KnifeLemon) dan para kontributor, juga berlisensi MIT. Repo ini bukan rilis resmi Filee. Ghostscript yang diunduh saat merakit berlisensi AGPL-3.0. Microsoft Office, Word, Excel, dan PowerPoint adalah merek dagang Microsoft.
