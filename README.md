# Office Supplies by Mr.Rm19

Sistem otomatisasi dan  manajemen infrastruktur IT lokal yang dirancang  untuk mengoptimalkan operasional harian, pemeliharaan sistem, serta konektivitas jaringan pada komputer kerja karyawan di lingkungan perusahaan skala besar.

---

## Pengembang
* **Nama Pengembang :** Mr.Rm19
* **Tujuan Proyek    :** Menyediakan perkakas otomasi ringan berbasis VBScript (Windows Script Host) yang berjalan secara efisien tanpa membebani penggunaan RAM/CPU komputer pengguna.

---

##  Penjelasan  Fitur Modul

### 1. Panel Kendali Utama (`main_launcher.vbs`)
* **Fungsi:** Bertindak sebagai jembatan interaktif satu pintu (*GUI Box*) bagi staf IT untuk mengeksekusi semua modul tanpa harus membuka folder satu per satu.
* **Mekanisme:** Menggunakan logika pencarian jalur dinamis (*dynamic relative path*) sehingga aman dipindahkan ke direktori lokal mana pun selama struktur sub-folder tidak diubah.

### 2. Kelompok Modul: Core System
* **`system_greeting.vbs` :** Membaca nama akun aktif komputer secara dinamis dan memberikan sapaan profesional yang adaptif terhadap waktu sistem (Pagi/Siang/Sore/Malam), dilengkapi opsi interaktif menuju laman pengembang.
* **`hardware_scanner.vbs` :** Memanfaatkan kueri *Windows Management Instrumentation* (WMI) untuk mengekstrak data manufaktur, tipe CPU, arsitektur OS, total RAM, serta sisa ruang penyimpanan. Hasil audit otomatis dicetak ke dalam file teks `.txt` berbasis nama komputer.
* **`uptime_monitor.vbs` :** Menghitung selisih waktu dari *booting* terakhir sistem untuk mendeteksi PC yang jarang dimatikan oleh karyawan. Data disajikan dalam konversi format Hari, Jam, dan Menit yang mudah dipahami.
* **`safe_scheduler.vbs` :** Mengotomatiskan manajemen daya untuk efisiensi listrik kantor. Memiliki sistem hitung mundur (*countdown*) 60 detik interaktif yang memungkinkan karyawan membatalkan perintah jika harus melakukan kerja lembur.

### 3. Kelompok Modul: Network & Connectivity
* **`printer_mapper.vbs` :** Menghubungkan PC karyawan ke jalur *Print Server* korporat lewat alamat UNC secara senyap dan otomatis menetapkannya sebagai alat cetak utama (*Default Printer*).
* **`network_drive.vbs` :** Memetakan folder penyimpanan terpusat (NAS/*File Server*) menjadi partisi *drive* lokal (misal Drive Z: atau Y:) di File Explorer dengan parameter persisten (tetap terhubung setelah komputer dinyalakan ulang).
* **`wifi_config.vbs` :** Mengimpor profil keamanan Wi-Fi kantor (WPA2-PSK AES) secara otomatis menggunakan metode `netsh` latar belakang. File konfigurasi transisi langsung dihapus setelah berhasil demi menjaga keamanan kredensial kata sandi kantor.

### 4. Kelompok Modul: Maintenance & Deployment
* **`bulk_deployment.vbs` :** Memfasilitasi instalasi aplikasi kerja standar (format `.msi` atau `.exe`) dari server distribusi lokal ke PC pengguna secara massal tanpa memunculkan jendela interaksi (senyap/*silent installation*).
* **`cache_purger.vbs` :** Membaca direktori `%LOCALAPPDATA%` untuk mengosongkan folder penyimpanan *cache* Google Chrome dan Microsoft Edge guna memulihkan ruang penyimpanan hardisk yang terbuang.
* **`process_killer.vbs` :** Menyediakan kolom input bagi pengguna atau teknisi untuk mematikan secara paksa (*terminate*) aplikasi yang menggantung (*not responding/freeze*) langsung dari memori sistem.
* **`shortcut_deploy.vbs` :** Menyisipkan berkas pintasan web resmi (`.lnk`) ke area desktop pengguna agar mempermudah akses cepat seluruh karyawan menuju web portal utama perusahaan.

---

##  Panduan Penggunaan di Kantor

1. **Persiapan:** Unduh atau salin seluruh folder proyek ke komputer target atau taruh di flashdisk penunjang kerja *IT Support*.
2. **Eksekusi:** Jalankan berkas `main_launcher.vbs` dengan cara klik ganda (*double click*).
3. **Navigasi:** Masukkan nomor menu yang ingin dieksekusi pada kotak dialog yang muncul, lalu tekan **OK**.
4. **Hak Akses:** Untuk modul yang memerlukan modifikasi sistem tingkat tinggi seperti `bulk_deployment.vbs` dan `wifi_config.vbs`, pastikan *launcher* dijalankan melalui akun dengan hak akses **Administrator**.

> ⚠️ **Catatan Internal:** Dokumentasi ini dikunci dan disahkan untuk standardisasi infrastruktur IT lokal.
