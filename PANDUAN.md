# Aplikasi Input Peserta Pendidikan: panduan pasang

## Coba dulu di laptop (opsional, pakai data karangan)

```
pip install -r requirements.txt
python -m streamlit run app.py
```

Buka halaman **Pendidikan**, upload Excel Monitoring, lalu coba **Input peserta**.

## Pasang di Azure

Ganti `rg-pendidikan` dan `NAMA-APP` dengan nama milikmu. `NAMA-APP` harus unik.

### 1. Buat database
Di portal.azure.com, cari **Azure Database for PostgreSQL flexible servers** → **Create**.
- Resource group: `rg-pendidikan`
- Workload: Development, ukuran paling kecil dulu
- Authentication: PostgreSQL authentication. Buat username dan password **huruf dan angka saja**, supaya alamat database tidak rusak
- Networking: ikuti aturan IT. Kalau memakai public access, centang **Allow public access from any Azure service**. Kalau IT meminta private access, Web App perlu disambungkan ke VNet yang sama

Setelah jadi, buka **Databases** → **Add** → beri nama `peserta`.

### 2. Buat Web App
Cari **App Services** → **Create** → **Web App**.
- Publish: Code
- Runtime: Python 3.13
- Operating system: Linux
- Region: sama dengan database
- Paket: Basic B1 cukup untuk percobaan

### 3. Nyalakan login kantor (jangan dilewati)
Web App → **Authentication** → **Add identity provider** → **Microsoft**.
- Supported account types: Current tenant, single tenant
- Restrict access: Require authentication

Lalu **Microsoft Entra ID** → **Enterprise applications** → pilih aplikasi ini → **Properties** → **Assignment required? = Yes**. Di **Users and groups**, tambahkan orang yang boleh masuk. Langkah ini mungkin perlu dilakukan IT.

Aplikasi sengaja menolak dibuka di Azure kalau login ini belum aktif.

### 4. Isi pengaturan
Web App → **Settings** → **Environment variables** → tambahkan:

| Name | Value |
|---|---|
| `DATABASE_URL` | `postgresql://USER:PASSWORD@NAMA-SERVER.postgres.database.azure.com:5432/peserta?sslmode=require` |
| `ADMIN_EMAIL` | email kantor admin, pisahkan dengan koma |
| `SCM_DO_BUILD_DURING_DEPLOYMENT` | `true` |

Lalu **Configuration** → **Stack settings** → **Startup command**:

```
python -m streamlit run app.py --server.port 8000 --server.address 0.0.0.0
```

Di **General settings**, nyalakan **Web sockets** (kalau ada), **Session affinity**, dan **HTTPS only**.

### 5. Kirim aplikasinya
Di portal, buka **Cloud Shell** (ikon `>_` di atas) → Bash → **Manage files** → **Upload** → `aplikasi-peserta.zip`. Lalu jalankan:

```
az webapp deploy --resource-group rg-pendidikan --name NAMA-APP --src-path aplikasi-peserta.zip --type zip
```

Tunggu beberapa menit, lalu buka alamat di **Default domain**.

### 6. Isi data awal
1. Admin upload Excel Monitoring di halaman **Pendidikan**. Ulangi tiap kali Excel berubah.
2. Upload daftar peserta 30 hari terakhir: di **Input peserta**, centang **Tampilkan pendidikan yang sudah selesai**. Tanpa ini, aturan 30 hari belum lengkap.

## Kalau bermasalah
- **Login Microsoft belum aktif:** cek langkah 3.
- **Application Error:** cek Startup command dan `DATABASE_URL`, lalu lihat **Log stream**.
- **Layar loading terus:** cek Web sockets.

## Aturan yang dipakai
Ada di `aturan.py`.

| Aturan | Hasil |
|---|---|
| PN sama, tanggal pendidikan beririsan | Ditolak |
| PN sama, jarak antar pendidikan 1–30 hari | Perlu konfirmasi dan alasan |
| Region 01–18, uker dan orgeh sama, di pendidikan yang sama | Ditolak |
| Ruangan sama di tanggal yang sama | Ditolak |

Setelah mengubah kode, jalankan `python tes.py`. Tes ini memakai database sementara, bukan data asli.
