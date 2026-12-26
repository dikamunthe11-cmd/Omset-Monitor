# OMSET MONITOR

Dashboard Flask untuk memeriksa revenue dari empat provider sekaligus.

## Format CSV
Header wajib: `user_id,nama_toko`
Satu toko per baris. Ganti contoh User ID dengan User ID yang benar.

## Environment Variables di Render
- `DASHBOARD_PASSWORD`: password untuk membuka dashboard
- `FLASK_SECRET_KEY`: secret session (Render blueprint dapat membuat otomatis)
- `LUNAQRIS_TOKEN`
- `QRISELITE_TOKEN`
- `QRISMVP_TOKEN`
- `QRISKD_TOKEN`

Masukkan token sebagai secret di Render, jangan di GitHub atau CSV.

## Deploy
Build command: `pip install -r requirements.txt`
Start command: `gunicorn app:app --workers 1 --threads 8 --timeout 300`

## Catatan
Aplikasi menjalankan request secara berurutan untuk setiap toko dan provider. Pastikan penggunaan API sesuai izin provider. Response revenue yang tidak sesuai format `content.revenue` akan ditandai ERROR.
