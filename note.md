Solusi
Anda tidak perlu mengubah kode script (Code.gs). Anda hanya perlu mengubah data di Google Sheet.

Langkah Perbaikan:

Buka Sheet Config.

Cari baris EVENTBRITE_EVENT_STATUSES (Baris 4).

Ubah nilai di kolom Value (Kolom B) dari:
live,started

Menjadi:
live,started,ended,completed

Simpan Sheet, lalu jalankan fungsi syncAll() lagi secara manual untuk mengetes.

Penjelasan Tambahan (Opsional)
Secara default, kode Anda sudah memiliki logika time_filter yang benar (|| "all"), yang artinya script mencoba mengambil semua waktu. Namun, filter status bekerja lebih kuat daripada time_filter. Jika Anda meminta "Semua Waktu" tapi statusnya harus "Live", maka event tahun 2026 yang sudah selesai (ended) tetap tidak akan muncul.

Jika setelah menambahkan ended data yang masuk terlalu banyak (misal event tahun 2023-2025 ikut masuk), baru kita perlu memfilter tahunnya secara spesifik di dalam kode.

Apakah Anda ingin saya bantu buatkan filter tambahan di script agar hanya mengambil tahun 2026 saja (jika nanti data tahun-tahun sebelumnya ikut masuk)?