# Wine Quality — PCA (Unsupervised Learning)

Notebook berbahasa Indonesia: konsep, matematika, contoh manual, standardisasi, PCA, visualisasi PC1/PC2, interpretasi koefisien, dan galat rekonstruksi.

## Google Colab
1. Buka https://colab.research.google.com/.
2. File → Upload notebook → pilih Wine_Quality_PCA.ipynb.
3. Runtime → Run all. CPU cukup; CSV diunduh otomatis jika belum tersedia.

Lokal: pasang requirements.txt dalam virtual environment lalu jalankan notebook dari direktori ini. Output eksekusi dan grafik sudah disimpan dalam notebook. CSV hasil proyeksi, variasi, dan koefisien dihasilkan saat eksekusi.

PCA memakai 11 fitur kimia. quality dan wine_type hanya sebagai metadata visualisasi. Semua data digunakan untuk eksplorasi; tidak ada evaluasi prediksi pada data baru.

Sumber data: Cortez et al. (2009), UCI Wine Quality, https://doi.org/10.24432/C56S3T, CC BY 4.0. CSV asli disertakan tanpa perubahan. Pengolahan data dijelaskan dalam notebook.
