# AlexNet pada Imagenette 160px

Notebook klasifikasi gambar 10 kelas memakai AlexNet dan PyTorch.

## Setup lokal (macOS/Linux)

Jalankan dari folder `imagenette-alexnet`:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
```

Install PyTorch/torchvision yang sesuai perangkat dari [panduan resmi PyTorch](https://pytorch.org/get-started/locally/). Untuk CPU, biasanya:

```bash
python -m pip install torch torchvision
python -m pip install -r requirements.txt
```

Untuk GPU NVIDIA, pilih perintah instalasi yang sesuai versi CUDA di laman resmi; jangan gunakan perintah CPU di atas. Setelah itu:

```bash
jupyter notebook AlexNet_Imagenette_160.ipynb
```

Windows PowerShell: buat venv dengan `py -m venv .venv`, aktifkan memakai `.venv\\Scripts\\Activate.ps1`, lalu jalankan perintah `python -m pip ...` yang sama.

## Dataset

Arsip `imagenette2-160.tgz` disediakan terpisah dan sengaja tidak dilacak Git. Ekstrak sehingga struktur berikut ada di dalam folder proyek:

```text
imagenette-alexnet/
  imagenette2-160/
    train/<kode-kelas>/...
    val/<kode-kelas>/...
```

macOS/Linux: `tar -xzf /path/ke/imagenette2-160.tgz`. Jika dataset belum ditemukan, notebook lokal akan meminta file arsip untuk dipilih (fitur unggah hanya tersedia di Colab); cara paling mudah adalah ekstrak manual ke folder proyek. Folder data dan arsip diabaikan oleh `.gitignore`.

## Jalankan

Aktifkan `.venv`, lalu buka notebook dan jalankan semua sel dari atas. Notebook memakai AlexNet dengan bobot acak (training dari awal), 5 epoch demonstrasi, dan memuat bobot dari epoch dengan akurasi validasi tertinggi. GPU disarankan; `BATCH_SIZE` otomatis lebih kecil di CPU. Atur `EPOCHS` untuk eksperimen lebih lama.

Metrik belum tersedia sebelum training dijalankan. Untuk mendorong proyek ke Git, commit notebook, README, requirements, dan `.gitignore`; dataset dan `.venv` tidak ikut.
