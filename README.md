# Tugas Pengganti Puncak MORRIS IF 26

Edit `Template-Pengganti Puncak-MORRIS-IF-26.tex`, lalu jalankan perintah ini dari folder repo untuk membuat PDF dan DOCX sekaligus.

```powershell
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File .\compile-latex.ps1 -Docx -Clean
```

- PDF tersimpan di `output/pdf/Templat-MORRIS-IF-26.pdf`.
- Salinan Word tersimpan di `output/docx/Templat-MORRIS-IF-26.docx`.
- Hilangkan `-Docx` untuk membuat PDF saja. Ganti `-Clean` dengan `-KeepAux` untuk menyimpan berkas bantu.

Kompilasi memakai XeLaTeX dari MiKTeX dan Times New Roman. Ekspor Word juga memerlukan `pdftohtml.exe` dari MiKTeX serta Python dengan paket `python-docx`. Skrip memakai Python bawaan Codex jika tersedia, lalu Python di PATH jika runtime tersebut tidak ada. Microsoft Word tidak perlu dibuka.

## Mengedit hasil

DOCX mengikuti tata letak PDF per baris. Teks dan tabel pengujian dapat diedit. Nomor halaman, rujukan, dan daftar isi berupa teks statis. Garis bingkai, bentuk vektor, dan rumus kompleks bisa berbeda dari PDF. Gunakan PDF untuk memeriksa tampilan cetak.

Simpan perubahan utama di berkas LaTeX. Kompilasi dengan `-Docx` mengganti salinan Word sebelumnya. Jika ingin menyunting DOCX secara terpisah, simpan dengan nama lain terlebih dahulu.
