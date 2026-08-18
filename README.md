# DocuMerge Engine: Spesifikasi Teknis & Dokumentasi Arsitektur

Dokumentasi teknis mengenai mekanisme pemrosesan dokumen OpenXML (Microsoft Word `.docx` dan PowerPoint `.pptx`) secara *client-side* (100% di browser pengguna) tanpa server backend.

---

## 1. Arsitektur Dokumen OpenXML (OPC Package)

File Microsoft Office modern (`.docx` dan `.pptx`) menggunakan standar **ISO/IEC 29500 (Open Packaging Conventions)**. Format ini merupakan arsip ZIP yang berisi kumpulan dokumen XML, relasi (`.rels`), dan file biner media.

### Struktur `.docx` (WordprocessingML)
```
Document.docx (ZIP)
├── [Content_Types].xml                 # Manifest MIME-type semua part dokumen
├── _rels/.rels                         # Relasi root package
└── word/
    ├── document.xml                    # Konten utama (paragraf, tabel, teks)
    ├── header1.xml / footer1.xml       # Header dan footer dokumen
    ├── styles.xml                      # Definisi gaya font, paragraf, dan heading
    └── _rels/document.xml.rels         # Relasi internal Word (gambar, link, font)
```

### Struktur `.pptx` (PresentationML)
```
Presentation.pptx (ZIP)
├── [Content_Types].xml                 # Manifest tipe konten slide
├── _rels/.rels                         # Relasi root
└── ppt/
    ├── presentation.xml                # Struktur dan daftar slide (sldIdLst)
    ├── slides/
    │   ├── slide1.xml                  # Struktur bentuk, vektor, dan teks per slide
    │   └── _rels/slide1.xml.rels       # Relasi slide ke master layout & gambar
    ├── slideLayouts/ & slideMasters/   # Master layout dan template warna
    └── _rels/presentation.xml.rels     # Relasi slide ke manifest presentasi
```

---

## 2. Mengapa Hasil Keluaran 100% Presisi (Zero Fidelity Loss)?

Aplikasi konvensional sering mengalami distorsi format karena mengonversi dokumen ke HTML/Canvas terlebih dahulu lalu merendernya ulang. Engine ini menggunakan pendekatan **In-Place OpenXML AST Mutation**:

```
[File Template .docx/.pptx]
            │
            ▼ (Binary Reading via ArrayBuffer)
       [JSZip Engine]
            │
            ▼ (Extract XML strings)
     [DOMParser (XML)]
            │
            ▼ (In-Place Mutation pada Node <w:t> atau <a:t>)
    [XMLSerializer (XML)]
            │
            ▼ (Re-pack ZIP)
[Dokumen Baru (Presisi 100%)]
```

### Komponen yang Tetap Utuh Tanpa Modifikasi:
1. **Node Properti Gaya (`<w:rPr>`, `<a:rPr>`)**: Font family, font size, warna hex, bold, italic, kerning, underline, dan strikethrough tidak disentuh.
2. **Geometri Vektor & Shape (`<p:spPr>`, `<w:drawing>`)**: Path vektor, bezier curves, drop shadow, gradasi warna, dan koordinat posisi tetap pada unit EMU (*English Metric Units*) bawaan Microsoft Office.
3. **Master Layout & Theme (`ppt/theme/`, `word/styles.xml`)**: Skema warna korporat dan master slide tidak diubah.
4. **Media Binari (`word/media/`, `ppt/media/`)**: Gambar dan logo tidak mengalami kompresi ulang.

---

## 3. Penanganan Masalah Split-Run XML (The Split-Run Problem)

Microsoft Word dan PowerPoint sering memecah satu kata (misal: `<<NAMA>>`) menjadi beberapa run (`<w:r>` atau `<a:r>`) akibat *spellcheck*, riwayat revisi, atau penempatan kursor saat pengetikan.

### Contoh Kondisi XML yang Terpecah:
```xml
<!-- Kondisi Asli di Word XML -->
<w:p>
    <w:r><w:rPr><w:b/></w:rPr><w:t>&lt;&lt;NA</w:t></w:r>
    <w:proofErr w:type="gramStart"/>
    <w:r><w:rPr><w:b/></w:rPr><w:t>MA&gt;&gt;</w:t></w:r>
</w:p>
```
Jika hanya menggunakan `String.replace()`, tag `<<NAMA>>` tidak akan pernah ditemukan.

### Algoritma Parser Multi-Run (`doc_merger.js`):
1. **Ekstraksi Level Paragraf**: Mengiterasi seluruh elemen `<w:p>` (Word) atau `<a:p>` (PowerPoint).
2. **Concatenation**: Menggabungkan seluruh teks dari elemen anak (`<w:t>` atau `<a:t>`) dalam satu paragraf menjadi string utuh.
3. **Pattern Matching**: Mengevaluasi regex placeholder `<<TAG>>` atau `{{TAG}}` terhadap string gabungan tersebut.
4. **Targeted Replacement**: Mengganti teks placeholder dengan nilai data baris dataset.
5. **Node Distribution**:
   - Teks hasil penggantian dimasukkan ke elemen `<w:t>` pertama.
   - Atribut `xml:space="preserve"` diterapkan pada elemen `<w:t>` pertama untuk mencegah pemotongan spasi di awal/akhir teks oleh XML parser.
   - Elemen `<w:t>` berikutnya dalam paragraf tersebut dikosongkan (`""`).
   - Node styling (`<w:rPr>`) pada run pertama dipertahankan sehingga format font tidak berubah.

---

## 4. Sanitasi Karakter Khusus XML (Entity Escaping)

Nilai data yang mengandung karakter khusus di-encode ke XML entities yang valid untuk mencegah XML Parser Error (dokumen corrupt):
* `&` $\rightarrow$ `&amp;`
* `<` $\rightarrow$ `&lt;`
* `>` $\rightarrow$ `&gt;`
* `"` $\rightarrow$ `&quot;`
* `'` $\rightarrow$ `&apos;`

---

## 5. Mekanisme Penggabungan Dokumen (Multi-Record Merge)

### A. Word Single Merged Document (`.docx`)
* Mengakses root `<w:body>` di `word/document.xml`.
* Mengambil konfigurasi section halaman terakhir (`<w:sectPr>`).
* Untuk setiap baris data setelah baris pertama, disisipkan *page break* XML:
  ```xml
  <w:p>
      <w:r>
          <w:br w:type="page"/>
      </w:r>
  </w:p>
  ```
* Menduplikasi node konten body template, mengganti placeholder-nya, lalu memasukkannya ke dalam `<w:body>` sebelum `<w:sectPr>`.

### B. PowerPoint Single Merged Presentation (`.pptx`)
* Menduplikasi file slide `ppt/slides/slide1.xml` menjadi `ppt/slides/slide{N}.xml`.
* Menduplikasi file relasi `ppt/slides/_rels/slide{N}.xml.rels`.
* Mendaftarkan slide baru ke:
  1. `ppt/presentation.xml` (menambahkan `<p:sldId id="256+" r:id="rIdX"/>` di `<p:sldIdLst>`).
  2. `ppt/_rels/presentation.xml.rels` (menambahkan entry relasi tipe `.../relationships/slide`).
  3. `[Content_Types].xml` (menambahkan `<Override PartName="/ppt/slides/slide{N}.xml" .../>`).

---

## 6. Parsing Dataset Spreadsheet & Clipboard

Engine mendukung dua mode input data:
1. **File Input (`.xlsx`, `.xls`, `.csv`)**: Diproses menggunakan `SheetJS` (array buffer) menjadi JSON array.
2. **Direct Clipboard Paste**:
   - Membaca baris data teks dari textarea.
   - Menganalisis baris pertama untuk menentukan pembatas (delimiter): Tab (`\t`), Koma (`,`), Titik Koma (`;`), atau Pipe (`|`).
   - Baris pertama dipetakan sebagai header kolom, baris selanjutnya sebagai data record.

---

## 7. Batasan Teknis & Pertimbangan Memori

* **Lingkungan Eksekusi**: Seluruh operasi berlangsung di memori RAM browser (V8 Engine heap limit).
* **Ukuran Dataset**: Direkomendasikan untuk dataset hingga 1.000 record per batch. Untuk dataset di atas 2.000 record dengan template berat (>20 MB), disarankan memproses dalam beberapa batch agar tidak melebihi alokasi memori tab browser.
