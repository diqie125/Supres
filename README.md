# Maya Office Tools v1

Project ini TERPISAH dari Maya Tools foto. Jangan gabungkan repository, deployment, URL API, atau source code keduanya.

## Fitur awal
- Membuat DOCX, PDF, XLSX.
- Membaca metadata dasar DOCX/PDF/XLSX.
- Mengubah nilai sel XLSX dan mengganti teks sederhana di DOCX.
- API mendukung penggabungan dan pemisahan PDF.
- Pemrosesan file di browser/WebView; dokumen tidak dikirim ke server oleh library ini.

## Menjalankan
`npm install` lalu `npm run dev`.

## Deploy Vercel
Buat repository baru untuk folder ini. Import repository baru di Vercel. Root Directory harus folder yang berisi package.json. Build Command `npm run build`; Output Directory `dist`.

## API Maya
Setelah deploy, import `https://DOMAIN/maya-office-api.js?v=1`.
Contoh:
```js
const office = await import('https://DOMAIN/maya-office-api.js?v=1');
const result = await office.createWord({filename:'Catatan.docx',title:'Catatan',paragraphs:['Isi paragraf pertama','Isi paragraf kedua']});
office.download(result);
```

## Batasan yang perlu diketahui
- Penggantian teks DOCX dasar tidak selalu menemukan teks yang dipecah Word menjadi beberapa XML run; format kompleks perlu editor DOCX khusus.
- PDF-lib bisa menggabungkan/memisahkan halaman dan mengubah struktur PDF, tetapi bukan editor teks PDF penuh. Edit teks PDF memerlukan pendekatan overlay atau konversi dokumen.
- Versi pertama ini adalah fondasi. Integrasi Android Maya untuk menampilkan progress dan mengirim Blob sebagai attachment masih tahap berikutnya.
