/* Amajing Sheet — pilihan bahasa (Indonesia / English)
   Teks antarmuka ditulis dalam bahasa Indonesia di kode. Saat bahasa Inggris dipilih,
   pengamat DOM menerjemahkan teks & atribut (title, placeholder, aria-label) memakai kamus di bawah.
   Isi sel, nama sheet dan nama file tidak pernah diterjemahkan (elemen bertanda data-noi18n). */
(function () {
  'use strict';
  const KEY = 'amjsheet.lang';
  let lang = 'id';
  try { if (localStorage.getItem(KEY) === 'en') lang = 'en'; } catch (e) { /* abaikan */ }

  const D = {
    // --- kepala & menu ---
    'Nama dokumen': 'Document name', 'Edit': 'Edit', 'Sisip': 'Insert', 'Format': 'Format', 'Data': 'Data', 'Bantuan': 'Help',
    'Tersimpan': 'Saved', 'Semua perubahan disimpan otomatis di perangkat ini': 'All changes are saved automatically on this device',
    'Simpan .xlsx': 'Save .xlsx', 'Simpan ke file Excel (Ctrl+S)': 'Save to an Excel file (Ctrl+S)', 'Menyimpan…': 'Saving…', 'Belum ada perubahan': 'No changes yet',
    'Tersimpan di perangkat': 'Saved on device', 'Gagal menyimpan otomatis': 'Auto-save failed',
    'Alat format': 'Formatting tools',
    'Urungkan (Ctrl+Z)': 'Undo (Ctrl+Z)', 'Ulangi (Ctrl+Y)': 'Redo (Ctrl+Y)', 'Format angka': 'Number format',
    'Umum': 'General', 'Angka 1.000': 'Number 1,000', 'Angka 1.000,00': 'Number 1,000.00', 'Rupiah': 'Rupiah', 'Persen': 'Percent', 'Persen 0,00%': 'Percent 0.00%',
    'Tanggal 09/12/2026': 'Date 09/12/2026', 'Tanggal 9 Desember 2026': 'Long date (9 Desember 2026)', 'Hari, tanggal': 'Day, date', 'Jam 13:30': 'Time 13:30', 'Teks': 'Text', 'Kustom': 'Custom',
    'Format Rupiah': 'Rupiah format', 'Format persen': 'Percent format', 'Kurangi desimal': 'Fewer decimals', 'Tambah desimal': 'More decimals',
    'Ukuran huruf': 'Font size', 'Ukuran huruf (ketik angka lalu Enter)': 'Font size (type a number, then Enter)', 'Pilih ukuran huruf': 'Choose font size',
    'Ukuran huruf harus angka 1 sampai 409': 'Font size must be a number from 1 to 409',
    'Tebal (Ctrl+B)': 'Bold (Ctrl+B)', 'Miring (Ctrl+I)': 'Italic (Ctrl+I)', 'Garis bawah (Ctrl+U)': 'Underline (Ctrl+U)', 'Coret': 'Strikethrough',
    'Warna huruf (pakai warna di garis bawah)': 'Font color (applies the color shown underneath)', 'Pilih warna huruf': 'Choose font color',
    'Warna isi sel (pakai warna di garis bawah)': 'Fill color (applies the color shown underneath)', 'Pilih warna isi sel': 'Choose fill color',
    'Warna huruf': 'Font color', 'Warna isi': 'Fill color', 'Otomatis (hitam)': 'Automatic (black)', 'Tanpa warna': 'No fill',
    'Rata kiri': 'Align left', 'Rata tengah': 'Center', 'Rata kanan': 'Align right', 'Bungkus teks (teks turun ke baris baru)': 'Wrap text (text flows to new lines)',
    'Garis tepi': 'Borders', 'Gabung sel': 'Merge cells', 'Jumlah otomatis (Alt+=)': 'AutoSum (Alt+=)',
    'Urutkan A→Z / kecil→besar': 'Sort A→Z / smallest→largest', 'Urutkan Z→A / besar→kecil': 'Sort Z→A / largest→smallest',
    'Sisipkan gambar': 'Insert picture', 'Sisipkan grafik': 'Insert chart', 'Filter': 'Filter', 'Bekukan baris/kolom': 'Freeze rows/columns', 'Cari & ganti (Ctrl+F)': 'Find & replace (Ctrl+F)',
    'Alamat sel': 'Cell address', 'Sisipkan fungsi': 'Insert function', 'Isi sel / rumus': 'Cell content / formula', 'Penyunting sel': 'Cell editor',
    'Tambah sheet': 'Add sheet', 'Perbesar/perkecil': 'Zoom', 'Dibuat oleh': 'Made by', '💬 Kirim masukan': '💬 Send feedback', '☕ Traktir kopi': '☕ Buy me a coffee', '⬇️ Instal': '⬇️ Install',
    'Bahasa / Language': 'Bahasa / Language', 'Ganti bahasa': 'Change language',
    // --- menu File/Edit/... ---
    'Buku kerja baru': 'New workbook', 'Buka file Excel / CSV…': 'Open Excel / CSV file…', 'Dokumen tersimpan…': 'Saved documents…',
    'Simpan ke file .xlsx': 'Save to .xlsx file', 'Simpan sebagai…': 'Save as…', 'Unduh CSV (sheet ini)': 'Download CSV (this sheet)', 'Cetak / simpan PDF': 'Print / save PDF',
    'Urungkan': 'Undo', 'Ulangi': 'Redo', 'Potong': 'Cut', 'Salin': 'Copy', 'Tempel': 'Paste', 'Tempel nilai saja': 'Paste values only',
    'Isi ke bawah': 'Fill down', 'Isi ke kanan': 'Fill right', 'Hapus isi': 'Clear contents', 'Hapus format': 'Clear formatting', 'Hapus semua': 'Clear all', 'Cari & ganti': 'Find & replace',
    'Catatan…': 'Note…', 'Edit catatan…': 'Edit note…', 'Sisipkan catatan…': 'Insert note…', 'Hapus catatan': 'Delete note', 'Pilih dari daftar': 'Pick from list',
    'Format bersyarat…': 'Conditional formatting…', 'Hapus format bersyarat di pilihan': 'Clear conditional formatting in selection', 'Daftar pilihan (dropdown)…': 'Dropdown list…',
    'Format bersyarat': 'Conditional formatting', 'Berlaku untuk sel': 'Applies to cells', 'Aturan': 'Rule', 'Nilai': 'Value', 'Sampai': 'To', 'Tambah aturan': 'Add rule', 'Aturan di sheet ini': 'Rules on this sheet',
    'Naikkan prioritas': 'Raise priority', 'Hapus aturan': 'Delete rule', 'Daftar pilihan (dropdown)': 'Dropdown list', 'Untuk sel': 'For cells',
    'Pilihan, dipisah koma — atau alamat sumber, mis. =$F$2:$F$10': 'Choices separated by commas — or a source range, e.g. =$F$2:$F$10',
    'Tolak isian yang tidak ada di daftar': 'Reject entries that are not in the list', 'Hapus daftar': 'Remove list', 'Ya, Tidak, Mungkin': 'Yes, No, Maybe', 'Pilih dari daftar (Alt+↓)': 'Pick from list (Alt+↓)',
    'Gambar…': 'Picture…', 'Grafik…': 'Chart…', 'Baris di atas': 'Row above', 'Baris di bawah': 'Row below', 'Kolom di kiri': 'Column left', 'Kolom di kanan': 'Column right',
    'Sheet baru': 'New sheet', 'Fungsi…': 'Function…', 'Tanggal hari ini': "Today's date", 'Jam sekarang': 'Current time',
    'Tebal': 'Bold', 'Miring': 'Italic', 'Garis bawah': 'Underline', 'Format angka kustom…': 'Custom number format…', 'Garis tepi…': 'Borders…', 'Gabung / lepas sel': 'Merge / unmerge cells', 'Bungkus teks': 'Wrap text',
    'Lebar kolom…': 'Column width…', 'Tinggi baris…': 'Row height…', 'Sesuaikan lebar kolom otomatis': 'AutoFit column width',
    'Sembunyikan baris': 'Hide rows', 'Tampilkan baris': 'Show rows', 'Sembunyikan kolom': 'Hide columns', 'Tampilkan kolom': 'Show columns',
    'Matikan filter': 'Turn off filter', 'Pasang filter': 'Turn on filter', 'Hapus baris duplikat…': 'Remove duplicate rows…',
    'Bekukan baris atas': 'Freeze top row', 'Bekukan 2 baris atas': 'Freeze top 2 rows', 'Bekukan kolom pertama': 'Freeze first column', 'Bekukan sampai sel aktif': 'Freeze up to active cell', 'Lepas bekuan': 'Unfreeze',
    'Pintasan keyboard': 'Keyboard shortcuts', 'Daftar fungsi': 'Function list', 'Tentang Amajing Sheet': 'About Amajing Sheet',
    'Semua garis': 'All borders', 'Garis luar': 'Outside borders', 'Garis luar tebal': 'Thick outside borders', 'Garis atas': 'Top border', 'Garis bawah tebal': 'Thick bottom border', 'Tanpa garis': 'No border',
    // --- klik kanan ---
    'Sisipkan baris di atas': 'Insert row above', 'Sisipkan baris di bawah': 'Insert row below', 'Sisipkan kolom di kiri': 'Insert column left', 'Sisipkan kolom di kanan': 'Insert column right',
    'Hapus baris': 'Delete rows', 'Hapus kolom': 'Delete columns', 'Kosongkan baris': 'Clear rows', 'Kosongkan kolom': 'Clear columns', 'Sesuaikan lebar otomatis': 'AutoFit width',
    'Tampilkan kolom tersembunyi': 'Unhide columns', 'Tampilkan baris tersembunyi': 'Unhide rows', 'Urutkan A→Z': 'Sort A→Z', 'Urutkan Z→A': 'Sort Z→A',
    'Ganti nama': 'Rename', 'Duplikat': 'Duplicate', 'Geser ke kiri': 'Move left', 'Geser ke kanan': 'Move right', 'Hapus sheet': 'Delete sheet',
    // --- gambar ---
    'Posisi gambar': 'Picture position', 'Posisi:': 'Position:', 'Di dalam sel': 'In cell', 'Di atas teks': 'Over text', 'Di bawah teks': 'Behind text',
    'Pilihan lain': 'More options', 'Ukuran asli': 'Original size', 'Unduh gambar': 'Download picture', 'Hapus gambar': 'Delete picture',
    'Bawa ke depan': 'Bring to front', 'Kirim ke belakang': 'Send to back', 'Pilih gambar di bawah teks': 'Select the picture behind text',
    'File ini bukan gambar': 'This file is not a picture', 'Gambar tidak bisa dibaca': 'The picture could not be read', 'Gambar dihapus': 'Picture deleted',
    'Gambar disisipkan. Atur posisinya lewat tombol di atas gambar.': 'Picture inserted. Set its position with the buttons above it.',
    // --- grafik ---
    'Edit grafik…': 'Edit chart…', 'Edit grafik': 'Edit chart', 'Unduh sebagai gambar (PNG)': 'Download as picture (PNG)', 'Hapus grafik': 'Delete chart',
    'Grafik dihapus': 'Chart deleted', 'Grafik diperbarui': 'Chart updated', 'Grafik disisipkan. Seret untuk memindah, tarik sudutnya untuk mengubah ukuran.': 'Chart inserted. Drag to move it, drag a corner to resize.',
    'Kolom': 'Column', 'Kolom bertumpuk': 'Stacked column', 'Batang': 'Bar', 'Batang bertumpuk': 'Stacked bar', 'Garis': 'Line', 'Area': 'Area', 'Pai': 'Pie', 'Donat': 'Doughnut', 'Sebar (XY)': 'Scatter (XY)',
    'Judul': 'Title', '(tanpa judul)': '(no title)', 'Pakai pilihan': 'Use selection', 'Pilih sel di lembar, lalu klik ini': 'Select cells on the sheet, then click this', 'mis. A1:C7': 'e.g. A1:C7',
    'Seri diambil dari': 'Series in', 'Baris': 'Rows', 'Legenda': 'Legend', 'Otomatis': 'Automatic', 'Bawah': 'Bottom', 'Kanan': 'Right', 'Atas': 'Top', 'Sembunyikan': 'Hide',
    'Tampilkan angka di grafik': 'Show values on chart', 'Belum ada data angka untuk grafik ini.': 'There is no numeric data for this chart yet.',
    'Tidak ada angka di rentang ini. Pilih kolom/baris yang berisi angka.': 'There are no numbers in this range. Select columns/rows that contain numbers.',
    'Tidak ada kolom angka di data ini.': 'This data has no numeric columns.', 'Isi alamat data dulu.': 'Enter the data range first.',
    'Alamat data tidak dikenal. Contoh: A1:C7 atau Sheet2!B2:D10': 'Unknown data range. Example: A1:C7 or Sheet2!B2:D10', 'Alamat data tidak dikenal. Contoh: B1:B6, F1:F6': 'Unknown data range. Example: B1:B6, F1:F6',
    'Pilih dulu data yang mau dibuat grafik, mis. kolom nama + kolom angka': 'First select the data for the chart, e.g. a name column + a number column',
    'Sisipkan': 'Insert', 'Simpan': 'Save',
    // --- dialog umum ---
    'Batal': 'Cancel', 'Terapkan': 'Apply', 'Tutup': 'Close', 'OK': 'OK', 'Hapus': 'Delete', 'Gabung': 'Merge', 'Cari': 'Find', 'Ganti': 'Replace', 'Ganti semua': 'Replace all', 'Cari berikutnya': 'Find next', 'Ganti dengan': 'Replace with',
    'Bedakan huruf besar/kecil': 'Match case', 'Seluruh isi sel harus sama': 'Match entire cell contents', 'Cari di dalam rumus juga': 'Also search inside formulas',
    'Tidak ditemukan.': 'Not found.', 'Cari / ganti': 'Find / replace',
    'Format angka kustom': 'Custom number format', 'Kode format (seperti di Excel)': 'Format code (as in Excel)', 'Contoh:': 'Examples:', 'Pratinjau:': 'Preview:',
    'Lebar kolom': 'Column width', 'Tinggi baris': 'Row height', 'Ukuran (piksel)': 'Size (pixels)',
    'Hapus baris duplikat': 'Remove duplicate rows', 'Area:': 'Range:', 'Baris pertama adalah judul': 'First row is a header', 'Dianggap sama bila kolom ini sama': 'Rows count as duplicates when these columns match', 'Hapus duplikat': 'Remove duplicates',
    'Sisipkan fungsi': 'Insert function', 'Cari fungsi, mis. jumlah, cari, tanggal…': 'Search functions, e.g. sum, lookup, date…',
    'Dokumen tersimpan': 'Saved documents', 'Tersimpan otomatis di browser perangkat ini. Untuk cadangan atau berbagi, simpan sebagai .xlsx.': 'Saved automatically in this device’s browser. To back up or share, save as .xlsx.',
    '+ Buku kerja baru': '+ New workbook', 'Hapus dokumen': 'Delete document', '(terbuka)': '(open)', 'Dokumen dihapus': 'Document deleted',
    'Gabung sel': 'Merge cells', 'Gabungan sel dilepas': 'Cells unmerged', 'Pilih beberapa sel dulu untuk digabung': 'Select several cells to merge first', 'Tidak bisa menggabung satu kolom/baris penuh': 'Cannot merge a whole column/row',
    // --- filter ---
    '↑ Urutkan A→Z': '↑ Sort A→Z', '↓ Urutkan Z→A': '↓ Sort Z→A', 'Cari…': 'Search…', '(Pilih semua)': '(Select all)', 'Hapus filter kolom': 'Clear column filter', '(Kosong)': '(Blanks)',
    'Filter aktif — klik tombol ▾ di baris judul': 'Filter on — click the ▾ buttons in the header row', 'Filter dimatikan': 'Filter turned off',
    // --- pesan ---
    'Dipotong': 'Cut', 'Dipotong — tempel di tujuan': 'Cut — paste at the destination', 'Disalin': 'Copied', 'Tekan Ctrl+V untuk menempel': 'Press Ctrl+V to paste',
    'Area terlalu besar untuk disalin': 'The area is too large to copy', 'Area terlalu besar untuk dicetak. Pilih bagian yang mau dicetak dulu.': 'The area is too large to print. Select the part to print first.',
    'Browser memblokir cetak di sini': 'The browser blocked printing here', 'Tidak ada yang bisa diurungkan': 'Nothing to undo',
    'Nama sheet sudah dipakai': 'That sheet name is already used', 'Minimal harus ada satu sheet': 'There must be at least one sheet', 'Sheet tidak ada': 'Sheet not found',
    'Tidak ada baris duplikat': 'No duplicate rows', 'Tidak ada data untuk diurutkan': 'No data to sort', 'Lepas dulu sel yang digabung di area ini sebelum mengurutkan': 'Unmerge the merged cells in this area before sorting',
    'Pilih tabel data (dengan baris judul) dulu': 'Select a data table (with a header row) first', 'Pilih tabel datanya dulu': 'Select the data table first',
    'File .xls (Excel lama) belum bisa dibuka. Di Excel, pilih Simpan Sebagai → .xlsx dulu.': 'Old .xls files cannot be opened yet. In Excel, use Save As → .xlsx first.',
    'Buku kerja baru dibuat. Yang lama tetap ada di File → Dokumen tersimpan': 'New workbook created. The old one is still in File → Saved documents',
    'Lepas file .xlsx / .csv untuk membuka': 'Drop an .xlsx / .csv file to open it', 'Alamat tidak dikenal. Contoh: B12 atau A1:D20': 'Unknown address. Example: B12 or A1:D20',
    'IndexedDB tidak tersedia': 'IndexedDB is not available',
    // --- status bar ---
    'Jumlah:': 'Sum:', 'Rata-rata:': 'Average:', 'Hitung:': 'Count:', 'Min:': 'Min:', 'Maks:': 'Max:',
    // --- pintasan ---
    'Simpan isi & pindah ke bawah / kanan': 'Confirm entry & move down / right', 'Batal edit': 'Cancel edit', 'Edit sel': 'Edit cell', 'F2 / klik dua kali': 'F2 / double-click',
    'Baris baru di dalam sel': 'New line inside a cell', 'Isi semua sel terpilih dengan teks yang sama': 'Fill all selected cells with the same text',
    'Salin / potong / tempel (bisa dari & ke Excel)': 'Copy / cut / paste (works with Excel too)', 'Urungkan / ulangi': 'Undo / redo', 'Tebal / miring / garis bawah': 'Bold / italic / underline',
    'Isi ke bawah / ke kanan': 'Fill down / right', 'Cari / ganti': 'Find / replace', 'Lompat ke ujung data': 'Jump to the edge of the data', 'Perluas pilihan': 'Extend selection',
    'Pilih kolom / baris': 'Select column / row', 'Pilih semua': 'Select all', 'Jumlah otomatis': 'AutoSum', 'Cetak / PDF': 'Print / PDF', 'Buka file': 'Open file',
    'Isi seri: 1,2,3 · Senin, Selasa · Jan, Feb': 'Fill a series: 1,2,3 · Mon, Tue · Jan, Feb', 'Seret kotak kecil di pojok pilihan': 'Drag the small square at the corner of the selection',
    'Mulai rumus. Klik sel lain untuk memasukkan alamatnya': 'Starts a formula. Click another cell to insert its address', 'Ketik =': 'Type =',
    'Ctrl+Panah': 'Ctrl+Arrow', 'Shift+Panah': 'Shift+Arrow', 'Ctrl+Spasi / Shift+Spasi': 'Ctrl+Space / Shift+Space',
    // --- tentang ---
    'Spreadsheet gratis yang berjalan di browser, tanpa akun dan tanpa internet setelah dibuka sekali. Data tersimpan otomatis di perangkat ini saja.': 'A free spreadsheet that runs in the browser, with no account and no internet needed after the first visit. Data is saved automatically on this device only.',
  };
  // pesan yang berisi angka/nama
  const P = [
    [/^(\d+) baris disisipkan$/, '$1 row(s) inserted'], [/^(\d+) kolom disisipkan$/, '$1 column(s) inserted'],
    [/^(\d+) baris dihapus$/, '$1 row(s) deleted'], [/^(\d+) kolom dihapus$/, '$1 column(s) deleted'],
    [/^(\d+) dari (\d+) baris ditampilkan$/, '$1 of $2 rows shown'],
    [/^(\d+) baris duplikat dihapus, (\d+) baris unik tersisa$/, '$1 duplicate row(s) removed, $2 unique row(s) left'],
    [/^Diurutkan (A→Z|Z→A) menurut kolom ([A-Z]+)( \(baris judul tidak ikut\))?$/, (m, a, c, h) => 'Sorted ' + a + ' by column ' + c + (h ? ' (header row kept)' : '')],
    [/^Gambar sekarang di dalam sel ([A-Z]+\d+) dan ikut ukuran sel$/, 'The picture is now inside cell $1 and follows its size'],
    [/^Membuka ([\s\S]+)…$/, 'Opening $1…'], [/^Gagal membuka: ([\s\S]*)$/, 'Could not open: $1'], [/^Gagal membuat file: ([\s\S]*)$/, 'Could not create the file: $1'],
    [/^Tersimpan ke ([\s\S]+)$/, 'Saved to $1'], [/^File ([\s\S]+)\.xlsx diunduh$/, 'File $1.xlsx downloaded'],
    [/^Terbuka: ([\s\S]+?) \((\d+) sheet, ([\d.,]+) sel((?:, \d+ grafik)?)((?:, \d+ gambar)?)\)((?:\. Perhatian: \d+ bentuk\/objek[\s\S]*)?)$/, (m, f, s, c, g, i, w) => 'Opened: ' + f + ' (' + s + ' sheet(s), ' + c + ' cells' + g.replace('grafik', 'chart(s)') + i.replace('gambar', 'picture(s)') + ')' + (w ? '. Note: ' + /\d+/.exec(w)[0] + ' shape(s)/object(s) in this file are not supported and will not be saved.' : '')],
    [/^Ketemu di ([A-Z]+\d+)$/, 'Found at $1'], [/^(\d+) sel diganti\.$/, '$1 cell(s) replaced.'],
    [/^Hapus sheet "([\s\S]*)"\? \(Bisa dibatalkan dengan Urungkan\)$/, 'Delete sheet "$1"? (You can undo this)'],
    [/^Hapus "([\s\S]*)" dari perangkat ini\? Ini tidak bisa dibatalkan\.$/, 'Delete "$1" from this device? This cannot be undone.'],
    [/^Hanya isi sel kiri-atas yang dipertahankan\. Isi (\d+) sel lainnya akan dihapus\.$/, 'Only the top-left cell keeps its content. The content of $1 other cell(s) will be deleted.'],
    [/^Grafik pai hanya memakai seri pertama \(([\s\S]*)\)\.$/, 'A pie chart only uses the first series ($1).'],
    [/^Dari file \((\d+) seri\) — isi untuk mengganti$/, 'From file ($1 series) — type to replace'],
    [/^Tampilkan nilai di kolom ([A-Z]+)$/, 'Show values in column $1'], [/^Bekukan sampai sel aktif \(([A-Z]+\d+)\)$/, 'Freeze up to active cell ($1)'],
    [/^Kustom: ([\s\S]*)$/, 'Custom: $1'], [/^\((\d+) baris\)$/, '($1 rows)'], [/^(\d+) sheet$/, '$1 sheet(s)'], [/^Kolom ([A-Z]+)$/, 'Column $1'],
    [/^Hapus "([\s\S]*)"$/, 'Delete "$1"'], [/^Seri (\d+)$/, 'Series $1'],
  ];
  // pola P untuk kata yang sama dengan isi sel umum ("Kolom X", "Seri 1") hanya dipakai di luar elemen data

  function tr(s, force) {
    if ((lang !== 'en' && !force) || !s) return s;
    const m = /^(\s*)([\s\S]*?)(\s*)$/.exec(s); const core = m[2]; if (!core) return s;
    const ck = /^(✓\s*)([\s\S]+)$/.exec(core); if (ck) { const r = tr(ck[2], force); return r === ck[2] ? s : m[1] + ck[1] + r + m[3]; }
    let t = Object.prototype.hasOwnProperty.call(D, core) ? D[core] : undefined;
    if (t === undefined) for (const [re, f] of P) { if (re.test(core)) { t = typeof f === 'function' ? core.replace(re, f) : core.replace(re, f); break; } }
    return t === undefined ? s : m[1] + t + m[3];
  }
  const skip = (el) => !el || el.nodeName === 'SCRIPT' || el.nodeName === 'STYLE' || el.nodeName === 'TEXTAREA' || (el.closest && el.closest('[data-noi18n]'));
  const origT = new WeakMap(); const origA = new WeakMap();
  const ATTRS = ['title', 'placeholder', 'aria-label'];
  function doText(n) {
    if (skip(n.parentElement)) return;
    const cur = n.nodeValue; let o = origT.get(n);
    if (o === undefined || (cur !== o && cur !== tr(o, true))) { o = cur; origT.set(n, o); }
    const want = lang === 'en' ? tr(o) : o;
    if (cur !== want) n.nodeValue = want;
  }
  function doEl(el) {
    if (skip(el)) return;
    let map = origA.get(el);
    for (const a of ATTRS) {
      if (!el.hasAttribute(a)) continue;
      const cur = el.getAttribute(a); if (!map) { map = {}; origA.set(el, map); }
      let o = map[a]; if (o === undefined || (cur !== o && cur !== tr(o, true))) { o = cur; map[a] = o; }
      const want = lang === 'en' ? tr(o) : o;
      if (cur !== want) el.setAttribute(a, want);
    }
  }
  function walk(root) {
    if (!root) return;
    if (root.nodeType === 3) { doText(root); return; }
    if (root.nodeType !== 1 || skip(root)) return;
    doEl(root);
    const w = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.nodeType === 1 && skip(n) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
    let n = w.nextNode(); while (n) { if (n.nodeType === 3) doText(n); else doEl(n); n = w.nextNode(); }
  }
  let obs = null;
  function start() {
    walk(document.body);
    if (obs) return;
    obs = new MutationObserver((muts) => {
      for (const m of muts) {
        if (m.type === 'childList') m.addedNodes.forEach(walk);
        else if (m.type === 'characterData') doText(m.target);
        else if (m.type === 'attributes') doEl(m.target);
      }
    });
    obs.observe(document.body, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ATTRS });
  }
  const listeners = [];
  window.I18N = {
    get lang() { return lang; },
    set(l) {
      lang = l === 'en' ? 'en' : 'id';
      try { localStorage.setItem(KEY, lang); } catch (e) { /* abaikan */ }
      document.documentElement.lang = lang;
      walk(document.body);
      listeners.forEach((f) => { try { f(lang); } catch (e) { console.error(e); } });
    },
    onChange(f) { listeners.push(f); },
    tr, L: (id, en) => (lang === 'en' ? en : id),
  };
  document.documentElement.lang = lang;
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
