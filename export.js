/* Pembuat file export laporan lembur: PDF (jsPDF + autotable) dan Excel (ExcelJS).
   Library dimuat dari CDN saat tombol diklik, jadi halaman tetap ringan. */
var EXPORT_LIB = {
  jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js',
  autotable: 'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js',
  exceljs: 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'
};

var HARI_ID = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];

function hariDariKey(key) {
  var p = key.split('-');
  return HARI_ID[new Date(Date.UTC(+p[2], +p[1] - 1, +p[0])).getUTCDay()];
}
function periodeTeks(d) {
  return d.awal === d.akhir ? hariDariKey(d.awal) + ', ' + d.awal : d.awal + ' s/d ' + d.akhir;
}
function angkaID(n) { return Math.round(n).toLocaleString('id-ID'); }
function jamTeks(n) { return String(Math.round(n * 100) / 100).replace('.', ','); }
function namaFileExport(d, opsi, ext) {
  var per = d.awal === d.akhir ? d.awal : d.awal + '_sd_' + d.akhir;
  return 'Laporan-' + (opsi.uang ? 'Lembur' : (opsi.jam ? 'Jam-Lembur' : 'Kehadiran-Lembur')) + '_' + per + '.' + ext;
}
/** Mode laporan: uang (lengkap dengan rupiah), jam (jam lembur tanpa rupiah, jam di-highlight), atau kehadiran saja. */
function judulLaporan(opsi) { return opsi.uang ? 'Laporan Lembur' : (opsi.jam ? 'Laporan Jam Lembur' : 'Laporan Kehadiran Lembur'); }
function catatanJam(d) {
  return 'Jam dihitung per 30 menit (sisa kurang dari 30 menit tidak dihitung) mulai weekday ' + menitTeks(d.set.mulaiWd) + ' dan weekend/libur ' +
    menitTeks(d.set.mulaiWe) + ' sampai jam selesai. (cek) = jam selesai belum diisi.';
}
function menitTeks(m) { var h = Math.floor(m / 60), n = m % 60; return (h < 10 ? '0' : '') + h + ':' + (n < 10 ? '0' : '') + n; }
function jumlahOrang(d) { return d.rows.filter(function (r) { return r.weekday + r.weekend > 0; }).length; }
function adaAdj(d) { return !!(d.adj && d.adj.length); }
function nominalTeks(n) { return (n < 0 ? '-' : '') + angkaID(Math.abs(n)); }
function lemburTotal(d) { return d.total.weekday + d.total.weekend; }
function yaTidak(b) { return b ? 'Ya' : 'Tidak'; }
function waktuTeks(r) { return r.mulai + '-' + r.selesai + (r.perluDicek ? ' (cek)' : ''); }
/** Tarif per jam yang dipakai di periode laporan: satu angka, atau beberapa kalau berubah menurut tanggal berlaku. */
function tarifRingkas(d) {
  var t = d.set.tarif;
  if (!t) return 'Rp ' + angkaID(d.set.tarif30 * 2);
  var aktif = t.daftar.filter(function (x) { return x.status === 'AKTIF'; });
  if (t.mode === 'SEMUA' || aktif.length < 2) return 'Rp ' + angkaID(t.mode === 'SEMUA' ? aktif[aktif.length - 1].perJam : d.set.tarifPerJam);
  var perTgl = {};
  aktif.forEach(function (x) { perTgl[x.berlaku] = x; }); // tanggal sama: yang terakhir dibuat
  var kunci = function (b) { if (!b) return 0; var p = b.split('-'); return +(p[2] + p[1] + p[0]); };
  return Object.keys(perTgl).sort(function (a, b) { return kunci(a) - kunci(b); })
    .map(function (b) { return 'Rp ' + angkaID(perTgl[b].perJam) + (b ? ' sejak ' + b : ''); }).join('; ');
}
function catatanTarif(d) {
  return 'Tarif per jam ' + tarifRingkas(d) + ', dihitung per 30 menit (sisa kurang dari 30 menit tidak dihitung), dihitung mulai weekday ' +
    menitTeks(d.set.mulaiWd) + ' dan weekend/libur ' + menitTeks(d.set.mulaiWe) + '. Yang dapat konsumsi dihitung sampai ' +
    menitTeks(d.set.makanWd) + ' (weekday) / ' + menitTeks(d.set.makanWe) + ' (weekend/libur) kecuali jam selesai diisi. ' +
    'Tanda (M) = manajemen: dapat makan, tanpa uang lembur. (cek) = jam selesai belum diisi.';
}

/* ---------- PDF ---------- */
function buatPdf(d, opsi, jsPDF) {
  var doc = new jsPDF({ unit: 'pt', format: 'a4' });
  var W = doc.internal.pageSize.getWidth();
  var H = doc.internal.pageSize.getHeight();
  var M = 40;
  var HITAM = [26, 31, 43], ABU = [61, 68, 81], GARIS = [201, 206, 216], KUNING = [255, 235, 140];
  var y = 52;

  doc.setTextColor.apply(doc, HITAM);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(18);
  doc.text(judulLaporan(opsi), M, y);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(10);
  doc.text('Periode: ' + periodeTeks(d), W - M, y - 8, { align: 'right' });
  doc.text('Dicetak: ' + d.dicetak + ' WIB', W - M, y + 6, { align: 'right' });
  if (d.perusahaan) { doc.setFontSize(11); doc.text(d.perusahaan, M, y + 16); }
  y += 26;
  doc.setDrawColor.apply(doc, HITAM); doc.setLineWidth(1.5); doc.line(M, y, W - M, y);
  y += 18;

  if (opsi.uang) {
    doc.setFontSize(9); doc.setTextColor.apply(doc, ABU);
    var baris = doc.splitTextToSize(catatanTarif(d), W - 2 * M);
    doc.text(baris, M, y);
    y += baris.length * 12 + 8;
    doc.setTextColor.apply(doc, HITAM);
  }

  if (opsi.jam && !opsi.uang) {
    doc.setFontSize(9); doc.setTextColor.apply(doc, ABU);
    var barisJam = doc.splitTextToSize(catatanJam(d), W - 2 * M);
    doc.text(barisJam, M, y);
    y += barisJam.length * 12 + 8;
    doc.setTextColor.apply(doc, HITAM);
  }

  var kartu = opsi.uang
    ? [['Total lembur', String(lemburTotal(d))], ['Porsi konsumsi', String(d.total.porsi)], ['Total jam', jamTeks(d.total.jam)], [adaAdj(d) ? 'Total dana + adjustment' : 'Total dana lembur', 'Rp ' + angkaID(d.total.dana)]]
    : (opsi.jam
      ? [['Total lembur', String(lemburTotal(d))], ['Weekday / Libur', d.total.weekday + ' / ' + d.total.weekend], ['Porsi konsumsi', String(d.total.porsi)], ['Total jam lembur', jamTeks(d.total.jam), true]]
      : [['Total lembur', String(lemburTotal(d))], ['Weekday / Libur', d.total.weekday + ' / ' + d.total.weekend], ['Porsi konsumsi', String(d.total.porsi)], ['Jumlah orang', String(jumlahOrang(d))]]);
  var gap = 8, bw = (W - 2 * M - gap * (kartu.length - 1)) / kartu.length, bh = 46;
  doc.setDrawColor.apply(doc, GARIS); doc.setLineWidth(1);
  kartu.forEach(function (k, i) {
    var x = M + i * (bw + gap);
    if (k[2]) { doc.setFillColor.apply(doc, KUNING); doc.roundedRect(x, y, bw, bh, 4, 4, 'FD'); } else doc.roundedRect(x, y, bw, bh, 4, 4);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.setTextColor.apply(doc, ABU);
    doc.text(k[0], x + 9, y + 15);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(14); doc.setTextColor.apply(doc, HITAM);
    doc.text(k[1], x + 9, y + 35);
  });
  y += bh + 26;

  var gayaTabel = {
    theme: 'grid',
    margin: { left: M, right: M, top: 48, bottom: 48 },
    styles: { font: 'helvetica', fontSize: 9, cellPadding: 4, lineColor: GARIS, lineWidth: 0.75, textColor: HITAM },
    headStyles: { fillColor: [238, 241, 245], textColor: HITAM, fontStyle: 'bold' },
    footStyles: { fillColor: [246, 247, 249], textColor: HITAM, fontStyle: 'bold' },
    showFoot: 'lastPage'
  };
  function judulBagian(teks) {
    if (y > H - 120) { doc.addPage(); y = 56; }
    doc.setFont('helvetica', 'bold'); doc.setFontSize(12); doc.setTextColor.apply(doc, HITAM);
    doc.text(teks, M, y);
    y += 8;
  }
  function tabel(head, body, foot, kolomKanan, ukuranFont, kolomSorot) {
    var cs = {};
    kolomKanan.forEach(function (i) { cs[i] = { halign: 'right' }; });
    var o = Object.assign({}, gayaTabel, {
      startY: y, head: [head], body: body, columnStyles: cs,
      didParseCell: function (data) {
        if (kolomKanan.indexOf(data.column.index) >= 0 && data.cell.colSpan === 1) data.cell.styles.halign = 'right';
        if (kolomSorot && kolomSorot.indexOf(data.column.index) >= 0 && data.cell.colSpan === 1) { // kolom jam di-highlight
          data.cell.styles.fillColor = KUNING; data.cell.styles.fontStyle = 'bold';
        }
      }
    });
    if (ukuranFont) o.styles = Object.assign({}, gayaTabel.styles, { fontSize: ukuranFont });
    if (foot) o.foot = [foot];
    if (!body.length) o.body = [[{ content: 'Tidak ada lembur pada periode ini.', colSpan: head.length, styles: { halign: 'center', textColor: ABU } }]];
    doc.autoTable(o);
    y = doc.lastAutoTable.finalY + 26;
  }

  // A. Rekap per orang
  judulBagian('A. Rekap per orang');
  var nama = function (r) { return r.nama + (opsi.uang && r.manajemen ? ' (M)' : ''); };
  if (opsi.uang) {
    tabel(['No', 'Nama', 'Departemen', 'Weekday', 'Libur', 'Konsumsi', 'Jam', 'Lembur (Rp)', 'Adjustment (Rp)', 'Total (Rp)'],
      d.rows.map(function (r, i) { return [i + 1, nama(r), r.departemen, r.weekday, r.weekend, r.porsi, jamTeks(r.jam), angkaID(r.danaLembur), nominalTeks(r.adjustment), angkaID(r.total)]; }),
      ['', 'TOTAL', '', d.total.weekday, d.total.weekend, d.total.porsi, jamTeks(d.total.jam), angkaID(d.total.danaLembur), nominalTeks(d.total.adjustment), angkaID(d.total.dana)],
      [3, 4, 5, 6, 7, 8, 9], 8.5);
  } else if (opsi.jam) {
    var orangJam = d.rows.filter(function (r) { return r.weekday + r.weekend > 0; });
    tabel(['No', 'Nama', 'Departemen', 'Weekday', 'Libur', 'Total', 'Konsumsi', 'Jam'],
      orangJam.map(function (r, i) { return [i + 1, nama(r), r.departemen, r.weekday, r.weekend, r.weekday + r.weekend, r.porsi, jamTeks(r.jam)]; }),
      ['', 'TOTAL', '', d.total.weekday, d.total.weekend, lemburTotal(d), d.total.porsi, jamTeks(d.total.jam)],
      [3, 4, 5, 6, 7], null, [7]);
  } else {
    var orangHadir = d.rows.filter(function (r) { return r.weekday + r.weekend > 0; });
    tabel(['No', 'Nama', 'Departemen', 'Weekday', 'Libur', 'Total', 'Konsumsi'],
      orangHadir.map(function (r, i) { return [i + 1, nama(r), r.departemen, r.weekday, r.weekend, r.weekday + r.weekend, r.porsi]; }),
      ['', 'TOTAL', '', d.total.weekday, d.total.weekend, lemburTotal(d), d.total.porsi],
      [3, 4, 5, 6]);
  }

  // B. Rincian per tanggal
  judulBagian('B. Rincian per tanggal');
  if (opsi.uang) {
    tabel(['Tanggal', 'Hari', 'Nama', 'Departemen', 'Jenis', 'Konsumsi', 'Waktu', 'Jam', 'Dana (Rp)', 'Alasan'],
      d.detail.map(function (r) { return [r.tanggal, r.hari, nama(r), r.departemen, r.jenis, yaTidak(r.konsumsi), waktuTeks(r), jamTeks(r.jam), angkaID(r.dana), r.alasan || '-']; }),
      null, [7, 8], 8);
  } else if (opsi.jam) {
    tabel(['Tanggal', 'Hari', 'Nama', 'Departemen', 'Jenis', 'Konsumsi', 'Waktu', 'Jam', 'Alasan'],
      d.detail.map(function (r) { return [r.tanggal, r.hari, r.nama, r.departemen, r.jenis, yaTidak(r.konsumsi), waktuTeks(r), jamTeks(r.jam), r.alasan || '-']; }),
      null, [7], 8, [6, 7]);
  } else {
    tabel(['Tanggal', 'Hari', 'Nama', 'Departemen', 'Jenis', 'Konsumsi', 'Alasan'],
      d.detail.map(function (r) { return [r.tanggal, r.hari, r.nama, r.departemen, r.jenis, yaTidak(r.konsumsi), r.alasan || '-']; }),
      null, []);
  }

  // C. Adjustment (hanya laporan dengan uang)
  if (opsi.uang && adaAdj(d)) {
    judulBagian('C. Adjustment');
    tabel(['Tanggal', 'Nama', 'Departemen', 'Nominal (Rp)', 'Catatan'],
      d.adj.map(function (a) { return [a.tanggal, a.nama, a.departemen, nominalTeks(a.nominal), a.catatan]; }),
      null, [3]);
  }

  // Tanda tangan
  if (y + 100 > H - 48) { doc.addPage(); y = 64; }
  var kolom = ['Disiapkan oleh,', 'Diperiksa oleh,', 'Disetujui oleh,'];
  var cw = (W - 2 * M) / 3;
  doc.setFont('helvetica', 'normal'); doc.setFontSize(10); doc.setDrawColor.apply(doc, HITAM); doc.setLineWidth(0.75);
  kolom.forEach(function (t, i) {
    var cx = M + i * cw + cw / 2;
    doc.text(t, cx, y + 4, { align: 'center' });
    doc.line(cx - cw / 2 + 18, y + 70, cx + cw / 2 - 18, y + 70);
  });

  // Nomor halaman
  var n = doc.getNumberOfPages();
  for (var i = 1; i <= n; i++) {
    doc.setPage(i);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor.apply(doc, ABU);
    doc.text(judulLaporan(opsi) + ' · ' + periodeTeks(d), M, H - 24);
    doc.text('Halaman ' + i + ' dari ' + n, W - M, H - 24, { align: 'right' });
  }
  return doc;
}

/* ---------- Excel ---------- */
function buatExcel(d, opsi, ExcelJS) {
  var wb = new ExcelJS.Workbook();
  wb.creator = 'Absensi Lembur';
  var RP = '"Rp "#,##0';
  var tipis = { style: 'thin', color: { argb: 'FFC9CED8' } };
  var garis = { top: tipis, left: tipis, bottom: tipis, right: tipis };
  var hijau = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F3EC' } };
  var abu = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF6F7F9' } };
  var kuning = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEB8C' } };

  function tabelSheet(ws, header, rows, opsiKolom, total) {
    ws.columns = opsiKolom.map(function (k) { return { width: k.w }; });
    var h = ws.addRow(header);
    h.eachCell(function (c, i) { c.font = { bold: true }; c.fill = opsiKolom[i - 1].hl ? kuning : hijau; c.border = garis; });
    rows.forEach(function (r) {
      var row = ws.addRow(r);
      row.eachCell({ includeEmpty: true }, function (c, i) {
        c.border = garis;
        if (opsiKolom[i - 1].hl) { c.fill = kuning; c.font = { bold: true }; } // kolom jam di-highlight
        if (opsiKolom[i - 1].fmt) c.numFmt = opsiKolom[i - 1].fmt;
        if (opsiKolom[i - 1].wrap) c.alignment = { wrapText: true, vertical: 'top' };
      });
    });
    if (total) {
      ws.addRow([]); // baris kosong: TOTAL tidak ikut teracak saat data di-sort/filter
      var t = ws.addRow(total);
      t.eachCell({ includeEmpty: true }, function (c, i) {
        c.font = { bold: true }; c.fill = opsiKolom[i - 1].hl ? kuning : abu; c.border = garis;
        if (opsiKolom[i - 1].fmt) c.numFmt = opsiKolom[i - 1].fmt;
      });
    }
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: header.length } };
  }

  // Ringkasan
  var s1 = wb.addWorksheet('Ringkasan');
  s1.columns = [{ width: 40 }, { width: 30 }];
  s1.addRow([judulLaporan(opsi)]).font = { bold: true, size: 14 };
  if (d.perusahaan) s1.addRow([d.perusahaan]);
  s1.addRow(['Periode', periodeTeks(d)]);
  s1.addRow(['Dicetak', d.dicetak + ' WIB']);
  if (opsi.uang) {
    s1.addRow(['Tarif per jam', tarifRingkas(d)]);
    s1.addRow(['Mulai hitung weekday / libur', menitTeks(d.set.mulaiWd) + ' / ' + menitTeks(d.set.mulaiWe)]);
    s1.addRow(['Batas selesai konsumsi weekday / libur', menitTeks(d.set.makanWd) + ' / ' + menitTeks(d.set.makanWe)]);
  }
  if (opsi.jam && !opsi.uang) {
    s1.addRow(['Mulai hitung weekday / libur', menitTeks(d.set.mulaiWd) + ' / ' + menitTeks(d.set.mulaiWe)]);
    s1.addRow(['Catatan', 'Jam dihitung per 30 menit sampai jam selesai']);
  }
  s1.addRow([]);
  s1.addRow(['Total lembur', lemburTotal(d)]);
  s1.addRow(['Lembur weekday', d.total.weekday]);
  s1.addRow(['Lembur weekend/libur', d.total.weekend]);
  s1.addRow(['Porsi konsumsi', d.total.porsi]);
  s1.addRow(['Jumlah orang', jumlahOrang(d)]);
  if (opsi.jam && !opsi.uang) {
    var rj = s1.addRow(['Total jam lembur', d.total.jam]);
    rj.font = { bold: true }; rj.eachCell(function (c) { c.fill = kuning; });
  }
  if (opsi.uang) {
    s1.addRow(['Lembur manajemen (tanpa uang lembur)', d.total.lemburManajemen]);
    if (adaAdj(d)) {
      s1.addRow(['Dana lembur', d.total.danaLembur]).getCell(2).numFmt = RP;
      s1.addRow(['Adjustment', d.total.adjustment]).getCell(2).numFmt = RP;
    }
    var td = s1.addRow([adaAdj(d) ? 'Total dana + adjustment' : 'Total dana lembur', d.total.dana]);
    td.font = { bold: true }; td.getCell(2).numFmt = RP;
  }
  s1.getColumn(2).alignment = { horizontal: 'left' };

  // Per Orang
  var s2 = wb.addWorksheet('Per Orang');
  if (opsi.uang) {
    tabelSheet(s2, ['Nama', 'Departemen', 'Manajemen', 'Weekday', 'Libur', 'Total Lembur', 'Konsumsi', 'Total Jam', 'Lembur (Rp)', 'Adjustment (Rp)', 'Total (Rp)'],
      d.rows.map(function (r) { return [r.nama, r.departemen, r.manajemen ? 'Ya' : '', r.weekday, r.weekend, r.weekday + r.weekend, r.porsi, r.jam, r.danaLembur, r.adjustment, r.total]; }),
      [{ w: 26 }, { w: 18 }, { w: 12 }, { w: 10 }, { w: 10 }, { w: 13 }, { w: 11 }, { w: 11 }, { w: 16, fmt: RP }, { w: 17, fmt: RP }, { w: 16, fmt: RP }],
      ['TOTAL', '', '', d.total.weekday, d.total.weekend, lemburTotal(d), d.total.porsi, d.total.jam, d.total.danaLembur, d.total.adjustment, d.total.dana]);
  } else if (opsi.jam) {
    tabelSheet(s2, ['Nama', 'Departemen', 'Weekday', 'Libur', 'Total Lembur', 'Konsumsi', 'Total Jam'],
      d.rows.filter(function (r) { return r.weekday + r.weekend > 0; }).map(function (r) { return [r.nama, r.departemen, r.weekday, r.weekend, r.weekday + r.weekend, r.porsi, r.jam]; }),
      [{ w: 26 }, { w: 18 }, { w: 10 }, { w: 10 }, { w: 13 }, { w: 11 }, { w: 12, hl: true }],
      ['TOTAL', '', d.total.weekday, d.total.weekend, lemburTotal(d), d.total.porsi, d.total.jam]);
  } else {
    tabelSheet(s2, ['Nama', 'Departemen', 'Weekday', 'Libur', 'Total Lembur', 'Konsumsi'],
      d.rows.filter(function (r) { return r.weekday + r.weekend > 0; }).map(function (r) { return [r.nama, r.departemen, r.weekday, r.weekend, r.weekday + r.weekend, r.porsi]; }),
      [{ w: 26 }, { w: 18 }, { w: 10 }, { w: 10 }, { w: 13 }, { w: 11 }],
      ['TOTAL', '', d.total.weekday, d.total.weekend, lemburTotal(d), d.total.porsi]);
  }

  // Detail (tanggal disimpan sebagai tanggal asli, tampil DD-MM-YYYY)
  var s3 = wb.addWorksheet('Detail');
  var tgl = function (key) { var p = key.split('-'); return new Date(Date.UTC(+p[2], +p[1] - 1, +p[0])); };
  if (opsi.uang) {
    var blokTotal = d.detail.reduce(function (a, r) { return a + r.blok; }, 0);
    tabelSheet(s3, ['Tanggal', 'Hari', 'Nama', 'Departemen', 'Jenis', 'Manajemen', 'Konsumsi', 'Mulai', 'Selesai', 'Periksa', 'Blok 30 menit', 'Jam', 'Dana (Rp)', 'Alasan'],
      d.detail.map(function (r) { return [tgl(r.tanggal), r.hari, r.nama, r.departemen, r.jenis, r.manajemen ? 'Ya' : '', yaTidak(r.konsumsi), r.mulai, r.selesai, r.perluDicek ? 'Jam selesai kosong' : '', r.blok, r.jam, r.dana, r.alasan || '']; }),
      [{ w: 13, fmt: 'dd-mm-yyyy' }, { w: 10 }, { w: 26 }, { w: 18 }, { w: 10 }, { w: 12 }, { w: 11 }, { w: 8 }, { w: 8 }, { w: 18 }, { w: 14 }, { w: 8 }, { w: 16, fmt: RP }, { w: 45, wrap: true }],
      ['TOTAL', '', '', '', '', '', '', '', '', '', blokTotal, d.total.jam, d.total.dana, '']);
  } else if (opsi.jam) {
    tabelSheet(s3, ['Tanggal', 'Hari', 'Nama', 'Departemen', 'Jenis', 'Konsumsi', 'Mulai', 'Selesai', 'Periksa', 'Jam', 'Alasan'],
      d.detail.map(function (r) { return [tgl(r.tanggal), r.hari, r.nama, r.departemen, r.jenis, yaTidak(r.konsumsi), r.mulai, r.selesai, r.perluDicek ? 'Jam selesai kosong' : '', r.jam, r.alasan || '']; }),
      [{ w: 13, fmt: 'dd-mm-yyyy' }, { w: 10 }, { w: 26 }, { w: 18 }, { w: 10 }, { w: 11 }, { w: 8, hl: true }, { w: 8, hl: true }, { w: 18 }, { w: 8, hl: true }, { w: 45, wrap: true }],
      ['TOTAL', '', '', '', '', '', '', '', '', d.total.jam, '']);
  } else {
    tabelSheet(s3, ['Tanggal', 'Hari', 'Nama', 'Departemen', 'Jenis', 'Konsumsi', 'Alasan'],
      d.detail.map(function (r) { return [tgl(r.tanggal), r.hari, r.nama, r.departemen, r.jenis, yaTidak(r.konsumsi), r.alasan || '']; }),
      [{ w: 13, fmt: 'dd-mm-yyyy' }, { w: 10 }, { w: 26 }, { w: 18 }, { w: 10 }, { w: 11 }, { w: 45, wrap: true }],
      null);
  }
  // Adjustment (hanya laporan dengan uang)
  if (opsi.uang && adaAdj(d)) {
    var s4 = wb.addWorksheet('Adjustment');
    var totalAdj = d.adj.reduce(function (a, x) { return a + x.nominal; }, 0);
    tabelSheet(s4, ['Tanggal', 'Nama', 'Departemen', 'Nominal (Rp)', 'Catatan'],
      d.adj.map(function (x) { return [tgl(x.tanggal), x.nama, x.departemen, x.nominal, x.catatan]; }),
      [{ w: 13, fmt: 'dd-mm-yyyy' }, { w: 26 }, { w: 18 }, { w: 16, fmt: RP }, { w: 50, wrap: true }],
      ['TOTAL', '', '', totalAdj, '']);
  }
  return wb;
}

if (typeof module !== 'undefined') module.exports = { buatPdf: buatPdf, buatExcel: buatExcel, namaFileExport: namaFileExport, periodeTeks: periodeTeks };
