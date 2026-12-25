(function (root) {
  'use strict';

  function csvCell(val) {
    const s = String(val === undefined || val === null ? '' : val).replace(/\r?\n/g, ' ');
    if (/[",\n\r]/.test(s)) {
      return '"' + s.replace(/"/g, '""') + '"';
    }
    return s;
  }

  function downloadCSV(filename, headers, rows) {
    const safeName = String(filename || 'ekspor-tpa.csv');
    const hdrLine = (Array.isArray(headers) ? headers : []).map(csvCell).join(',');
    const bodyLines = (Array.isArray(rows) ? rows : []).map((row) =>
      (Array.isArray(row) ? row : []).map(csvCell).join(',')
    );
    const csvContent = '\uFEFF' + [hdrLine].concat(bodyLines).join('\r\n');
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = safeName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return safeName;
  }

  function todayWibISO() {
    if (root.MDTA_UI && typeof root.MDTA_UI.todayISO === 'function') {
      return root.MDTA_UI.todayISO();
    }
    const wib = new Date(Date.now() + 7 * 3600 * 1000);
    return wib.toISOString().slice(0, 10);
  }

  function downloadExcelXLSX(filename, sheets) {
    const safeName = String(filename || 'Laporan-TPA.xlsx').replace(/\.csv$/i, '.xlsx');
    const sheetList = Array.isArray(sheets) ? sheets : [];
    if (sheetList.length === 0) return null;

    const writeWorkbook = () => {
      if (!root.XLSX || !root.XLSX.utils) {
        const first = sheetList[0];
        return downloadCSV(safeName.replace(/\.xlsx$/i, '.csv'), first.headers || [], first.rows || []);
      }

      const wb = root.XLSX.utils.book_new();
      const usedNames = new Set();

      sheetList.forEach((sh, idx) => {
        let sName = String(sh.name || `Sheet${idx + 1}`).replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 28) || `Sheet${idx + 1}`;
        while (usedNames.has(sName)) {
          sName = `${sName.slice(0, 24)}_${idx + 1}`;
        }
        usedNames.add(sName);

        const headers = Array.isArray(sh.headers) ? sh.headers : [];
        const rows = Array.isArray(sh.rows) ? sh.rows : [];
        const aoa = [headers].concat(rows);
        const ws = root.XLSX.utils.aoa_to_sheet(aoa);

        // Auto column width
        ws['!cols'] = headers.map((h, cIdx) => {
          let maxLen = String(h || '').length;
          rows.forEach((r) => {
            const valLen = String((r && r[cIdx]) ?? '').length;
            if (valLen > maxLen) maxLen = valLen;
          });
          return { wch: Math.min(46, Math.max(10, maxLen + 3)) };
        });

        root.XLSX.utils.book_append_sheet(wb, ws, sName);
      });

      root.XLSX.writeFile(wb, safeName);
      return safeName;
    };

    if ((!root.XLSX || !root.XLSX.utils) && root.MDTA_UI && typeof root.MDTA_UI.ensureLib === 'function') {
      root.MDTA_UI.ensureLib('xlsx')
        .then(() => writeWorkbook())
        .catch(() => writeWorkbook());
      return safeName;
    }

    return writeWorkbook();
  }

  function downloadTemplateXLSX(type) {
    if (type === 'santri') {
      return downloadExcelXLSX('Template-Impor-Santri-TPA.xlsx', [
        {
          name: 'Data Santri',
          headers: ['nama_lengkap', 'kelas', 'jenis_kelamin', 'alamat', 'no_wa_ortu', 'nis', 'nama_ayah_kandung'],
          rows: [
            ['Ahmad Fauzi', 'Diniyyah 1', 'L', 'Kp. Kekencehan RT 03/01', '081234567890', '2026001', 'Bpk. Hendra'],
            ['Siti Aisyah', 'Diniyyah 1', 'P', 'Ds. Cangkuang RT 02/01', '081298765432', '2026002', 'Bpk. Yusuf'],
          ],
        },
      ]);
    }
    return downloadExcelXLSX('Template-Impor-Nilai-TPA.xlsx', [
      {
        name: 'Nilai Santri',
        headers: ['nama_lengkap', 'n_harian', 'n_uas', 'n_kehadiran'],
        rows: [
          ['Ahmad Fauzi', 88, 90, 95],
          ['Siti Aisyah', 84, 86, 100],
        ],
      },
    ]);
  }

  function formatDateIndoShort(d) {
    try {
      return new Intl.DateTimeFormat('id-ID', {
        day: '2-digit',
        month: 'long',
        year: 'numeric',
        timeZone: 'Asia/Jakarta',
      }).format(d || new Date());
    } catch (e) {
      return todayWibISO();
    }
  }

  function getLembagaInfo() {
    if (root.MDTA_LEMBAGA && typeof root.MDTA_LEMBAGA.get === 'function') {
      return root.MDTA_LEMBAGA.get();
    }
    return {
      nama: (root.MDTA_CONFIG && root.MDTA_CONFIG.APP_NAME) || 'Portal Terpadu TPA',
      yayasan: (root.MDTA_CONFIG && root.MDTA_CONFIG.INSTITUTION_NAME) || 'YAYASAN DARUL ULUM CANGKUANG',
      nsm: (root.MDTA_CONFIG && root.MDTA_CONFIG.INSTITUTION_NPSN) || '70023603',
      alamat:
        (root.MDTA_CONFIG && root.MDTA_CONFIG.INSTITUTION_LOCATION) ||
        'Kp. Kekencehan, Ds. Cangkuang, Kec. Rancaekek, Kab. Bandung, RT 03 / RW 01, No. 120',
      kota: (root.MDTA_CONFIG && root.MDTA_CONFIG.INSTITUTION_KABUPATEN) || 'Bandung',
      kepsek_nama: (root.MDTA_CONFIG && root.MDTA_CONFIG.KEPSEK_NAME) || 'Engkok Kosasih',
      kepsek_nip: '',
    };
  }

  function buildOfficialTablePDF(opts) {
    if (!root.jspdf || typeof root.jspdf.jsPDF !== 'function') {
      throw new Error('Library jsPDF belum termuat. Muat ulang halaman.');
    }

    const cfg = opts || {};
    const orientation = cfg.orientation === 'landscape' ? 'landscape' : 'portrait';
    const doc = new root.jspdf.jsPDF({ orientation, unit: 'mm', format: 'a4' });
    const pageW = doc.internal.pageSize.getWidth();
    const pageH = doc.internal.pageSize.getHeight();
    const marginX = 14;
    const contentW = pageW - marginX * 2;
    const centerX = pageW / 2;

    const lembaga = getLembagaInfo();
    const namaYayasan = String(lembaga.yayasan || 'YAYASAN DARUL ULUM CANGKUANG');
    const namaLembaga = String(lembaga.nama || 'Portal Terpadu TPA');
    const alamatLembaga = String(
      lembaga.alamat || 'Kp. Kekencehan, Ds. Cangkuang, Kec. Rancaekek, Kab. Bandung, RT 03 / RW 01, No. 120'
    );
    const nsmVal = String(lembaga.nsm || '70023603').trim();
    const nsmLine = nsmVal ? `NPSN: ${nsmVal} | ` : '';

    const title = String(cfg.title || 'LAPORAN RESMI TPA');
    const metaLines = Array.isArray(cfg.metaLines) ? cfg.metaLines.filter(Boolean) : [];
    const columns = Array.isArray(cfg.columns) ? cfg.columns : [];
    const rows = Array.isArray(cfg.rows) ? cfg.rows : [];
    const filename = String(cfg.filename || 'Laporan-TPA.pdf');
    const guruName = String(cfg.guruName || 'Guru Pengampu');
    const guruNip = String(cfg.guruNip || '');
    const kepsekName = String(cfg.kepsekName || lembaga.kepsek_nama || 'Engkok Kosasih');
    const kepsekNip = String(cfg.kepsekNip || lembaga.kepsek_nip || '');
    const printedDate = String(cfg.printedDate || formatDateIndoShort(new Date()));
    const kotaLokasi = String(cfg.lokasi || lembaga.kota || 'Bandung').trim();

    const drawKopSurat = (includeMeta) => {
      let y = 13;
      if (lembaga.logo_data_url && /^data:image\//i.test(lembaga.logo_data_url)) {
        try {
          const imgFmt = /^data:image\/jpe?g/i.test(lembaga.logo_data_url) ? 'JPEG' : 'PNG';
          doc.addImage(lembaga.logo_data_url, imgFmt, marginX, 10, 16, 16);
        } catch (_) {
          // Ignore unsupported image format in PDF header
        }
      }
      doc.setTextColor(15, 23, 42);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9.5);
      doc.text(namaYayasan.toUpperCase(), centerX, y, { align: 'center' });
      y += 5.2;
      doc.setFontSize(14);
      doc.text(namaLembaga.toUpperCase(), centerX, y, { align: 'center' });
      y += 4.5;
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8.2);
      doc.setTextColor(71, 85, 105);
      const addrLines = doc.splitTextToSize(`${nsmLine}${alamatLembaga}`, contentW);
      addrLines.forEach((ln) => {
        doc.text(ln, centerX, y, { align: 'center' });
        y += 3.8;
      });
      y += 0.6;

      doc.setDrawColor(15, 23, 42);
      doc.setLineWidth(0.7);
      doc.line(marginX, y, pageW - marginX, y);
      doc.setLineWidth(0.25);
      doc.line(marginX, y + 1.1, pageW - marginX, y + 1.1);
      y += 6.2;

      doc.setTextColor(15, 23, 42);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      doc.text(title, centerX, y, { align: 'center' });
      y += 5;

      if (includeMeta && metaLines.length > 0) {
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(8.5);
        doc.setTextColor(51, 65, 85);
        metaLines.forEach((line) => {
          doc.text(String(line), marginX, y);
          y += 4.2;
        });
        y += 1.5;
      } else {
        y += 1.5;
      }
      return y;
    };

    let finalY = drawKopSurat(true);

    if (typeof doc.autoTable === 'function') {
      const colStyles = {};
      const rawWeights = columns.map((c) => Number(c.width) || 1);
      const totalWeight = rawWeights.reduce((a, b) => a + b, 0) || 1;
      columns.forEach((c, idx) => {
        colStyles[idx] = {
          cellWidth: (rawWeights[idx] / totalWeight) * contentW,
          halign: c.align === 'center' ? 'center' : c.align === 'right' ? 'right' : 'left',
        };
      });

      const bodyData = rows.length > 0
        ? rows.map((r) => columns.map((_, idx) => (r && r[idx] !== undefined && r[idx] !== null ? String(r[idx]) : '-')))
        : [['Tidak ada data untuk dicetak.']];

      doc.autoTable({
        startY: finalY,
        margin: { left: marginX, right: marginX, top: 44, bottom: 18 },
        head: [columns.map((c) => String(c.label || ''))],
        body: bodyData,
        theme: 'grid',
        headStyles: {
          fillColor: [236, 253, 245],
          textColor: [15, 23, 42],
          fontStyle: 'bold',
          fontSize: 8,
          lineColor: [167, 243, 208],
          lineWidth: 0.25,
        },
        bodyStyles: {
          fontSize: 8,
          textColor: [15, 23, 42],
          lineColor: [226, 232, 240],
          lineWidth: 0.2,
          cellPadding: 2.2,
        },
        alternateRowStyles: {
          fillColor: [248, 250, 252],
        },
        columnStyles: colStyles,
        showHead: 'everyPage',
        didDrawPage: (hookData) => {
          if (hookData.pageNumber > 1) {
            drawKopSurat(false);
          }
        },
      });
      finalY = doc.lastAutoTable ? doc.lastAutoTable.finalY : finalY + 20;
    } else {
      // Fallback manual table if autoTable not loaded
      const rawWeights = columns.map((c) => Number(c.width) || 1);
      const totalWeight = rawWeights.reduce((a, b) => a + b, 0) || 1;
      const colWidths = rawWeights.map((w) => (w / totalWeight) * contentW);
      const drawTableHeader = (yPos) => {
        const headerH = 8;
        doc.setFillColor(236, 253, 245);
        doc.setDrawColor(167, 243, 208);
        doc.setLineWidth(0.25);
        doc.rect(marginX, yPos, contentW, headerH, 'FD');
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(8);
        doc.setTextColor(15, 23, 42);
        let cx = marginX;
        columns.forEach((col, i) => {
          const w = colWidths[i];
          if (i > 0) doc.line(cx, yPos, cx, yPos + headerH);
          const align = col.align === 'center' ? 'center' : col.align === 'right' ? 'right' : 'left';
          const tx = align === 'center' ? cx + w / 2 : align === 'right' ? cx + w - 2 : cx + 2;
          doc.text(String(col.label || ''), tx, yPos + 5.3, { align });
          cx += w;
        });
        return yPos + headerH;
      };

      let y = drawTableHeader(finalY);
      const lineHeight = 4.1;
      const cellPadY = 2.2;
      const bottomLimit = pageH - 20;

      rows.forEach((row, rIdx) => {
        const wrappedCells = columns.map((col, cIdx) => {
          const val = row && row[cIdx] !== undefined && row[cIdx] !== null ? String(row[cIdx]) : '-';
          return doc.splitTextToSize(val, Math.max(6, colWidths[cIdx] - 4));
        });
        const maxLines = Math.max(1, ...wrappedCells.map((l) => l.length));
        const rowH = Math.max(7, maxLines * lineHeight + cellPadY * 2);
        if (y + rowH > bottomLimit) {
          doc.addPage();
          y = drawKopSurat(false);
          y = drawTableHeader(y);
        }
        if (rIdx % 2 === 1) {
          doc.setFillColor(248, 250, 252);
          doc.rect(marginX, y, contentW, rowH, 'F');
        }
        doc.setDrawColor(226, 232, 240);
        doc.setLineWidth(0.2);
        doc.rect(marginX, y, contentW, rowH, 'S');
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(8);
        doc.setTextColor(15, 23, 42);
        let cx = marginX;
        columns.forEach((col, cIdx) => {
          const w = colWidths[cIdx];
          if (cIdx > 0) doc.line(cx, y, cx, y + rowH);
          const align = col.align === 'center' ? 'center' : col.align === 'right' ? 'right' : 'left';
          const tx = align === 'center' ? cx + w / 2 : align === 'right' ? cx + w - 2 : cx + 2;
          wrappedCells[cIdx].forEach((ln, lIdx) => {
            doc.text(ln, tx, y + cellPadY + 3.1 + lIdx * lineHeight, { align });
          });
          cx += w;
        });
        y += rowH;
      });
      finalY = y;
    }

    // Official Indonesian Signature Order:
    // Left: Mengetahui, Kepala Madrasah
    // Right: [Lokasi], [Tanggal] / Guru Pengampu
    const sigBlockHeight = 42;
    let sigY = finalY;
    if (sigY + sigBlockHeight > pageH - 16) {
      doc.addPage();
      sigY = drawKopSurat(false);
    } else {
      sigY += 8;
    }

    const leftSigX = marginX + 40;
    const rightSigX = pageW - marginX - 40;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(15, 23, 42);
    doc.text('Mengetahui,', leftSigX, sigY + 4.5, { align: 'center' });
    doc.text('Kepala Madrasah', leftSigX, sigY + 9, { align: 'center' });

    doc.text(`${kotaLokasi}, ${printedDate}`, rightSigX, sigY + 4.5, { align: 'center' });
    doc.text('Guru Pengampu,', rightSigX, sigY + 9, { align: 'center' });

    doc.setFont('helvetica', 'bold');
    doc.text(kepsekName, leftSigX, sigY + 29, { align: 'center' });
    doc.text(guruName, rightSigX, sigY + 29, { align: 'center' });
    doc.setLineWidth(0.25);
    doc.line(leftSigX - 28, sigY + 30.2, leftSigX + 28, sigY + 30.2);
    doc.line(rightSigX - 26, sigY + 30.2, rightSigX + 26, sigY + 30.2);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(71, 85, 105);
    if (kepsekNip) doc.text(`NIP. ${kepsekNip}`, leftSigX, sigY + 34.5, { align: 'center' });
    if (guruNip) doc.text(`NIP/NUPTK. ${guruNip}`, rightSigX, sigY + 34.5, { align: 'center' });

    const totalPages = typeof doc.getNumberOfPages === 'function' ? doc.getNumberOfPages() : 1;
    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.5);
      doc.setTextColor(100, 116, 139);
      doc.text(`Dicetak: ${printedDate} | Portal Digital ${namaLembaga}`, marginX, pageH - 8);
      doc.text(`Halaman ${p} / ${totalPages}`, pageW - marginX, pageH - 8, { align: 'right' });
    }

    const dataUri = doc.output('datauristring');
    const base64 = dataUri.includes(',') ? dataUri.split(',')[1] : dataUri;

    return {
      doc,
      filename,
      base64,
      download: () => doc.save(filename),
    };
  }

  async function backupPdfToDrive(pdfResult, meta) {
    const API = root.MDTA_API;
    if (!API || typeof API.uploadDokumenDrive !== 'function') {
      throw new Error('Modul API Drive belum siap.');
    }
    const info = meta || {};
    return API.uploadDokumenDrive({
      filename: pdfResult.filename,
      mimeType: 'application/pdf',
      base64Content: pdfResult.base64,
      kategori: 'Laporan PDF',
      judul: info.judul || pdfResult.filename.replace(/\.pdf$/i, ''),
      diunggah_oleh: info.diunggah_oleh || 'Admin',
    });
  }

  function downloadSystemBackupJSON(snapshotObj, filename) {
    const safeName = String(filename || `Backup-Portal-TPA-${todayWibISO()}.json`);
    const jsonStr = JSON.stringify(snapshotObj || {}, null, 2);
    const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = safeName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return safeName;
  }

  function compressImageFile(file, maxDim, quality) {
    return new Promise((resolve, reject) => {
      if (!file) return reject(new Error('File gambar tidak ditemukan.'));
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Gagal membaca file gambar.'));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error('Format gambar tidak valid.'));
        img.onload = () => {
          const limit = Number(maxDim) || 1200;
          let w = img.naturalWidth || img.width || 800;
          let h = img.naturalHeight || img.height || 600;
          if (w > limit || h > limit) {
            if (w >= h) {
              h = Math.round((h * limit) / w);
              w = limit;
            } else {
              w = Math.round((w * limit) / h);
              h = limit;
            }
          }
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/jpeg', Number(quality) || 0.78);
          const base64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : dataUrl;
          resolve({ base64, dataUrl, mimeType: 'image/jpeg', width: w, height: h });
        };
        img.src = String(reader.result || '');
      };
      reader.readAsDataURL(file);
    });
  }

  function parseDelimitedLine(line, sep) {
    const out = [];
    let cur = '';
    let inQ = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQ && line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQ = !inQ;
        }
      } else if (ch === sep && !inQ) {
        out.push(cur.trim());
        cur = '';
      } else {
        cur += ch;
      }
    }
    out.push(cur.trim());
    return out;
  }

  function parseDelimitedTextToMatrix(rawText) {
    const clean = String(rawText || '').replace(/^\uFEFF/, '').trim();
    if (!clean) return [];
    const lines = clean.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    if (!lines.length) return [];
    const sample = lines.slice(0, 20).join('\n');
    const countOutsideQuotes = (ch) => {
      let count = 0;
      let inQ = false;
      for (let i = 0; i < sample.length; i++) {
        const c = sample[i];
        if (c === '"') inQ = !inQ;
        else if (!inQ && c === ch) count++;
      }
      return count;
    };
    const tabCount = countOutsideQuotes('\t');
    const semiCount = countOutsideQuotes(';');
    const pipeCount = countOutsideQuotes('|');
    const commaCount = countOutsideQuotes(',');
    let sep = ',';
    if (tabCount >= 1 && tabCount >= commaCount && tabCount >= semiCount) sep = '\t';
    else if (semiCount > commaCount && semiCount >= 1) sep = ';';
    else if (pipeCount > commaCount && pipeCount >= 2) sep = '|';
    return lines.map((l) => parseDelimitedLine(l, sep));
  }

  function extractPdfMatrixFromContent(content) {
    const items = content && Array.isArray(content.items) ? content.items : [];
    const rows = [];
    items.forEach((it) => {
      const txt = String(it.str || '').trim();
      if (!txt) return;
      const tr = it.transform || [1, 0, 0, 1, 0, 0];
      const x = Number(tr[4]) || 0;
      const y = Number(tr[5]) || 0;
      const width = Number(it.width) || (txt.length * 4.5);
      let bucket = rows.find((r) => Math.abs(r.y - y) <= 3.5);
      if (!bucket) {
        bucket = { y, cells: [] };
        rows.push(bucket);
      }
      bucket.cells.push({ x, endX: x + width, str: txt });
    });
    rows.sort((a, b) => b.y - a.y);
    return rows.map((r) => {
      r.cells.sort((a, b) => a.x - b.x);
      const cols = [];
      let prevEndX = null;
      r.cells.forEach((c) => {
        if (prevEndX !== null && (c.x - prevEndX) < 7 && cols.length) {
          cols[cols.length - 1] += ' ' + c.str;
        } else {
          cols.push(c.str);
        }
        prevEndX = Math.max(prevEndX === null ? c.endX : prevEndX, c.endX);
      });
      return cols;
    });
  }

  function normalizeSantriJK(raw) {
    const v = String(raw || '').trim().toLowerCase();
    if (!v) return '';
    if (/^(l|lk|laki|laki-laki|laki laki|putra|male|m)$/.test(v)) return 'L';
    if (/^(p|pr|perempuan|putri|wanita|female|f)$/.test(v)) return 'P';
    return String(raw || '').trim();
  }

  function normalizeSantriWA(raw) {
    const s = String(raw || '').trim();
    if (!s) return '';
    const digits = s.replace(/[^\d+]/g, '');
    if (digits.length < 8) return s;
    return digits;
  }

  function mapSantriMatrix(matrix, defaultKelas) {
    if (!Array.isArray(matrix) || !matrix.length) return [];
    const cleanRows = matrix
      .filter((cols) => Array.isArray(cols) && cols.some((c) => String(c ?? '').trim() !== ''))
      .map((cols) => cols.map((c) => String(c ?? '').trim()));
    if (!cleanRows.length) return [];

    const fallbackKelas = String(defaultKelas || '').trim();

    let headerIdx = -1;
    for (let i = 0; i < Math.min(20, cleanRows.length); i++) {
      const nonEmpty = cleanRows[i].filter(Boolean);
      const line = nonEmpty.join(' ').toLowerCase();
      const hasNameHeader = /\b(nama_lengkap|nama\s+lengkap|nama\s+santri|nama\s+siswa|nama\s+peserta|nama)\b/.test(line);
      const hasOtherCol = /\b(kelas|rombel|jk|l\/p|jenis_kelamin|jenis\s+kelamin|kelamin|alamat|wa|hp|telepon|nis|nisn|nik|ayah|ortu|wali)\b/.test(line);
      if (hasNameHeader && (hasOtherCol || nonEmpty.length === 1)) {
        headerIdx = i;
        break;
      }
    }

    const colIdx = {
      nama: -1,
      kelas: -1,
      jk: -1,
      alamat: -1,
      wa: -1,
      nis: -1,
      nik: -1,
      ayah: -1,
      tempat_lahir: -1,
      tanggal_lahir: -1,
    };

    if (headerIdx >= 0) {
      cleanRows[headerIdx].forEach((h, idx) => {
        const hl = h.toLowerCase().replace(/[_-]+/g, ' ').trim();
        if (colIdx.nama < 0 && /(nama\s*(lengkap|santri|siswa|peserta\s*didik|murid)?|^nama$)/.test(hl) && !/(ayah|ibu|ortu|orang\s*tua|wali|guru|kepala)/.test(hl)) {
          colIdx.nama = idx;
        } else if (colIdx.kelas < 0 && /\b(kelas|rombel|tingkat|class)\b/.test(hl)) {
          colIdx.kelas = idx;
        } else if (colIdx.jk < 0 && /\b(jenis\s*kelamin|kelamin|jk|l\/p|gender)\b/.test(hl)) {
          colIdx.jk = idx;
        } else if (colIdx.alamat < 0 && /\b(alamat|domisili|kampung|kp|desa)\b/.test(hl)) {
          colIdx.alamat = idx;
        } else if (colIdx.wa < 0 && /\b(wa|whatsapp|no\s*wa|hp|no\s*hp|telp|telepon|kontak)\b/.test(hl)) {
          colIdx.wa = idx;
        } else if (colIdx.nis < 0 && /\b(nis|nisn|nipd|no\s*induk)\b/.test(hl)) {
          colIdx.nis = idx;
        } else if (colIdx.nik < 0 && /\b(nik|no\s*nik)\b/.test(hl)) {
          colIdx.nik = idx;
        } else if (colIdx.ayah < 0 && /(ayah|orang\s*tua|ortu|wali)/.test(hl) && !/(wa|hp|telp|telepon|no\s*wa|no\s*hp)/.test(hl)) {
          colIdx.ayah = idx;
        } else if (colIdx.tempat_lahir < 0 && /(tempat\s*lahir|tmp\s*lahir)/.test(hl)) {
          colIdx.tempat_lahir = idx;
        } else if (colIdx.tanggal_lahir < 0 && /(tanggal\s*lahir|tgl\s*lahir)/.test(hl)) {
          colIdx.tanggal_lahir = idx;
        }
      });
    }

    const startIdx = headerIdx >= 0 ? headerIdx + 1 : 0;
    const noiseRowRe = /^(jumlah|total|rata-rata|keterangan|catatan|mengetahui|kepala|wali\s*kelas|bendahara|dicetak|halaman\s+\d|yayasan|npsn|daftar\s+(santri|siswa|peserta))\b/i;
    const headerRepeatRe = /^(no\.?|nama|nama_lengkap|nama\s+lengkap|nama\s+santri|kelas|jk|l\/p|jenis_kelamin|nis|nisn|nik)$/i;

    const results = [];
    for (let i = startIdx; i < cleanRows.length; i++) {
      const cols = cleanRows[i];
      const joinedText = cols.join(' ').trim();
      if (!joinedText || noiseRowRe.test(joinedText)) continue;

      let nama = '';
      let kelas = '';
      let jk = '';
      let alamat = '';
      let wa = '';
      let nis = '';
      let nik = '';
      let ayah = '';
      let tempatLahir = '';
      let tanggalLahir = '';

      if (headerIdx >= 0 && colIdx.nama >= 0) {
        nama = cols[colIdx.nama] || '';
        kelas = colIdx.kelas >= 0 ? (cols[colIdx.kelas] || '') : '';
        jk = colIdx.jk >= 0 ? (cols[colIdx.jk] || '') : '';
        alamat = colIdx.alamat >= 0 ? (cols[colIdx.alamat] || '') : '';
        wa = colIdx.wa >= 0 ? (cols[colIdx.wa] || '') : '';
        nis = colIdx.nis >= 0 ? (cols[colIdx.nis] || '') : '';
        nik = colIdx.nik >= 0 ? (cols[colIdx.nik] || '') : '';
        ayah = colIdx.ayah >= 0 ? (cols[colIdx.ayah] || '') : '';
        tempatLahir = colIdx.tempat_lahir >= 0 ? (cols[colIdx.tempat_lahir] || '') : '';
        tanggalLahir = colIdx.tanggal_lahir >= 0 ? (cols[colIdx.tanggal_lahir] || '') : '';
      } else {
        // Headerless mode: handle optional leading row number (e.g., "1", "2.")
        const offset = /^\d{1,4}\.?$/.test(cols[0] || '') && cols.length >= 2 ? 1 : 0;
        const c = cols.slice(offset);
        if (c.length === 1) {
          nama = c[0];
        } else {
          nama = c[0] || '';
          if (c.length >= 2 && /^(l|p|lk|pr|laki-laki|perempuan)$/i.test(c[1])) {
            jk = c[1];
            alamat = c[2] || '';
            wa = c[3] || '';
          } else {
            kelas = c[1] || '';
            jk = c[2] || '';
            alamat = c[3] || '';
            wa = c[4] || '';
            nis = c[5] || '';
            ayah = c[6] || '';
          }
        }
        // Fallback smart detection for WA / NIS / JK if misplaced
        if (!wa) {
          const waHit = c.find((v) => /^(08|628|\+628)\d{7,13}$/.test(String(v).replace(/[\s\-().]/g, '')));
          if (waHit) wa = waHit;
        }
        if (!jk) {
          const jkHit = c.find((v) => /^(l|p|lk|pr|laki-laki|perempuan)$/i.test(String(v).trim()));
          if (jkHit) jk = jkHit;
        }
      }

      nama = String(nama || '').replace(/^\d{1,4}\.\s*/, '').trim();
      if (!nama || nama.length < 2 || /^\d+$/.test(nama) || headerRepeatRe.test(nama)) continue;

      const item = {
        nama_lengkap: nama,
        kelas: String(kelas || fallbackKelas || '').trim(),
        jenis_kelamin: normalizeSantriJK(jk),
        alamat: String(alamat || '').trim(),
        no_wa_ortu: normalizeSantriWA(wa),
      };
      if (nis) item.nis = String(nis).trim();
      if (nik) item.nik = String(nik).trim();
      if (ayah) item.nama_ayah_kandung = String(ayah).trim();
      if (tempatLahir) item.tempat_lahir = String(tempatLahir).trim();
      if (tanggalLahir) item.tanggal_lahir = String(tanggalLahir).trim();
      results.push(item);
    }

    return results;
  }

  async function parseMultiFormatFile(file) {
    if (!file) throw new Error('Pilih file terlebih dahulu.');
    const name = String(file.name || '').toLowerCase();
    const mime = String(file.type || '').toLowerCase();

    if (
      /\.(xlsx|xls|xlsm|xlsb|ods)$/i.test(name) ||
      /spreadsheet|excel|officedocument\.spreadsheetml|opendocument\.spreadsheet/i.test(mime)
    ) {
      if (!root.XLSX && root.MDTA_UI && typeof root.MDTA_UI.ensureLib === 'function') {
        await root.MDTA_UI.ensureLib('xlsx');
      }
      if (!root.XLSX) throw new Error('Library Excel (SheetJS) belum termuat.');
      const buf = await file.arrayBuffer();
      const wb = root.XLSX.read(new Uint8Array(buf), { type: 'array' });
      let pickedRows = [];
      let pickedSheet = wb.SheetNames[0] || '';
      for (let i = 0; i < wb.SheetNames.length; i++) {
        const sName = wb.SheetNames[i];
        const ws = wb.Sheets[sName];
        const candidate = root.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: false });
        if (
          Array.isArray(candidate) &&
          candidate.some((r) => Array.isArray(r) && r.some((c) => String(c ?? '').trim() !== ''))
        ) {
          pickedRows = candidate;
          pickedSheet = sName;
          break;
        }
      }
      const csvText = pickedRows.map((r) => r.map(csvCell).join(',')).join('\n');
      return {
        kind: 'table',
        mode: 'rows',
        sheetName: pickedSheet,
        matrix: pickedRows,
        rows: pickedRows,
        text: csvText,
        needsAiFallback: false,
      };
    }

    if (/\.(csv|tsv|txt)$/i.test(name) || mime.includes('csv') || mime.includes('tab-separated') || mime.startsWith('text/')) {
      const text = await file.text();
      const matrix = parseDelimitedTextToMatrix(text);
      return {
        kind: 'csv',
        mode: 'rows',
        matrix,
        rows: matrix,
        text,
        needsAiFallback: false,
      };
    }

    if (name.endsWith('.pdf') || mime === 'application/pdf') {
      if (!root.pdfjsLib && root.MDTA_UI && typeof root.MDTA_UI.ensureLib === 'function') {
        try { await root.MDTA_UI.ensureLib('pdfjs'); } catch (_) {}
      }
      if (root.pdfjsLib && typeof root.pdfjsLib.getDocument === 'function') {
        try {
          if (root.pdfjsLib.GlobalWorkerOptions) {
            root.pdfjsLib.GlobalWorkerOptions.workerSrc = './libs/pdf.worker.min.js';
          }
          const buf = await file.arrayBuffer();
          const pdf = await root.pdfjsLib.getDocument({ data: buf }).promise;
          const allMatrix = [];
          const maxPages = Math.min(pdf.numPages, 25);
          for (let p = 1; p <= maxPages; p++) {
            const page = await pdf.getPage(p);
            const tc = await page.getTextContent();
            const pageMatrix = extractPdfMatrixFromContent(tc);
            if (pageMatrix.length) allMatrix.push(...pageMatrix);
          }
          const fullText = allMatrix.map((r) => r.join(', ')).join('\n').trim();
          if (allMatrix.length > 0 && fullText.length >= 10) {
            return {
              kind: 'pdf-text',
              mode: 'rows',
              matrix: allMatrix,
              rows: allMatrix,
              text: fullText,
              needsAiFallback: false,
            };
          }
        } catch (err) {
          // fall through to pdf-scan indicator
        }
      }
      const rawBuf = await file.arrayBuffer();
      const bytes = new Uint8Array(rawBuf);
      let bin = '';
      for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
      return {
        kind: 'pdf-scan',
        mode: 'scan',
        matrix: [],
        rows: [],
        text: '',
        base64Content: btoa(bin),
        mimeType: 'application/pdf',
        filename: file.name,
        needsAiFallback: true,
      };
    }

    if (mime.startsWith('image/') || /\.(png|jpe?g|webp)$/i.test(name)) {
      const comp = await compressImageFile(file, 1280, 0.8);
      return {
        kind: 'image',
        mode: 'scan',
        matrix: [],
        rows: [],
        text: '',
        base64Content: comp.base64,
        mimeType: comp.mimeType,
        filename: file.name,
        needsAiFallback: true,
      };
    }

    throw new Error('Format file belum didukung. Gunakan Excel (.xlsx/.xls), Google Sheets (.ods/.tsv/.csv), atau PDF teks (.pdf).');
  }

  function shareWhatsAppSummary(text) {
    const clean = String(text || '').trim();
    if (!clean) throw new Error('Teks ringkasan kosong.');
    const url = `https://wa.me/?text=${encodeURIComponent(clean)}`;
    root.open(url, '_blank', 'noopener,noreferrer');
    return url;
  }

  function escapeHtml(str) {
    return String(str === undefined || str === null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  const QR_CARD_FONT = "system-ui, -apple-system, 'Segoe UI', Arial, sans-serif";
  const qrLogoImageCache = new Map();

  function makeQRTransparentCanvas(qrSource, size) {
    const pxSize = Math.max(1, Math.round(size));
    const srcW = Math.max(1, Math.round(qrSource.width || qrSource.naturalWidth || pxSize));
    const srcH = Math.max(1, Math.round(qrSource.height || qrSource.naturalHeight || pxSize));

    const srcCanvas = document.createElement('canvas');
    srcCanvas.width = srcW;
    srcCanvas.height = srcH;
    const sCtx = srcCanvas.getContext('2d');
    if (!sCtx) return qrSource;

    sCtx.imageSmoothingEnabled = false;
    sCtx.drawImage(qrSource, 0, 0, srcW, srcH);

    let qrMinX = srcW;
    let qrMaxX = -1;
    let qrMinY = srcH;
    let qrMaxY = -1;

    try {
      const frame = sCtx.getImageData(0, 0, srcW, srcH);
      const pixels = frame.data;
      for (let y = 0; y < srcH; y += 1) {
        const rowOffset = y * srcW * 4;
        for (let x = 0; x < srcW; x += 1) {
          const i = rowOffset + (x * 4);
          if (pixels[i] > 200 && pixels[i + 1] > 200 && pixels[i + 2] > 200) {
            pixels[i + 3] = 0;
          } else if (pixels[i + 3] > 0) {
            if (x < qrMinX) qrMinX = x;
            if (x > qrMaxX) qrMaxX = x;
            if (y < qrMinY) qrMinY = y;
            if (y > qrMaxY) qrMaxY = y;
          }
        }
      }
      sCtx.putImageData(frame, 0, 0);
    } catch (_) {
      // Ignore if tainted
    }

    const cropX = qrMaxX >= qrMinX ? qrMinX : 0;
    const cropY = qrMaxY >= qrMinY ? qrMinY : 0;
    const cropW = qrMaxX >= qrMinX ? (qrMaxX - qrMinX + 1) : srcW;
    const cropH = qrMaxY >= qrMinY ? (qrMaxY - qrMinY + 1) : srcH;

    const outCanvas = document.createElement('canvas');
    outCanvas.width = pxSize;
    outCanvas.height = pxSize;
    const oCtx = outCanvas.getContext('2d');
    if (!oCtx) return srcCanvas;

    oCtx.imageSmoothingEnabled = false;
    oCtx.drawImage(srcCanvas, cropX, cropY, cropW, cropH, 0, 0, pxSize, pxSize);
    return outCanvas;
  }

  function createQRCodeSource(token, pxSize) {
    return new Promise((resolve) => {
      if (typeof root.QRCode !== 'function') {
        resolve(null);
        return;
      }
      const holder = document.createElement('div');
      try {
        new root.QRCode(holder, {
          text: String(token || '-'),
          width: pxSize,
          height: pxSize,
          colorDark: '#09090b',
          colorLight: 'rgba(0,0,0,0)',
          correctLevel: root.QRCode.CorrectLevel ? root.QRCode.CorrectLevel.H : 2,
        });
      } catch (_) {
        resolve(null);
        return;
      }

      const qrCanvas = holder.querySelector('canvas');
      if (qrCanvas) {
        resolve(qrCanvas);
        return;
      }
      const qrImg = holder.querySelector('img');
      if (qrImg) {
        if (qrImg.complete) {
          resolve(qrImg);
        } else {
          qrImg.onload = () => resolve(qrImg);
          qrImg.onerror = () => resolve(null);
        }
        return;
      }
      resolve(null);
    });
  }

  function normalizeQRCardData(raw) {
    const src = raw || {};
    const idSantri = src.id_santri || '-';
    return {
      id_santri: idSantri,
      nama: String(src.nama || src.nama_lengkap || '-').trim(),
      kelas: String(src.kelas || '-').trim(),
      token: String(src.token || src.qr_token || `QR-TPA-${src.id_santri || ''}`).trim(),
    };
  }

  function loadCustomLogoImage(url) {
    if (!url) return Promise.resolve(null);
    if (qrLogoImageCache.has(url)) return qrLogoImageCache.get(url);
    const promise = new Promise((resolve) => {
      const img = new Image();
      if (/^https?:\/\//i.test(url)) {
        img.crossOrigin = 'anonymous';
      }
      img.onload = () => resolve(img);
      img.onerror = () => {
        qrLogoImageCache.delete(url);
        resolve(null);
      };
      img.src = url;
    });
    qrLogoImageCache.set(url, promise);
    return promise;
  }

  function wrapCanvasTextLines(ctx, text, maxWidth, maxLines) {
    const clean = String(text || '').trim();
    if (!clean) return [];
    const words = clean.split(/\s+/);
    const lines = [];
    let current = '';
    for (let i = 0; i < words.length; i += 1) {
      const next = current ? `${current} ${words[i]}` : words[i];
      if (!current || ctx.measureText(next).width <= maxWidth) {
        current = next;
      } else if (lines.length + 1 < maxLines) {
        lines.push(current);
        current = words[i];
      } else {
        let clipped = `${current} ${words[i]}`;
        while (clipped.length > 6 && ctx.measureText(`${clipped}…`).width > maxWidth) {
          clipped = clipped.slice(0, -1).trim();
        }
        current = `${clipped}…`;
        break;
      }
    }
    if (current) lines.push(current);
    return lines;
  }

  function drawDynamicQRCardBackground(ctx, w, h, lembaga, logoImg) {
    const bounds = {
      minX: Math.round(w * 0.058),
      maxX: w,
      minY: Math.round(h * 0.236),
      maxY: Math.round(h * 0.942),
    };
    const radius = Math.round(w * 0.054);

    // Base emerald gradient frame (identitas TPA, bebas teks/logo MDTA)
    const bgGrad = ctx.createLinearGradient(0, 0, w, h);
    bgGrad.addColorStop(0, '#0f422f');
    bgGrad.addColorStop(0.45, '#166534');
    bgGrad.addColorStop(1, '#1e7a4f');
    ctx.fillStyle = bgGrad;
    ctx.fillRect(0, 0, w, h);

    // Subtle geometric accent lines on left & bottom margins
    ctx.save();
    ctx.strokeStyle = 'rgba(190, 242, 100, 0.09)';
    ctx.lineWidth = Math.max(2, Math.round(w * 0.004));
    for (let i = -h; i < w + h; i += Math.round(w * 0.065)) {
      ctx.beginPath();
      ctx.moveTo(i, 0);
      ctx.lineTo(i - h * 0.35, h);
      ctx.stroke();
    }
    ctx.restore();

    // Header area with dynamic institution identity & logo
    const headerH = bounds.minY;
    drawCustomQRHeader(ctx, w, headerH, bounds.minX, lembaga, logoImg);

    // Rounded-left bright content surface for high-contrast QR scanning
    ctx.save();
    ctx.fillStyle = '#f8faf8';
    ctx.beginPath();
    ctx.moveTo(w, bounds.minY);
    ctx.lineTo(bounds.minX + radius, bounds.minY);
    ctx.quadraticCurveTo(bounds.minX, bounds.minY, bounds.minX, bounds.minY + radius);
    ctx.lineTo(bounds.minX, bounds.maxY - radius);
    ctx.quadraticCurveTo(bounds.minX, bounds.maxY, bounds.minX + radius, bounds.maxY);
    ctx.lineTo(w, bounds.maxY);
    ctx.closePath();
    ctx.fill();

    // Subtle crisp emerald border on card panel
    ctx.strokeStyle = 'rgba(20, 83, 60, 0.22)';
    ctx.lineWidth = Math.max(2, Math.round(w * 0.003));
    ctx.stroke();
    ctx.restore();

    // Bottom identity strip
    const footH = h - bounds.maxY;
    ctx.save();
    const limeBarH = Math.max(4, Math.round(h * 0.0045));
    ctx.fillStyle = '#a3e635';
    ctx.fillRect(0, bounds.maxY, w, limeBarH);

    const npsn = String((lembaga && lembaga.nsm) || '').trim();
    const appTitle = String((lembaga && lembaga.nama) || 'Portal Terpadu TPA').trim();
    const footerParts = [];
    if (npsn) footerParts.push(`NPSN: ${npsn}`);
    if (appTitle) footerParts.push(appTitle);
    const footerText = footerParts.join('  ·  ');
    if (footerText && footH > 20) {
      const ff = Math.max(12, Math.round(footH * 0.34));
      ctx.font = `600 ${ff}px ${QR_CARD_FONT}`;
      ctx.fillStyle = 'rgba(240, 253, 244, 0.92)';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(footerText, w / 2, bounds.maxY + limeBarH + (footH - limeBarH) / 2);
    }
    ctx.restore();

    return bounds;
  }

  function drawCustomQRHeader(ctx, w, headerH, marginX, lembaga, logoImg) {
    if (headerH <= 16) return;
    ctx.save();
    ctx.beginPath();
    ctx.rect(0, 0, w, headerH);
    ctx.clip();

    if (logoImg && logoImg.naturalWidth > 0 && logoImg.naturalHeight > 0) {
      ctx.save();
      ctx.globalAlpha = 0.045;
      const wmSize = headerH * 1.4;
      ctx.drawImage(logoImg, w * 0.54 - wmSize / 2, headerH * 0.52 - wmSize / 2, wmSize, wmSize);
      ctx.restore();
    }

    const pillH = Math.round(headerH * 0.54);
    const pillW = Math.round(Math.min(w * 0.23, pillH * 1.38));
    const pillX = w - pillW;
    const pillY = Math.round((headerH - pillH) * 0.5);
    const pillR = Math.round(pillH / 2);

    ctx.fillStyle = '#FFFFFF';
    ctx.beginPath();
    ctx.moveTo(w, pillY);
    ctx.lineTo(pillX + pillR, pillY);
    ctx.arc(pillX + pillR, pillY + pillR, pillR, -Math.PI / 2, Math.PI / 2, true);
    ctx.lineTo(w, pillY + pillH);
    ctx.closePath();
    ctx.fill();

    if (logoImg && logoImg.naturalWidth > 0 && logoImg.naturalHeight > 0) {
      const pad = Math.round(pillH * 0.11);
      const availW = pillW - pad * 2;
      const availH = pillH - pad * 2;
      const scale = Math.min(availW / logoImg.naturalWidth, availH / logoImg.naturalHeight);
      const drawW = logoImg.naturalWidth * scale;
      const drawH = logoImg.naturalHeight * scale;
      const lx = pillX + (pillW - drawW) / 2 + Math.round(pillW * 0.02);
      const ly = pillY + (pillH - drawH) / 2;
      ctx.drawImage(logoImg, lx, ly, drawW, drawH);
    }

    const textMaxW = Math.max(120, pillX - marginX - Math.round(w * 0.032));
    ctx.textAlign = 'left';
    ctx.textBaseline = 'top';

    const title1 = 'KARTU PRESENSI SANTRI';
    let f1 = Math.round(headerH * 0.19);
    ctx.font = `800 ${f1}px ${QR_CARD_FONT}`;
    while (f1 > 14 && ctx.measureText(title1).width > textMaxW) {
      f1 -= 1;
      ctx.font = `800 ${f1}px ${QR_CARD_FONT}`;
    }

    const title2 = String((lembaga && (lembaga.yayasan || lembaga.nama)) || 'YAYASAN DARUL ULUM CANGKUANG').toUpperCase();
    let f2 = Math.round(headerH * 0.135);
    ctx.font = `700 ${f2}px ${QR_CARD_FONT}`;
    while (f2 > 12 && ctx.measureText(title2).width > textMaxW) {
      f2 -= 1;
      ctx.font = `700 ${f2}px ${QR_CARD_FONT}`;
    }

    const rawAddr = String((lembaga && lembaga.alamat) || '').trim();
    const f3 = Math.max(11, Math.round(headerH * 0.084));
    ctx.font = `500 ${f3}px ${QR_CARD_FONT}`;
    const addrLines = wrapCanvasTextLines(ctx, rawAddr, textMaxW, 2);

    const gap1 = Math.round(headerH * 0.045);
    const gap2 = Math.round(headerH * 0.045);
    const addrLineH = Math.round(f3 * 1.28);
    const addrBlockH = addrLines.length > 0 ? gap2 + (addrLines.length * addrLineH) : 0;
    const blockH = f1 + gap1 + f2 + addrBlockH;
    const ty = Math.round((headerH - blockH) / 2);

    ctx.font = `800 ${f1}px ${QR_CARD_FONT}`;
    ctx.fillStyle = '#bef264';
    ctx.fillText(title1, marginX, ty);

    ctx.font = `700 ${f2}px ${QR_CARD_FONT}`;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillText(title2, marginX, ty + f1 + gap1);

    if (addrLines.length > 0) {
      ctx.font = `500 ${f3}px ${QR_CARD_FONT}`;
      ctx.fillStyle = 'rgba(255, 255, 255, 0.9)';
      addrLines.forEach((line, idx) => {
        ctx.fillText(line, marginX, ty + f1 + gap1 + f2 + gap2 + (idx * addrLineH));
      });
    }

    ctx.restore();
  }

  async function renderSantriQRCardCanvas(targetCanvas, rawData, opts = {}) {
    if (!targetCanvas || !rawData) return null;
    const data = normalizeQRCardData(rawData);
    const minWidth = Number(opts.minWidth) || 1000;

    targetCanvas.width = minWidth;
    targetCanvas.height = Math.round(minWidth * 1.25);

    const ctx = targetCanvas.getContext('2d');
    if (!ctx) return null;

    const lembaga = getLembagaInfo();
    const logoSrc =
      (lembaga && lembaga.logo_data_url) ||
      (root.MDTA_LEMBAGA && root.MDTA_LEMBAGA.DEFAULT_LOGO) ||
      './LogoTpa.png';
    const logoImg = await loadCustomLogoImage(logoSrc);
    const bounds = drawDynamicQRCardBackground(ctx, targetCanvas.width, targetCanvas.height, lembaga, logoImg);
    const boxW = bounds.maxX - bounds.minX;
    const boxH = bounds.maxY - bounds.minY;
    const centerX = bounds.minX + (boxW / 2);
    const centerY = bounds.minY + (boxH / 2);

    const qrSize = Math.round(boxW * 0.44);
    const gapQRtoName = Math.round(boxH * 0.055);
    const gapNameToClass = Math.round(boxH * 0.020);
    const gapClassToToken = Math.round(boxH * 0.018);
    const maxTextWidth = boxW * 0.86;

    const namaText = data.nama || '-';
    let nameFontSize = Math.round(boxW * 0.060);
    ctx.font = `700 ${nameFontSize}px ${QR_CARD_FONT}`;
    while (nameFontSize > 16 && ctx.measureText(namaText).width > maxTextWidth) {
      nameFontSize -= 2;
      ctx.font = `700 ${nameFontSize}px ${QR_CARD_FONT}`;
    }

    const metaText = `${data.kelas || '-'}  ·  ID: ${data.id_santri || '-'}`;
    let classFontSize = Math.round(boxW * 0.036);
    ctx.font = `600 ${classFontSize}px ${QR_CARD_FONT}`;
    while (classFontSize > 12 && ctx.measureText(metaText).width > maxTextWidth) {
      classFontSize -= 1;
      ctx.font = `600 ${classFontSize}px ${QR_CARD_FONT}`;
    }

    const tokenText = data.token || '-';
    let tokenFontSize = Math.round(boxW * 0.025);
    ctx.font = `500 ${tokenFontSize}px ${QR_CARD_FONT}`;
    while (tokenFontSize > 11 && ctx.measureText(tokenText).width > maxTextWidth) {
      tokenFontSize -= 1;
      ctx.font = `500 ${tokenFontSize}px ${QR_CARD_FONT}`;
    }

    const totalHeight = qrSize + gapQRtoName + nameFontSize + gapNameToClass + classFontSize + gapClassToToken + tokenFontSize;
    const startY = Math.round(centerY - (totalHeight / 2));
    const qrX = Math.round(centerX - (qrSize / 2));
    const qrY = startY;

    const qrSource = await createQRCodeSource(tokenText, Math.max(520, qrSize));
    if (qrSource) {
      const transparentQr = makeQRTransparentCanvas(qrSource, qrSize);
      ctx.imageSmoothingEnabled = false;
      ctx.drawImage(transparentQr, qrX, qrY, qrSize, qrSize);
      ctx.imageSmoothingEnabled = true;
    }

    ctx.textAlign = 'center';
    ctx.textBaseline = 'top';

    const nameY = startY + qrSize + gapQRtoName;
    ctx.font = `700 ${nameFontSize}px ${QR_CARD_FONT}`;
    ctx.fillStyle = '#0F172A';
    ctx.fillText(namaText, centerX, nameY);

    const classY = nameY + nameFontSize + gapNameToClass;
    ctx.font = `600 ${classFontSize}px ${QR_CARD_FONT}`;
    ctx.fillStyle = '#166534';
    ctx.fillText(metaText, centerX, classY);

    const tokenY = classY + classFontSize + gapClassToToken;
    ctx.font = `500 ${tokenFontSize}px ${QR_CARD_FONT}`;
    ctx.fillStyle = '#64748B';
    ctx.fillText(tokenText, centerX, tokenY);

    return targetCanvas;
  }

  function printAllSantriQRCards(santriList, kelasLabel) {
    const list = Array.isArray(santriList) ? santriList : [];
    if (list.length === 0) {
      throw new Error('Tidak ada data santri untuk dicetak kartu QR-nya.');
    }
    const win = root.open('', '_blank', 'width=980,height=800');
    if (!win) {
      throw new Error('Popup diblokir browser. Izinkan popup untuk mencetak semua kartu QR.');
    }

    const labelText = kelasLabel || 'Semua Kelas';
    const safeKelasFile = String(labelText)
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-|-$/g, '') || 'semua-kelas';

    win.document.open();
    win.document.write(`<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="utf-8" />
  <title>Cetak Kartu QR Santri - ${escapeHtml(labelText)}</title>
  <style>
    @page { size: A4 portrait; margin: 8mm; }
    * { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    body { font-family: system-ui, -apple-system, 'Segoe UI', Arial, sans-serif; margin: 0; padding: 14px; color: #0F172A; background: #fff; }
    .toolbar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 14px; padding-bottom: 10px; border-bottom: 2px solid #047857; }
    .toolbar h1 { font-size: 15px; margin: 0; }
    .toolbar-status { font-size: 12px; color: #475569; margin-top: 2px; display: block; }
    .toolbar-actions { display: flex; gap: 8px; flex-wrap: wrap; }
    .toolbar button { padding: 8px 16px; border: 1px solid transparent; border-radius: 999px; font-weight: 700; cursor: pointer; font-size: 13px; }
    .toolbar button:disabled { opacity: 0.55; cursor: not-allowed; }
    .btn-pdf { background: #ffffff; color: #047857; border-color: #047857 !important; }
    .btn-print { background: #047857; color: #fff; }
    .qr-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 8px; }
    .qr-card-item { break-inside: avoid; page-break-inside: avoid; border-radius: 8px; overflow: hidden; border: 1px solid rgba(15, 23, 42, 0.08); }
    .qr-card-item img { width: 100%; height: auto; display: block; }
    @media print {
      .toolbar { display: none; }
      body { padding: 0; }
      .qr-grid { gap: 4mm; }
      .qr-card-item { border: none; }
    }
  </style>
</head>
<body>
  <div class="toolbar">
    <div>
      <h1>Kartu QR Santri &mdash; ${escapeHtml(labelText)} (${list.length} santri)</h1>
      <span id="qr-batch-status" class="toolbar-status">Menyiapkan kartu 0 / ${list.length}...</span>
    </div>
    <div class="toolbar-actions">
      <button id="btn-batch-pdf" class="btn-pdf" type="button" disabled>Unduh PDF (A4)</button>
      <button id="btn-batch-print" class="btn-print" type="button" disabled>Cetak / Simpan PDF</button>
    </div>
  </div>
  <div id="qr-batch-grid" class="qr-grid"></div>
</body>
</html>`);
    win.document.close();

    (async () => {
      const gridEl = win.document.getElementById('qr-batch-grid');
      const statusEl = win.document.getElementById('qr-batch-status');
      const printBtn = win.document.getElementById('btn-batch-print');
      const pdfBtn = win.document.getElementById('btn-batch-pdf');
      if (!gridEl) return;

      const workCanvas = document.createElement('canvas');
      const renderedDataUrls = [];
      let cardAspect = 0.8;

      await loadQRTemplateImage();

      for (let idx = 0; idx < list.length; idx += 1) {
        if (win.closed) return;
        const item = list[idx];
        const cardData = normalizeQRCardData(item);
        const rendered = await renderSantriQRCardCanvas(workCanvas, cardData, { minWidth: 819 });
        if (!rendered || win.closed) return;

        if (workCanvas.height > 0) {
          cardAspect = workCanvas.width / workCanvas.height;
        }
        const dataUrl = workCanvas.toDataURL('image/png');
        renderedDataUrls.push(dataUrl);

        const wrap = win.document.createElement('div');
        wrap.className = 'qr-card-item';
        const img = win.document.createElement('img');
        img.src = dataUrl;
        img.alt = `Kartu QR ${cardData.nama}`;
        wrap.appendChild(img);
        gridEl.appendChild(wrap);

        if (statusEl) {
          statusEl.textContent = `Menyiapkan kartu ${idx + 1} / ${list.length}...`;
        }
        if ((idx + 1) % 4 === 0) {
          await new Promise((r) => setTimeout(r, 0));
        }
      }

      if (win.closed) return;
      if (statusEl) {
        statusEl.textContent = `Siap cetak (${renderedDataUrls.length} kartu · sama dengan preview)`;
      }
      if (printBtn) {
        printBtn.disabled = false;
        printBtn.addEventListener('click', () => win.print());
      }
      if (pdfBtn) {
        const jsPDFCtor = root.jspdf && root.jspdf.jsPDF;
        if (jsPDFCtor) {
          pdfBtn.disabled = false;
          pdfBtn.addEventListener('click', () => {
            const doc = new jsPDFCtor({ orientation: 'portrait', unit: 'mm', format: 'a4' });
            const pageW = 210;
            const pageH = 297;
            const margin = 8;
            const gap = 4;
            const cols = 3;
            const rows = 3;
            const perPage = cols * rows;
            const cardW = (pageW - (margin * 2) - (gap * (cols - 1))) / cols;
            const maxCardH = (pageH - (margin * 2) - (gap * (rows - 1))) / rows;
            const naturalH = cardW / cardAspect;
            const drawH = Math.min(naturalH, maxCardH);
            const drawW = drawH * cardAspect;
            const cellOffsetX = (cardW - drawW) / 2;

            renderedDataUrls.forEach((url, i) => {
              if (i > 0 && i % perPage === 0) doc.addPage();
              const slot = i % perPage;
              const col = slot % cols;
              const row = Math.floor(slot / cols);
              const x = margin + (col * (cardW + gap)) + cellOffsetX;
              const y = margin + (row * (drawH + gap));
              doc.addImage(url, 'PNG', x, y, drawW, drawH, undefined, 'FAST');
            });
            doc.save(`Kartu-QR-Santri-${safeKelasFile}.pdf`);
          });
        } else {
          pdfBtn.title = 'Library jsPDF belum termuat.';
        }
      }
    })();
  }

  root.MDTA_EXPORT = {
    downloadCSV,
    downloadExcelXLSX,
    downloadTemplateXLSX,
    buildOfficialTablePDF,
    backupPdfToDrive,
    renderSantriQRCardCanvas,
    printAllSantriQRCards,
    downloadSystemBackupJSON,
    compressImageFile,
    parseDelimitedTextToMatrix,
    extractPdfMatrixFromContent,
    mapSantriMatrix,
    parseMultiFormatFile,
    shareWhatsAppSummary,
  };
})(window);
