/* ============================================================
   Shared Billing Engine for RGN, CRL, and ABB Billing tools.
   - Exact integer-cent arithmetic (no floating-point drift)
   - Direct key-based pairing of cover pages & detail reports
     (no fragile filename regex splitting)
   - Instant on-page Summary Preview before generating ZIP
   - Consistent row filtering, progress bar, drag-drop, & PDF
     field appearance updates / optional flattening
   ============================================================ */
(function (global) {
  'use strict';

  var Shared = global.ImpShared;

  /* ---------- Header & number utilities ---------- */
  function normalizeHeader(s) {
    if (s == null) return '';
    return String(s).replace(/\u00A0/g, ' ').trim().replace(/\s+/g, ' ');
  }

  function normForCompare(s) {
    return String(s || '').toLowerCase().replace(/[^a-z0-9#]/g, '');
  }

  function findColIndex(headerRow, name) {
    if (!headerRow) return -1;
    var normTarget = normalizeHeader(name);
    for (var i = 0; i < headerRow.length; i++) {
      if (normalizeHeader(headerRow[i]) === normTarget) return i;
    }
    var lowerTarget = String(name).toLowerCase();
    for (var j = 0; j < headerRow.length; j++) {
      if (String(headerRow[j] || '').toLowerCase() === lowerTarget) return j;
    }
    var compactTarget = normForCompare(name);
    for (var k = 0; k < headerRow.length; k++) {
      var h = normForCompare(headerRow[k]);
      if (!h) continue;
      if (h === compactTarget || h.indexOf(compactTarget) !== -1 || compactTarget.indexOf(h) !== -1) return k;
    }
    return -1;
  }

  function findAnyHeader(headerRow, candidates) {
    for (var i = 0; i < candidates.length; i++) {
      var idx = findColIndex(headerRow, candidates[i]);
      if (idx !== -1) return idx;
    }
    return -1;
  }

  function parseNumeric(v) {
    if (v == null || v === '') return NaN;
    if (typeof v === 'number') return v;
    var s = String(v).trim();
    var neg = false;
    if (s.charAt(0) === '(' && s.charAt(s.length - 1) === ')') {
      neg = true;
      s = s.slice(1, -1);
    }
    s = s.replace(/[^0-9.\-]/g, '');
    if (s === '' || s === '.' || s === '-') return NaN;
    var n = parseFloat(s);
    return isNaN(n) ? NaN : (neg ? -n : n);
  }

  function toCents(v) {
    var n = parseNumeric(v);
    if (!isFinite(n) || isNaN(n)) return 0;
    return Math.round(n * 100);
  }

  function centsToFixed(c) {
    return (c / 100).toFixed(2);
  }

  function centsToCurrency(c) {
    return (c / 100).toLocaleString('en-US', { style: 'currency', currency: 'USD' });
  }

  function safeKeyName(s) {
    if (s == null) return 'UNKNOWN';
    var t = String(s)
      .normalize('NFKD')
      .replace(/[\u0300-\u036f]/g, '')
      .trim()
      .replace(/\s+/g, '_')
      .replace(/[^a-zA-Z0-9_\-.]/g, '_')
      .replace(/_+/g, '_')
      .slice(0, 80);
    return t || 'UNKNOWN';
  }

  function formatDateForPdf(isoValue, fmt) {
    if (!isoValue) return '';
    var m = String(isoValue).trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return String(isoValue).trim();
    if (fmt === 'YYYY-MM-DD') return m[1] + '-' + m[2] + '-' + m[3];
    return m[2] + '/' + m[3] + '/' + m[1]; // MM/DD/YYYY
  }

  function isCellBlank(cell) {
    if (!cell) return true;
    var v = (cell.v === undefined || cell.v === null) ? '' : String(cell.v).trim();
    return v === '';
  }

  function isCellBold(cell) {
    if (!cell || !cell.s) return false;
    try {
      var f = cell.s.font || {};
      if (f.bold === true) return true;
      if (f.fontWeight && (String(f.fontWeight).toLowerCase() === 'bold' || parseInt(f.fontWeight, 10) >= 700)) return true;
    } catch (e) {}
    return false;
  }

  /* ---------- PDF Form helpers ---------- */
  function findPdfField(fields, candidates) {
    var list = Array.isArray(candidates) ? candidates : [candidates];
    for (var c = 0; c < list.length; c++) {
      var name = list[c];
      if (!name) continue;
      for (var i = 0; i < fields.length; i++) {
        try { if (fields[i].getName && fields[i].getName() === name) return fields[i]; } catch (e) {}
      }
      var low = name.toLowerCase();
      for (var j = 0; j < fields.length; j++) {
        try {
          var fn = String((fields[j].getName && fields[j].getName()) || '');
          if (fn.toLowerCase() === low) return fields[j];
        } catch (e) {}
      }
      for (var k = 0; k < fields.length; k++) {
        try {
          var fn2 = String((fields[k].getName && fields[k].getName()) || '');
          if (fn2.toLowerCase().indexOf(low) !== -1 || low.indexOf(fn2.toLowerCase()) !== -1) return fields[k];
        } catch (e) {}
      }
    }
    return null;
  }

  function setFieldText(field, value) {
    if (!field) return false;
    try {
      if (typeof field.setText === 'function') { field.setText(String(value)); return true; }
      if (typeof field.setValue === 'function') { field.setValue(String(value)); return true; }
    } catch (e) {}
    return false;
  }

  /* ---------- Parse workbook according to customer mode ---------- */
  function parseBillingWorkbook(workbook, config) {
    var ws = workbook.Sheets[workbook.SheetNames[0]];
    if (!ws) throw new Error('Source worksheet not found.');

    var aoaRaw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
    var aoaDisplay = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
    if (!aoaRaw || aoaRaw.length < 2) throw new Error('Source sheet is empty or has no data rows.');

    var header = aoaRaw[0].map(function (h) { return h == null ? '' : String(h); });
    var displayHeader = aoaDisplay[0].map(function (h) { return h == null ? '' : String(h); });

    var masterIdx = findAnyHeader(header, ['MASTER INV NBR', 'MASTER INV NUMBER', 'MASTER INV', 'MASTER INVOICE NBR', 'MASTER INVOICE NUMBER', 'MASTER INVOICE', 'MASTER INVOICE #', 'MASTERINVNBR', 'MASTERINVOICE']);
    var costCenterIdx = findAnyHeader(header, ['COST CENTER', 'COST_CENTER', 'COSTCENTER', 'COST CENTRE']);
    var catalogIdx = findAnyHeader(header, ['CATALOG #', 'CATALOG', 'CATALOGNO', 'CATALOG#']);
    var unitIdx = findAnyHeader(header, ['UNIT', 'UNIT OF MEASURE', 'UOM', 'QTY']);
    var extIdx = findAnyHeader(header, ['EXT $', 'EXT', 'EXTENDED', 'LINE TOTAL', 'UNIT $', 'UNIT$']);
    var taxIdx = findAnyHeader(header, ['TAX', 'TAX $', 'TAX$', 'TAX TOTAL', 'TAX TOTAL $']);
    var totalIdx = findAnyHeader(header, config.mode === 'rgn'
      ? ['TOTAL', 'EXT $', 'EXT', 'EXTENDED', 'LINE TOTAL', 'UNIT $', 'UNIT$']
      : ['TOTAL', 'GRAND TOTAL', 'GRANDTOTAL', 'AMOUNT TOTAL']);
    var poIdx = findAnyHeader(header, ['PO NBR', 'PO NBR.', 'PO NBR#', 'PO', 'PO#', 'PO NUMBER']);
    var orderDateIdx = findAnyHeader(header, ['ORDER DATE', 'ORDERDATE', 'DATE']);
    var fsIdx = findAnyHeader(header, ['FS #', 'FS#', 'FS NUMBER', 'FS NO']);

    var warnings = [];
    if (config.mode === 'rgn') {
      if (masterIdx === -1 && header.length >= 1) { masterIdx = 0; warnings.push('MASTER INV NBR column not matched by header; using Column A.'); }
      if (poIdx === -1 && header.length >= 3) { poIdx = 2; warnings.push('PO NBR column not matched by header; using Column C.'); }
    }

    var groupByMaster = config.mode !== 'crl' || masterIdx !== -1;
    var groupingIdx = groupByMaster ? masterIdx : costCenterIdx;

    var missing = [];
    if (groupingIdx === -1) missing.push(config.mode === 'crl' ? 'MASTER INV NBR or COST CENTER' : 'MASTER INV NBR');
    if (totalIdx === -1) missing.push('TOTAL');
    if (poIdx === -1) missing.push('PO / PO NBR');
    if (orderDateIdx === -1) missing.push('ORDER DATE');
    if (fsIdx === -1) missing.push('FS #');
    if (config.mode === 'crl' || config.mode === 'rgn') {
      if (catalogIdx === -1) missing.push('CATALOG #');
      if (unitIdx === -1) missing.push('UNIT / QTY');
    }
    if (config.mode === 'crl') {
      if (extIdx === -1) missing.push('EXT $');
      if (taxIdx === -1) missing.push('TAX');
    }
    if (missing.length) throw new Error('Missing required column(s): ' + missing.join(', '));

    /* Pass 1: Build summary groups (exact integer cents) */
    var groupsMap = new Map();
    var groupOrder = [];
    var skippedRows = 0;
    var validRowCount = 0;
    var lastSeenGroup = '';

    for (var r = 1; r < aoaRaw.length; r++) {
      var row = aoaRaw[r] || [];
      var dispRow = aoaDisplay[r] || [];
      var poVal = row[poIdx];
      var orderDateVal = row[orderDateIdx];
      var fsVal = row[fsIdx];

      if (poVal == null || String(poVal).trim() === '' ||
          orderDateVal == null || String(orderDateVal).trim() === '' ||
          fsVal == null || String(fsVal).trim() === '') {
        skippedRows++;
        continue;
      }

      var rawGrp = row[groupingIdx];
      var grp = (rawGrp != null && String(rawGrp).trim() !== '') ? String(rawGrp).trim() : (lastSeenGroup || 'UNSPECIFIED');
      if (rawGrp != null && String(rawGrp).trim() !== '') lastSeenGroup = grp;

      if (!groupsMap.has(grp)) {
        var masterVal = groupByMaster
          ? grp
          : (masterIdx !== -1 && row[masterIdx] != null && String(row[masterIdx]).trim() !== ''
            ? String(row[masterIdx]).trim()
            : (row[0] != null && String(row[0]).trim() !== '' ? String(row[0]).trim() : ''));
        var ccVal = (costCenterIdx !== -1 && row[costCenterIdx] != null) ? String(row[costCenterIdx]).trim() : (groupByMaster ? '' : grp);
        var poStr = (poVal != null) ? String(poVal).trim() : '';

        var rec = {
          key: grp,
          master: masterVal,
          costCenter: ccVal,
          po: poStr,
          transportCents: 0,
          merchCents: 0,
          taxCents: 0,
          grandCents: 0,
          allCents: 0,
          filteredDisplayRows: [],
          sectionDisplayRows: []
        };
        groupsMap.set(grp, rec);
        groupOrder.push(rec);
      }

      var g = groupsMap.get(grp);
      validRowCount++;

      var formattedRow = displayHeader.map(function (_, c) {
        var cellVal = dispRow[c];
        return (cellVal === undefined || cellVal === null) ? '' : String(cellVal);
      });
      g.filteredDisplayRows.push(formattedRow);

      var totalC = toCents(row[totalIdx]);
      if (config.mode === 'abb') {
        g.grandCents += totalC;
      } else if (config.mode === 'crl') {
        g.merchCents += toCents(row[extIdx]);
        g.taxCents += toCents(row[taxIdx]);
        g.grandCents += totalC;
        var catBlank = (row[catalogIdx] == null || String(row[catalogIdx]).trim() === '');
        var unitEA = (row[unitIdx] != null && String(row[unitIdx]).trim().toUpperCase() === 'EA');
        if (catBlank && unitEA) g.transportCents += totalC;
      } else if (config.mode === 'rgn') {
        g.allCents += totalC;
        var catBlankR = (row[catalogIdx] == null || String(row[catalogIdx]).trim() === '');
        var unitEAR = (row[unitIdx] != null && String(row[unitIdx]).trim().toUpperCase() === 'EA');
        if (catBlankR && unitEAR) g.transportCents += totalC;
      }
    }

    if (groupOrder.length === 0) {
      throw new Error('No valid billing rows found (all ' + skippedRows + ' rows were missing PO, Order Date, or FS #).');
    }

    if (config.mode === 'rgn') {
      groupOrder.forEach(function (g) {
        g.merchCents = g.allCents - g.transportCents;
        g.grandCents = g.transportCents + g.merchCents;
      });

      /* RGN detail sections: preserve sheet subtotal/boundary rows per master group if present */
      var lastRow = aoaDisplay.length;
      if (ws['!ref']) {
        try { lastRow = XLSX.utils.decode_range(ws['!ref']).e.r + 1; } catch (e) {}
      }
      var boundaries = [];
      var sawStyle = false;
      for (var rr = 2; rr <= lastRow; rr++) {
        var Ac = ws['A' + rr], Bc = ws['B' + rr], Cc = ws['C' + rr], Dc = ws['D' + rr], Ec = ws['E' + rr];
        var restBlank = isCellBlank(Bc) && isCellBlank(Cc) && isCellBlank(Dc) && isCellBlank(Ec);
        var boldA = isCellBold(Ac);
        if (boldA) sawStyle = true;
        if ((boldA && restBlank) || (!sawStyle && !isCellBlank(Ac) && restBlank)) {
          boundaries.push(rr);
        }
      }

      if (boundaries.length > 0) {
        var secRanges = [];
        var startR = 2;
        for (var bi = 0; bi < boundaries.length; bi++) {
          if (startR <= boundaries[bi]) secRanges.push({ from: startR, to: boundaries[bi] });
          startR = boundaries[bi] + 1;
        }
        if (startR <= lastRow) secRanges.push({ from: startR, to: lastRow });

        secRanges.forEach(function (rng) {
          var firstDisp = aoaDisplay[rng.from - 1] || [];
          var mVal = String((masterIdx >= 0 ? firstDisp[masterIdx] : firstDisp[0]) || '').trim();
          if (mVal && groupsMap.has(mVal)) {
            var target = groupsMap.get(mVal);
            for (var x = rng.from; x <= rng.to; x++) {
              var dr = aoaDisplay[x - 1] || [];
              if (!dr.some(function (v) { return String(v == null ? '' : v).trim() !== ''; })) continue;
              target.sectionDisplayRows.push(displayHeader.map(function (_, c) {
                return (dr[c] === undefined || dr[c] === null) ? '' : String(dr[c]);
              }));
            }
          }
        });
      }
    }

    /* Build summary table columns matching each customer's exact manifest schema */
    var summaryColumns;
    if (config.mode === 'abb') {
      summaryColumns = [
        { header: 'MASTER INV NBR', prop: 'master', money: false },
        { header: 'PO NBR', prop: 'po', money: false },
        { header: 'GRAND_TOTAL', prop: 'grandCents', money: true }
      ];
    } else if (config.mode === 'rgn') {
      summaryColumns = [
        { header: 'COST CENTER', prop: 'costCenter', money: false },
        { header: 'MASTER INV NBR', prop: 'master', money: false },
        { header: 'PO NBR', prop: 'po', money: false },
        { header: 'TRANSPORTATION_SUBTOTAL', prop: 'transportCents', money: true },
        { header: 'MERCHANDISE_SUBTOTAL', prop: 'merchCents', money: true },
        { header: 'GRAND_TOTAL', prop: 'grandCents', money: true }
      ];
    } else {
      summaryColumns = groupByMaster ? [
        { header: 'MASTER INV NBR', prop: 'master', money: false },
        { header: 'PO NBR', prop: 'po', money: false },
        { header: 'TRANSPORTATION_SUBTOTAL', prop: 'transportCents', money: true },
        { header: 'MERCHANDISE_SUBTOTAL', prop: 'merchCents', money: true },
        { header: 'TAX_SUBTOTAL', prop: 'taxCents', money: true },
        { header: 'GRAND_TOTAL', prop: 'grandCents', money: true }
      ] : [
        { header: 'COST CENTER', prop: 'costCenter', money: false },
        { header: 'MASTER INV NBR', prop: 'master', money: false },
        { header: 'PO NBR', prop: 'po', money: false },
        { header: 'TRANSPORTATION_SUBTOTAL', prop: 'transportCents', money: true },
        { header: 'MERCHANDISE_SUBTOTAL', prop: 'merchCents', money: true },
        { header: 'TAX_SUBTOTAL', prop: 'taxCents', money: true },
        { header: 'GRAND_TOTAL', prop: 'grandCents', money: true }
      ];
    }

    return {
      displayHeader: displayHeader,
      groups: groupOrder,
      summaryColumns: summaryColumns,
      validRowCount: validRowCount,
      skippedRows: skippedRows,
      warnings: warnings
    };
  }

  /* ---------- Render Styled Detail PDF for one invoice group ---------- */
  function buildDetailPdfBytes(headerRow, rows, grandTotalCents, includeGrandTotalFooter) {
    var jsPDFCtor = (global.jspdf && global.jspdf.jsPDF) ? global.jspdf.jsPDF : global.jsPDF;
    if (!jsPDFCtor) throw new Error('jsPDF library failed to load.');
    var doc = new jsPDFCtor({ orientation: 'landscape', unit: 'pt', format: 'letter' });
    if (typeof doc.autoTable !== 'function' && typeof global.autoTable === 'function') {
      doc.autoTable = global.autoTable;
    }
    doc.setFont('helvetica');

    var marginPt = 18;
    var baseFontSize = 10;
    var minFontSize = 6;
    var pw = doc.internal.pageSize.getWidth();
    var usableW = pw - (marginPt * 2);
    var numCols = headerRow.length;

    var numericCol = new Array(numCols).fill(false);
    for (var c = 0; c < numCols; c++) {
      var numericCount = 0, totalCount = 0;
      for (var r = 0; r < Math.min(rows.length, 80); r++) {
        var v = rows[r][c];
        if (v === undefined || v === null || String(v).trim() === '') continue;
        totalCount++;
        if (!isNaN(parseNumeric(v))) numericCount++;
      }
      if (totalCount > 0 && (numericCount / totalCount) >= 0.6) numericCol[c] = true;
      var hl = String(headerRow[c] || '').toLowerCase();
      if (hl.indexOf('total') !== -1 || hl.indexOf('ext') !== -1 || hl.indexOf('amount') !== -1 || hl.indexOf('$') !== -1 || hl.indexOf('grand') !== -1) {
        numericCol[c] = true;
      }
    }

    doc.setFontSize(baseFontSize);
    function measure(txt) {
      try { return doc.getTextWidth(String(txt)); }
      catch (e) { return String(txt).length * (baseFontSize * 0.5); }
    }

    var maxWidths = new Array(numCols).fill(0);
    for (var ci = 0; ci < numCols; ci++) maxWidths[ci] = Math.max(maxWidths[ci], measure(headerRow[ci] || ''));
    for (var ri = 0; ri < Math.min(rows.length, 400); ri++) {
      for (var cj = 0; cj < numCols; cj++) {
        var cell = rows[ri][cj] != null ? String(rows[ri][cj]) : '';
        maxWidths[cj] = Math.max(maxWidths[cj], measure(cell));
      }
    }

    var paddedWidths = maxWidths.map(function (w) { return Math.max(30, w + 12); });
    var totalNatural = paddedWidths.reduce(function (a, b) { return a + b; }, 0) || 1;
    var hScale = Math.min(1, usableW / totalNatural);
    var fontSize = Math.max(minFontSize, Math.floor(baseFontSize * hScale));

    var colWidths = paddedWidths.map(function (w) { return Math.floor(w * hScale); });
    var assigned = colWidths.reduce(function (a, b) { return a + b; }, 0);
    var leftover = Math.round(usableW - assigned);
    var idx = 0;
    while (leftover > 0) {
      colWidths[idx % numCols] += 1;
      leftover--;
      idx++;
    }

    var columnStyles = {};
    for (var i = 0; i < numCols; i++) {
      columnStyles[i] = { cellWidth: colWidths[i], halign: numericCol[i] ? 'right' : 'left', valign: 'middle' };
    }

    doc.autoTable({
      head: [headerRow.map(function (h) { return String(h || ''); })],
      body: rows.map(function (row) { return row.map(function (cell) { return cell == null ? '' : String(cell); }); }),
      startY: marginPt,
      margin: { left: marginPt, right: marginPt },
      styles: { font: 'helvetica', fontSize: fontSize, cellPadding: 4, overflow: 'linebreak', valign: 'middle' },
      headStyles: { fillColor: [245, 245, 245], textColor: 20, fontStyle: 'bold', halign: 'left' },
      alternateRowStyles: { fillColor: [250, 250, 250] },
      theme: 'grid',
      columnStyles: columnStyles,
      tableWidth: 'auto',
      showHead: 'everyPage'
    });

    if (includeGrandTotalFooter) {
      var lastY = (doc.lastAutoTable && typeof doc.lastAutoTable.finalY === 'number') ? doc.lastAutoTable.finalY : marginPt;
      var pageHeight = doc.internal.pageSize.getHeight();
      var lineText = 'Grand Total: ' + centsToFixed(grandTotalCents);
      var lineY = lastY + 18;
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      if (lineY > pageHeight - marginPt) {
        doc.addPage();
        doc.text(lineText, marginPt, marginPt + 10);
      } else {
        doc.text(lineText, marginPt, lineY);
      }
    }

    return doc.output('arraybuffer');
  }

  /* ---------- Render Billing Manifest PDF ---------- */
  function buildManifestPdfBytes(parsed, baseName, titlePrefix) {
    var jsPDFCtor = (global.jspdf && global.jspdf.jsPDF) ? global.jspdf.jsPDF : global.jsPDF;
    if (!jsPDFCtor) throw new Error('jsPDF library failed to load.');
    var pdf = new jsPDFCtor({ unit: 'pt', format: 'letter', orientation: 'landscape' });
    if (typeof pdf.autoTable !== 'function' && typeof global.autoTable === 'function') {
      pdf.autoTable = global.autoTable;
    }

    var margin = 36;
    var cols = parsed.summaryColumns;
    var head = [cols.map(function (c) { return c.header; })];
    var body = parsed.groups.map(function (g) {
      return cols.map(function (c) {
        return c.money ? centsToCurrency(g[c.prop]) : String(g[c.prop] || '');
      });
    });

    var totalRow = cols.map(function (c, idx) {
      if (idx === 0) return 'TOTAL';
      if (!c.money) return '';
      var sumCents = parsed.groups.reduce(function (acc, g) { return acc + (g[c.prop] || 0); }, 0);
      return centsToCurrency(sumCents);
    });
    body.push(totalRow);

    var columnStyles = {};
    cols.forEach(function (c, idx) {
      if (c.money) columnStyles[idx] = { halign: 'right' };
    });

    pdf.setFontSize(18);
    pdf.text((titlePrefix ? titlePrefix + ' ' : '') + 'Billing Manifest', margin, 56);
    pdf.setFontSize(10);
    pdf.text('Source: ' + baseName + '  |  Invoices: ' + parsed.groups.length, margin, 74);

    pdf.autoTable({
      startY: 92,
      head: head,
      body: body,
      styles: { fontSize: 9, cellPadding: 6 },
      headStyles: { fillColor: 220, textColor: 20, fontStyle: 'bold' },
      alternateRowStyles: { fillColor: 245 },
      columnStyles: columnStyles,
      didParseCell: function (data) {
        if (data.row.index === body.length - 1) {
          data.cell.styles.fontStyle = 'bold';
          data.cell.styles.fillColor = [230, 236, 244];
        }
      },
      theme: 'grid'
    });
    return pdf.output('arraybuffer');
  }

  /* ---------- Fill one Cover Page PDF ---------- */
  async function buildCoverPdfBytes(group, templateBytes, config, startStr, invoiceStr, flattenForm) {
    var pdfDoc = await PDFLib.PDFDocument.load(templateBytes);
    var form = pdfDoc.getForm();
    var fields = form.getFields();
    var map = config.pdfFields;

    setFieldText(findPdfField(fields, map.invoice), group.master);
    setFieldText(findPdfField(fields, map.po), group.po);
    if (map.transport) setFieldText(findPdfField(fields, map.transport), centsToFixed(group.transportCents));
    if (map.merch) setFieldText(findPdfField(fields, map.merch), centsToFixed(group.merchCents));
    if (map.tax) setFieldText(findPdfField(fields, map.tax), centsToFixed(group.taxCents));
    if (map.grand) setFieldText(findPdfField(fields, map.grand), centsToFixed(group.grandCents));
    if (startStr && map.startDate) setFieldText(findPdfField(fields, map.startDate), startStr);
    if (invoiceStr && map.invoiceDate) setFieldText(findPdfField(fields, map.invoiceDate), invoiceStr);

    try {
      form.updateFieldAppearances();
    } catch (e) {}

    if (flattenForm) {
      try { form.flatten(); } catch (e) {}
    }

    return await pdfDoc.save();
  }

  /* ---------- Merge cover PDF + detail PDF directly ---------- */
  async function mergeTwoPdfs(coverBytes, detailBytes) {
    var out = await PDFLib.PDFDocument.create();
    var src1 = await PDFLib.PDFDocument.load(coverBytes);
    var pages1 = await out.copyPages(src1, src1.getPageIndices());
    pages1.forEach(function (p) { out.addPage(p); });

    if (detailBytes) {
      var src2 = await PDFLib.PDFDocument.load(detailBytes);
      var pages2 = await out.copyPages(src2, src2.getPageIndices());
      pages2.forEach(function (p) { out.addPage(p); });
    }
    return await out.save();
  }

  /* ---------- Wire full Billing page UI ---------- */
  function initBillingPage(config) {
    var xlsxEl = document.getElementById('excelFile');
    var pdfEl = document.getElementById('pdfTemplate');
    var xlsxZone = document.getElementById('excelZone');
    var pdfZone = document.getElementById('pdfZone');
    var startEl = document.getElementById('startDate');
    var invoiceEl = document.getElementById('invoiceDate');
    var dateFmtEl = document.getElementById('dateFormat');
    var flattenEl = document.getElementById('flattenPdf');
    var runBtn = document.getElementById('runBtn');
    var clearBtn = document.getElementById('clearBtn');
    var statusEl = document.getElementById('status');
    var previewWrap = document.getElementById('previewWrap');
    var previewStats = document.getElementById('previewStats');
    var previewHead = document.getElementById('previewHead');
    var previewBody = document.getElementById('previewBody');
    var progress = Shared.createProgress(
      document.getElementById('progressFill'),
      document.getElementById('progressLabel')
    );

    Shared.warnIfFileProtocol(statusEl);

    var currentParsed = null;
    var currentBaseName = 'workbook';

    function renderPreview(parsed) {
      previewWrap.style.display = 'block';
      var grandSum = parsed.groups.reduce(function (acc, g) { return acc + g.grandCents; }, 0);
      var pills = [
        '<span class="stat-pill">' + parsed.groups.length + ' Invoice' + (parsed.groups.length === 1 ? '' : 's') + '</span>',
        '<span class="stat-pill">' + parsed.validRowCount + ' Billing Lines</span>',
        '<span class="stat-pill">Grand Total: ' + Shared.escapeHtml(centsToCurrency(grandSum)) + '</span>'
      ];
      if (parsed.skippedRows > 0) {
        pills.push('<span class="stat-pill warn-pill">' + parsed.skippedRows + ' Skipped Row' + (parsed.skippedRows === 1 ? '' : 's') + ' (blank PO/Date/FS#)</span>');
      }
      previewStats.innerHTML = pills.join('');

      var cols = parsed.summaryColumns;
      previewHead.innerHTML = '<tr>' + cols.map(function (c) {
        return '<th class="' + (c.money ? 'num' : '') + '">' + Shared.escapeHtml(c.header) + '</th>';
      }).join('') + '<th class="num">Lines</th></tr>';

      var rowsHtml = parsed.groups.map(function (g) {
        var lineCount = g.filteredDisplayRows.length;
        return '<tr>' + cols.map(function (c) {
          var val = c.money ? centsToCurrency(g[c.prop]) : String(g[c.prop] || '');
          return '<td class="' + (c.money ? 'num' : '') + '">' + Shared.escapeHtml(val) + '</td>';
        }).join('') + '<td class="num">' + lineCount + '</td></tr>';
      });

      rowsHtml.push('<tr class="total-row">' + cols.map(function (c, i) {
        if (i === 0) return '<td>TOTAL</td>';
        if (!c.money) return '<td></td>';
        var sumC = parsed.groups.reduce(function (acc, g) { return acc + (g[c.prop] || 0); }, 0);
        return '<td class="num">' + Shared.escapeHtml(centsToCurrency(sumC)) + '</td>';
      }).join('') + '<td class="num">' + parsed.validRowCount + '</td></tr>');

      previewBody.innerHTML = rowsHtml.join('');
    }

    async function handleExcelSelected(file) {
      currentParsed = null;
      previewWrap.style.display = 'none';
      runBtn.disabled = true;
      progress.reset('Idle');

      if (!file) {
        Shared.setStatus(statusEl, 'Upload an Excel report to preview and generate billing packets.');
        return;
      }

      try {
        Shared.setStatus(statusEl, 'Reading Excel file for preview...');
        var wbData = await file.arrayBuffer();
        var workbook = XLSX.read(wbData, { type: 'array', cellDates: false, raw: false });
        currentParsed = parseBillingWorkbook(workbook, config);
        currentBaseName = String(file.name || 'workbook').replace(/\.(xlsx|xls)$/i, '');
        renderPreview(currentParsed);
        runBtn.disabled = false;

        var note = 'Preview ready: ' + currentParsed.groups.length + ' invoices detected. Review totals below, then click Create Billing Reports.';
        if (currentParsed.warnings.length) note += '\nNote: ' + currentParsed.warnings.join(' ');
        Shared.setStatus(statusEl, note, currentParsed.warnings.length ? 'warning' : 'success');
      } catch (err) {
        console.error(err);
        Shared.setStatus(statusEl, 'Error reading workbook: ' + (err && err.message ? err.message : String(err)), 'error');
      }
    }

    var excelDrop = Shared.wireDropzone(xlsxZone, xlsxEl, handleExcelSelected);
    var pdfDrop = Shared.wireDropzone(pdfZone, pdfEl);

    function clearAll() {
      xlsxEl.value = '';
      pdfEl.value = '';
      startEl.value = '';
      invoiceEl.value = '';
      currentParsed = null;
      previewWrap.style.display = 'none';
      runBtn.disabled = true;
      excelDrop.refresh();
      pdfDrop.refresh();
      progress.reset('Idle');
      Shared.setStatus(statusEl, 'Upload an Excel report to preview and generate billing packets.');
    }

    async function runWorkflow() {
      if (!currentParsed) {
        Shared.setStatus(statusEl, 'Please upload a valid Excel report first.', 'error');
        return;
      }

      runBtn.disabled = true;
      clearBtn.disabled = true;
      progress.set(5, 'Loading cover page template...');
      Shared.setStatus(statusEl, 'Generating billing reports...');

      try {
        var templateBytes;
        if (pdfEl.files && pdfEl.files.length) {
          templateBytes = await pdfEl.files[0].arrayBuffer();
        } else {
          var loaded = await Shared.fetchBinaryTemplate(config.defaultCoverUrl, null, config.title + ' cover page');
          templateBytes = loaded.buffer;
        }

        var fmt = dateFmtEl ? dateFmtEl.value : 'MM/DD/YYYY';
        var startStr = formatDateForPdf(startEl.value, fmt);
        var invoiceStr = formatDateForPdf(invoiceEl.value, fmt);
        var shouldFlatten = flattenEl ? flattenEl.checked : true;

        progress.set(12, 'Creating Billing Manifest PDF...');
        var manifestBytes = buildManifestPdfBytes(currentParsed, currentBaseName, config.shortName);
        await Shared.nextFrame();

        var zip = new JSZip();
        var manifestName = currentBaseName + '_Manifest.pdf';
        zip.file(manifestName, manifestBytes);
        var invoicesFolder = zip.folder('Invoices');

        var groups = currentParsed.groups;
        var usedFileNames = new Set();
        var includeFooter = (config.mode === 'abb' || config.mode === 'crl');

        for (var i = 0; i < groups.length; i++) {
          var g = groups[i];
          var pct = 16 + Math.round(((i + 1) / groups.length) * 72);
          progress.set(pct, 'Building invoice ' + (i + 1) + ' of ' + groups.length + ' (' + g.key + ')...');

          var coverBytes = await buildCoverPdfBytes(g, templateBytes, config, startStr, invoiceStr, shouldFlatten);
          var detailRows = (config.mode === 'rgn' && g.sectionDisplayRows.length > 0)
            ? g.sectionDisplayRows
            : g.filteredDisplayRows;
          var detailBytes = buildDetailPdfBytes(currentParsed.displayHeader, detailRows, g.grandCents, includeFooter);
          var mergedBytes = await mergeTwoPdfs(coverBytes, detailBytes);

          var basePdf = 'Invoice_' + safeKeyName(g.key);
          var fileName = basePdf + '.pdf';
          var dup = 2;
          while (usedFileNames.has(fileName.toLowerCase())) {
            fileName = basePdf + '_' + (dup++) + '.pdf';
          }
          usedFileNames.add(fileName.toLowerCase());
          invoicesFolder.file(fileName, mergedBytes);

          await Shared.nextFrame();
        }

        progress.set(92, 'Packaging ZIP archive...');
        var zipBlob = await zip.generateAsync({ type: 'blob' });
        var outName = currentBaseName + '_billing_output.zip';
        Shared.downloadBlob(zipBlob, outName);

        progress.set(100, 'Done');
        Shared.setStatus(
          statusEl,
          'Done — downloaded ' + outName + '.\nContains ' + manifestName + ' plus ' + groups.length + ' invoice PDF' + (groups.length === 1 ? '' : 's') + ' in the Invoices folder.',
          'success'
        );
      } catch (err) {
        console.error(err);
        progress.reset('Error');
        Shared.setStatus(statusEl, 'Error: ' + (err && err.message ? err.message : String(err)), 'error');
      } finally {
        runBtn.disabled = !currentParsed;
        clearBtn.disabled = false;
      }
    }

    runBtn.addEventListener('click', runWorkflow);
    clearBtn.addEventListener('click', clearAll);
  }

  global.ImpBilling = {
    initBillingPage: initBillingPage
  };
})(window);
