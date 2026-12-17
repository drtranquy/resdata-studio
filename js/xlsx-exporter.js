/* ==========================================================================
   ResData Studio — Zero-Dependency Multi-Sheet Styled Excel (.xlsx) & CSV Engine
   Generates spec-compliant OpenXML .xlsx compatible with Excel, SPSS, R, Python
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});

  /* ---------- CRC32 & Pure-JS ZIP Builder (STORE method, UTF-8) ---------- */
  const CRC_TABLE = (function () {
    const tbl = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      }
      tbl[i] = c >>> 0;
    }
    return tbl;
  })();

  function crc32(bytes) {
    let crc = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  function encodeUTF8(str) {
    if (typeof TextEncoder !== 'undefined') {
      return new TextEncoder().encode(str);
    }
    const out = [];
    for (let i = 0; i < str.length; i++) {
      let c = str.charCodeAt(i);
      if (c < 0x80) out.push(c);
      else if (c < 0x800) out.push(0xC0 | (c >> 6), 0x80 | (c & 0x3F));
      else if (c < 0xD800 || c >= 0xE000) out.push(0xE0 | (c >> 12), 0x80 | ((c >> 6) & 0x3F), 0x80 | (c & 0x3F));
      else {
        i++;
        c = 0x10000 + (((c & 0x3FF) << 10) | (str.charCodeAt(i) & 0x3FF));
        out.push(0xF0 | (c >> 18), 0x80 | ((c >> 12) & 0x3F), 0x80 | ((c >> 6) & 0x3F), 0x80 | (c & 0x3F));
      }
    }
    return new Uint8Array(out);
  }

  function getDosDateTime() {
    const d = new Date();
    const dosTime = ((d.getHours() & 0x1F) << 11) | ((d.getMinutes() & 0x3F) << 5) | ((d.getSeconds() >> 1) & 0x1F);
    const dosDate = (((Math.max(1980, d.getFullYear()) - 1980) & 0x7F) << 9) | (((d.getMonth() + 1) & 0x0F) << 5) | (d.getDate() & 0x1F);
    return { dosTime, dosDate };
  }

  function buildZip(entries) {
    // entries: [{ name: string, content: string | Uint8Array }]
    const { dosTime, dosDate } = getDosDateTime();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    entries.forEach(entry => {
      const nameBytes = encodeUTF8(entry.name);
      const dataBytes = entry.content instanceof Uint8Array ? entry.content : encodeUTF8(String(entry.content));
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local File Header (30 bytes + name)
      const localHeader = new ArrayBuffer(30 + nameBytes.length);
      const lv = new DataView(localHeader);
      lv.setUint32(0, 0x04034B50, true); // signature
      lv.setUint16(4, 20, true);         // version needed 2.0
      lv.setUint16(6, 0x0800, true);     // UTF-8 filename flag
      lv.setUint16(8, 0, true);          // method 0 = STORE
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);      // compressed size
      lv.setUint32(22, size, true);      // uncompressed size
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);         // extra length
      new Uint8Array(localHeader, 30).set(nameBytes);

      localParts.push(new Uint8Array(localHeader), dataBytes);

      // Central Directory Header (46 bytes + name)
      const centralHeader = new ArrayBuffer(46 + nameBytes.length);
      const cv = new DataView(centralHeader);
      cv.setUint32(0, 0x02014B50, true); // signature
      cv.setUint16(4, 20, true);         // version made by
      cv.setUint16(6, 20, true);         // version needed
      cv.setUint16(8, 0x0800, true);     // UTF-8 flag
      cv.setUint16(10, 0, true);         // STORE
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);         // extra len
      cv.setUint16(32, 0, true);         // comment len
      cv.setUint16(34, 0, true);         // disk number
      cv.setUint16(36, 0, true);         // internal attr
      cv.setUint32(38, 0, true);         // external attr
      cv.setUint32(42, offset, true);    // local header offset
      new Uint8Array(centralHeader, 46).set(nameBytes);

      centralParts.push(new Uint8Array(centralHeader));
      offset += 30 + nameBytes.length + size;
    });

    const centralSize = centralParts.reduce((s, p) => s + p.length, 0);

    // End of Central Directory Record (22 bytes)
    const eocd = new ArrayBuffer(22);
    const ev = new DataView(eocd);
    ev.setUint32(0, 0x06054B50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, new Uint8Array(eocd)], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
  }

  /* ---------- OpenXML Helpers ---------- */
  function xmlEscape(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function colIndexToLetter(colIdx) {
    let n = colIdx + 1;
    let letters = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      letters = String.fromCharCode(65 + rem) + letters;
      n = Math.floor((n - 1) / 26);
    }
    return letters;
  }

  function sanitizeSheetName(name, existing) {
    let s = String(name || 'Sheet')
      .replace(/[:\\/?*\[\]]/g, '_')
      .trim()
      .slice(0, 31);
    if (!s) s = 'Sheet';
    let candidate = s;
    let idx = 2;
    while (existing.has(candidate.toLowerCase())) {
      const suffix = '_' + idx++;
      candidate = s.slice(0, 31 - suffix.length) + suffix;
    }
    existing.add(candidate.toLowerCase());
    return candidate;
  }

  function buildStylesXml() {
    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      '<numFmts count="2">',
      '  <numFmt numFmtId="164" formatCode="0.00"/>',
      '  <numFmt numFmtId="165" formatCode="0.0"/>',
      '</numFmts>',
      '<fonts count="4">',
      '  <font><sz val="11"/><color rgb="FF0C2D48"/><name val="Calibri"/></font>',
      '  <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>',
      '  <font><b/><sz val="11"/><color rgb="FF0369A1"/><name val="Calibri"/></font>',
      '  <font><b/><sz val="11"/><color rgb="FF0C2D48"/><name val="Calibri"/></font>',
      '</fonts>',
      '<fills count="5">',
      '  <fill><patternFill patternType="none"/></fill>',
      '  <fill><patternFill patternType="gray125"/></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FF15803D"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFF0F9FF"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFE0F2FE"/><bgColor indexed="64"/></patternFill></fill>',
      '</fills>',
      '<borders count="3">',
      '  <border><left/><right/><top/><bottom/><diagonal/></border>',
      '  <border>',
      '    <left style="thin"><color rgb="FFBAE6FD"/></left>',
      '    <right style="thin"><color rgb="FFBAE6FD"/></right>',
      '    <top style="thin"><color rgb="FFBAE6FD"/></top>',
      '    <bottom style="thin"><color rgb="FFBAE6FD"/></bottom>',
      '  </border>',
      '  <border>',
      '    <left style="thin"><color rgb="FF16A34A"/></left>',
      '    <right style="thin"><color rgb="FF16A34A"/></right>',
      '    <top style="thin"><color rgb="FF16A34A"/></top>',
      '    <bottom style="medium"><color rgb="FF166534"/></bottom>',
      '  </border>',
      '</borders>',
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
      '<cellXfs count="10">',
      // 0: default text cell
      '  <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>',
      // 1: header cell (teal fill, white bold)
      '  <xf numFmtId="0" fontId="1" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>',
      // 2: zebra text cell
      '  <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>',
      // 3: numeric cell
      '  <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      // 4: zebra numeric cell
      '  <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      // 5: section banner cell (soft teal, bold teal text)
      '  <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>',
      // 6: bold label / ID cell
      '  <xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>',
      // 7: zebra bold label / ID cell
      '  <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>',
      // 8: numeric 2 decimals (0.00)
      '  <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      // 9: numeric 1 decimal (0.0)
      '  <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '</cellXfs>',
      '</styleSheet>'
    ].join('\n');
  }

  function buildWorksheetXml(sheet) {
    // sheet: { name, rows: [ [ { v, s } | primitive ] ], freezeHeader: bool, autoFilter: bool }
    const rows = sheet.rows || [];
    const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 1);

    // Estimate column widths
    const colWidths = new Array(maxCols).fill(10);
    rows.forEach(row => {
      row.forEach((cell, cIdx) => {
        const val = (cell && typeof cell === 'object' && 'v' in cell) ? cell.v : cell;
        if (val !== null && val !== undefined && val !== '') {
          const strLen = String(val).length;
          colWidths[cIdx] = Math.min(46, Math.max(colWidths[cIdx], strLen + 4));
        }
      });
    });

    const colsXml = '<cols>' + colWidths.map((w, i) =>
      `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`
    ).join('') + '</cols>';

    const viewsXml = sheet.freezeHeader
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';

    const rowXmlParts = [];
    rows.forEach((row, rIdx) => {
      const rowNum = rIdx + 1;
      const isHeader = sheet.freezeHeader && rIdx === 0;
      const htAttr = isHeader ? ' ht="26" customHeight="1"' : ' ht="20" customHeight="1"';
      const cellsXml = [];

      for (let cIdx = 0; cIdx < row.length; cIdx++) {
        const rawCell = row[cIdx];
        const isObj = rawCell && typeof rawCell === 'object' && 'v' in rawCell;
        const val = isObj ? rawCell.v : rawCell;
        const styleId = isObj && rawCell.s !== undefined ? rawCell.s : (isHeader ? 1 : 0);
        const ref = colIndexToLetter(cIdx) + rowNum;

        if (val === null || val === undefined || val === '') {
          cellsXml.push(`<c r="${ref}" s="${styleId}"/>`);
        } else if (typeof val === 'number' && Number.isFinite(val)) {
          cellsXml.push(`<c r="${ref}" s="${styleId}"><v>${val}</v></c>`);
        } else {
          cellsXml.push(`<c r="${ref}" t="inlineStr" s="${styleId}"><is><t xml:space="preserve">${xmlEscape(val)}</t></is></c>`);
        }
      }
      rowXmlParts.push(`<row r="${rowNum}"${htAttr}>${cellsXml.join('')}</row>`);
    });

    const lastColLetter = colIndexToLetter(Math.max(0, maxCols - 1));
    const lastRowNum = Math.max(1, rows.length);
    const autoFilterXml = (sheet.autoFilter && rows.length > 0)
      ? `<autoFilter ref="A1:${lastColLetter}${lastRowNum}"/>`
      : '';

    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      viewsXml,
      colsXml,
      '<sheetData>',
      rowXmlParts.join('\n'),
      '</sheetData>',
      autoFilterXml,
      '</worksheet>'
    ].join('\n');
  }

  function createWorkbookBlob(sheets) {
    const usedNames = new Set();
    const prepared = sheets.map((s, idx) => ({
      ...s,
      safeName: sanitizeSheetName(s.name, usedNames),
      sheetId: idx + 1,
      rId: 'rId' + (idx + 1),
      file: `xl/worksheets/sheet${idx + 1}.xml`
    }));

    const contentTypes = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
      '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
      '  <Default Extension="xml" ContentType="application/xml"/>',
      '  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
      '  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
      ...prepared.map(s => `  <Override PartName="/${s.file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`),
      '</Types>'
    ].join('\n');

    const rootRels = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
      '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>',
      '</Relationships>'
    ].join('\n');

    const workbookXml = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
      '  <sheets>',
      ...prepared.map(s => `    <sheet name="${xmlEscape(s.safeName)}" sheetId="${s.sheetId}" r:id="${s.rId}"/>`),
      '  </sheets>',
      '</workbook>'
    ].join('\n');

    const stylesRelId = 'rId' + (prepared.length + 1);
    const workbookRels = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
      ...prepared.map(s => `  <Relationship Id="${s.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s.sheetId}.xml"/>`),
      `  <Relationship Id="${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
      '</Relationships>'
    ].join('\n');

    const zipEntries = [
      { name: '[Content_Types].xml', content: contentTypes },
      { name: '_rels/.rels', content: rootRels },
      { name: 'xl/workbook.xml', content: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', content: workbookRels },
      { name: 'xl/styles.xml', content: buildStylesXml() },
      ...prepared.map(s => ({ name: s.file, content: buildWorksheetXml(s) }))
    ];

    return buildZip(zipEntries);
  }

  /* ---------- Build Research Workbook Datasets ---------- */
  function parseMissingValue(missingToken) {
    if (!missingToken || missingToken === 'blank') return '';
    if (missingToken === '999') return 999;
    if (missingToken === '-99') return -99;
    return missingToken; // e.g. 'NA'
  }

  function buildDataSheet(study, mode, options) {
    // mode: 'coded' | 'labeled'
    const stats = ResData.stats;
    const vars = study.variables || [];
    const records = study.records || [];
    const missingVal = parseMissingValue(options.missingValue);
    const expandMulti = !!options.expandMultiChoice;
    const includeMeta = !!options.includeMetadata;

    // Build headers
    const headers = ['Ma_Ban_Ghi'];
    const columns = [{ kind: 'recordCode' }];

    vars.forEach(v => {
      if (v.type === 'multi' && expandMulti && mode === 'coded' && (v.options || []).length > 0) {
        // Keep combined column AND binary 0/1 columns per option for SPSS Multiple Response!
        headers.push(v.code);
        columns.push({ kind: 'var', variable: v });
        v.options.forEach(opt => {
          headers.push(`${v.code}_${opt.code}`);
          columns.push({ kind: 'multi_dummy', variable: v, optionCode: String(opt.code) });
        });
      } else {
        headers.push(mode === 'labeled' ? `${v.label} (${v.code})` : v.code);
        columns.push({ kind: 'var', variable: v });
      }
    });

    if (includeMeta) {
      headers.push('Nguoi_Nhap', 'Thoi_Gian_Nhap', 'Ty_Le_Hoan_Thien_Pct');
      columns.push({ kind: 'enteredBy' }, { kind: 'createdAt' }, { kind: 'completionPct' });
    }

    const rows = [headers.map(h => ({ v: h, s: 1 }))];

    records.forEach((rec, idx) => {
      const zebra = idx % 2 === 1;
      const textStyle = zebra ? 2 : 0;
      const numStyle = zebra ? 4 : 3;
      const boldStyle = zebra ? 7 : 6;
      const q = stats.getRecordQuality(study, rec);

      const row = columns.map(col => {
        if (col.kind === 'recordCode') {
          return { v: rec.recordCode || '', s: boldStyle };
        }
        if (col.kind === 'enteredBy') {
          return { v: rec.enteredBy || '', s: textStyle };
        }
        if (col.kind === 'createdAt') {
          return { v: rec.createdAt ? rec.createdAt.replace('T', ' ').slice(0, 19) : '', s: textStyle };
        }
        if (col.kind === 'completionPct') {
          return { v: q.pct, s: numStyle };
        }

        const v = col.variable;
        const raw = rec.values ? rec.values[v.code] : undefined;

        if (col.kind === 'multi_dummy') {
          const arr = Array.isArray(raw) ? raw.map(String) : [];
          const has = arr.includes(col.optionCode) ? 1 : 0;
          return { v: has, s: numStyle };
        }

        if (stats.isEmptyValue(raw)) {
          const isNumMissing = typeof missingVal === 'number';
          return { v: missingVal, s: isNumMissing ? numStyle : textStyle };
        }

        if (v.type === 'number') {
          const n = stats.toNumber(raw);
          if (Number.isFinite(n)) return { v: n, s: numStyle };
          return { v: String(raw), s: textStyle };
        }

        if (v.type === 'single' || v.type === 'likert' || v.type === 'boolean') {
          if (mode === 'coded') {
            const n = stats.toNumber(raw);
            if (Number.isFinite(n)) return { v: n, s: numStyle };
            return { v: String(raw), s: textStyle };
          }
          return { v: stats.getOptionLabel(v, raw), s: textStyle };
        }

        if (v.type === 'multi') {
          const arr = Array.isArray(raw) ? raw : String(raw).split(';').map(s => s.trim()).filter(Boolean);
          if (mode === 'coded') {
            return { v: arr.join(';'), s: textStyle };
          }
          return { v: arr.map(c => stats.getOptionLabel(v, c)).join('; '), s: textStyle };
        }

        return { v: String(raw), s: textStyle };
      });

      rows.push(row);
    });

    return {
      name: mode === 'coded' ? 'Du_Lieu_Ma_Hoa' : 'Du_Lieu_Nhan',
      rows,
      freezeHeader: true,
      autoFilter: true
    };
  }

  function buildCodebookSheet(study) {
    const vars = study.variables || [];
    const headers = [
      'STT', 'Ma_Bien', 'Nhan_Hien_Thi', 'Phan_Nhom', 'Loai_Bien',
      'Don_Vi', 'Bat_Buoc', 'Min', 'Max', 'Bang_Ma_Hoa_Gia_Tri', 'Cong_Thuc', 'Huong_Dan'
    ];
    const rows = [headers.map(h => ({ v: h, s: 1 }))];

    // First row: record ID info
    rows.push([
      { v: 0, s: 3 },
      { v: 'Ma_Ban_Ghi', s: 6 },
      { v: 'Mã định danh bản ghi nghiên cứu', s: 0 },
      { v: 'Hệ thống', s: 0 },
      { v: 'Định danh', s: 0 },
      { v: '', s: 0 },
      { v: 'Có', s: 0 },
      { v: '', s: 0 },
      { v: '', s: 0 },
      { v: `Tiền tố: ${study.idPrefix || 'NC'}`, s: 0 },
      { v: '', s: 0 },
      { v: 'Tự sinh theo thứ tự', s: 0 }
    ]);

    vars.forEach((v, idx) => {
      const zebra = idx % 2 === 0;
      const t = zebra ? 2 : 0;
      const n = zebra ? 4 : 3;
      const b = zebra ? 7 : 6;
      const typeInfo = ResData.VARIABLE_TYPES[v.type] || { label: v.type };
      const mapping = (v.options || []).map(o => `${o.code} = ${o.label}`).join('; ');

      rows.push([
        { v: idx + 1, s: n },
        { v: v.code, s: b },
        { v: v.label, s: t },
        { v: v.section || '', s: t },
        { v: typeInfo.label, s: t },
        { v: v.unit || '', s: t },
        { v: v.required ? 'Có' : 'Không', s: t },
        { v: (v.min !== undefined && v.min !== '' && v.min !== null) ? Number(v.min) : '', s: n },
        { v: (v.max !== undefined && v.max !== '' && v.max !== null) ? Number(v.max) : '', s: n },
        { v: mapping, s: t },
        { v: v.formula || '', s: t },
        { v: v.helpText || '', s: t }
      ]);
    });

    return {
      name: 'Tu_Dien_Bien',
      rows,
      freezeHeader: true,
      autoFilter: true
    };
  }

  function buildSummaryStatsSheet(study) {
    const summary = ResData.stats.computeStudySummary(study);
    const rows = [];

    rows.push([
      { v: 'BÁO CÁO THỐNG KÊ MÔ TẢ TỔNG QUAN', s: 1 },
      { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 },
      { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }
    ]);
    rows.push([{ v: 'Tên nghiên cứu', s: 6 }, { v: study.name, s: 0 }]);
    rows.push([{ v: 'Mã đề tài', s: 6 }, { v: study.code || '', s: 0 }]);
    rows.push([{ v: 'Thời điểm xuất file', s: 6 }, { v: new Date().toLocaleString('vi-VN'), s: 0 }]);
    rows.push([{ v: 'Tổng số bản ghi (N)', s: 6 }, { v: summary.recordCount, s: 3 }]);
    rows.push([{ v: 'Tổng số biến số', s: 6 }, { v: summary.variableCount, s: 3 }]);
    rows.push([{ v: 'Tỷ lệ hoàn thiện dữ liệu (%)', s: 6 }, { v: summary.completionRate, s: 3 }]);
    rows.push([]);

    // Section 1: Numeric & Likert
    rows.push([
      { v: 'I. THỐNG KÊ BIẾN ĐỊNH LƯỢNG & THANG ĐO', s: 5 },
      { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 },
      { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 }
    ]);
    rows.push([
      'Ma_Bien', 'Nhan_Bien', 'N_Hop_Le', 'Thieu', 'Mean', 'SD', 'Median', 'Q1', 'Q3', 'Min', 'Max'
    ].map(h => ({ v: h, s: 1 })));

    summary.numericSummaries.forEach(item => {
      const s = item.stats;
      rows.push([
        { v: item.variable.code, s: 6 },
        { v: item.variable.label, s: 0 },
        { v: s.n, s: 3 },
        { v: s.missing, s: 3 },
        { v: s.mean !== null ? Number(s.mean.toFixed(4)) : '', s: 8 },
        { v: s.sd !== null ? Number(s.sd.toFixed(4)) : '', s: 8 },
        { v: s.median !== null ? Number(s.median.toFixed(4)) : '', s: 8 },
        { v: s.q1 !== null ? Number(s.q1.toFixed(4)) : '', s: 8 },
        { v: s.q3 !== null ? Number(s.q3.toFixed(4)) : '', s: 8 },
        { v: s.min !== null ? s.min : '', s: 3 },
        { v: s.max !== null ? s.max : '', s: 3 }
      ]);
    });

    rows.push([]);

    // Section 2: Categorical Frequencies
    rows.push([
      { v: 'II. BẢNG TẦN SUẤT BIẾN ĐỊNH TÍNH', s: 5 },
      { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 }, { v: '', s: 5 }
    ]);
    rows.push([
      'Ma_Bien', 'Nhan_Bien', 'Ma_Gia_Tri', 'Nhan_Gia_Tri', 'Tan_So_n', 'Ty_Le_Hop_Le_Pct'
    ].map(h => ({ v: h, s: 1 })));

    summary.categoricalSummaries.forEach(item => {
      item.stats.items.forEach(opt => {
        rows.push([
          { v: item.variable.code, s: 6 },
          { v: item.variable.label, s: 0 },
          { v: isNaN(Number(opt.code)) ? opt.code : Number(opt.code), s: 3 },
          { v: opt.label, s: 0 },
          { v: opt.count, s: 3 },
          { v: Number(opt.pct.toFixed(1)), s: 9 }
        ]);
      });
      if (item.stats.missing > 0) {
        rows.push([
          { v: item.variable.code, s: 2 },
          { v: item.variable.label, s: 2 },
          { v: 'Missing', s: 2 },
          { v: '(Khuyết dữ liệu)', s: 2 },
          { v: item.stats.missing, s: 4 },
          { v: '', s: 2 }
        ]);
      }
    });

    return {
      name: 'Thong_Ke_Mo_Ta',
      rows,
      freezeHeader: false,
      autoFilter: false
    };
  }

  function buildAuditSheet(study) {
    const audit = ResData.stats.auditStudy(study);
    const headers = ['Ma_Ban_Ghi', 'Nguoi_Nhap', 'Ma_Bien', 'Nhan_Bien', 'Gia_Tri_Hien_Tai', 'Muc_Do', 'Mo_Ta_Loi'];
    const rows = [headers.map(h => ({ v: h, s: 1 }))];

    if (audit.totalIssues === 0) {
      rows.push([{ v: 'Không phát hiện lỗi hoặc cảnh báo nào so với thiết kế nghiên cứu!', s: 6 }]);
    } else {
      let rowIdx = 0;
      audit.recordAudits.forEach(({ record, audit: recAudit }) => {
        recAudit.issues.forEach(iss => {
          const zebra = rowIdx++ % 2 === 1;
          const t = zebra ? 2 : 0;
          const b = zebra ? 7 : 6;
          const rawStr = Array.isArray(iss.rawValue) ? iss.rawValue.join(';') : (iss.rawValue !== undefined && iss.rawValue !== null ? String(iss.rawValue) : '(Trống)');
          rows.push([
            { v: record.recordCode || '', s: b },
            { v: record.enteredBy || '', s: t },
            { v: iss.varCode, s: b },
            { v: iss.varLabel, s: t },
            { v: rawStr, s: t },
            { v: iss.severity === 'error' ? 'Lỗi nghiêm trọng' : 'Cảnh báo thiết kế', s: t },
            { v: iss.message, s: t }
          ]);
        });
      });
    }

    return {
      name: 'Kiem_Tra_Loi',
      rows,
      freezeHeader: true,
      autoFilter: true
    };
  }

  function buildExportSheets(study, options) {
    const opts = Object.assign({
      formatMode: 'both', // 'both' | 'coded' | 'labeled'
      includeCodebook: true,
      includeStats: true,
      includeAudit: true,
      expandMultiChoice: true,
      includeMetadata: true,
      missingValue: 'blank'
    }, options);

    const sheets = [];
    if (opts.formatMode === 'both' || opts.formatMode === 'coded') {
      sheets.push(buildDataSheet(study, 'coded', opts));
    }
    if (opts.formatMode === 'both' || opts.formatMode === 'labeled') {
      sheets.push(buildDataSheet(study, 'labeled', opts));
    }
    if (opts.includeCodebook) {
      sheets.push(buildCodebookSheet(study));
    }
    if (opts.includeStats) {
      sheets.push(buildSummaryStatsSheet(study));
    }
    if (opts.includeAudit) {
      sheets.push(buildAuditSheet(study));
    }
    return sheets;
  }

  function exportToExcel(study, options) {
    const sheets = buildExportSheets(study, options);
    const blob = createWorkbookBlob(sheets);
    const codePrefix = study.code ? ResData.slugifyVarCode(study.code) + '_' : '';
    const baseName = (options && options.filename)
      ? options.filename.replace(/\.xlsx$/i, '')
      : `${codePrefix}${ResData.slugifyVarCode(study.name)}_${new Date().toISOString().slice(0, 10)}`;
    const filename = baseName + '.xlsx';
    ResData.storage.triggerDownload(blob, filename);
    return { filename, sheetCount: sheets.length, sheetNames: sheets.map(s => s.name), sizeBytes: blob.size };
  }

  /* ---------- CSV Export (UTF-8 BOM) & CSV Import ---------- */
  function csvEscape(val) {
    if (val === null || val === undefined) return '';
    const s = String(val);
    if (/[",\r\n]/.test(s)) {
      return '"' + s.replace(/"/g, '""') + '"';
    }
    return s;
  }

  function exportToCSV(study, mode, options) {
    const sheet = buildDataSheet(study, mode || 'coded', Object.assign({
      expandMultiChoice: true,
      includeMetadata: false,
      missingValue: 'blank'
    }, options));
    const lines = sheet.rows.map(row =>
      row.map(cell => csvEscape((cell && typeof cell === 'object') ? cell.v : cell)).join(',')
    );
    // Prepend UTF-8 BOM so Excel displays Vietnamese characters cleanly
    const csvContent = '\uFEFF' + lines.join('\r\n');
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8' });
    const filename = `${ResData.slugifyVarCode(study.name)}_${mode || 'coded'}_${new Date().toISOString().slice(0, 10)}.csv`;
    ResData.storage.triggerDownload(blob, filename);
    return filename;
  }

  function parseCSV(text) {
    // Strip UTF-8 BOM
    const clean = text.replace(/^\uFEFF/, '');
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      const next = clean[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') {
          field += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          field += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === ',') {
          row.push(field);
          field = '';
        } else if (ch === '\r' && next === '\n') {
          row.push(field);
          rows.push(row);
          row = [];
          field = '';
          i++;
        } else if (ch === '\n' || ch === '\r') {
          row.push(field);
          rows.push(row);
          row = [];
          field = '';
        } else {
          field += ch;
        }
      }
    }
    if (field.length > 0 || row.length > 0) {
      row.push(field);
      rows.push(row);
    }
    return rows.filter(r => r.some(c => String(c).trim() !== ''));
  }

  function importCSVIntoStudy(study, csvText) {
    const rows = parseCSV(csvText);
    if (rows.length < 2) {
      throw new Error('File CSV cần có ít nhất 1 dòng tiêu đề và 1 dòng dữ liệu.');
    }
    const headers = rows[0].map(h => String(h).trim());
    const vars = study.variables || [];
    const varByCode = new Map();
    const varByLabel = new Map();
    vars.forEach(v => {
      varByCode.set(v.code.toLowerCase(), v);
      varByLabel.set(v.label.toLowerCase(), v);
    });

    const colMap = headers.map(h => {
      const low = h.toLowerCase();
      if (low === 'ma_ban_ghi' || low === 'id' || low === 'record_id' || low === 'ma_bn') {
        return { kind: 'recordCode' };
      }
      if (varByCode.has(low)) return { kind: 'var', variable: varByCode.get(low) };
      if (varByLabel.has(low)) return { kind: 'var', variable: varByLabel.get(low) };
      // Check "Label (Code)" format
      const match = h.match(/\(([^)]+)\)\s*$/);
      if (match && varByCode.has(match[1].toLowerCase())) {
        return { kind: 'var', variable: varByCode.get(match[1].toLowerCase()) };
      }
      return null;
    });

    const imported = [];
    const now = new Date().toISOString();

    for (let i = 1; i < rows.length; i++) {
      const cells = rows[i];
      const values = {};
      let recordCode = '';

      colMap.forEach((m, cIdx) => {
        if (!m) return;
        const raw = cells[cIdx] !== undefined ? String(cells[cIdx]).trim() : '';
        if (m.kind === 'recordCode') {
          recordCode = raw;
          return;
        }
        const v = m.variable;
        if (raw === '' || raw.toUpperCase() === 'NA') return;

        if (v.type === 'number') {
          const n = ResData.stats.toNumber(raw);
          values[v.code] = Number.isFinite(n) ? n : raw;
        } else if (v.type === 'multi') {
          const parts = raw.split(/[;,]/).map(s => s.trim()).filter(Boolean);
          values[v.code] = parts.map(p => {
            const opt = (v.options || []).find(o => String(o.code) === p || o.label.toLowerCase() === p.toLowerCase());
            return opt ? String(opt.code) : p;
          });
        } else if (v.type === 'single' || v.type === 'likert' || v.type === 'boolean') {
          const opt = (v.options || []).find(o => String(o.code) === raw || o.label.toLowerCase() === raw.toLowerCase());
          values[v.code] = opt ? String(opt.code) : raw;
        } else {
          values[v.code] = raw;
        }
      });

      imported.push({
        id: ResData.uid('rec'),
        recordCode: recordCode || ResData.storage.generateNextRecordCode({ ...study, records: [...(study.records || []), ...imported] }),
        createdAt: now,
        updatedAt: now,
        values
      });
    }

    return imported;
  }

  ResData.exporter = {
    buildExportSheets,
    createWorkbookBlob,
    exportToExcel,
    exportToCSV,
    importCSVIntoStudy
  };
})(window);
