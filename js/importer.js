/* ==========================================================================
   ResData Studio — Smart File Importer & Auto-Converter
   Supports Excel (.xlsx), CSV/TSV (.csv, .tsv, .txt), Pasted Tables, and Key:Value text
   Zero external dependencies (uses native browser DecompressionStream + DOMParser)
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});

  /* ---------- Pure-JS ZIP Reader for .xlsx ---------- */
  async function inflateRaw(compressedBytes) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Trình duyệt hiện tại chưa hỗ trợ giải nén file .xlsx (hãy dùng Chrome/Edge/Firefox bản mới hoặc xuất sang .csv).');
    }
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    writer.write(compressedBytes);
    writer.close();

    const reader = ds.readable.getReader();
    const chunks = [];
    let totalLen = 0;
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      chunks.push(value);
      totalLen += value.length;
    }
    const out = new Uint8Array(totalLen);
    let offset = 0;
    for (const chunk of chunks) {
      out.set(chunk, offset);
      offset += chunk.length;
    }
    return out;
  }

  async function unzipEntries(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(arrayBuffer);
    const decoder = new TextDecoder('utf-8');

    // Locate End of Central Directory (signature 0x06054b50)
    let eocdOffset = -1;
    const minPos = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset === -1) {
      throw new Error('File không đúng định dạng Excel (.xlsx) hợp lệ.');
    }

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    const cdOffset = view.getUint32(eocdOffset + 16, true);

    const files = new Map();
    let ptr = cdOffset;

    for (let i = 0; i < totalEntries; i++) {
      if (view.getUint32(ptr, true) !== 0x02014b50) break;
      const method = view.getUint16(ptr + 10, true);
      const compSize = view.getUint32(ptr + 20, true);
      const nameLen = view.getUint16(ptr + 28, true);
      const extraLen = view.getUint16(ptr + 30, true);
      const commentLen = view.getUint16(ptr + 32, true);
      const localHeaderOffset = view.getUint32(ptr + 42, true);

      const fileName = decoder.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      // Read local file header to find actual data start
      if (view.getUint32(localHeaderOffset, true) !== 0x04034b50) continue;
      const localNameLen = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

      files.set(fileName.replace(/^\/+/, ''), { method, rawSlice });
    }

    async function readText(path) {
      const normalized = path.replace(/^\/+/, '');
      const entry = files.get(normalized);
      if (!entry) return null;
      if (entry.method === 0) {
        return decoder.decode(entry.rawSlice);
      }
      if (entry.method === 8) {
        const inflated = await inflateRaw(entry.rawSlice);
        return decoder.decode(inflated);
      }
      throw new Error(`Phương thức nén ZIP (${entry.method}) chưa được hỗ trợ.`);
    }

    return { files, readText };
  }

  /* ---------- Excel (.xlsx) XML Parsing ---------- */
  function colLettersToIndex(letters) {
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function excelSerialToIsoDate(serial) {
    if (!Number.isFinite(serial) || serial < 1 || serial > 100000) return null;
    // Excel epoch: 1899-12-30 (accounts for 1900 leap-year bug)
    const utcMs = Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000;
    const d = new Date(utcMs);
    if (isNaN(d.getTime())) return null;
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, '0');
    const day = String(d.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function parseXml(xmlText) {
    if (!xmlText) return null;
    const parser = new DOMParser();
    return parser.parseFromString(xmlText, 'application/xml');
  }

  function extractDateStyleIndexes(stylesXml) {
    const dateStyles = new Set();
    const doc = parseXml(stylesXml);
    if (!doc) return dateStyles;

    const customDateFmtIds = new Set();
    const numFmts = doc.getElementsByTagName('numFmt');
    for (let i = 0; i < numFmts.length; i++) {
      const id = parseInt(numFmts[i].getAttribute('numFmtId'), 10);
      const code = (numFmts[i].getAttribute('formatCode') || '').toLowerCase();
      if (/[dy]/.test(code) && !/\[h\]|0\.0|#/.test(code)) {
        customDateFmtIds.add(id);
      }
    }

    const cellXfs = doc.getElementsByTagName('cellXfs')[0];
    if (!cellXfs) return dateStyles;
    const xfs = cellXfs.getElementsByTagName('xf');
    for (let i = 0; i < xfs.length; i++) {
      const numFmtId = parseInt(xfs[i].getAttribute('numFmtId'), 10);
      const isBuiltInDate = (numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 45 && numFmtId <= 47);
      if (isBuiltInDate || customDateFmtIds.has(numFmtId)) {
        dateStyles.add(i);
      }
    }
    return dateStyles;
  }

  function extractSharedStrings(ssXml) {
    const list = [];
    const doc = parseXml(ssXml);
    if (!doc) return list;
    const sis = doc.getElementsByTagName('si');
    for (let i = 0; i < sis.length; i++) {
      const ts = sis[i].getElementsByTagName('t');
      let combined = '';
      for (let k = 0; k < ts.length; k++) {
        combined += ts[k].textContent || '';
      }
      list.push(combined);
    }
    return list;
  }

  function parseWorksheetMatrix(sheetXml, sharedStrings, dateStyles) {
    const doc = parseXml(sheetXml);
    if (!doc) return [];
    const rowNodes = doc.getElementsByTagName('row');
    const matrix = [];
    let maxCols = 0;

    for (let r = 0; r < rowNodes.length; r++) {
      const rowNode = rowNodes[r];
      const cells = rowNode.getElementsByTagName('c');
      const rowArr = [];
      let fallbackCol = 0;

      for (let c = 0; c < cells.length; c++) {
        const cell = cells[c];
        const ref = cell.getAttribute('r') || '';
        const colMatch = ref.match(/^([A-Z]+)/i);
        const colIdx = colMatch ? colLettersToIndex(colMatch[1].toUpperCase()) : fallbackCol;
        fallbackCol = colIdx + 1;

        const type = cell.getAttribute('t') || 'n';
        const styleIdx = parseInt(cell.getAttribute('s') || '-1', 10);
        let value = '';

        if (type === 's') {
          const vNode = cell.getElementsByTagName('v')[0];
          const ssIdx = vNode ? parseInt(vNode.textContent, 10) : -1;
          value = (ssIdx >= 0 && ssIdx < sharedStrings.length) ? sharedStrings[ssIdx] : '';
        } else if (type === 'inlineStr') {
          const ts = cell.getElementsByTagName('t');
          for (let k = 0; k < ts.length; k++) value += ts[k].textContent || '';
        } else if (type === 'b') {
          const vNode = cell.getElementsByTagName('v')[0];
          value = vNode && vNode.textContent === '1' ? 'Có' : 'Không';
        } else if (type === 'str' || type === 'e') {
          const vNode = cell.getElementsByTagName('v')[0];
          value = vNode ? vNode.textContent : '';
        } else {
          const vNode = cell.getElementsByTagName('v')[0];
          const raw = vNode ? vNode.textContent : '';
          if (raw !== '') {
            const num = Number(raw);
            if (Number.isFinite(num) && dateStyles.has(styleIdx) && num > 20000 && num < 80000) {
              value = excelSerialToIsoDate(num) || raw;
            } else {
              value = raw;
            }
          }
        }

        rowArr[colIdx] = value;
        if (colIdx + 1 > maxCols) maxCols = colIdx + 1;
      }

      if (rowArr.some(v => v !== undefined && String(v).trim() !== '')) {
        matrix.push(rowArr);
      }
    }

    // Normalize row lengths
    return matrix.map(row => {
      const normalized = new Array(maxCols).fill('');
      for (let i = 0; i < maxCols; i++) {
        normalized[i] = row[i] !== undefined ? String(row[i]).trim() : '';
      }
      return normalized;
    });
  }

  async function parseXlsxFile(file) {
    const buffer = await file.arrayBuffer();
    const zip = await unzipEntries(buffer);

    const wbXml = await zip.readText('xl/workbook.xml');
    const relsXml = await zip.readText('xl/_rels/workbook.xml.rels');
    const ssXml = await zip.readText('xl/sharedStrings.xml');
    const stylesXml = await zip.readText('xl/styles.xml');

    const sharedStrings = extractSharedStrings(ssXml);
    const dateStyles = extractDateStyleIndexes(stylesXml);

    const relMap = new Map();
    const relsDoc = parseXml(relsXml);
    if (relsDoc) {
      const relNodes = relsDoc.getElementsByTagName('Relationship');
      for (let i = 0; i < relNodes.length; i++) {
        const id = relNodes[i].getAttribute('Id');
        const target = relNodes[i].getAttribute('Target') || '';
        relMap.set(id, target.startsWith('/') ? target.slice(1) : ('xl/' + target.replace(/^\.?\//, '')));
      }
    }

    const sheets = [];
    const wbDoc = parseXml(wbXml);
    if (wbDoc) {
      const sheetNodes = wbDoc.getElementsByTagName('sheet');
      for (let i = 0; i < sheetNodes.length; i++) {
        const name = sheetNodes[i].getAttribute('name') || `Sheet${i + 1}`;
        const rId = sheetNodes[i].getAttribute('r:id') || sheetNodes[i].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
        const targetPath = relMap.get(rId) || `xl/worksheets/sheet${i + 1}.xml`;
        const sheetXml = await zip.readText(targetPath);
        if (sheetXml) {
          const matrix = parseWorksheetMatrix(sheetXml, sharedStrings, dateStyles);
          if (matrix.length > 0) {
            sheets.push({ name, matrix });
          }
        }
      }
    }

    if (!sheets.length) {
      throw new Error('Không tìm thấy dữ liệu bảng hợp lệ trong file Excel này.');
    }
    return { sourceType: 'xlsx', fileName: file.name, sheets };
  }

  /* ---------- Delimited Text (CSV / TSV / Pasted Table) & Key:Value Parser ---------- */
  function detectDelimiter(sampleLines) {
    const candidates = ['\t', ';', ','];
    let bestDelim = ',';
    let bestScore = -1;

    candidates.forEach(d => {
      const counts = sampleLines.map(line => {
        let inQuotes = false;
        let cnt = 0;
        for (let i = 0; i < line.length; i++) {
          const ch = line[i];
          if (ch === '"') inQuotes = !inQuotes;
          else if (!inQuotes && ch === d) cnt++;
        }
        return cnt;
      }).filter(c => c > 0);

      if (counts.length > 0) {
        const avg = counts.reduce((a, b) => a + b, 0) / counts.length;
        // Prefer consistent column count across lines
        const consistent = counts.every(c => c === counts[0]) ? 2 : 1;
        const score = avg * consistent * (d === '\t' ? 1.5 : 1);
        if (score > bestScore) {
          bestScore = score;
          bestDelim = d;
        }
      }
    });
    return bestDelim;
  }

  function parseDelimitedText(text, forcedDelim) {
    const clean = String(text || '').replace(/^\uFEFF/, '').trim();
    if (!clean) return [];

    const rawLines = clean.split(/\r?\n/).filter(l => l.trim() !== '');
    const delim = forcedDelim || detectDelimiter(rawLines.slice(0, 10));

    // Check if this looks like Key: Value lab report text (e.g. "Tuổi: 54\nHuyết áp: 140 mmHg")
    const hasTabs = rawLines.some(l => l.includes('\t'));
    const hasMultipleCommas = rawLines.some(l => (l.match(/[,;]/g) || []).length >= 2);
    if (!hasTabs && !hasMultipleCommas) {
      const kvPairs = [];
      let kvMatches = 0;
      rawLines.forEach(line => {
        const m = line.match(/^([^:=|]{1,60})\s*[:=]\s*(.+)$/);
        if (m) {
          kvMatches++;
          kvPairs.push([m[1].trim(), m[2].trim()]);
        }
      });
      if (kvMatches >= 2 && kvMatches >= rawLines.length * 0.6) {
        return [
          kvPairs.map(p => p[0]),
          kvPairs.map(p => p[1])
        ];
      }
    }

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
        } else if (ch === delim) {
          row.push(field.trim());
          field = '';
        } else if (ch === '\r' && next === '\n') {
          row.push(field.trim());
          rows.push(row);
          row = [];
          field = '';
          i++;
        } else if (ch === '\n' || ch === '\r') {
          row.push(field.trim());
          rows.push(row);
          row = [];
          field = '';
        } else {
          field += ch;
        }
      }
    }
    if (field.length > 0 || row.length > 0) {
      row.push(field.trim());
      rows.push(row);
    }

    const nonEmpty = rows.filter(r => r.some(c => c !== ''));
    const maxCols = nonEmpty.reduce((m, r) => Math.max(m, r.length), 0);
    return nonEmpty.map(r => {
      const padded = r.slice();
      while (padded.length < maxCols) padded.push('');
      return padded;
    });
  }

  async function parseUploadedFile(file) {
    const lower = (file.name || '').toLowerCase();
    if (lower.endsWith('.xlsx')) {
      return parseXlsxFile(file);
    }
    if (lower.endsWith('.xls')) {
      throw new Error('File .xls (Excel 97–2003 cũ) chưa hỗ trợ trực tiếp. Hãy mở bằng Excel chọn Save As → .xlsx hoặc .csv rồi tải lên.');
    }
    const text = await file.text();
    const matrix = parseDelimitedText(text);
    if (matrix.length < 2) {
      throw new Error('File cần có ít nhất 1 dòng tiêu đề cột và 1 dòng dữ liệu.');
    }
    return {
      sourceType: 'text',
      fileName: file.name,
      sheets: [{ name: file.name, matrix }]
    };
  }

  function parsePastedText(text) {
    const matrix = parseDelimitedText(text);
    if (matrix.length < 2) {
      throw new Error('Dữ liệu dán vào cần có ít nhất 1 dòng tiêu đề + 1 dòng giá trị (hoặc tối thiểu 2 dòng dạng "Tên chỉ số: Giá trị").');
    }
    return {
      sourceType: 'paste',
      fileName: 'Dữ liệu dán trực tiếp',
      sheets: [{ name: 'Bang_Dan_Truc_Tiep', matrix }]
    };
  }

  /* ---------- Smart Value Normalization & Column Type Inference ---------- */
  function normalizeDateValue(raw) {
    const s = String(raw || '').trim();
    if (!s) return null;
    // YYYY-MM-DD
    if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(s)) {
      const [y, m, d] = s.split('-');
      return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
    }
    // DD/MM/YYYY or DD-MM-YYYY
    const vn = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (vn) {
      const day = parseInt(vn[1], 10);
      const mon = parseInt(vn[2], 10);
      const yr = parseInt(vn[3], 10);
      if (mon >= 1 && mon <= 12 && day >= 1 && day <= 31) {
        return `${yr}-${String(mon).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      }
      if (day >= 1 && day <= 12 && mon >= 1 && mon <= 31) {
        return `${yr}-${String(day).padStart(2, '0')}-${String(mon).padStart(2, '0')}`;
      }
    }
    return null;
  }

  function extractNumericAndUnit(raw) {
    const s = String(raw || '').trim();
    if (!s) return null;
    // e.g. "145 mmHg", "68,5 kg", "-3.2%", "120"
    const m = s.match(/^([+-]?\d+(?:[.,]\d+)?)\s*([A-Za-z%°²³/µμ]+)?$/);
    if (!m) return null;
    const num = Number(m[1].replace(',', '.'));
    if (!Number.isFinite(num)) return null;
    return { num, unit: m[2] || '' };
  }

  function isRecordIdHeader(header) {
    const low = ResData.slugifyVarCode(header).toLowerCase();
    return ['ma_ban_ghi', 'ma_bn', 'ma_benh_nhan', 'ma_phieu', 'ma_mau', 'ma_hs', 'record_id', 'record_code', 'id', 'patient_id', 'subject_id'].includes(low);
  }

  function analyzeSheetForStudy(matrix, study) {
    const headers = (matrix[0] || []).map((h, i) => (h && h.trim()) ? h.trim() : `Cot_${i + 1}`);
    const dataRows = matrix.slice(1).filter(r => r.some(c => String(c || '').trim() !== ''));
    const existingVars = (study && study.variables) || [];

    const varByCode = new Map();
    const varByLabel = new Map();
    const varBySlug = new Map();
    existingVars.forEach(v => {
      varByCode.set(v.code.toLowerCase(), v);
      varByLabel.set(v.label.toLowerCase(), v);
      varBySlug.set(ResData.slugifyVarCode(v.label).toLowerCase(), v);
    });

    let foundRecordIdCol = false;

    const columns = headers.map((header, idx) => {
      const colVals = dataRows.map(r => (r[idx] !== undefined ? String(r[idx]).trim() : '')).filter(v => v !== '' && v.toUpperCase() !== 'NA');
      const headerLow = header.toLowerCase();
      const headerSlug = ResData.slugifyVarCode(header);

      // Try matching existing study variable
      let matchedVar = varByCode.get(headerLow) || varByLabel.get(headerLow) || varBySlug.get(headerSlug.toLowerCase()) || null;
      if (!matchedVar) {
        const paren = header.match(/\(([^)]+)\)\s*$/);
        if (paren) matchedVar = varByCode.get(paren[1].toLowerCase()) || null;
      }

      // Check if Record ID column
      let targetAction = 'create'; // 'recordCode' | 'existing:<code_>' | 'create' | 'skip'
      if (!matchedVar && !foundRecordIdCol && isRecordIdHeader(header)) {
        targetAction = 'recordCode';
        foundRecordIdCol = true;
      } else if (matchedVar) {
        targetAction = 'existing:' + matchedVar.code;
      } else if (['stt', 'thoi_gian_nhap', 'ty_le_hoan_thien_pct', 'nguoi_nhap'].includes(headerSlug.toLowerCase())) {
        targetAction = 'skip';
      }

      // Infer data type & metadata from values
      let inferredType = 'text';
      let inferredUnit = '';
      let inferredOptions = [];

      if (colVals.length > 0) {
        const dateHits = colVals.filter(v => normalizeDateValue(v) !== null).length;
        const numParsed = colVals.map(extractNumericAndUnit).filter(Boolean);
        const uniqueVals = Array.from(new Set(colVals));
        const uniqueLow = uniqueVals.map(v => v.toLowerCase());

        if (dateHits >= colVals.length * 0.8) {
          inferredType = 'date';
        } else if (
          uniqueVals.length <= 2 &&
          uniqueLow.every(v => ['có', 'co', 'không', 'khong', 'yes', 'no', 'true', 'false', 'đạt', 'không đạt'].includes(v))
        ) {
          inferredType = 'boolean';
          inferredOptions = [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
        } else if (numParsed.length >= colVals.length * 0.8) {
          inferredType = 'number';
          const units = numParsed.map(x => x.unit).filter(Boolean);
          if (units.length >= numParsed.length * 0.5) inferredUnit = units[0];
        } else if (uniqueVals.length >= 2 && uniqueVals.length <= 10 && dataRows.length >= 3) {
          inferredType = 'single';
          inferredOptions = uniqueVals.map((lbl, i) => ({ code: String(i + 1), label: lbl }));
        } else {
          inferredType = 'text';
        }
      }

      return {
        colIdx: idx,
        header,
        suggestedCode: headerSlug,
        sampleValues: colVals.slice(0, 3),
        nonEmptyCount: colVals.length,
        inferredType,
        inferredUnit,
        inferredOptions,
        matchedVarCode: matchedVar ? matchedVar.code : null,
        targetAction
      };
    });

    return { headers, dataRows, columns };
  }

  function buildConvertedPayload(analysis, columnConfigs, study) {
    // columnConfigs: array matching analysis.columns with updated { targetAction, inferredType, suggestedCode }
    const existingVars = (study && study.variables) || [];
    const existingCodes = new Set(existingVars.map(v => v.code.toLowerCase()));
    const varMap = new Map(existingVars.map(v => [v.code, v]));

    const newVariables = [];
    const colBindings = [];

    columnConfigs.forEach(cfg => {
      const action = cfg.targetAction;
      if (action === 'skip') return;
      if (action === 'recordCode') {
        colBindings.push({ kind: 'recordCode', colIdx: cfg.colIdx });
        return;
      }
      if (action.startsWith('existing:')) {
        const code = action.slice('existing:'.length);
        const v = varMap.get(code);
        if (v) colBindings.push({ kind: 'var', colIdx: cfg.colIdx, variable: v });
        return;
      }
      if (action === 'create') {
        let code = ResData.slugifyVarCode(cfg.suggestedCode || cfg.header);
        let suffix = 2;
        while (existingCodes.has(code.toLowerCase())) {
          code = ResData.slugifyVarCode(cfg.suggestedCode || cfg.header) + '_' + suffix++;
        }
        existingCodes.add(code.toLowerCase());

        const newVar = {
          id: ResData.uid('v'),
          code,
          label: cfg.header,
          section: 'Dữ liệu nhập từ file',
          type: cfg.inferredType || 'text',
          required: false
        };
        if (newVar.type === 'number') {
          newVar.unit = cfg.inferredUnit || '';
          newVar.decimals = 2;
        } else if (newVar.type === 'boolean') {
          newVar.options = [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
        } else if (newVar.type === 'single' || newVar.type === 'likert' || newVar.type === 'multi') {
          newVar.options = (cfg.inferredOptions && cfg.inferredOptions.length)
            ? cfg.inferredOptions
            : [{ code: '1', label: 'Nhóm 1' }, { code: '2', label: 'Nhóm 2' }];
        }
        newVariables.push(newVar);
        colBindings.push({ kind: 'var', colIdx: cfg.colIdx, variable: newVar });
      }
    });

    const records = analysis.dataRows.map(row => {
      let recordCode = '';
      const values = {};

      colBindings.forEach(b => {
        const raw = row[b.colIdx] !== undefined ? String(row[b.colIdx]).trim() : '';
        if (b.kind === 'recordCode') {
          recordCode = raw;
          return;
        }
        const v = b.variable;
        if (raw === '' || raw.toUpperCase() === 'NA' || raw === '—') return;

        if (v.type === 'number') {
          const parsed = extractNumericAndUnit(raw);
          if (parsed) values[v.code] = parsed.num;
          else {
            const fallback = ResData.stats.toNumber(raw);
            values[v.code] = Number.isFinite(fallback) ? fallback : raw;
          }
        } else if (v.type === 'date') {
          values[v.code] = normalizeDateValue(raw) || raw;
        } else if (v.type === 'boolean') {
          const low = raw.toLowerCase();
          if (['1', 'có', 'co', 'yes', 'true', 'đạt'].includes(low)) values[v.code] = '1';
          else if (['0', 'không', 'khong', 'no', 'false', 'không đạt'].includes(low)) values[v.code] = '0';
          else values[v.code] = raw;
        } else if (v.type === 'single' || v.type === 'likert') {
          const opt = (v.options || []).find(
            o => String(o.code).toLowerCase() === raw.toLowerCase() || o.label.toLowerCase() === raw.toLowerCase()
          );
          values[v.code] = opt ? String(opt.code) : raw;
        } else if (v.type === 'multi') {
          const parts = raw.split(/[;,]/).map(s => s.trim()).filter(Boolean);
          values[v.code] = parts.map(p => {
            const opt = (v.options || []).find(
              o => String(o.code).toLowerCase() === p.toLowerCase() || o.label.toLowerCase() === p.toLowerCase()
            );
            return opt ? String(opt.code) : p;
          });
        } else {
          values[v.code] = raw;
        }
      });

      return { recordCode, values };
    });

    return { newVariables, records };
  }

  ResData.importer = {
    parseUploadedFile,
    parsePastedText,
    analyzeSheetForStudy,
    buildConvertedPayload
  };
})(window);
