/* ==========================================================================
   ResData Studio — Smart File Importer & Auto-Converter
   Supports:
   - Excel (.xlsx) — pure JS ZIP + OpenXML parser
   - Word (.docx)  — pure JS ZIP + WordprocessingML (<w:tbl> & <w:p>) parser
   - PDF (.pdf)    — Mozilla pdf.js (lazy-loaded) with (x, y) table & lab-report extraction
   - CSV / TSV / TXT & Direct Paste (tables or Key:Value reports)
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});

  /* ---------- Pure-JS ZIP Reader (used by .xlsx and .docx) ---------- */
  async function inflateRaw(compressedBytes) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Trình duyệt hiện tại chưa hỗ trợ giải nén file Office (.xlsx/.docx). Hãy dùng Chrome, Edge hoặc Firefox bản mới.');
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

    let eocdOffset = -1;
    const minPos = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset === -1) {
      throw new Error('File không đúng định dạng nén Office (.xlsx / .docx) hợp lệ.');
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

      if (view.getUint32(localHeaderOffset, true) !== 0x04034b50) continue;
      const localNameLen = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

      const normKey = fileName.replace(/\\/g, '/').replace(/^\/+/, '').toLowerCase();
      files.set(normKey, { method, rawSlice });
    }

    async function readText(path) {
      const normalized = path.replace(/\\/g, '/').replace(/^\/+/, '').toLowerCase();
      const entry = files.get(normalized);
      if (!entry) return null;
      if (entry.method === 0) return decoder.decode(entry.rawSlice);
      if (entry.method === 8) {
        const inflated = await inflateRaw(entry.rawSlice);
        return decoder.decode(inflated);
      }
      throw new Error(`Phương thức nén ZIP (${entry.method}) chưa được hỗ trợ.`);
    }

    return { files, readText };
  }

  function parseXml(xmlText) {
    if (!xmlText) return null;
    const parser = new DOMParser();
    return parser.parseFromString(xmlText, 'application/xml');
  }

  /* ---------- Excel (.xlsx) Parser ---------- */
  function colLettersToIndex(letters) {
    let idx = 0;
    for (let i = 0; i < letters.length; i++) idx = idx * 26 + (letters.charCodeAt(i) - 64);
    return idx - 1;
  }

  function excelSerialToIsoDate(serial) {
    if (!Number.isFinite(serial) || serial < 1 || serial > 100000) return null;
    const utcMs = Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000;
    const d = new Date(utcMs);
    if (isNaN(d.getTime())) return null;
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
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
      if (/[dy]/.test(code) && !/\[h\]|0\.0|#/.test(code)) customDateFmtIds.add(id);
    }

    const cellXfs = doc.getElementsByTagName('cellXfs')[0];
    if (!cellXfs) return dateStyles;
    const xfs = cellXfs.getElementsByTagName('xf');
    for (let i = 0; i < xfs.length; i++) {
      const numFmtId = parseInt(xfs[i].getAttribute('numFmtId'), 10);
      const isBuiltInDate = (numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 45 && numFmtId <= 47);
      if (isBuiltInDate || customDateFmtIds.has(numFmtId)) dateStyles.add(i);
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
      for (let k = 0; k < ts.length; k++) combined += ts[k].textContent || '';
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
      const cells = rowNodes[r].getElementsByTagName('c');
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
            } else value = raw;
          }
        }

        rowArr[colIdx] = value;
        if (colIdx + 1 > maxCols) maxCols = colIdx + 1;
      }

      if (rowArr.some(v => v !== undefined && String(v).trim() !== '')) matrix.push(rowArr);
    }

    return matrix.map(row => {
      const normalized = new Array(maxCols).fill('');
      for (let i = 0; i < maxCols; i++) normalized[i] = row[i] !== undefined ? String(row[i]).trim() : '';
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
          if (matrix.length > 0) sheets.push({ name, matrix });
        }
      }
    }

    if (!sheets.length) throw new Error('Không tìm thấy dữ liệu bảng hợp lệ trong file Excel này.');
    return { sourceType: 'xlsx', fileName: file.name, sheets, rawText: '' };
  }

  /* ---------- Helper: Convert Vertical Lab Report Table -> 1-Row Research Record ---------- */
  function tryExtractLabReportRecord(matrix) {
    // Handles vertical result tables like:
    // ["Chỉ số", "Kết quả", "Đơn vị", "Tham chiếu"] -> ["Glucose", "6.2", "mmol/L", "3.9-6.1"]
    // or 2-column ["Họ tên", "Nguyễn A"], ["Tuổi", "52"], ["HA tâm thu", "145 mmHg"]
    if (!matrix || matrix.length < 2) return null;
    const colCount = matrix[0].length;
    if (colCount < 2 || colCount > 5) return null;

    const firstRowJoined = matrix[0].join(' ').toLowerCase();
    const looksLikeLabHeader = /(xét nghiệm|xet nghiem|chỉ số|chi so|chỉ tiêu|chi tieu|thông số|thong so|tên|ten|parameter|test)/i.test(firstRowJoined) &&
      /(kết quả|ket qua|giá trị|gia tri|result|value)/i.test(firstRowJoined);

    const startIdx = looksLikeLabHeader ? 1 : 0;
    let valColIdx = 1;
    let unitColIdx = -1;

    if (looksLikeLabHeader) {
      matrix[0].forEach((h, i) => {
        const low = h.toLowerCase();
        if (/(kết quả|ket qua|giá trị|gia tri|result|value)/i.test(low)) valColIdx = i;
        if (/(đơn vị|don vi|unit)/i.test(low)) unitColIdx = i;
      });
    }

    const headers = [];
    const values = [];
    for (let r = startIdx; r < matrix.length; r++) {
      const row = matrix[r];
      const key = (row[0] || '').replace(/[:=]\s*$/, '').trim();
      const val = (row[valColIdx] || '').trim();
      const unit = (unitColIdx >= 0 && row[unitColIdx]) ? row[unitColIdx].trim() : '';
      if (!key || !val) continue;
      // Skip pure section header lines where key repeats or is too long
      if (key.length > 80) continue;
      headers.push(key);
      values.push(unit && !val.includes(unit) ? `${val} ${unit}` : val);
    }

    if (headers.length >= 2) {
      return [headers, values];
    }
    return null;
  }

  function extractKeyValueMatrixFromLines(lines) {
    const headers = [];
    const values = [];
    lines.forEach(rawLine => {
      const line = rawLine.trim();
      if (!line) return;
      // Support multiple pairs separated by big spaces or "|" on one line, e.g. "Họ tên: Nguyễn A   Tuổi: 52   Giới tính: Nam"
      const segments = line.split(/\s{3,}|\t|\s*\|\s*/).map(s => s.trim()).filter(Boolean);
      const targets = segments.length > 1 && segments.every(s => /[:=]/.test(s)) ? segments : [line];

      targets.forEach(seg => {
        const m = seg.match(/^([^:=]{1,65}?)\s*[:=]\s*(.+)$/);
        if (m) {
          const k = m[1].replace(/^[-•*0-9.)\s]+/, '').trim();
          const v = m[2].trim();
          if (k && v && k.length <= 65) {
            headers.push(k);
            values.push(v);
          }
        }
      });
    });

    if (headers.length >= 2) return [headers, values];
    return null;
  }

  /* ---------- Word (.docx) Parser (Pure JS) ---------- */
  function getWordParagraphText(pNode) {
    const parts = [];
    const walk = (node) => {
      for (let i = 0; i < node.childNodes.length; i++) {
        const ch = node.childNodes[i];
        const local = ch.localName || ch.nodeName.replace(/^w:/, '');
        if (local === 't') parts.push(ch.textContent || '');
        else if (local === 'tab') parts.push('\t');
        else if (local === 'br') parts.push('\n');
        else if (ch.childNodes && ch.childNodes.length) walk(ch);
      }
    };
    walk(pNode);
    return parts.join('').replace(/\u00A0/g, ' ').trim();
  }

  async function parseDocxFile(file) {
    const buffer = await file.arrayBuffer();
    const zip = await unzipEntries(buffer);
    const docXml = await zip.readText('word/document.xml');
    if (!docXml) throw new Error('Không đọc được nội dung word/document.xml trong file Word.');

    const doc = parseXml(docXml);
    const body = doc.getElementsByTagName('w:body')[0] || doc.getElementsByTagNameNS('*', 'body')[0];
    if (!body) throw new Error('File Word không có nội dung hợp lệ.');

    const sheets = [];
    const rawLines = [];
    const tables = body.getElementsByTagNameNS('*', 'tbl');

    // 1. Extract every Word table
    for (let t = 0; t < tables.length; t++) {
      const tbl = tables[t];
      // Direct rows of this table (avoid double-counting nested tables)
      const trs = Array.from(tbl.childNodes).filter(n => (n.localName || n.nodeName) === 'tr' || n.nodeName === 'w:tr');
      const matrix = [];
      let maxCols = 0;

      trs.forEach(tr => {
        const tcs = Array.from(tr.childNodes).filter(n => (n.localName || n.nodeName) === 'tc' || n.nodeName === 'w:tc');
        const rowVals = tcs.map(tc => {
          const ps = tc.getElementsByTagNameNS('*', 'p');
          const cellLines = [];
          for (let p = 0; p < ps.length; p++) {
            const txt = getWordParagraphText(ps[p]);
            if (txt) cellLines.push(txt);
          }
          return cellLines.join(' ').trim();
        });
        if (rowVals.some(v => v !== '')) {
          if (rowVals.length > maxCols) maxCols = rowVals.length;
          matrix.push(rowVals);
        }
      });

      if (matrix.length >= 2) {
        const normalized = matrix.map(r => {
          const out = r.slice();
          while (out.length < maxCols) out.push('');
          return out;
        });

        // Check if this looks like a vertical lab-result table (Chỉ tiêu | Kết quả)
        const transposedLab = tryExtractLabReportRecord(normalized);
        if (transposedLab && normalized[0].length <= 4) {
          sheets.push({ name: `Bảng ${t + 1} — Dạng Phiếu kết quả (1 bản ghi)`, matrix: transposedLab });
        }
        sheets.push({ name: `Bảng ${t + 1} — Nguyên bản (${normalized.length - 1} dòng)`, matrix: normalized });
      }
    }

    // 2. Extract top-level paragraphs (outside tables) for Key: Value reports
    const topParagraphs = Array.from(body.childNodes).filter(n => (n.localName || n.nodeName) === 'p' || n.nodeName === 'w:p');
    topParagraphs.forEach(p => {
      const txt = getWordParagraphText(p);
      if (txt) {
        txt.split(/\r?\n/).forEach(l => { if (l.trim()) rawLines.push(l.trim()); });
      }
    });

    // Also include table text in rawText for user inspection/editing
    const allParagraphs = body.getElementsByTagNameNS('*', 'p');
    const fullRawLines = [];
    for (let i = 0; i < allParagraphs.length; i++) {
      const txt = getWordParagraphText(allParagraphs[i]);
      if (txt) fullRawLines.push(txt);
    }

    const kvMatrix = extractKeyValueMatrixFromLines(rawLines);
    if (kvMatrix) {
      // Combine KV fields + first lab table if both exist (common in hospital reports: Patient Info above + Lab Table below!)
      if (sheets.length > 0 && sheets[0].name.includes('Phiếu kết quả')) {
        const combinedHeaders = [...kvMatrix[0], ...sheets[0].matrix[0]];
        const combinedValues = [...kvMatrix[1], ...sheets[0].matrix[1]];
        sheets.unshift({
          name: 'Toàn bộ phiếu kết quả (Thông tin + Bảng)',
          matrix: [combinedHeaders, combinedValues]
        });
      } else {
        sheets.unshift({
          name: 'Văn bản dạng Chỉ số : Giá trị',
          matrix: kvMatrix
        });
      }
    }

    if (!sheets.length) {
      // Fallback: try parsing all text lines as delimited or KV
      const fallbackKv = extractKeyValueMatrixFromLines(fullRawLines);
      if (fallbackKv) {
        sheets.push({ name: 'Trích xuất từ Word', matrix: fallbackKv });
      } else {
        throw new Error('Không tìm thấy bảng hoặc dòng "Chỉ số: Giá trị" trong file Word. Bạn có thể chuyển sang tab "Dán bảng" để chỉnh nhanh nội dung.');
      }
    }

    return {
      sourceType: 'docx',
      fileName: file.name,
      sheets,
      rawText: fullRawLines.join('\n')
    };
  }

  /* ---------- PDF (.pdf) Parser via Lazy-Loaded Mozilla pdf.js ---------- */
  let pdfJsPromise = null;

  function loadPdfJsLibrary() {
    if (global.pdfjsLib) return Promise.resolve(global.pdfjsLib);
    if (pdfJsPromise) return pdfJsPromise;

    const sources = [
      {
        script: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
        worker: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js'
      },
      {
        script: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js',
        worker: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js'
      }
    ];

    pdfJsPromise = new Promise((resolve, reject) => {
      let idx = 0;
      function tryNext() {
        if (idx >= sources.length) {
          pdfJsPromise = null;
          reject(new Error('Không tải được thư viện đọc PDF (cần kết nối Internet lần đầu). Bạn có thể copy văn bản từ PDF rồi dán vào tab "Dán bảng".'));
          return;
        }
        const src = sources[idx++];
        const s = document.createElement('script');
        s.src = src.script;
        s.async = true;
        s.onload = () => {
          if (global.pdfjsLib) {
            global.pdfjsLib.GlobalWorkerOptions.workerSrc = src.worker;
            resolve(global.pdfjsLib);
          } else {
            tryNext();
          }
        };
        s.onerror = () => tryNext();
        document.head.appendChild(s);
      }
      tryNext();
    });
    return pdfJsPromise;
  }

  function reconstructPdfLines(items) {
    // Group text items by visual Y coordinate (tolerance 3.5pt)
    const cleanItems = items
      .filter(it => it && typeof it.str === 'string' && it.str.trim() !== '')
      .map(it => ({
        str: it.str.trim(),
        x: it.transform ? it.transform[4] : 0,
        y: it.transform ? it.transform[5] : 0,
        w: it.width || 0
      }));

    // Sort top-to-bottom (higher Y first in PDF coordinates), then left-to-right
    cleanItems.sort((a, b) => {
      if (Math.abs(b.y - a.y) > 3.5) return b.y - a.y;
      return a.x - b.x;
    });

    const lines = [];
    cleanItems.forEach(item => {
      let line = lines.find(l => Math.abs(l.y - item.y) <= 3.5);
      if (!line) {
        line = { y: item.y, items: [] };
        lines.push(line);
      }
      line.items.push(item);
    });

    // Sort items left-to-right within each line and split into columns by horizontal gaps
    return lines.map(line => {
      line.items.sort((a, b) => a.x - b.x);
      const cells = [];
      let curCell = '';
      let prevEnd = null;

      line.items.forEach(it => {
        if (prevEnd === null) {
          curCell = it.str;
        } else {
          const gap = it.x - prevEnd;
          if (gap > 14) {
            cells.push(curCell.trim());
            curCell = it.str;
          } else {
            curCell += (gap > 2.5 ? ' ' : '') + it.str;
          }
        }
        prevEnd = it.x + (it.w || it.str.length * 5);
      });
      if (curCell.trim()) cells.push(curCell.trim());

      return {
        text: cells.join('   '),
        cells
      };
    });
  }

  async function parsePdfFile(file) {
    const pdfjsLib = await loadPdfJsLibrary();
    const buffer = await file.arrayBuffer();
    const loadingTask = pdfjsLib.getDocument({ data: new Uint8Array(buffer) });
    const pdf = await loadingTask.promise;

    const allLines = [];
    const maxPages = Math.min(pdf.numPages, 30);

    for (let p = 1; p <= maxPages; p++) {
      const page = await pdf.getPage(p);
      const textContent = await page.getTextContent();
      const pageLines = reconstructPdfLines(textContent.items || []);
      pageLines.forEach(l => allLines.push(l));
    }

    const rawTextLines = allLines.map(l => l.text).filter(Boolean);
    if (rawTextLines.length === 0) {
      throw new Error('File PDF này có thể là ảnh chụp/scan chưa có lớp chữ (OCR). Hãy chuyển sang Word/Excel hoặc sao chép văn bản kết quả rồi dán vào tab "Dán bảng".');
    }

    const sheets = [];

    // Strategy 1: Extract tabular rows (lines with >= 2 separated columns)
    const multiColLines = allLines.filter(l => l.cells.length >= 2);
    if (multiColLines.length >= 2) {
      // Find dominant column count to filter out headers/footers/titles
      const freq = new Map();
      multiColLines.forEach(l => {
        const k = l.cells.length;
        freq.set(k, (freq.get(k) || 0) + 1);
      });
      let bestColCount = 2;
      let bestHits = 0;
      freq.forEach((cnt, cols) => {
        if (cnt > bestHits || (cnt === bestHits && cols > bestColCount)) {
          bestHits = cnt;
          bestColCount = cols;
        }
      });

      const tableRows = multiColLines
        .filter(l => l.cells.length >= Math.max(2, bestColCount - 1) && l.cells.length <= bestColCount + 1)
        .map(l => {
          const out = l.cells.slice(0, bestColCount);
          while (out.length < bestColCount) out.push('');
          return out;
        });

      if (tableRows.length >= 2) {
        const labTransposed = tryExtractLabReportRecord(tableRows);
        if (labTransposed && bestColCount <= 4) {
          sheets.push({
            name: `PDF — Dạng Phiếu xét nghiệm (1 bản ghi)`,
            matrix: labTransposed
          });
        }
        sheets.push({
          name: `PDF — Dạng Bảng (${tableRows.length - 1} dòng × ${bestColCount} cột)`,
          matrix: tableRows
        });
      }
    }

    // Strategy 2: Extract Key: Value pairs from lines (e.g. "Họ tên: Nguyễn A", "Tuổi: 54", "Glucose: 6.2 mmol/L")
    const kvMatrix = extractKeyValueMatrixFromLines(rawTextLines);
    if (kvMatrix) {
      if (sheets.length > 0 && sheets[0].name.includes('Phiếu xét nghiệm')) {
        sheets.unshift({
          name: 'PDF — Toàn bộ phiếu kết quả (Thông tin + Chỉ số)',
          matrix: [
            [...kvMatrix[0], ...sheets[0].matrix[0]],
            [...kvMatrix[1], ...sheets[0].matrix[1]]
          ]
        });
      } else {
        sheets.unshift({
          name: 'PDF — Trích xuất Chỉ số : Giá trị (1 bản ghi)',
          matrix: kvMatrix
        });
      }
    }

    // Fallback: if neither structured table nor KV matched cleanly, try lab-style "Name   Number   Unit" lines
    if (!sheets.length) {
      const labHeaders = [];
      const labVals = [];
      rawTextLines.forEach(line => {
        const m = line.match(/^([A-Za-zÀ-ỹ0-9\s()/%._-]{2,45}?)\s{2,}([+-]?\d+(?:[.,]\d+)?(?:\s*[A-Za-z%°²³/µμ]+)?)/);
        if (m) {
          labHeaders.push(m[1].trim());
          labVals.push(m[2].trim());
        }
      });
      if (labHeaders.length >= 2) {
        sheets.push({ name: 'PDF — Chỉ số nhận diện tự động', matrix: [labHeaders, labVals] });
      }
    }

    if (!sheets.length) {
      // Return raw text so the UI can offer 1-click edit in Paste tab!
      const err = new Error('Đã đọc được chữ trong PDF nhưng bố cục không theo bảng chuẩn. Đã chép toàn bộ văn bản sang tab "Dán bảng" để bạn chỉnh nhanh thành dạng "Tên biến: Giá trị".');
      err.extractedRawText = rawTextLines.join('\n');
      throw err;
    }

    return {
      sourceType: 'pdf',
      fileName: file.name,
      sheets,
      rawText: rawTextLines.join('\n')
    };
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
        const consistent = counts.every(c => c === counts[0]) ? 2 : 1;
        const score = avg * consistent * (d === '\t' ? 1.5 : 1);
        if (score > bestScore) { bestScore = score; bestDelim = d; }
      }
    });
    return bestDelim;
  }

  function parseDelimitedText(text, forcedDelim) {
    const clean = String(text || '').replace(/^\uFEFF/, '').trim();
    if (!clean) return [];

    const rawLines = clean.split(/\r?\n/).filter(l => l.trim() !== '');
    const delim = forcedDelim || detectDelimiter(rawLines.slice(0, 10));

    const hasTabs = rawLines.some(l => l.includes('\t'));
    const hasMultipleCommas = rawLines.some(l => (l.match(/[,;]/g) || []).length >= 2);
    if (!hasTabs && !hasMultipleCommas) {
      const kv = extractKeyValueMatrixFromLines(rawLines);
      if (kv) return kv;
    }

    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      const next = clean[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') { field += '"'; i++; }
        else if (ch === '"') inQuotes = false;
        else field += ch;
      } else {
        if (ch === '"') inQuotes = true;
        else if (ch === delim) { row.push(field.trim()); field = ''; }
        else if (ch === '\r' && next === '\n') { row.push(field.trim()); rows.push(row); row = []; field = ''; i++; }
        else if (ch === '\n' || ch === '\r') { row.push(field.trim()); rows.push(row); row = []; field = ''; }
        else field += ch;
      }
    }
    if (field.length > 0 || row.length > 0) { row.push(field.trim()); rows.push(row); }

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
    if (lower.endsWith('.xlsx')) return parseXlsxFile(file);
    if (lower.endsWith('.docx')) return parseDocxFile(file);
    if (lower.endsWith('.pdf')) return parsePdfFile(file);

    if (lower.endsWith('.xls')) {
      throw new Error('File .xls (Excel 97–2003 cũ) chưa hỗ trợ trực tiếp. Hãy mở bằng Excel chọn Save As → .xlsx hoặc .csv rồi tải lên.');
    }
    if (lower.endsWith('.doc')) {
      throw new Error('File .doc (Word 97–2003 cũ) chưa hỗ trợ trực tiếp. Hãy mở bằng Word chọn Save As → .docx rồi tải lên.');
    }

    const text = await file.text();
    const matrix = parseDelimitedText(text);
    if (matrix.length < 2) {
      throw new Error('File cần có ít nhất 1 dòng tiêu đề cột và 1 dòng dữ liệu (hoặc dạng "Tên chỉ số: Giá trị").');
    }
    return {
      sourceType: 'text',
      fileName: file.name,
      sheets: [{ name: file.name, matrix }],
      rawText: text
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
      sheets: [{ name: 'Bang_Dan_Truc_Tiep', matrix }],
      rawText: text
    };
  }

  /* ---------- Smart Value Normalization & Column Type Inference ---------- */
  function normalizeDateValue(raw) {
    const s = String(raw || '').trim();
    if (!s) return null;
    if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(s)) {
      const [y, m, d] = s.split('-');
      return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
    }
    const vn = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (vn) {
      const day = parseInt(vn[1], 10);
      const mon = parseInt(vn[2], 10);
      const yr = parseInt(vn[3], 10);
      if (mon >= 1 && mon <= 12 && day >= 1 && day <= 31) return `${yr}-${String(mon).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      if (day >= 1 && day <= 12 && mon >= 1 && mon <= 31) return `${yr}-${String(day).padStart(2, '0')}-${String(mon).padStart(2, '0')}`;
    }
    return null;
  }

  function extractNumericAndUnit(raw) {
    const s = String(raw || '').trim();
    if (!s) return null;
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

      let matchedVar = varByCode.get(headerLow) || varByLabel.get(headerLow) || varBySlug.get(headerSlug.toLowerCase()) || null;
      if (!matchedVar) {
        const paren = header.match(/\(([^)]+)\)\s*$/);
        if (paren) matchedVar = varByCode.get(paren[1].toLowerCase()) || null;
      }

      let targetAction = 'create';
      if (!matchedVar && !foundRecordIdCol && isRecordIdHeader(header)) {
        targetAction = 'recordCode';
        foundRecordIdCol = true;
      } else if (matchedVar) {
        targetAction = 'existing:' + matchedVar.code;
      } else if (['stt', 'thoi_gian_nhap', 'ty_le_hoan_thien_pct', 'nguoi_nhap'].includes(headerSlug.toLowerCase())) {
        targetAction = 'skip';
      }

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
    const existingVars = (study && study.variables) || [];
    const existingCodes = new Set(existingVars.map(v => v.code.toLowerCase()));
    const varMap = new Map(existingVars.map(v => [v.code, v]));

    const newVariables = [];
    const colBindings = [];

    columnConfigs.forEach(cfg => {
      const action = cfg.targetAction;
      if (action === 'skip') return;
      if (action === 'recordCode') { colBindings.push({ kind: 'recordCode', colIdx: cfg.colIdx }); return; }
      if (action.startsWith('existing:')) {
        const v = varMap.get(action.slice('existing:'.length));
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
        if (b.kind === 'recordCode') { recordCode = raw; return; }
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

  /* ---------- Reusable Document Structure Extractor (for CRF / Questionnaire Variable Generator) ---------- */
  async function extractRawDocument(file) {
    const lower = (file.name || '').toLowerCase();
    if (lower.endsWith('.doc')) {
      throw new Error('File .doc (Word 97–2003 cũ) chưa hỗ trợ trực tiếp. Hãy mở bằng Word chọn Save As → .docx rồi tải lên.');
    }

    if (lower.endsWith('.docx')) {
      const buffer = await file.arrayBuffer();
      const zip = await unzipEntries(buffer);
      const docXml = await zip.readText('word/document.xml');
      if (!docXml) throw new Error('Không đọc được nội dung word/document.xml trong file Word.');

      const doc = parseXml(docXml);
      const body = doc.getElementsByTagName('w:body')[0] || doc.getElementsByTagNameNS('*', 'body')[0];
      if (!body) throw new Error('File Word không có nội dung hợp lệ.');

      const blocks = [];
      const rawLines = [];

      Array.from(body.childNodes).forEach(node => {
        const local = node.localName || node.nodeName.replace(/^w:/, '');
        if (local === 'p') {
          const txt = getWordParagraphText(node);
          if (txt) {
            txt.split(/\r?\n/).forEach(line => {
              if (line.trim()) {
                blocks.push({ type: 'paragraph', text: line.trim() });
                rawLines.push(line.trim());
              }
            });
          }
        } else if (local === 'tbl') {
          const trs = Array.from(node.childNodes).filter(n => (n.localName || n.nodeName) === 'tr' || n.nodeName === 'w:tr');
          const rows = [];
          trs.forEach(tr => {
            const tcs = Array.from(tr.childNodes).filter(n => (n.localName || n.nodeName) === 'tc' || n.nodeName === 'w:tc');
            const cells = tcs.map(tc => {
              const ps = tc.getElementsByTagNameNS('*', 'p');
              const parts = [];
              for (let p = 0; p < ps.length; p++) {
                const t = getWordParagraphText(ps[p]);
                if (t) parts.push(t);
              }
              return parts.join('\n').trim();
            });
            if (cells.some(c => c !== '')) {
              rows.push(cells);
              rawLines.push(cells.join('\t'));
            }
          });
          if (rows.length) blocks.push({ type: 'table', rows });
        }
      });

      return { fileName: file.name, sourceType: 'docx', blocks, rawText: rawLines.join('\n') };
    }

    if (lower.endsWith('.pdf')) {
      const pdfjsLib = await loadPdfJsLibrary();
      const buffer = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buffer) }).promise;
      const blocks = [];
      const rawLines = [];
      const maxPages = Math.min(pdf.numPages, 40);

      for (let p = 1; p <= maxPages; p++) {
        const page = await pdf.getPage(p);
        const textContent = await page.getTextContent();
        const lines = reconstructPdfLines(textContent.items || []);
        lines.forEach(l => {
          if (l.text) {
            blocks.push({ type: 'paragraph', text: l.text, cells: l.cells });
            rawLines.push(l.text);
          }
        });
      }

      if (!rawLines.length) {
        throw new Error('File PDF này có thể là ảnh scan chưa có lớp chữ (OCR). Hãy chuyển sang Word (.docx) hoặc sao chép văn bản rồi dán trực tiếp.');
      }
      return { fileName: file.name, sourceType: 'pdf', blocks, rawText: rawLines.join('\n') };
    }

    // Plain text / TXT / Markdown
    const text = await file.text();
    const lines = text.replace(/^\uFEFF/, '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    return {
      fileName: file.name,
      sourceType: 'text',
      blocks: lines.map(l => ({ type: 'paragraph', text: l })),
      rawText: lines.join('\n')
    };
  }

  ResData.importer = {
    parseUploadedFile,
    parsePastedText,
    analyzeSheetForStudy,
    buildConvertedPayload,
    extractRawDocument
  };
})(window);
