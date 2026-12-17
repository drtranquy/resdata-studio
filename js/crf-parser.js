/* ==========================================================================
   ResData Studio — Case Report Form (Bệnh án nghiên cứu) & Questionnaire Parser
   Extracts structured Variable Tables (Codebook) from Word (.docx), PDF (.pdf), or Text
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});

  const SECTION_REGEX = /^(?:PHẦN\s+[IVXLCDM0-9]+|MỤC\s+[IVXLCDM0-9]+|[IVXLCDM]+\.\s+|[A-F]\.\s+)/i;
  const CHECKBOX_GLYPHS = /[□☐☑✓✔○◯■▪▫]|(?:\[\s*\])|(?:\(\s*\))/;
  const CHECKBOX_SPLIT = /(?:[□☐☑✓✔○◯■▪▫]|\[\s*\]|\(\s*\))\s*/g;
  const BLANK_DOTS_REGEX = /(\.{3,}|…{2,}|_{3,})/;

  const KNOWN_UNITS = [
    'mmHg', 'mmol/L', 'mg/dL', 'mg/L', 'g/L', 'g/dL', 'U/L', 'IU/L', 'mIU/L', 'µmol/L', 'umol/L',
    'ng/mL', 'pg/mL', 'mEq/L', 'G/L', 'T/L', 'K/µL', 'M/µL', 'kg/m²', 'kg/m2',
    'lần/phút', 'nhịp/phút', 'chu kỳ/phút', 'giờ/ngày', 'phút/ngày', 'ngày', 'tuần', 'tháng', 'năm', 'tuổi',
    'cm', 'mm', 'm', 'kg', 'g', 'mg', 'ml', 'mL', 'L', '%', '°C', 'oC', 'điểm', 'triệu', 'VNĐ', 'đồng'
  ];

  const NUMBER_LABEL_HINTS = /(tuổi|tuoi|năm sinh|nam sinh|chiều cao|chieu cao|cân nặng|can nang|bmi|vòng bụng|vong bung|vòng eo|huyết áp|huyet ap|mạch|mach|nhịp tim|nhip tim|nhiệt độ|nhiet do|nhịp thở|spo2|glucose|đường huyết|hba1c|cholesterol|triglycerid|hdl|ldl|ure|creatinin|ast|alt|got|gpt|bilirubin|bạch cầu|hồng cầu|tiểu cầu|hemoglobin|hgb|hct|crp|procalcitonin|số lần|so lan|số ngày|so ngay|thời gian|thoi gian|điểm|diem|nồng độ|nong do|kích thước|kich thuoc|liều|lieu|tần số|tan so|tỷ lệ|ty le|chi phí|thu nhập|khoảng cách|cỡ mẫu)/i;
  const DATE_LABEL_HINTS = /(ngày|ngay|thời điểm|thoi diem|date|dob|sinh nhật)/i;
  const TEXTAREA_LABEL_HINTS = /(ghi chú|ghi chu|nhận xét|nhan xet|ý kiến|y kien|đề xuất|de xuat|mô tả chi tiết|tiền sử khác|chẩn đoán ra viện|tóm tắt|kết luận)/i;
  const MULTI_HINTS = /(chọn nhiều|chon nhieu|nhiều lựa chọn|nhiều đáp án|có thể chọn >\s*1|multiple|tích nhiều)/i;
  const SKIP_META_LINES = /^(bệnh án nghiên cứu|phiếu thu thập|phiếu khảo sát|bộ câu hỏi|cộng hòa xã hội|độc lập\s*-|bộ y tế|bệnh viện|trường đại học|khoa\s+[\wÀ-ỹ\s]+$|xin chân thành cảm ơn|hướng dẫn điền|lưu ý:|chú thích:|mã số phiếu|mã bệnh án|mã hồ sơ|stt\s*$)/i;

  function cleanLabel(str) {
    return String(str || '')
      .replace(/^[\d]+[.)\s-]+/, '')       // strip leading "1. ", "12) "
      .replace(/^[a-z]\)\s+/i, '')         // strip leading "a) "
      .replace(/^[-•*+]\s+/, '')           // strip bullets
      .replace(/[:：]\s*$/, '')            // strip trailing colon
      .replace(/\s+/g, ' ')
      .trim();
  }

  function extractUnitFromText(text) {
    // Check inside parentheses first, e.g. "(mmHg)", "(kg)", "(mmol/L)"
    const parenMatches = text.match(/\(([^)]{1,22})\)/g) || [];
    for (const pm of parenMatches) {
      const inner = pm.slice(1, -1).trim();
      const found = KNOWN_UNITS.find(u => u.toLowerCase() === inner.toLowerCase());
      if (found) return found;
    }
    // Check right after blanks: "...... mmHg" or "____ kg"
    const afterBlank = text.match(/(?:\.{3,}|…{2,}|_{3,})\s*\(?([A-Za-zÀ-ỹ%°²³/µμ0-9]+(?:\/[A-Za-zÀ-ỹ0-9²µμ]+)?)\)?/);
    if (afterBlank) {
      const cand = afterBlank[1].trim();
      const found = KNOWN_UNITS.find(u => u.toLowerCase() === cand.toLowerCase());
      if (found) return found;
    }
    return '';
  }

  function extractOptionsFromLine(text) {
    // Pattern 1: Checkboxes □ Nam □ Nữ  or [ ] Thành thị [ ] Nông thôn
    if (CHECKBOX_GLYPHS.test(text)) {
      const parts = text.split(CHECKBOX_SPLIT).map(s => s.trim()).filter(Boolean);
      if (parts.length >= 2) {
        // First part might be the question label if the line didn't start with a checkbox!
        const startsWithBox = /^\s*(?:[□☐☑✓✔○◯■▪▫]|\[\s*\]|\(\s*\))/.test(text);
        const optTexts = startsWithBox ? parts : parts.slice(1);
        const cleanedOpts = optTexts
          .map(o => o.replace(/[;,.]+$/, '').replace(/^\d+[.)]\s*/, '').trim())
          .filter(o => o && !/^\.{3,}$/.test(o));
        if (cleanedOpts.length >= 2) {
          return {
            prefixLabel: startsWithBox ? '' : parts[0],
            options: cleanedOpts.map((lbl, i) => ({ code: String(i + 1), label: lbl }))
          };
        }
      }
    }

    // Pattern 2: Numbered inline choices: "1. Nam   2. Nữ" or "1) Có   2) Không" or "0. Không  1. Có"
    const numChoices = [];
    const re = /(?:^|\s)(\d{1,2})\s*[.)\-]\s*([^\d][^;|\n]*?)(?=(?:\s+\d{1,2}\s*[.)\-]\s)|\s*$)/g;
    let m;
    // Check if there is a colon splitting label and choices
    let prefix = '';
    let searchPart = text;
    const colonIdx = text.indexOf(':');
    if (colonIdx > 0 && colonIdx < 90) {
      prefix = text.slice(0, colonIdx);
      searchPart = text.slice(colonIdx + 1);
    }
    while ((m = re.exec(searchPart)) !== null) {
      const lbl = m[2].replace(/[;,.]+$/, '').trim();
      if (lbl && lbl.length <= 60) numChoices.push({ code: m[1], label: lbl });
    }
    if (numChoices.length >= 2) {
      return { prefixLabel: prefix, options: numChoices };
    }

    return null;
  }

  function normalizeBooleanOptions(options) {
    if (!options || options.length !== 2) return null;
    const low = options.map(o => o.label.toLowerCase().trim());
    const hasYes = low.some(x => /^(có|co|yes|đạt|dat|dương tính|duong tinh)$/.test(x));
    const hasNo = low.some(x => /^(không|khong|no|không đạt|khong dat|âm tính|am tinh)$/.test(x));
    if (hasYes && hasNo) {
      const noItem = options.find(o => /^(không|khong|no|không đạt|khong dat|âm tính|am tinh)$/i.test(o.label.trim()));
      const yesItem = options.find(o => o !== noItem);
      return [
        { code: '0', label: noItem ? noItem.label : 'Không' },
        { code: '1', label: yesItem ? yesItem.label : 'Có' }
      ];
    }
    return null;
  }

  function inferFieldTypeFromLabelAndBlank(label, fullLine) {
    if (DATE_LABEL_HINTS.test(label) || /(\.{2,}|_{2,})\s*\/\s*(\.{2,}|_{2,})\s*\//.test(fullLine)) {
      return { type: 'date', unit: '' };
    }
    const unit = extractUnitFromText(fullLine);
    if (unit || NUMBER_LABEL_HINTS.test(label)) {
      return { type: 'number', unit };
    }
    if (TEXTAREA_LABEL_HINTS.test(label)) {
      return { type: 'textarea', unit: '' };
    }
    return { type: 'text', unit: '' };
  }

  function isStandaloneOptionLine(line) {
    if (/^\s*(?:[□☐☑✓✔○◯■▪▫]|\[\s*\]|\(\s*\))\s*\S/.test(line)) return true;
    if (/^\s*[a-f]\)\s+\S/i.test(line)) return true;
    if (/^\s*[-•]\s+\S/.test(line) && !BLANK_DOTS_REGEX.test(line) && !line.includes(':')) return true;
    return false;
  }

  function parseSingleOptionLine(line) {
    // Might contain 1 or multiple checkbox options on the same line, e.g. "□ Tăng huyết áp   □ Đái tháo đường"
    if (CHECKBOX_GLYPHS.test(line)) {
      return line.split(CHECKBOX_SPLIT)
        .map(s => s.replace(/[;,.]+$/, '').replace(/^\d+[.)]\s*/, '').trim())
        .filter(Boolean);
    }
    const cleaned = line
      .replace(/^\s*(?:[a-f]\)|[-•*]|\d+[.)])\s+/i, '')
      .replace(/[;,.]+$/, '')
      .trim();
    return cleaned ? [cleaned] : [];
  }

  function isSectionHeading(line) {
    if (line.length > 95) return false;
    if (BLANK_DOTS_REGEX.test(line) || CHECKBOX_GLYPHS.test(line)) return false;
    if (SECTION_REGEX.test(line)) return true;
    // ALL CAPS Vietnamese heading line (e.g. "THÔNG TIN HÀNH CHÍNH", "CHỈ SỐ CẬN LÂM SÀNG")
    if (line.length >= 5 && line.length <= 65 && line === line.toUpperCase() && /[A-ZÀ-Ỹ]{3,}/.test(line) && !/[:=]/.test(line)) {
      return true;
    }
    return false;
  }

  /* ---------- Parse Tables inside a Word Bệnh án / Phiếu thu thập ---------- */
  function extractVariablesFromTable(rows, currentSection) {
    const vars = [];
    if (!rows || rows.length < 2) return vars;

    const headerRow = rows[0].map(c => String(c || '').trim());
    const headerJoined = headerRow.join(' ').toLowerCase();
    const colCount = headerRow.length;

    // Case 1: Likert Matrix Table (e.g. STT | Nội dung | 1 | 2 | 3 | 4 | 5  OR  Rất không đồng ý ... Rất đồng ý)
    const likertCols = [];
    headerRow.forEach((h, i) => {
      if (i >= 1 && (/^[1-7]$/.test(h) || /(rất không|không đồng ý|trung lập|đồng ý|rất đồng ý|hiếm khi|thỉnh thoảng|thường xuyên|luôn luôn)/i.test(h))) {
        likertCols.push({ idx: i, header: h });
      }
    });
    if (likertCols.length >= 4 && likertCols.length <= 7) {
      const labelCol = /(stt|tt|mã|#)/i.test(headerRow[0]) ? 1 : 0;
      const likertOpts = likertCols.map((c, idx) => ({
        code: /^[1-7]$/.test(c.header) ? c.header : String(idx + 1),
        label: /^[1-7]$/.test(c.header) ? `Mức ${c.header}` : c.header
      }));
      for (let r = 1; r < rows.length; r++) {
        const lbl = cleanLabel(rows[r][labelCol]);
        if (!lbl || lbl.length < 2) continue;
        vars.push({
          label: lbl,
          section: currentSection,
          type: 'likert',
          options: likertOpts.map(o => ({ ...o }))
        });
      }
      return vars;
    }

    // Case 2: Codebook / Variable Definition Table (Tên biến | Nhãn | Loại biến | Giá trị)
    if (/(tên biến|ten bien|mã biến|ma bien|biến số|bien so)/i.test(headerJoined) && colCount >= 2) {
      let nameCol = 0;
      let typeCol = -1;
      let valCol = -1;
      headerRow.forEach((h, i) => {
        const l = h.toLowerCase();
        if (/(tên biến|ten bien|biến số|bien so|chỉ tiêu|nội dung)/i.test(l)) nameCol = i;
        else if (/(loại biến|loai bien|phân loại|thang đo)/i.test(l)) typeCol = i;
        else if (/(giá trị|gia tri|mã hóa|ma hoa|đơn vị|don vi|quy ước)/i.test(l)) valCol = i;
      });
      for (let r = 1; r < rows.length; r++) {
        const lbl = cleanLabel(rows[r][nameCol]);
        if (!lbl || lbl.length < 2) continue;
        const typeTxt = typeCol >= 0 ? String(rows[r][typeCol] || '') : '';
        const valTxt = valCol >= 0 ? String(rows[r][valCol] || '') : '';
        const optParsed = extractOptionsFromLine(valTxt);
        let type = 'text';
        let unit = extractUnitFromText(lbl + ' ' + valTxt);
        let options = [];

        if (optParsed) {
          const boolOpts = normalizeBooleanOptions(optParsed.options);
          if (boolOpts) { type = 'boolean'; options = boolOpts; }
          else { type = MULTI_HINTS.test(lbl + ' ' + typeTxt) ? 'multi' : 'single'; options = optParsed.options; }
        } else if (/(định lượng|dinh luong|liên tục|lien tuc|số|number|scale)/i.test(typeTxt) || unit) {
          type = 'number';
        } else if (/(nhị phân|nhi phan|có\/không|yes\/no)/i.test(typeTxt)) {
          type = 'boolean';
          options = [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
        } else if (/(ngày|date)/i.test(typeTxt) || DATE_LABEL_HINTS.test(lbl)) {
          type = 'date';
        } else if (/(định tính|dinh tinh|danh mục|thứ bậc|nominal|ordinal)/i.test(typeTxt)) {
          type = 'single';
          options = [{ code: '1', label: 'Nhóm 1' }, { code: '2', label: 'Nhóm 2' }];
        }
        vars.push({ label: lbl, section: currentSection, type, unit, options });
      }
      return vars;
    }

    // Case 3: Lab / Clinical Measurement Table (STT | Chỉ số xét nghiệm | Kết quả | Đơn vị | Tham chiếu)
    const hasStt = /^(stt|tt|#)$/i.test(headerRow[0]);
    const looksLikeMeasurementTable = /(chỉ số|chi so|xét nghiệm|xet nghiem|thông số|thong so|chỉ tiêu|chi tieu|triệu chứng|trieu chung|nội dung|câu hỏi)/i.test(headerJoined);
    if (looksLikeMeasurementTable) {
      const labelCol = hasStt && colCount > 1 ? 1 : 0;
      let unitCol = -1;
      let valueCol = -1;
      headerRow.forEach((h, i) => {
        const l = h.toLowerCase();
        if (/(đơn vị|don vi|unit)/i.test(l)) unitCol = i;
        else if (/(kết quả|ket qua|giá trị|gia tri|trả lời|ghi nhận|có\/không)/i.test(l)) valueCol = i;
      });

      for (let r = 1; r < rows.length; r++) {
        const rawLbl = rows[r][labelCol];
        const lbl = cleanLabel(rawLbl);
        if (!lbl || lbl.length < 2) continue;
        const unitCell = unitCol >= 0 ? String(rows[r][unitCol] || '').trim() : '';
        const valCell = valueCol >= 0 ? String(rows[r][valueCol] || '').trim() : '';

        // Check if value cell contains checkbox choices (e.g. "□ Có  □ Không")
        const optFound = extractOptionsFromLine(valCell || rawLbl);
        if (optFound) {
          const boolOpts = normalizeBooleanOptions(optFound.options);
          if (boolOpts) {
            vars.push({ label: lbl, section: currentSection, type: 'boolean', options: boolOpts });
          } else {
            vars.push({
              label: lbl, section: currentSection,
              type: MULTI_HINTS.test(lbl + ' ' + valCell) ? 'multi' : 'single',
              options: optFound.options
            });
          }
          continue;
        }

        const inferred = inferFieldTypeFromLabelAndBlank(lbl, lbl + ' ' + unitCell + ' ' + valCell);
        const finalUnit = unitCell || inferred.unit;
        vars.push({
          label: lbl,
          section: currentSection,
          type: finalUnit ? 'number' : inferred.type,
          unit: finalUnit
        });
      }
      return vars;
    }

    // Case 4: Generic 2-column form table (e.g. "Họ và tên | ........", "Giới tính | □ Nam □ Nữ")
    if (colCount === 2) {
      rows.forEach(row => {
        const left = cleanLabel(row[0]);
        const right = String(row[1] || '').trim();
        if (!left || left.length < 2 || SKIP_META_LINES.test(left)) return;
        const optFound = extractOptionsFromLine(right);
        if (optFound) {
          const boolOpts = normalizeBooleanOptions(optFound.options);
          if (boolOpts) vars.push({ label: left, section: currentSection, type: 'boolean', options: boolOpts });
          else vars.push({ label: left, section: currentSection, type: MULTI_HINTS.test(left + ' ' + right) ? 'multi' : 'single', options: optFound.options });
        } else {
          const inferred = inferFieldTypeFromLabelAndBlank(left, left + ' ' + right);
          vars.push({ label: left, section: currentSection, type: inferred.type, unit: inferred.unit });
        }
      });
      return vars;
    }

    return vars;
  }

  /* ---------- Main CRF / Questionnaire Block Extractor ---------- */
  function extractVariablesFromDocument(docData) {
    // docData: { blocks: [{ type: 'paragraph', text } | { type: 'table', rows }], rawText }
    const blocks = docData.blocks || [];
    const rawVars = [];
    let currentSection = 'I. Thông tin chung';
    let pendingQuestion = null; // Holds a question waiting for next-line options

    function flushPendingQuestion() {
      if (!pendingQuestion) return;
      if (pendingQuestion.collectedOptions.length >= 2) {
        const opts = pendingQuestion.collectedOptions.map((lbl, idx) => ({ code: String(idx + 1), label: lbl }));
        const boolOpts = normalizeBooleanOptions(opts);
        if (boolOpts && !pendingQuestion.isMulti) {
          rawVars.push({
            label: pendingQuestion.label,
            section: pendingQuestion.section,
            type: 'boolean',
            options: boolOpts
          });
        } else {
          rawVars.push({
            label: pendingQuestion.label,
            section: pendingQuestion.section,
            type: pendingQuestion.isMulti ? 'multi' : 'single',
            options: opts
          });
        }
      } else {
        const inferred = inferFieldTypeFromLabelAndBlank(pendingQuestion.label, pendingQuestion.fullLine);
        rawVars.push({
          label: pendingQuestion.label,
          section: pendingQuestion.section,
          type: inferred.type,
          unit: inferred.unit
        });
      }
      pendingQuestion = null;
    }

    function processSingleLine(line) {
      if (!line || line.length < 2) return;
      if (SKIP_META_LINES.test(line)) return;

      // 1. Check Section Heading
      if (isSectionHeading(line)) {
        flushPendingQuestion();
        currentSection = line.replace(/[:：]\s*$/, '').trim();
        return;
      }

      // 2. Check if this line is a standalone option belonging to pendingQuestion
      if (pendingQuestion && isStandaloneOptionLine(line)) {
        const opts = parseSingleOptionLine(line);
        opts.forEach(o => pendingQuestion.collectedOptions.push(o));
        return;
      }

      // 3. Check if line has multiple fields on the same line (e.g. "Chiều cao: .... cm    Cân nặng: .... kg")
      const multiFieldSegments = line.split(/\s{3,}|\t/).map(s => s.trim()).filter(Boolean);
      if (multiFieldSegments.length >= 2 && multiFieldSegments.every(seg => /[:：]/.test(seg) && !CHECKBOX_GLYPHS.test(seg))) {
        flushPendingQuestion();
        multiFieldSegments.forEach(seg => processSingleLine(seg));
        return;
      }

      // 4. Check inline choices (checkboxes or numbered options on the same line as the question)
      const inlineOpts = extractOptionsFromLine(line);
      if (inlineOpts) {
        const lbl = cleanLabel(inlineOpts.prefixLabel);
        if (lbl && lbl.length >= 2) {
          flushPendingQuestion();
          const isMulti = MULTI_HINTS.test(line);
          const boolOpts = normalizeBooleanOptions(inlineOpts.options);
          if (boolOpts && !isMulti) {
            rawVars.push({ label: lbl, section: currentSection, type: 'boolean', options: boolOpts });
          } else {
            rawVars.push({
              label: lbl,
              section: currentSection,
              type: isMulti ? 'multi' : 'single',
              options: inlineOpts.options
            });
          }
          return;
        } else if (pendingQuestion) {
          inlineOpts.options.forEach(o => pendingQuestion.collectedOptions.push(o.label));
          return;
        }
      }

      // 5. Fill-in-the-blank line (contains "....", "____", or ends with ":")
      const hasBlank = BLANK_DOTS_REGEX.test(line);
      const endsWithColon = /[:：?]\s*$/.test(line);
      const isNumberedQuestion = /^(?:Câu\s+)?\d{1,3}\s*[.)\-]\s+\S/i.test(line);

      if (hasBlank) {
        flushPendingQuestion();
        // Extract label before colon or before dots
        let rawLbl = line;
        const colonPos = line.search(/[:：]/);
        const blankPos = line.search(BLANK_DOTS_REGEX);
        if (colonPos > 0 && (blankPos === -1 || colonPos < blankPos)) {
          rawLbl = line.slice(0, colonPos);
        } else if (blankPos > 0) {
          rawLbl = line.slice(0, blankPos);
        }
        const lbl = cleanLabel(rawLbl);
        if (lbl && lbl.length >= 2 && !SKIP_META_LINES.test(lbl)) {
          const inferred = inferFieldTypeFromLabelAndBlank(lbl, line);
          rawVars.push({
            label: lbl,
            section: currentSection,
            type: inferred.type,
            unit: inferred.unit
          });
        }
        return;
      }

      if (endsWithColon || isNumberedQuestion) {
        flushPendingQuestion();
        // Might have inline text after colon? Keep only label before colon if short
        let rawLbl = line;
        const colonPos = line.search(/[:：]/);
        if (colonPos > 0 && colonPos <= 85) {
          rawLbl = line.slice(0, colonPos);
        }
        const lbl = cleanLabel(rawLbl);
        if (lbl && lbl.length >= 2 && lbl.length <= 120 && !SKIP_META_LINES.test(lbl)) {
          pendingQuestion = {
            label: lbl,
            fullLine: line,
            section: currentSection,
            isMulti: MULTI_HINTS.test(line),
            collectedOptions: []
          };
        }
        return;
      }
    }

    blocks.forEach(block => {
      if (block.type === 'table') {
        flushPendingQuestion();
        const tblVars = extractVariablesFromTable(block.rows, currentSection);
        tblVars.forEach(v => rawVars.push(v));
      } else if (block.type === 'paragraph') {
        processSingleLine(block.text);
      }
    });
    flushPendingQuestion();

    // Deduplicate & assign clean unique SPSS variable codes
    const usedCodes = new Set();
    const finalVars = rawVars
      .filter(v => v.label && v.label.length >= 2)
      .map(v => {
        const baseCode = ResData.slugifyVarCode(v.label);
        let code = baseCode;
        let idx = 2;
        while (usedCodes.has(code.toLowerCase())) {
          code = `${baseCode}_${idx++}`;
        }
        usedCodes.add(code.toLowerCase());

        const item = {
          id: ResData.uid('v'),
          code,
          label: v.label,
          section: v.section || 'Thông tin nghiên cứu',
          type: v.type || 'text',
          required: false,
          selected: true
        };
        if (item.type === 'number') {
          item.unit = v.unit || '';
          item.decimals = 2;
        }
        if (v.options && v.options.length) {
          item.options = v.options;
        }
        return item;
      });

    return finalVars;
  }

  async function parseCrfFile(file) {
    const docData = await ResData.importer.extractRawDocument(file);
    const variables = extractVariablesFromDocument(docData);
    return {
      fileName: docData.fileName,
      sourceType: docData.sourceType,
      rawText: docData.rawText,
      variables
    };
  }

  function parseCrfText(text) {
    const lines = String(text || '').replace(/^\uFEFF/, '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    const blocks = [];
    // Detect tab-separated tables inside pasted text
    let i = 0;
    while (i < lines.length) {
      if (lines[i].includes('\t')) {
        const tblRows = [];
        while (i < lines.length && lines[i].includes('\t')) {
          tblRows.push(lines[i].split('\t').map(c => c.trim()));
          i++;
        }
        if (tblRows.length >= 2) blocks.push({ type: 'table', rows: tblRows });
        else tblRows.forEach(r => blocks.push({ type: 'paragraph', text: r.join('   ') }));
      } else {
        blocks.push({ type: 'paragraph', text: lines[i] });
        i++;
      }
    }
    const variables = extractVariablesFromDocument({ blocks, rawText: text });
    return {
      fileName: 'Văn bản Bệnh án / Phiếu thu thập',
      sourceType: 'text',
      rawText: text,
      variables
    };
  }

  ResData.crfParser = {
    parseCrfFile,
    parseCrfText,
    extractVariablesFromDocument
  };
})(window);
