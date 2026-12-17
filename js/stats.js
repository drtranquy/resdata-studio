/* ==========================================================================
   ResData Studio — Statistics, Validation, Data Quality Audit & Formula Engine
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});

  function isEmptyValue(val) {
    if (val === null || val === undefined) return true;
    if (Array.isArray(val)) return val.length === 0;
    return String(val).trim() === '';
  }

  function toNumber(val) {
    if (isEmptyValue(val)) return NaN;
    const n = Number(String(val).replace(',', '.').trim());
    return Number.isFinite(n) ? n : NaN;
  }

  function getTodayIso() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  /**
   * Safe arithmetic formula evaluator for computed variables (e.g. BMI)
   */
  function evaluateFormula(formula, valuesObj) {
    if (!formula || typeof formula !== 'string') return null;
    let hasMissing = false;
    const replaced = formula.replace(/[A-Za-z_][A-Za-z0-9_]*/g, function (ident) {
      const v = toNumber(valuesObj[ident]);
      if (!Number.isFinite(v)) {
        hasMissing = true;
        return 'NaN';
      }
      return '(' + v + ')';
    });
    if (hasMissing) return null;
    if (!/^[0-9+\-*/().\s]+$/.test(replaced)) return null;
    try {
      const result = Function('"use strict"; return (' + replaced + ');')();
      return (typeof result === 'number' && Number.isFinite(result)) ? result : null;
    } catch (_) {
      return null;
    }
  }

  function getOptionLabel(variable, code) {
    if (isEmptyValue(code)) return '';
    const opts = variable.options || [];
    const found = opts.find(o => String(o.code) === String(code));
    return found ? found.label : String(code);
  }

  function formatCellDisplay(variable, value, mode) {
    if (isEmptyValue(value)) return '';
    if (variable.type === 'single' || variable.type === 'likert' || variable.type === 'boolean') {
      const lbl = getOptionLabel(variable, value);
      if (mode === 'code') return String(value);
      if (mode === 'both') return `${value} — ${lbl}`;
      return lbl;
    }
    if (variable.type === 'multi') {
      const arr = Array.isArray(value) ? value : String(value).split(';').map(s => s.trim()).filter(Boolean);
      if (!arr.length) return '';
      if (mode === 'code') return arr.join('; ');
      if (mode === 'both') return arr.map(c => `${c}-${getOptionLabel(variable, c)}`).join('; ');
      return arr.map(c => getOptionLabel(variable, c)).join('; ');
    }
    if (variable.type === 'number') {
      const n = toNumber(value);
      if (!Number.isFinite(n)) return String(value);
      if (typeof variable.decimals === 'number' && variable.decimals >= 0) {
        return Number(n.toFixed(variable.decimals)).toString();
      }
      return String(n);
    }
    return String(value);
  }

  /**
   * Inspect a single cell against the variable's research design rules.
   * Returns null if valid, or { severity: 'error' | 'warning', kind, message }
   * kinds: 'required_missing' | 'invalid_number' | 'out_of_range' | 'date_invalid' | 'date_future' | 'date_out_of_range' | 'invalid_option'
   */
  function auditCellValue(v, val) {
    const empty = isEmptyValue(val);
    if (empty) {
      if (v.required) {
        return {
          severity: 'error',
          kind: 'required_missing',
          message: 'Thiếu trường bắt buộc'
        };
      }
      return null;
    }

    if (v.type === 'number') {
      const num = toNumber(val);
      if (!Number.isFinite(num)) {
        return {
          severity: 'error',
          kind: 'invalid_number',
          message: `Giá trị "${val}" không phải số hợp lệ`
        };
      }
      if (v.min !== undefined && v.min !== '' && v.min !== null && num < Number(v.min)) {
        return {
          severity: 'warning',
          kind: 'out_of_range',
          message: `${num} thấp hơn ngưỡng tối thiểu (${v.min})`
        };
      }
      if (v.max !== undefined && v.max !== '' && v.max !== null && num > Number(v.max)) {
        return {
          severity: 'warning',
          kind: 'out_of_range',
          message: `${num} vượt ngưỡng tối đa (${v.max})`
        };
      }
      return null;
    }

    if (v.type === 'date') {
      const s = String(val).trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || isNaN(Date.parse(s))) {
        return {
          severity: 'error',
          kind: 'date_invalid',
          message: `Ngày "${s}" không đúng định dạng YYYY-MM-DD`
        };
      }
      const today = getTodayIso();
      if (v.noFutureDate && s > today) {
        return {
          severity: 'warning',
          kind: 'date_future',
          message: `Quá ngày hôm nay (${s} > ${today})`
        };
      }
      if (v.minDate && s < v.minDate) {
        return {
          severity: 'warning',
          kind: 'date_out_of_range',
          message: `Trước ngày cho phép (${s} < ${v.minDate})`
        };
      }
      if (v.maxDate && s > v.maxDate) {
        return {
          severity: 'warning',
          kind: 'date_out_of_range',
          message: `Quá ngày kết thúc cho phép (${s} > ${v.maxDate})`
        };
      }
      return null;
    }

    if (v.type === 'single' || v.type === 'likert' || v.type === 'boolean') {
      const opts = v.options || [];
      if (opts.length > 0) {
        const validCodes = new Set(opts.map(o => String(o.code)));
        if (!validCodes.has(String(val))) {
          return {
            severity: 'warning',
            kind: 'invalid_option',
            message: `Giá trị "${val}" không thuộc bảng mã hóa {${Array.from(validCodes).join(', ')}}`
          };
        }
      }
      return null;
    }

    if (v.type === 'multi') {
      const opts = v.options || [];
      if (opts.length > 0) {
        const validCodes = new Set(opts.map(o => String(o.code)));
        const arr = Array.isArray(val) ? val : String(val).split(';').map(s => s.trim()).filter(Boolean);
        const bad = arr.filter(c => !validCodes.has(String(c)));
        if (bad.length > 0) {
          return {
            severity: 'warning',
            kind: 'invalid_option',
            message: `Mã "${bad.join(', ')}" không thuộc danh sách lựa chọn`
          };
        }
      }
      return null;
    }

    return null;
  }

  function validateRecord(study, values) {
    const errors = {};
    const warnings = {};

    (study.variables || []).forEach(v => {
      const issue = auditCellValue(v, values[v.code]);
      if (!issue) return;
      if (issue.severity === 'error') errors[v.code] = issue.message;
      else warnings[v.code] = issue.message;
    });

    return {
      isValid: Object.keys(errors).length === 0,
      errors,
      warnings,
      hasWarnings: Object.keys(warnings).length > 0
    };
  }

  function auditRecord(study, record) {
    const vars = study.variables || [];
    const issues = []; // [{ varCode, varLabel, severity, kind, message, rawValue }]
    const issueByVar = {};

    let filled = 0;
    let missingRequired = 0;
    let rangeWarnings = 0;
    let dateIssues = 0;
    let optionIssues = 0;
    let invalidNumbers = 0;

    vars.forEach(v => {
      const val = record.values ? record.values[v.code] : undefined;
      if (!isEmptyValue(val)) filled++;

      const issue = auditCellValue(v, val);
      if (issue) {
        const full = {
          varCode: v.code,
          varLabel: v.label,
          severity: issue.severity,
          kind: issue.kind,
          message: issue.message,
          rawValue: val
        };
        issues.push(full);
        issueByVar[v.code] = full;

        if (issue.kind === 'required_missing') missingRequired++;
        else if (issue.kind === 'out_of_range') rangeWarnings++;
        else if (issue.kind === 'date_future' || issue.kind === 'date_out_of_range' || issue.kind === 'date_invalid') dateIssues++;
        else if (issue.kind === 'invalid_option') optionIssues++;
        else if (issue.kind === 'invalid_number') invalidNumbers++;
      }
    });

    const pct = vars.length ? Math.round((filled / vars.length) * 100) : 100;
    let status = 'complete';
    if (missingRequired > 0 || invalidNumbers > 0) status = 'incomplete';
    else if (issues.length > 0) status = 'warning';
    else if (filled < vars.length) status = 'partial';

    return {
      filled,
      total: vars.length,
      pct,
      missingRequired,
      rangeWarnings,
      dateIssues,
      optionIssues,
      invalidNumbers,
      issueCount: issues.length,
      hasIssues: issues.length > 0,
      issues,
      issueByVar,
      status
    };
  }

  function getRecordQuality(study, record) {
    return auditRecord(study, record);
  }

  function auditStudy(study) {
    const records = study.records || [];
    const varIssueMap = new Map();
    const recordAudits = [];
    let totalIssues = 0;
    let recordsWithIssues = 0;

    records.forEach(rec => {
      const a = auditRecord(study, rec);
      if (a.hasIssues) {
        recordsWithIssues++;
        totalIssues += a.issueCount;
        recordAudits.push({ record: rec, audit: a });
        a.issues.forEach(iss => {
          if (!varIssueMap.has(iss.varCode)) {
            varIssueMap.set(iss.varCode, {
              varCode: iss.varCode,
              varLabel: iss.varLabel,
              count: 0,
              kinds: new Set()
            });
          }
          const entry = varIssueMap.get(iss.varCode);
          entry.count++;
          entry.kinds.add(iss.kind);
        });
      }
    });

    const variableSummaries = Array.from(varIssueMap.values())
      .map(item => ({ ...item, kinds: Array.from(item.kinds) }))
      .sort((a, b) => b.count - a.count);

    return {
      totalRecords: records.length,
      recordsWithIssues,
      totalIssues,
      variableSummaries,
      recordAudits
    };
  }

  function percentile(sorted, p) {
    if (!sorted.length) return null;
    if (sorted.length === 1) return sorted[0];
    const idx = (sorted.length - 1) * p;
    const lo = Math.floor(idx);
    const hi = Math.ceil(idx);
    const weight = idx - lo;
    return sorted[lo] * (1 - weight) + sorted[hi] * weight;
  }

  function computeNumericStats(values) {
    const nums = values.map(toNumber).filter(Number.isFinite).sort((a, b) => a - b);
    const n = nums.length;
    const missing = values.length - n;
    if (n === 0) {
      return { n: 0, missing, mean: null, sd: null, median: null, q1: null, q3: null, min: null, max: null };
    }
    const sum = nums.reduce((acc, x) => acc + x, 0);
    const mean = sum / n;
    const variance = n > 1 ? nums.reduce((acc, x) => acc + Math.pow(x - mean, 2), 0) / (n - 1) : 0;
    const sd = n > 1 ? Math.sqrt(variance) : 0;

    return {
      n, missing, mean, sd,
      median: percentile(nums, 0.5),
      q1: percentile(nums, 0.25),
      q3: percentile(nums, 0.75),
      min: nums[0],
      max: nums[n - 1]
    };
  }

  function computeCategoricalStats(variable, records) {
    const counts = new Map();
    (variable.options || []).forEach(opt => {
      counts.set(String(opt.code), { code: String(opt.code), label: opt.label, count: 0 });
    });

    let validN = 0;
    let missing = 0;

    records.forEach(rec => {
      const val = rec.values ? rec.values[variable.code] : undefined;
      if (isEmptyValue(val)) { missing++; return; }
      validN++;
      if (variable.type === 'multi') {
        const arr = Array.isArray(val) ? val : String(val).split(';').map(s => s.trim()).filter(Boolean);
        arr.forEach(code => {
          const key = String(code);
          if (!counts.has(key)) counts.set(key, { code: key, label: key, count: 0 });
          counts.get(key).count++;
        });
      } else {
        const key = String(val);
        if (!counts.has(key)) counts.set(key, { code: key, label: key, count: 0 });
        counts.get(key).count++;
      }
    });

    const items = Array.from(counts.values()).map(item => ({
      ...item,
      pct: validN > 0 ? (item.count / validN) * 100 : 0
    }));

    return { validN, missing, total: records.length, items };
  }

  function computeStudySummary(study) {
    const records = study.records || [];
    const vars = study.variables || [];

    const totalCells = records.length * vars.length;
    let filledCells = 0;
    let incompleteRecords = 0;
    let warningRecords = 0;
    let issueRecords = 0;

    records.forEach(rec => {
      const q = auditRecord(study, rec);
      filledCells += q.filled;
      if (q.missingRequired > 0 || q.invalidNumbers > 0) incompleteRecords++;
      if (q.rangeWarnings > 0 || q.dateIssues > 0 || q.optionIssues > 0) warningRecords++;
      if (q.hasIssues) issueRecords++;
    });

    const completionRate = totalCells > 0 ? Math.round((filledCells / totalCells) * 100) : 100;

    const numericSummaries = vars
      .filter(v => v.type === 'number' || v.type === 'likert')
      .map(v => ({
        variable: v,
        stats: computeNumericStats(records.map(r => (r.values ? r.values[v.code] : undefined)))
      }));

    const categoricalSummaries = vars
      .filter(v => v.type === 'single' || v.type === 'likert' || v.type === 'boolean' || v.type === 'multi')
      .map(v => ({
        variable: v,
        stats: computeCategoricalStats(v, records)
      }));

    return {
      recordCount: records.length,
      variableCount: vars.length,
      completionRate,
      incompleteRecords,
      warningRecords,
      issueRecords,
      numericSummaries,
      categoricalSummaries
    };
  }

  function fmtNum(val, digits) {
    if (val === null || val === undefined || !Number.isFinite(val)) return '—';
    return Number(val).toFixed(digits !== undefined ? digits : 2);
  }

  ResData.stats = {
    isEmptyValue,
    toNumber,
    getTodayIso,
    evaluateFormula,
    getOptionLabel,
    formatCellDisplay,
    auditCellValue,
    validateRecord,
    auditRecord,
    getRecordQuality,
    auditStudy,
    computeNumericStats,
    computeCategoricalStats,
    computeStudySummary,
    fmtNum
  };
})(window);
