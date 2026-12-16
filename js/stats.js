/* ==========================================================================
   ResData Studio — Statistics, Validation & Formula Engine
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

  /**
   * Safe arithmetic formula evaluator for computed variables (e.g. BMI)
   * Only allows variable identifiers, numbers, +, -, *, /, (, ), whitespace
   */
  function evaluateFormula(formula, valuesObj) {
    if (!formula || typeof formula !== 'string') return null;
    // Replace variable names with numeric values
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
    // Strict whitelist check: only digits, decimal points, arithmetic ops, parens, whitespace
    if (!/^[0-9+\-*/().\s]+$/.test(replaced)) return null;
    try {
      const result = Function('"use strict"; return (' + replaced + ');')();
      if (typeof result === 'number' && Number.isFinite(result)) {
        return result;
      }
      return null;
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
    // mode: 'label' | 'code' | 'both'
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

  function validateRecord(study, values) {
    const errors = {};
    const warnings = {};

    (study.variables || []).forEach(v => {
      const val = values[v.code];
      const empty = isEmptyValue(val);

      if (v.required && empty) {
        errors[v.code] = 'Trường bắt buộc chưa nhập';
        return;
      }

      if (!empty && v.type === 'number') {
        const num = toNumber(val);
        if (!Number.isFinite(num)) {
          errors[v.code] = 'Giá trị phải là số hợp lệ';
        } else {
          if (v.min !== undefined && v.min !== '' && v.min !== null && num < Number(v.min)) {
            warnings[v.code] = `Thấp hơn ngưỡng tối thiểu (${v.min})`;
          }
          if (v.max !== undefined && v.max !== '' && v.max !== null && num > Number(v.max)) {
            warnings[v.code] = `Cao hơn ngưỡng tối đa (${v.max})`;
          }
        }
      }
    });

    return {
      isValid: Object.keys(errors).length === 0,
      errors,
      warnings,
      hasWarnings: Object.keys(warnings).length > 0
    };
  }

  function getRecordQuality(study, record) {
    const vars = study.variables || [];
    if (!vars.length) return { filled: 0, total: 0, pct: 100, missingRequired: 0, rangeWarnings: 0, status: 'complete' };

    let filled = 0;
    let missingRequired = 0;
    let rangeWarnings = 0;

    vars.forEach(v => {
      const val = record.values ? record.values[v.code] : undefined;
      const empty = isEmptyValue(val);
      if (!empty) {
        filled++;
        if (v.type === 'number') {
          const num = toNumber(val);
          if (Number.isFinite(num)) {
            if (v.min !== undefined && v.min !== '' && v.min !== null && num < Number(v.min)) rangeWarnings++;
            if (v.max !== undefined && v.max !== '' && v.max !== null && num > Number(v.max)) rangeWarnings++;
          }
        }
      } else if (v.required) {
        missingRequired++;
      }
    });

    const pct = Math.round((filled / vars.length) * 100);
    let status = 'complete';
    if (missingRequired > 0) status = 'incomplete';
    else if (rangeWarnings > 0) status = 'warning';
    else if (filled < vars.length) status = 'partial';

    return { filled, total: vars.length, pct, missingRequired, rangeWarnings, status };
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
    const variance = n > 1
      ? nums.reduce((acc, x) => acc + Math.pow(x - mean, 2), 0) / (n - 1)
      : 0;
    const sd = n > 1 ? Math.sqrt(variance) : 0;

    return {
      n,
      missing,
      mean,
      sd,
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
      if (isEmptyValue(val)) {
        missing++;
        return;
      }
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

    let totalCells = records.length * vars.length;
    let filledCells = 0;
    let incompleteRecords = 0;
    let warningRecords = 0;

    records.forEach(rec => {
      const q = getRecordQuality(study, rec);
      filledCells += q.filled;
      if (q.missingRequired > 0) incompleteRecords++;
      if (q.rangeWarnings > 0) warningRecords++;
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
    evaluateFormula,
    getOptionLabel,
    formatCellDisplay,
    validateRecord,
    getRecordQuality,
    computeNumericStats,
    computeCategoricalStats,
    computeStudySummary,
    fmtNum
  };
})(window);
