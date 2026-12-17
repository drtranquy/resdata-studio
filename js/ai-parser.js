/* ==========================================================================
   ResData Studio — Gemini AI Multimodal Parser
   Supports TWO secure modes:
   1. Shared Team AI via Supabase Edge Function (GEMINI_API_KEY kept secret on server!)
   2. Optional Personal API Key (BYOK, stored locally in user's browser)
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});
  const AI_CONFIG_KEY = 'resdata_gemini_ai_config_v2';
  const EDGE_FUNCTION_URL = 'https://lonszmhkwtewkuhsiulq.supabase.co/functions/v1/ai-research-parser';

  let sharedServerConfigured = false;
  let sharedServerChecked = false;

  const DEFAULT_CONFIG = {
    provider: 'shared', // 'shared' | 'personal'
    apiKey: '',
    model: 'gemini-3.5-flash-lite',
    enabled: true
  };

  function loadConfig() {
    try {
      const raw = global.localStorage.getItem(AI_CONFIG_KEY) || global.localStorage.getItem('resdata_gemini_ai_config_v1');
      if (!raw) return { ...DEFAULT_CONFIG };
      const parsed = JSON.parse(raw);
      let model = parsed.model || 'gemini-3.5-flash-lite';
      if (model === 'gemini-2.5-flash' || model === 'gemini-2.5-pro') model = 'gemini-3.5-flash-lite';
      return {
        provider: parsed.provider || (parsed.apiKey ? 'personal' : 'shared'),
        apiKey: String(parsed.apiKey || '').trim(),
        model,
        enabled: parsed.enabled !== false
      };
    } catch (_) {
      return { ...DEFAULT_CONFIG };
    }
  }

  function saveConfig(cfg) {
    const clean = {
      provider: cfg.provider || 'shared',
      apiKey: String(cfg.apiKey || '').trim(),
      model: cfg.model || 'gemini-3.5-flash-lite',
      enabled: cfg.enabled !== false
    };
    try {
      global.localStorage.setItem(AI_CONFIG_KEY, JSON.stringify(clean));
    } catch (_) {}
    return clean;
  }

  async function checkSharedServerStatus() {
    try {
      const res = await fetch(EDGE_FUNCTION_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'health' })
      });
      const data = await res.json().catch(() => null);
      sharedServerConfigured = !!(res.ok && data && data.configured);
      sharedServerChecked = true;
      return sharedServerConfigured;
    } catch (_) {
      sharedServerConfigured = false;
      sharedServerChecked = true;
      return false;
    }
  }

  function getStatus() {
    const cfg = loadConfig();
    const usePersonal = cfg.provider === 'personal' && !!cfg.apiKey;
    const useShared = cfg.provider === 'shared' && sharedServerConfigured;
    // Fallback: if provider is 'shared' but server not configured yet, check if user has a personal key
    const activeProvider = usePersonal ? 'personal' : (useShared ? 'shared' : (cfg.apiKey ? 'personal' : 'none'));
    return {
      ready: cfg.enabled && activeProvider !== 'none',
      activeProvider, // 'shared' | 'personal' | 'none'
      sharedServerConfigured,
      sharedServerChecked,
      model: cfg.model,
      config: cfg
    };
  }

  function isReady() {
    return getStatus().ready;
  }

  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    const chunkSize = 0x8000;
    const chunks = [];
    for (let i = 0; i < bytes.length; i += chunkSize) {
      chunks.push(String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize)));
    }
    return btoa(chunks.join(''));
  }

  function getImageOrPdfMime(fileName, fileType) {
    const low = (fileName || '').toLowerCase();
    if (low.endsWith('.pdf') || fileType === 'application/pdf') return 'application/pdf';
    if (low.endsWith('.png') || fileType === 'image/png') return 'image/png';
    if (low.endsWith('.jpg') || low.endsWith('.jpeg') || fileType === 'image/jpeg') return 'image/jpeg';
    if (low.endsWith('.webp') || fileType === 'image/webp') return 'image/webp';
    return null;
  }

  function formatDocBlocksAsMarkdown(docData) {
    const lines = [];
    (docData.blocks || []).forEach(b => {
      if (b.type === 'paragraph') {
        lines.push(b.text);
      } else if (b.type === 'table' && b.rows && b.rows.length) {
        lines.push('');
        b.rows.forEach((row, rIdx) => {
          lines.push('| ' + row.map(c => String(c || '').replace(/\r?\n/g, ' ').replace(/\|/g, '/')).join(' | ') + ' |');
          if (rIdx === 0) lines.push('| ' + row.map(() => '---').join(' | ') + ' |');
        });
        lines.push('');
      }
    });
    return lines.join('\n').trim() || docData.rawText || '';
  }

  async function buildPartsFromInput({ file, rawText }) {
    const parts = [];
    let extractedRawText = rawText || '';

    if (file) {
      const multimodalMime = getImageOrPdfMime(file.name, file.type);
      if (multimodalMime) {
        if (file.size > 15 * 1024 * 1024) {
          throw new Error('File PDF/Ảnh vượt quá 15 MB. Hãy nén nhỏ hơn hoặc tách trang trước khi gửi AI.');
        }
        const buf = await file.arrayBuffer();
        parts.push({
          inline_data: {
            mime_type: multimodalMime,
            data: arrayBufferToBase64(buf)
          }
        });
        return { parts, rawText: '' };
      }

      const lower = (file.name || '').toLowerCase();
      if (lower.endsWith('.docx')) {
        const docData = await ResData.importer.extractRawDocument(file);
        const md = formatDocBlocksAsMarkdown(docData);
        extractedRawText = md;
        parts.push({ text: `NỘI DUNG FILE WORD (${file.name}):\n\n${md}` });
        return { parts, rawText: extractedRawText };
      }

      if (lower.endsWith('.xlsx')) {
        const parsed = await ResData.importer.parseUploadedFile(file);
        const mdParts = parsed.sheets.map(sh => {
          const rows = sh.matrix.slice(0, 60).map(r => '| ' + r.join(' | ') + ' |');
          return `### Sheet: ${sh.name}\n${rows.join('\n')}`;
        });
        extractedRawText = mdParts.join('\n\n');
        parts.push({ text: `NỘI DUNG FILE EXCEL (${file.name}):\n\n${extractedRawText}` });
        return { parts, rawText: extractedRawText };
      }

      const txt = await file.text();
      extractedRawText = txt;
      parts.push({ text: `NỘI DUNG FILE (${file.name}):\n\n${txt}` });
      return { parts, rawText: extractedRawText };
    }

    if (rawText && rawText.trim()) {
      parts.push({ text: `NỘI DUNG VĂN BẢN:\n\n${rawText.trim()}` });
      return { parts, rawText: rawText.trim() };
    }

    throw new Error('Không có file hoặc văn bản để phân tích.');
  }

  async function callSharedEdgeFunction({ action, parts, prompt, model, authContext }) {
    let res;
    try {
      res = await fetch(EDGE_FUNCTION_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action,
          model: model || 'gemini-3.5-flash-lite',
          studyCode: (authContext && authContext.studyCode) || '',
          pin: (authContext && authContext.pin) || '',
          parts: parts || [],
          prompt: prompt || ''
        })
      });
    } catch (_) {
      throw new Error('Không thể kết nối tới Supabase Edge Function AI. Vui lòng kiểm tra kết nối mạng.');
    }

    const payload = await res.json().catch(() => null);
    if (!res.ok) {
      throw new Error((payload && payload.error) || `Lỗi máy chủ AI (${res.status})`);
    }
    return payload.data || payload;
  }

  async function callDirectGeminiJson(parts, promptText, apiKey, model) {
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model || 'gemini-3.5-flash-lite')}:generateContent`;
    let res;
    try {
      res = await fetch(endpoint, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-goog-api-key': apiKey
        },
        body: JSON.stringify({
          contents: [{ role: 'user', parts: [...parts, { text: promptText }] }],
          generationConfig: { temperature: 0.1, response_mime_type: 'application/json' }
        })
      });
    } catch (_) {
      throw new Error('Không thể kết nối tới Gemini API. Vui lòng kiểm tra kết nối mạng.');
    }

    const payload = await res.json().catch(() => null);
    if (!res.ok) {
      const apiMsg = payload && payload.error && payload.error.message ? payload.error.message : `HTTP ${res.status}`;
      if (res.status === 400 || res.status === 403) throw new Error(`Gemini API Key không hợp lệ (${apiMsg}).`);
      if (res.status === 429) throw new Error('Đã chạm giới hạn lượt gọi miễn phí/phút của Gemini. Đợi 20–30 giây rồi thử lại nhé.');
      throw new Error('Lỗi Gemini API: ' + apiMsg);
    }

    const candidate = payload && payload.candidates && payload.candidates[0];
    const textOut = candidate && candidate.content && candidate.content.parts
      ? candidate.content.parts.map(p => p.text || '').join('')
      : '';
    if (!textOut) throw new Error('AI không trả về dữ liệu JSON hợp lệ.');

    try {
      return JSON.parse(textOut.replace(/^```json\s*/i, '').replace(/```\s*$/, '').trim());
    } catch (_) {
      throw new Error('Không phân tích được phản hồi JSON từ AI.');
    }
  }

  async function runAiRequest({ action, parts, prompt, authContext }) {
    const st = getStatus();
    if (!st.ready) {
      throw new Error('Chưa sẵn sàng AI. Hãy thêm GEMINI_API_KEY vào Supabase Secret (dùng chung) hoặc nhập API Key cá nhân.');
    }
    if (st.activeProvider === 'shared') {
      return callSharedEdgeFunction({ action, parts, prompt, model: st.model, authContext });
    }
    return callDirectGeminiJson(parts, prompt, st.config.apiKey, st.model);
  }

  async function testConnection({ provider, apiKey, model, authContext }) {
    if (provider === 'shared') {
      const res = await callSharedEdgeFunction({ action: 'test', model, authContext });
      sharedServerConfigured = true;
      return !!(res && res.ok);
    }
    const res = await callDirectGeminiJson(
      [],
      'Trả về JSON đúng dạng {"ok": true}',
      (apiKey || '').trim(),
      model || 'gemini-3.5-flash-lite'
    );
    return !!(res && res.ok);
  }

  /* ---------- 1. AI: Bệnh án nghiên cứu / Phiếu thu thập -> Bảng biến số ---------- */
  async function extractVariablesWithAI({ file, rawText, authContext }) {
    const { parts, rawText: extractedText } = await buildPartsFromInput({ file, rawText });

    const prompt = `Bạn là chuyên gia thiết kế cơ sở dữ liệu nghiên cứu y sinh và khoa học xã hội (SPSS / REDCap).
Hãy đọc thật kỹ tài liệu "Bệnh án nghiên cứu" hoặc "Phiếu thu thập số liệu" được cung cấp (bao gồm bảng biểu, ô ghép, hộp chọn □/☐, câu hỏi nhánh "Nếu có, ghi rõ...", thang đo Likert, các chỉ số lâm sàng và cận lâm sàng) và trích xuất TOÀN BỘ danh sách biến số theo đúng thứ tự xuất hiện.

QUY TẮC BẮT BUỘC:
1. Bỏ qua tiêu đề quốc hiệu, tên bệnh viện/trường, lời cảm ơn, hướng dẫn chung, và bỏ qua cột STT / Mã bệnh án (vì hệ thống đã có sẵn cột Ma_Ban_Ghi riêng).
2. Giữ nguyên phân nhóm phần mục vào trường "section" (VD: "I. Thông tin hành chính", "II. Lâm sàng", "III. Cận lâm sàng").
3. "code": Mã biến chuẩn SPSS/Excel ngắn gọn, không dấu, chỉ gồm chữ cái Latinh, số và dấu gạch dưới (VD: "Tuoi", "Gioi_Tinh", "HA_TamThu", "Glucose_Doi", "Benh_Kem_Theo"). Không trùng lặp.
4. "label": Nhãn câu hỏi/chỉ số tiếng Việt đầy đủ, rõ ràng, dễ hiểu khi nhập liệu.
5. "type": Chọn CHÍNH XÁC 1 trong 8 giá trị: "number", "single", "boolean", "multi", "likert", "date", "text", "textarea".
   - "boolean": câu hỏi Có/Không, Đạt/Không đạt, Dương tính/Âm tính (luôn mã hóa [{"code":"0","label":"Không"},{"code":"1","label":"Có"}]).
6. Với "number": trích xuất đúng "unit" (VD: "mmHg", "mmol/L", "kg", "cm", "%", "tuổi") và gợi ý "min", "max" lâm sàng hợp lý nếu rõ ràng (hoặc null nếu không chắc).
7. Với "date": đặt "noFutureDate": true nếu là ngày sinh/ngày khám/ngày nhập viện.
8. Với "single", "multi", "likert", "boolean": trích xuất đầy đủ mảng "options": [{"code":"1","label":"..."}, ...]. Nếu tài liệu đã đánh số mã hóa (0, 1, 2...) thì giữ nguyên mã đó.
9. Nếu một bảng có nhiều chỉ số xét nghiệm hoặc nhiều câu hỏi Likert, tạo MỖI DÒNG là 1 biến riêng biệt.

Trả về DUY NHẤT JSON đúng cấu trúc:
{
  "variables": [
    {
      "section": "I. Thông tin hành chính",
      "code": "Tuoi",
      "label": "Tuổi đối tượng",
      "type": "number",
      "unit": "tuổi",
      "min": 0,
      "max": 120,
      "noFutureDate": false,
      "required": false,
      "helpText": "",
      "options": []
    }
  ]
}`;

    const json = await runAiRequest({ action: 'extract_crf', parts, prompt, authContext });
    const rawList = Array.isArray(json.variables) ? json.variables : (Array.isArray(json) ? json : []);
    const allowedTypes = new Set(['number', 'single', 'likert', 'multi', 'boolean', 'date', 'text', 'textarea']);
    const usedCodes = new Set();

    const variables = rawList
      .filter(v => v && (v.label || v.code))
      .map(v => {
        const baseCode = ResData.slugifyVarCode(v.code || v.label);
        let code = baseCode;
        let idx = 2;
        while (usedCodes.has(code.toLowerCase())) code = `${baseCode}_${idx++}`;
        usedCodes.add(code.toLowerCase());

        const type = allowedTypes.has(v.type) ? v.type : 'text';
        const out = {
          id: ResData.uid('v'),
          code,
          label: String(v.label || code).trim(),
          section: String(v.section || 'Thông tin nghiên cứu').trim(),
          type,
          required: !!v.required,
          helpText: String(v.helpText || '').trim(),
          selected: true
        };

        if (type === 'number') {
          out.unit = String(v.unit || '').trim();
          out.decimals = 2;
          if (v.min !== null && v.min !== undefined && v.min !== '' && Number.isFinite(Number(v.min))) out.min = Number(v.min);
          if (v.max !== null && v.max !== undefined && v.max !== '' && Number.isFinite(Number(v.max))) out.max = Number(v.max);
        } else if (type === 'date') {
          out.noFutureDate = v.noFutureDate !== false;
        } else if (type === 'boolean') {
          out.options = (Array.isArray(v.options) && v.options.length === 2)
            ? v.options.map(o => ({ code: String(o.code), label: String(o.label) }))
            : [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
        } else if (type === 'single' || type === 'likert' || type === 'multi') {
          out.options = (Array.isArray(v.options) && v.options.length)
            ? v.options.map((o, i) => ({ code: String(o.code !== undefined ? o.code : i + 1), label: String(o.label || '') }))
            : [{ code: '1', label: 'Lựa chọn 1' }, { code: '2', label: 'Lựa chọn 2' }];
        }

        return out;
      });

    return {
      fileName: file ? file.name : 'Văn bản Bệnh án / Phiếu thu thập',
      sourceType: 'ai',
      rawText: extractedText,
      variables
    };
  }

  /* ---------- 2. AI: File Kết quả (PDF/Ảnh/Word/Excel) -> Bản ghi khớp bộ biến ---------- */
  async function extractRecordsWithAI({ file, rawText, study, authContext }) {
    const { parts, rawText: extractedText } = await buildPartsFromInput({ file, rawText });
    const vars = (study && study.variables) || [];

    const codebookDesc = vars.map(v => {
      const info = { code: v.code, label: v.label, type: v.type };
      if (v.unit) info.unit = v.unit;
      if (v.options && v.options.length) info.options = v.options;
      return info;
    });

    const prompt = `Bạn là trợ lý nhập liệu nghiên cứu y học/khoa học cực kỳ chính xác.
Hãy đọc tài liệu kết quả được cung cấp (có thể là 1 phiếu kết quả bệnh nhân/xét nghiệm, ảnh chụp phiếu giấy, file PDF, Word, hoặc bảng nhiều dòng) và trích xuất dữ liệu khớp chính xác vào BỘ BIẾN SỐ (CODEBOOK) của nghiên cứu dưới đây.

BỘ BIẾN SỐ HIỆN CÓ CỦA NGHIÊN CỨU:
${JSON.stringify(codebookDesc, null, 2)}

QUY TẮC TRÍCH XUẤT:
1. Nếu tài liệu là 1 phiếu kết quả của 1 đối tượng → trả về mảng "records" gồm 1 phần tử. Nếu là bảng nhiều đối tượng → trả về đầy đủ tất cả các dòng.
2. "recordCode": Trích xuất mã bệnh nhân / mã phiếu / ID nếu có trong tài liệu (nếu không có thì để "").
3. "values": Object ánh xạ đúng theo "code" trong bộ biến số ở trên:
   - Biến "number": chỉ ghi giá trị SỐ thuần (VD: 145, 6.4), tự loại bỏ đơn vị và đổi dấu phẩy thập phân thành dấu chấm.
   - Biến "date": chuyển về chuẩn "YYYY-MM-DD".
   - Biến "single", "boolean", "likert": ghi ĐÚNG "code" mã số trong danh sách "options" của biến đó.
   - Biến "multi": trả về mảng các "code" phù hợp (VD: ["1", "2"]).
   - KHÔNG tự bịa số liệu nếu tài liệu không đề cập.
4. Nếu bộ biến số hiện có đang trống (0 biến), hãy tự trích xuất tất cả các cặp chỉ số/kết quả tìm thấy vào "values" với tên mã biến ngắn gọn không dấu.

Trả về DUY NHẤT JSON:
{
  "records": [
    {
      "recordCode": "BN-001",
      "values": { "Tuoi": 54, "Gioi_Tinh": "1" }
    }
  ]
}`;

    const json = await runAiRequest({ action: 'extract_records', parts, prompt, authContext });
    const recs = Array.isArray(json.records) ? json.records : [];
    if (!recs.length) throw new Error('AI không tìm thấy dòng dữ liệu kết quả nào trong tài liệu này.');

    const allKeys = [];
    const keySet = new Set();
    if (recs.some(r => r.recordCode && String(r.recordCode).trim() !== '')) allKeys.push('Ma_Ban_Ghi');

    recs.forEach(r => {
      if (r && r.values && typeof r.values === 'object') {
        Object.keys(r.values).forEach(k => {
          if (!keySet.has(k)) { keySet.add(k); allKeys.push(k); }
        });
      }
    });

    if (allKeys.length === 0 || (allKeys.length === 1 && allKeys[0] === 'Ma_Ban_Ghi')) {
      throw new Error('AI không trích xuất được giá trị nào khớp với bộ biến hiện tại của nghiên cứu.');
    }

    const matrix = [allKeys];
    recs.forEach(r => {
      const row = allKeys.map(k => {
        if (k === 'Ma_Ban_Ghi') return String(r.recordCode || '').trim();
        const val = r.values ? r.values[k] : '';
        if (val === null || val === undefined) return '';
        return Array.isArray(val) ? val.join(';') : String(val);
      });
      matrix.push(row);
    });

    return {
      sourceType: 'ai',
      fileName: (file ? file.name : 'Dữ liệu dán') + ' (AI Gemini)',
      sheets: [{ name: 'Kết quả AI trích xuất', matrix }],
      rawText: extractedText
    };
  }

  ResData.ai = {
    EDGE_FUNCTION_URL,
    loadConfig,
    saveConfig,
    checkSharedServerStatus,
    getStatus,
    isReady,
    testConnection,
    extractVariablesWithAI,
    extractRecordsWithAI
  };
})(window);
