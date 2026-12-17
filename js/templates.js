/* ==========================================================================
   ResData Studio — Research Templates & Sample Datasets
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});

  const VARIABLE_TYPES = {
    number: { label: 'Số (Định lượng)', short: 'Số', badge: 'num' },
    single: { label: 'Định tính — Chọn 1 (Mã hóa số)', short: 'Chọn 1', badge: 'cat' },
    likert: { label: 'Thang đo Likert (1–5 / 1–7)', short: 'Likert', badge: 'likert' },
    multi: { label: 'Chọn nhiều (Multiple Choice)', short: 'Chọn nhiều', badge: 'multi' },
    boolean: { label: 'Có / Không (Nhị phân 0/1)', short: 'Có/Không', badge: 'bool' },
    date: { label: 'Ngày tháng (YYYY-MM-DD)', short: 'Ngày', badge: 'date' },
    text: { label: 'Văn bản ngắn', short: 'Văn bản', badge: 'text' },
    textarea: { label: 'Ghi chú dài', short: 'Ghi chú', badge: 'text' }
  };

  function slugifyVarCode(label) {
    if (!label) return 'Bien_Moi';
    const map = {
      'à':'a','á':'a','ạ':'a','ả':'a','ã':'a','â':'a','ầ':'a','ấ':'a','ậ':'a','ẩ':'a','ẫ':'a','ă':'a','ằ':'a','ắ':'a','ặ':'a','ẳ':'a','ẵ':'a',
      'è':'e','é':'e','ẹ':'e','ẻ':'e','ẽ':'e','ê':'e','ề':'e','ế':'e','ệ':'e','ể':'e','ễ':'e',
      'ì':'i','í':'i','ị':'i','ỉ':'i','ĩ':'i',
      'ò':'o','ó':'o','ọ':'o','ỏ':'o','õ':'o','ô':'o','ồ':'o','ố':'o','ộ':'o','ổ':'o','ỗ':'o','ơ':'o','ờ':'o','ớ':'o','ợ':'o','ở':'o','ỡ':'o',
      'ù':'u','ú':'u','ụ':'u','ủ':'u','ũ':'u','ư':'u','ừ':'u','ứ':'u','ự':'u','ử':'u','ữ':'u',
      'ỳ':'y','ý':'y','ỵ':'y','ỷ':'y','ỹ':'y',
      'đ':'d',
      'À':'A','Á':'A','Ạ':'A','Ả':'A','Ã':'A','Â':'A','Ầ':'A','Ấ':'A','Ậ':'A','Ẩ':'A','Ẫ':'A','Ă':'A','Ằ':'A','Ắ':'A','Ặ':'A','Ẳ':'A','Ẵ':'A',
      'È':'E','É':'E','Ẹ':'E','Ẻ':'E','Ẽ':'E','Ê':'E','Ề':'E','Ế':'E','Ệ':'E','Ể':'E','Ễ':'E',
      'Ì':'I','Í':'I','Ị':'I','Ỉ':'I','Ĩ':'I',
      'Ò':'O','Ó':'O','Ọ':'O','Ỏ':'O','Õ':'O','Ô':'O','Ồ':'O','Ố':'O','Ộ':'O','Ổ':'O','Ỗ':'O','Ơ':'O','Ờ':'O','Ớ':'O','Ợ':'O','Ở':'O','Ỡ':'O',
      'Ù':'U','Ú':'U','Ụ':'U','Ủ':'U','Ũ':'U','Ư':'U','Ừ':'U','Ứ':'U','ự':'u','Ử':'U','Ữ':'U',
      'Ỳ':'Y','Ý':'Y','Ỵ':'Y','Ỷ':'Y','Ỹ':'Y',
      'Đ':'D'
    };
    const ascii = String(label)
      .split('')
      .map(ch => map[ch] || ch)
      .join('');
    let cleaned = ascii
      .replace(/[^A-Za-z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .replace(/_+/g, '_');
    if (!cleaned) cleaned = 'Bien_Moi';
    if (/^[0-9]/.test(cleaned)) cleaned = 'V_' + cleaned;
    return cleaned.slice(0, 48);
  }

  function uid(prefix) {
    return (prefix || 'id') + '_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);
  }

  function createClinicalTemplate() {
    const now = new Date().toISOString();
    return {
      id: 'study_clinical_demo',
      name: 'Khảo sát Yếu tố Nguy cơ Tăng Huyết Áp',
      code: 'NC-THA-2026',
      description: 'Mẫu nghiên cứu Y học / Lâm sàng với biến định lượng (tuổi, BMI, huyết áp), biến định tính mã hóa số chuẩn SPSS và công thức tự tính BMI.',
      idPrefix: 'BN',
      targetSampleSize: 50,
      createdAt: now,
      updatedAt: now,
      variables: [
        {
          id: 'v_tuoi',
          code: 'Tuoi',
          label: 'Tuổi đối tượng',
          section: 'I. Thông tin hành chính',
          type: 'number',
          unit: 'tuổi',
          min: 18,
          max: 110,
          decimals: 0,
          required: true,
          helpText: 'Tuổi tính theo năm dương lịch (18–110)'
        },
        {
          id: 'v_gioi',
          code: 'Gioi_Tinh',
          label: 'Giới tính',
          section: 'I. Thông tin hành chính',
          type: 'single',
          required: true,
          options: [
            { code: '1', label: 'Nam' },
            { code: '2', label: 'Nữ' }
          ]
        },
        {
          id: 'v_cutru',
          code: 'Noi_Cu_Tru',
          label: 'Nơi cư trú',
          section: 'I. Thông tin hành chính',
          type: 'single',
          required: true,
          options: [
            { code: '1', label: 'Thành thị' },
            { code: '2', label: 'Nông thôn' },
            { code: '3', label: 'Miền núi / Vùng sâu' }
          ]
        },
        {
          id: 'v_ngay',
          code: 'Ngay_Kham',
          label: 'Ngày thu thập số liệu',
          section: 'I. Thông tin hành chính',
          type: 'date',
          noFutureDate: true,
          required: true
        },
        {
          id: 'v_chieucao',
          code: 'Chieu_Cao',
          label: 'Chiều cao',
          section: 'II. Chỉ số nhân trắc & Lâm sàng',
          type: 'number',
          unit: 'cm',
          min: 100,
          max: 230,
          decimals: 1,
          required: true
        },
        {
          id: 'v_cannang',
          code: 'Can_Nang',
          label: 'Cân nặng',
          section: 'II. Chỉ số nhân trắc & Lâm sàng',
          type: 'number',
          unit: 'kg',
          min: 25,
          max: 200,
          decimals: 1,
          required: true
        },
        {
          id: 'v_bmi',
          code: 'BMI',
          label: 'Chỉ số khối cơ thể (BMI)',
          section: 'II. Chỉ số nhân trắc & Lâm sàng',
          type: 'number',
          unit: 'kg/m²',
          min: 12,
          max: 55,
          decimals: 2,
          formula: 'Can_Nang / ((Chieu_Cao / 100) * (Chieu_Cao / 100))',
          required: false,
          helpText: 'Tự động tính từ Cân nặng và Chiều cao (có thể chỉnh tay nếu cần)'
        },
        {
          id: 'v_hatthu',
          code: 'HA_TamThu',
          label: 'Huyết áp tâm thu (SBP)',
          section: 'II. Chỉ số nhân trắc & Lâm sàng',
          type: 'number',
          unit: 'mmHg',
          min: 70,
          max: 260,
          decimals: 0,
          required: true
        },
        {
          id: 'v_hatruong',
          code: 'HA_TamTruong',
          label: 'Huyết áp tâm trương (DBP)',
          section: 'II. Chỉ số nhân trắc & Lâm sàng',
          type: 'number',
          unit: 'mmHg',
          min: 40,
          max: 160,
          decimals: 0,
          required: true
        },
        {
          id: 'v_hutthuoc',
          code: 'Hut_Thuoc',
          label: 'Có hút thuốc lá hiện tại',
          section: 'III. Hành vi & Yếu tố nguy cơ',
          type: 'boolean',
          required: true,
          options: [
            { code: '0', label: 'Không' },
            { code: '1', label: 'Có' }
          ]
        },
        {
          id: 'v_vandong',
          code: 'Muc_Do_Van_Dong',
          label: 'Mức độ hoạt động thể lực',
          section: 'III. Hành vi & Yếu tố nguy cơ',
          type: 'single',
          required: true,
          options: [
            { code: '1', label: 'Ít vận động' },
            { code: '2', label: 'Trung bình' },
            { code: '3', label: 'Vận động tích cực' }
          ]
        },
        {
          id: 'v_benhkem',
          code: 'Benh_Kem_Theo',
          label: 'Bệnh lý mạn tính kèm theo',
          section: 'III. Hành vi & Yếu tố nguy cơ',
          type: 'multi',
          required: false,
          options: [
            { code: '1', label: 'Đái tháo đường' },
            { code: '2', label: 'Rối loạn lipid máu' },
            { code: '3', label: 'Bệnh mạch vành' },
            { code: '4', label: 'Bệnh thận mạn' }
          ]
        },
        {
          id: 'v_tuanthu',
          code: 'Tuan_Thu_Dieu_Tri',
          label: 'Mức độ tuân thủ chế độ ăn giảm muối',
          section: 'III. Hành vi & Yếu tố nguy cơ',
          type: 'likert',
          required: false,
          options: [
            { code: '1', label: 'Rất kém' },
            { code: '2', label: 'Kém' },
            { code: '3', label: 'Trung bình' },
            { code: '4', label: 'Tốt' },
            { code: '5', label: 'Rất tốt' }
          ]
        },
        {
          id: 'v_ghichu',
          code: 'Ghi_Chu',
          label: 'Ghi chú lâm sàng',
          section: 'III. Hành vi & Yếu tố nguy cơ',
          type: 'textarea',
          required: false
        }
      ],
      records: [
        {
          id: 'rec_1',
          recordCode: 'BN-001',
          createdAt: '2026-12-10T08:15:00.000Z',
          updatedAt: '2026-12-10T08:15:00.000Z',
          values: {
            Tuoi: 54, Gioi_Tinh: '1', Noi_Cu_Tru: '1', Ngay_Kham: '2026-12-10',
            Chieu_Cao: 168, Can_Nang: 74.5, BMI: 26.4, HA_TamThu: 146, HA_TamTruong: 92,
            Hut_Thuoc: '1', Muc_Do_Van_Dong: '1', Benh_Kem_Theo: ['2'], Tuan_Thu_Dieu_Tri: '2',
            Ghi_Chu: 'Tiền sử gia đình có bố bị tăng huyết áp'
          }
        },
        {
          id: 'rec_2',
          recordCode: 'BN-002',
          createdAt: '2026-12-10T09:00:00.000Z',
          updatedAt: '2026-12-10T09:00:00.000Z',
          values: {
            Tuoi: 47, Gioi_Tinh: '2', Noi_Cu_Tru: '1', Ngay_Kham: '2026-12-10',
            Chieu_Cao: 158, Can_Nang: 56, BMI: 22.43, HA_TamThu: 122, HA_TamTruong: 78,
            Hut_Thuoc: '0', Muc_Do_Van_Dong: '3', Benh_Kem_Theo: [], Tuan_Thu_Dieu_Tri: '4',
            Ghi_Chu: ''
          }
        },
        {
          id: 'rec_3',
          recordCode: 'BN-003',
          createdAt: '2026-12-11T10:20:00.000Z',
          updatedAt: '2026-12-11T10:20:00.000Z',
          values: {
            Tuoi: 63, Gioi_Tinh: '1', Noi_Cu_Tru: '2', Ngay_Kham: '2026-12-11',
            Chieu_Cao: 165, Can_Nang: 79, BMI: 29.02, HA_TamThu: 158, HA_TamTruong: 96,
            Hut_Thuoc: '1', Muc_Do_Van_Dong: '1', Benh_Kem_Theo: ['1', '2'], Tuan_Thu_Dieu_Tri: '2',
            Ghi_Chu: 'Đang dùng thuốc hạ áp định kỳ'
          }
        },
        {
          id: 'rec_4',
          recordCode: 'BN-004',
          createdAt: '2026-12-11T14:05:00.000Z',
          updatedAt: '2026-12-11T14:05:00.000Z',
          values: {
            Tuoi: 39, Gioi_Tinh: '2', Noi_Cu_Tru: '2', Ngay_Kham: '2026-12-11',
            Chieu_Cao: 160, Can_Nang: 53.5, BMI: 20.9, HA_TamThu: 114, HA_TamTruong: 72,
            Hut_Thuoc: '0', Muc_Do_Van_Dong: '2', Benh_Kem_Theo: [], Tuan_Thu_Dieu_Tri: '5',
            Ghi_Chu: ''
          }
        },
        {
          id: 'rec_5',
          recordCode: 'BN-005',
          createdAt: '2026-12-12T08:40:00.000Z',
          updatedAt: '2026-12-12T08:40:00.000Z',
          values: {
            Tuoi: 58, Gioi_Tinh: '2', Noi_Cu_Tru: '1', Ngay_Kham: '2026-12-12',
            Chieu_Cao: 155, Can_Nang: 64, BMI: 26.64, HA_TamThu: 142, HA_TamTruong: 88,
            Hut_Thuoc: '0', Muc_Do_Van_Dong: '2', Benh_Kem_Theo: ['1'], Tuan_Thu_Dieu_Tri: '3',
            Ghi_Chu: 'Đo lặp 2 lần cách nhau 5 phút'
          }
        },
        {
          id: 'rec_6',
          recordCode: 'BN-006',
          createdAt: '2026-12-13T11:10:00.000Z',
          updatedAt: '2026-12-13T11:10:00.000Z',
          values: {
            Tuoi: 68, Gioi_Tinh: '1', Noi_Cu_Tru: '3', Ngay_Kham: '2026-12-13',
            Chieu_Cao: 162, Can_Nang: 68.5, BMI: 26.1, HA_TamThu: 164, HA_TamTruong: 98,
            Hut_Thuoc: '0', Muc_Do_Van_Dong: '1', Benh_Kem_Theo: ['2', '3'], Tuan_Thu_Dieu_Tri: '3',
            Ghi_Chu: 'Khuyên tái khám sau 2 tuần'
          }
        },
        {
          id: 'rec_7',
          recordCode: 'BN-007',
          createdAt: '2026-12-14T15:30:00.000Z',
          updatedAt: '2026-12-14T15:30:00.000Z',
          values: {
            Tuoi: 44, Gioi_Tinh: '1', Noi_Cu_Tru: '1', Ngay_Kham: '2026-12-14',
            Chieu_Cao: 172, Can_Nang: 71, BMI: 24.0, HA_TamThu: 128, HA_TamTruong: 82,
            Hut_Thuoc: '0', Muc_Do_Van_Dong: '3', Benh_Kem_Theo: [], Tuan_Thu_Dieu_Tri: '4',
            Ghi_Chu: ''
          }
        },
        {
          id: 'rec_8',
          recordCode: 'BN-008',
          createdAt: '2026-12-15T09:50:00.000Z',
          updatedAt: '2026-12-15T09:50:00.000Z',
          values: {
            Tuoi: 51, Gioi_Tinh: '2', Noi_Cu_Tru: '2', Ngay_Kham: '2026-12-15',
            Chieu_Cao: 159, Can_Nang: 61, BMI: 24.13, HA_TamThu: 136, HA_TamTruong: 86,
            Hut_Thuoc: '0', Muc_Do_Van_Dong: '2', Benh_Kem_Theo: ['2'], Tuan_Thu_Dieu_Tri: '',
            Ghi_Chu: 'Thiếu đánh giá tuân thủ giảm muối'
          }
        }
      ]
    };
  }

  function createSurveyTemplate() {
    const now = new Date().toISOString();
    const likert5 = [
      { code: '1', label: 'Rất không đồng ý' },
      { code: '2', label: 'Không đồng ý' },
      { code: '3', label: 'Trung lập' },
      { code: '4', label: 'Đồng ý' },
      { code: '5', label: 'Rất đồng ý' }
    ];
    return {
      id: uid('study'),
      name: 'Khảo sát Xã hội học — Thang đo Likert',
      code: 'KS-XHH-2026',
      description: 'Bộ phiếu khảo sát nhân khẩu học kết hợp thang đo Likert 5 mức độ, phù hợp phân tích Cronbach Alpha, EFA, hồi quy trên SPSS.',
      idPrefix: 'PH',
      createdAt: now,
      updatedAt: now,
      variables: [
        {
          id: uid('v'), code: 'Tuoi', label: 'Tuổi', section: 'I. Nhân khẩu học',
          type: 'number', unit: 'tuổi', min: 15, max: 90, decimals: 0, required: true
        },
        {
          id: uid('v'), code: 'Gioi_Tinh', label: 'Giới tính', section: 'I. Nhân khẩu học',
          type: 'single', required: true,
          options: [{ code: '1', label: 'Nam' }, { code: '2', label: 'Nữ' }, { code: '3', label: 'Khác' }]
        },
        {
          id: uid('v'), code: 'Hoc_Van', label: 'Trình độ học vấn', section: 'I. Nhân khẩu học',
          type: 'single', required: true,
          options: [
            { code: '1', label: 'THPT trở xuống' },
            { code: '2', label: 'Trung cấp / Cao đẳng' },
            { code: '3', label: 'Đại học' },
            { code: '4', label: 'Sau đại học' }
          ]
        },
        {
          id: uid('v'), code: 'Thu_Nhap', label: 'Mức thu nhập hàng tháng', section: 'I. Nhân khẩu học',
          type: 'single', required: false,
          options: [
            { code: '1', label: 'Dưới 5 triệu' },
            { code: '2', label: '5 – 10 triệu' },
            { code: '3', label: '10 – 20 triệu' },
            { code: '4', label: 'Trên 20 triệu' }
          ]
        },
        {
          id: uid('v'), code: 'CL1', label: 'CL1. Dịch vụ đáp ứng đúng nhu cầu của tôi',
          section: 'II. Thang đo Chất lượng (CL)', type: 'likert', required: true, options: likert5.map(o => ({ ...o }))
        },
        {
          id: uid('v'), code: 'CL2', label: 'CL2. Quy trình thực hiện rõ ràng, minh bạch',
          section: 'II. Thang đo Chất lượng (CL)', type: 'likert', required: true, options: likert5.map(o => ({ ...o }))
        },
        {
          id: uid('v'), code: 'CL3', label: 'CL3. Nhân viên hỗ trợ nhiệt tình và kịp thời',
          section: 'II. Thang đo Chất lượng (CL)', type: 'likert', required: true, options: likert5.map(o => ({ ...o }))
        },
        {
          id: uid('v'), code: 'HL1', label: 'HL1. Tôi hài lòng với trải nghiệm tổng thể',
          section: 'III. Sự hài lòng (HL)', type: 'likert', required: true, options: likert5.map(o => ({ ...o }))
        },
        {
          id: uid('v'), code: 'HL2', label: 'HL2. Tôi sẵn sàng giới thiệu cho người khác',
          section: 'III. Sự hài lòng (HL)', type: 'likert', required: true, options: likert5.map(o => ({ ...o }))
        },
        {
          id: uid('v'), code: 'Kenh_Biet_Den', label: 'Kênh biết đến (chọn nhiều)',
          section: 'IV. Thông tin bổ sung', type: 'multi', required: false,
          options: [
            { code: '1', label: 'Mạng xã hội' },
            { code: '2', label: 'Bạn bè / Đồng nghiệp' },
            { code: '3', label: 'Website / Tìm kiếm' },
            { code: '4', label: 'Hội thảo / Sự kiện' }
          ]
        },
        {
          id: uid('v'), code: 'Y_Kien_Khac', label: 'Đề xuất cải thiện',
          section: 'IV. Thông tin bổ sung', type: 'textarea', required: false
        }
      ],
      records: []
    };
  }

  function createExperimentTemplate() {
    const now = new Date().toISOString();
    return {
      id: uid('study'),
      name: 'Nghiên cứu Thực nghiệm — Chỉ tiêu Mẫu',
      code: 'TN-LAB-2026',
      description: 'Theo dõi nghiệm thức, lần lặp và các chỉ tiêu đo lường liên tục (phù hợp ANOVA, kiểm định t-test, biểu đồ phân tán).',
      idPrefix: 'MAU',
      createdAt: now,
      updatedAt: now,
      variables: [
        {
          id: uid('v'), code: 'Nghiem_Thuc', label: 'Nhóm nghiệm thức', section: 'I. Thiết kế thí nghiệm',
          type: 'single', required: true,
          options: [
            { code: '1', label: 'Đối chứng (Control)' },
            { code: '2', label: 'Nghiệm thức 1 (T1)' },
            { code: '3', label: 'Nghiệm thức 2 (T2)' },
            { code: '4', label: 'Nghiệm thức 3 (T3)' }
          ]
        },
        {
          id: uid('v'), code: 'Lan_Lap', label: 'Lần lặp (Replicate)', section: 'I. Thiết kế thí nghiệm',
          type: 'number', min: 1, max: 50, decimals: 0, required: true
        },
        {
          id: uid('v'), code: 'Ngay_Do', label: 'Ngày đo mẫu', section: 'I. Thiết kế thí nghiệm',
          type: 'date', required: true
        },
        {
          id: uid('v'), code: 'Nhiet_Do', label: 'Nhiệt độ môi trường', section: 'II. Chỉ tiêu đo lường',
          type: 'number', unit: '°C', min: -20, max: 100, decimals: 1, required: true
        },
        {
          id: uid('v'), code: 'Do_pH', label: 'Độ pH', section: 'II. Chỉ tiêu đo lường',
          type: 'number', unit: 'pH', min: 0, max: 14, decimals: 2, required: true
        },
        {
          id: uid('v'), code: 'Khoi_Luong', label: 'Khối lượng mẫu', section: 'II. Chỉ tiêu đo lường',
          type: 'number', unit: 'g', min: 0, max: 10000, decimals: 3, required: true
        },
        {
          id: uid('v'), code: 'Hieu_Suat', label: 'Hiệu suất thu hồi', section: 'II. Chỉ tiêu đo lường',
          type: 'number', unit: '%', min: 0, max: 100, decimals: 2, required: false
        },
        {
          id: uid('v'), code: 'Dat_Chuan', label: 'Mẫu đạt chuẩn kiểm định', section: 'II. Chỉ tiêu đo lường',
          type: 'boolean', required: true,
          options: [{ code: '0', label: 'Không đạt' }, { code: '1', label: 'Đạt' }]
        },
        {
          id: uid('v'), code: 'Ghi_Chu', label: 'Ghi chú thí nghiệm', section: 'II. Chỉ tiêu đo lường',
          type: 'textarea', required: false
        }
      ],
      records: []
    };
  }

  function createBlankTemplate(name) {
    const now = new Date().toISOString();
    return {
      id: uid('study'),
      name: name || 'Nghiên cứu mới',
      code: 'NC-' + new Date().getFullYear(),
      description: 'Nghiên cứu tùy chỉnh — hãy thêm các biến số trong mục Thiết kế biến.',
      idPrefix: 'NC',
      createdAt: now,
      updatedAt: now,
      variables: [
        {
          id: uid('v'), code: 'Ngay_Nhap', label: 'Ngày thu thập', section: 'Thông tin chung',
          type: 'date', required: false
        },
        {
          id: uid('v'), code: 'Chi_So_1', label: 'Chỉ số đo lường 1', section: 'Thông tin chung',
          type: 'number', decimals: 2, required: false
        },
        {
          id: uid('v'), code: 'Nhom_Doi_Tuong', label: 'Nhóm đối tượng', section: 'Thông tin chung',
          type: 'single', required: false,
          options: [{ code: '1', label: 'Nhóm A' }, { code: '2', label: 'Nhóm B' }]
        },
        {
          id: uid('v'), code: 'Ghi_Chu', label: 'Ghi chú', section: 'Thông tin chung',
          type: 'textarea', required: false
        }
      ],
      records: []
    };
  }

  ResData.VARIABLE_TYPES = VARIABLE_TYPES;
  ResData.slugifyVarCode = slugifyVarCode;
  ResData.uid = uid;
  ResData.templates = {
    clinical: {
      key: 'clinical',
      title: 'Y sinh / Lâm sàng (Có dữ liệu mẫu)',
      subtitle: 'Hồ sơ bệnh nhân, chỉ số BMI tự tính, huyết áp, bệnh kèm theo',
      create: createClinicalTemplate
    },
    survey: {
      key: 'survey',
      title: 'Khảo sát Xã hội học (Likert 1–5)',
      subtitle: 'Nhân khẩu học, thang đo Likert 5 mức, chọn nhiều',
      create: createSurveyTemplate
    },
    experiment: {
      key: 'experiment',
      title: 'Thực nghiệm / Phòng thí nghiệm',
      subtitle: 'Nghiệm thức, lần lặp, pH, nhiệt độ, khối lượng, hiệu suất',
      create: createExperimentTemplate
    },
    blank: {
      key: 'blank',
      title: 'Nghiên cứu trống (Tự thiết kế)',
      subtitle: 'Bắt đầu gọn nhẹ và tự thêm các biến số theo đề cương',
      create: createBlankTemplate
    }
  };
})(window);
