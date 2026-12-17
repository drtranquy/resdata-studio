/* ==========================================================================
   ResData Studio — Main Application Controller
   Supports: Supabase Cloud (Open or PIN-protected) + Offline Local Studies,
   Total Variable Count Setup, Smart .xlsx/.csv/Text Results Auto-Importer
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = global.ResData;
  const stats = ResData.stats;
  const storage = ResData.storage;
  const cloud = ResData.cloud;
  const importer = ResData.importer;
  const crfParser = ResData.crfParser;
  const aiParser = ResData.ai;
  const exporter = ResData.exporter;

  const appState = {
    mode: 'cloud', // 'cloud' | 'local'
    cloudSession: null, // { studyCode, pin, authorName, role, requirePin }
    cloudStudy: null,
    cloudTotalRecords: 0,
    cloudNextRecordCode: '',
    localData: null,
    activeTab: 'entry',
    isBusy: false,
    // Entry form state
    editingRecordId: null,
    draftValues: {},
    draftErrors: {},
    draftWarnings: {},
    // Table state
    tableSearch: '',
    tableQualityFilter: 'all',
    tableErrorVarFilter: '',
    tableAuthorFilter: 'all',
    tableDisplayMode: 'label',
    tableSortCol: 'recordCode',
    tableSortDir: 'asc',
    selectedRecordIds: new Set(),
    // Variable modal state
    editingVarId: null,
    varCodeManuallyEdited: false,
    // Share modal state
    lastCreatedPins: null,
    // Export preview state
    previewSheetIdx: 0,
    // Smart Importer state
    importParsed: null,
    importSheetIdx: 0,
    importAnalysis: null,
    importColConfigs: [],
    // CRF Variable Generator state
    crfExtractedVars: [],
    crfRawText: '',
    crfFileName: ''
  };

  /* ---------- Helpers ---------- */
  function esc(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function $(id) { return document.getElementById(id); }
  function isCloud() { return appState.mode === 'cloud'; }
  function isAdmin() {
    if (!isCloud()) return true;
    return appState.cloudSession && appState.cloudSession.role === 'admin';
  }
  function getCurrentAuthorName() {
    if (isCloud() && appState.cloudSession) return appState.cloudSession.authorName || 'Ẩn danh';
    return 'Cục bộ (Máy này)';
  }

  function getActiveStudy() {
    if (isCloud()) return appState.cloudStudy;
    if (!appState.localData) return null;
    const studies = appState.localData.studies;
    let found = studies.find(s => s.id === appState.localData.activeStudyId);
    if (!found && studies.length) {
      found = studies[0];
      appState.localData.activeStudyId = found.id;
    }
    return found;
  }

  function getNextRecordCode() {
    if (isCloud() && appState.cloudNextRecordCode) return appState.cloudNextRecordCode;
    const study = getActiveStudy();
    return study ? storage.generateNextRecordCode(study) : 'NC-001';
  }

  function persistLocal() {
    if (isCloud() || !appState.localData) return;
    const study = getActiveStudy();
    if (study) study.updatedAt = new Date().toISOString();
    storage.saveState(appState.localData);
  }

  function generatePlaceholderVariables(count, existingVars) {
    const used = new Set((existingVars || []).map(v => v.code.toLowerCase()));
    const created = [];
    let num = (existingVars || []).length + 1;
    for (let i = 0; i < count; i++) {
      while (used.has(('bien_' + num).toLowerCase())) num++;
      const code = 'Bien_' + num;
      used.add(code.toLowerCase());
      created.push({
        id: ResData.uid('v'),
        code,
        label: 'Biến số ' + num,
        section: 'Thông tin nghiên cứu',
        type: 'text',
        required: false
      });
      num++;
    }
    return created;
  }

  function toast(message, type) {
    const container = $('toastContainer');
    const el = document.createElement('div');
    el.className = 'toast ' + (type || 'success');
    el.textContent = message;
    container.appendChild(el);
    setTimeout(function () {
      el.style.opacity = '0';
      el.style.transform = 'translateX(12px)';
      el.style.transition = 'all 0.2s ease';
      setTimeout(function () { el.remove(); }, 220);
    }, 3400);
  }

  function openModal(backdropId) { $(backdropId).classList.remove('hidden'); }
  function closeModal(backdropId) { $(backdropId).classList.add('hidden'); }

  function getAiAuthContext() {
    if (isCloud() && appState.cloudSession) {
      return { studyCode: appState.cloudSession.studyCode || '', pin: appState.cloudSession.pin || '' };
    }
    return { studyCode: '', pin: '' };
  }

  function refreshAiIndicators() {
    const st = aiParser ? aiParser.getStatus() : { ready: false, activeProvider: 'none', model: 'gemini-3.5-flash-lite' };
    const dot = $('topbarAiDot');
    if (dot) dot.classList.toggle('ready', st.ready);

    ['chkCrfUseAi', 'chkImportUseAi'].forEach(id => {
      const el = $(id);
      if (el) el.checked = st.ready;
    });
    const label = st.ready
      ? (st.activeProvider === 'shared' ? `✓ AI Dùng chung (${st.model})` : `✓ Key cá nhân (${st.model})`)
      : 'Cài đặt AI';
    ['btnCrfConfigAi', 'btnImportConfigAi'].forEach(id => {
      const btn = $(id);
      if (btn) btn.textContent = label;
    });
  }

  function updateAiProviderUi() {
    const prov = (document.querySelector('input[name="aiProviderMode"]:checked') || {}).value || 'shared';
    $('aiPersonalKeyWrap').classList.toggle('hidden', prov !== 'personal');
  }

  function openAiSettingsModal() {
    const st = aiParser.getStatus();
    const cfg = st.config;
    const radio = document.querySelector(`input[name="aiProviderMode"][value="${cfg.provider || 'shared'}"]`);
    if (radio) radio.checked = true;
    $('aiApiKeyInput').value = cfg.apiKey || '';
    $('aiModelSelect').value = cfg.model || 'gemini-3.5-flash-lite';
    $('aiSharedStatusDesc').innerHTML = st.sharedServerConfigured
      ? '<strong style="color:var(--success);">✓ Đã kích hoạt trên máy chủ Supabase</strong> — Cả nhóm dùng chung tự động, không cần nhập Key.'
      : 'Máy chủ Supabase chưa có <code>GEMINI_API_KEY</code>. Trưởng nhóm chỉ cần thêm secret 1 lần trên Supabase Dashboard.';
    $('aiTestResultBox').textContent = '';
    updateAiProviderUi();
    openModal('aiSettingsBackdrop');
  }

  function applyBodyModeClasses() {
    document.body.classList.toggle('mode-is-cloud', isCloud());
    document.body.classList.toggle('mode-is-local', !isCloud());
    document.body.classList.toggle('role-is-collaborator', isCloud() && !isAdmin());
  }

  /* ---------- Navigation & Shell Rendering ---------- */
  function switchTab(tabName) {
    if (!isAdmin() && (tabName === 'variables' || tabName === 'stats' || tabName === 'export')) {
      tabName = 'entry';
    }
    appState.activeTab = tabName;
    document.querySelectorAll('.nav-item').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.view').forEach(view => {
      view.classList.toggle('active', view.id === 'view-' + tabName);
    });
    $('sidebar').classList.remove('open');

    if (tabName === 'entry') renderEntryView();
    else if (tabName === 'table') renderTableView();
    else if (tabName === 'variables') renderVariablesView();
    else if (tabName === 'stats') renderStatsView();
    else if (tabName === 'export') renderExportView();
  }

  function renderShell() {
    applyBodyModeClasses();
    const study = getActiveStudy();

    const roleBadge = $('sidebarRoleBadge');
    const modePill = $('sidebarModePill');
    if (isCloud()) {
      const admin = isAdmin();
      const openAccess = study && study.requirePin === false;
      roleBadge.textContent = openAccess ? 'Truy cập mở' : (admin ? 'Quản trị viên' : 'Cộng tác viên');
      roleBadge.className = 'role-badge ' + (admin ? 'role-admin' : 'role-collab');
      modePill.textContent = '☁ Supabase Cloud';
      $('sidebarUserName').textContent = getCurrentAuthorName();
      $('syncStatusText').textContent = 'Đồng bộ trực tuyến Supabase';
      $('navTableLabel').textContent = admin ? 'Bảng dữ liệu nhóm' : 'Bản ghi của tôi';
    } else {
      roleBadge.textContent = 'Cục bộ';
      roleBadge.className = 'role-badge role-admin';
      modePill.textContent = '💻 Offline';
      $('sidebarUserName').textContent = 'Lưu trên máy này';
      $('syncStatusText').textContent = 'Lưu tự động trên trình duyệt';
      $('navTableLabel').textContent = 'Bảng dữ liệu';
    }

    const sel = $('studySelect');
    if (isCloud()) {
      const saved = cloud.loadSavedCloudStudies();
      const activeCode = study ? study.code : '';
      const activeRole = appState.cloudSession ? appState.cloudSession.role : '';
      if (saved.length) {
        sel.innerHTML = saved.map((item, idx) => {
          const isCur = item.code.toLowerCase() === activeCode.toLowerCase() && item.role === activeRole;
          const roleLbl = item.pin ? (item.role === 'admin' ? 'QT' : 'CTV') : 'Mở';
          return `<option value="${idx}" ${isCur ? 'selected' : ''}>[${roleLbl}] ${esc(item.name)} (${esc(item.code)})</option>`;
        }).join('');
      } else if (study) {
        sel.innerHTML = `<option value="0" selected>${esc(study.name)} (${esc(study.code)})</option>`;
      } else {
        sel.innerHTML = `<option value="">Chưa mở nghiên cứu...</option>`;
      }
    } else if (appState.localData) {
      sel.innerHTML = appState.localData.studies.map(s =>
        `<option value="${esc(s.id)}" ${study && s.id === study.id ? 'selected' : ''}>${esc(s.name)} (${(s.records || []).length})</option>`
      ).join('');
    }

    if (!study) {
      $('activeStudyTitle').textContent = 'Chưa chọn nghiên cứu';
      $('activeStudyCode').textContent = '—';
      $('activeStudyMeta').textContent = 'Hãy mở hoặc tạo nghiên cứu mới để bắt đầu.';
      $('navBadgeRecords').textContent = '0';
      $('navBadgeVars').textContent = '0';
      return;
    }

    const summary = stats.computeStudySummary(study);
    const currentTotalN = isCloud() ? appState.cloudTotalRecords : summary.recordCount;
    const targetN = Number(study.targetSampleSize) || 0;

    $('activeStudyTitle').textContent = study.name;
    $('activeStudyCode').textContent = study.code || study.idPrefix || 'NC';

    // Update Sidebar Sample Size Progress Tracker
    const goalBox = $('sidebarSampleGoalBox');
    const goalText = $('sidebarSampleGoalText');
    const goalFill = $('sidebarSampleFill');
    const goalTrack = $('sidebarSampleTrack');
    if (goalBox && goalText && goalFill) {
      if (targetN > 0) {
        const pct = Math.min(100, Math.round((currentTotalN / targetN) * 100));
        goalText.textContent = currentTotalN >= targetN
          ? `Đạt ${currentTotalN}/${targetN} (100%)`
          : `${currentTotalN}/${targetN} mẫu (${pct}%)`;
        goalFill.style.width = pct + '%';
        goalTrack.classList.remove('hidden');
        goalBox.classList.toggle('sample-goal-done', currentTotalN >= targetN);
      } else {
        goalText.textContent = `${currentTotalN} mẫu (Chưa đặt chỉ tiêu)`;
        goalFill.style.width = '0%';
        goalTrack.classList.add('hidden');
        goalBox.classList.remove('sample-goal-done');
      }
    }

    const sampleProgressStr = targetN > 0
      ? `${currentTotalN}/${targetN} mẫu (${Math.min(100, Math.round((currentTotalN / targetN) * 100))}%)`
      : `${summary.recordCount} mẫu`;

    if (isCloud() && !isAdmin()) {
      $('activeStudyMeta').textContent =
        `Của bạn: ${summary.recordCount} mẫu • Tiến độ nhóm: ${sampleProgressStr} • ${summary.variableCount} biến số`;
    } else {
      const accessTag = isCloud() ? (study.requirePin === false ? ' • Truy cập mở' : ' • Có mật khẩu') : ' • Cục bộ';
      $('activeStudyMeta').textContent =
        `${sampleProgressStr} • ${summary.variableCount} biến số • ${summary.completionRate}% hoàn thiện${accessTag}` +
        (summary.issueRecords > 0 ? ` • ⚠ ${summary.issueRecords} mẫu cần kiểm tra` : '');
    }

    $('navBadgeRecords').textContent = summary.recordCount;
    $('navBadgeVars').textContent = summary.variableCount;

    const showCollab = isCloud() && !isAdmin();
    $('collabBanner').classList.toggle('hidden', !showCollab);
    $('collabTableNote').classList.toggle('hidden', !showCollab);
    if (showCollab) {
      $('collabBannerName').textContent = getCurrentAuthorName();
      $('collabTableName').textContent = getCurrentAuthorName();
      $('collabTotalCount').textContent = appState.cloudTotalRecords;
      $('recentListTitle').textContent = 'Bản ghi của bạn gần đây';
    } else {
      $('recentListTitle').textContent = 'Bản ghi vừa nhập';
    }
  }

  /* ==========================================================================
     STUDY PORTAL (OPEN CLOUD / CREATE CLOUD OR LOCAL)
     ========================================================================== */
  function updateCreateFormVisibility() {
    const storageRadio = document.querySelector('input[name="createStorageMode"]:checked');
    const storageMode = storageRadio ? storageRadio.value : 'cloud';
    const isCreateCloud = storageMode === 'cloud';

    $('createCloudAccessPanel').classList.toggle('hidden', !isCreateCloud);
    $('createCreatorWrap').classList.toggle('hidden', !isCreateCloud);
    $('newStudyCreator').required = isCreateCloud;

    const pinRadio = document.querySelector('input[name="createRequirePin"]:checked');
    const reqPin = isCreateCloud && pinRadio && pinRadio.value === 'true';
    $('createPinFieldsWrap').classList.toggle('hidden', !reqPin);
    $('newAdminPin').required = reqPin;
    $('newEntryPin').required = reqPin;

    $('btnCreateStudySubmit').textContent = isCreateCloud ? 'Tạo nghiên cứu trên Cloud' : 'Tạo nghiên cứu Cục bộ (Offline)';
  }

  function openCloudGate(initialTab, prefillCode, defaultStorageMode) {
    const canClose = !!getActiveStudy();
    $('btnCloseGate').classList.toggle('hidden', !canClose);

    // Saved Cloud studies shortcuts
    const saved = cloud.loadSavedCloudStudies();
    const savedSection = $('savedCloudStudiesSection');
    const savedList = $('savedCloudStudiesList');
    if (saved.length) {
      savedSection.classList.remove('hidden');
      savedList.innerHTML = saved.map((item, idx) => `
        <div class="saved-study-item" data-saved-idx="${idx}">
          <div class="saved-study-main">
            <div class="saved-study-title">${esc(item.name)} <code style="margin-left:4px;">${esc(item.code)}</code></div>
            <div class="saved-study-sub">
              ${!item.pin ? 'Truy cập mở' : (item.role === 'admin' ? 'Quản trị viên' : 'Cộng tác viên')} • ${esc(item.authorName)}
            </div>
          </div>
          <div style="display:flex; align-items:center; gap:6px;">
            <span class="btn btn-xs btn-secondary">Mở lại</span>
            <button type="button" class="btn-icon danger" data-remove-saved="${idx}" title="Gỡ khỏi danh sách nhanh">&times;</button>
          </div>
        </div>`).join('');
    } else {
      savedSection.classList.add('hidden');
    }

    if (prefillCode) {
      $('joinStudyCode').value = prefillCode;
    } else if (appState.cloudSession && !$('joinStudyCode').value) {
      $('joinStudyCode').value = appState.cloudSession.studyCode || '';
    }
    if (appState.cloudSession && appState.cloudSession.authorName && !$('joinAuthorName').value) {
      $('joinAuthorName').value = appState.cloudSession.authorName;
    }

    // Pre-select Cloud or Local in Create tab
    const modeToSelect = defaultStorageMode || (isCloud() ? 'cloud' : 'local');
    const radio = document.querySelector(`input[name="createStorageMode"][value="${modeToSelect}"]`);
    if (radio) radio.checked = true;
    updateCreateFormVisibility();

    setGateTab(initialTab || 'join');
    openModal('cloudGateBackdrop');
  }

  function setGateTab(tab) {
    document.querySelectorAll('.gate-tab[data-gate-tab]').forEach(b => b.classList.toggle('active', b.dataset.gateTab === tab));
    $('gatePanelJoin').classList.toggle('hidden', tab !== 'join');
    $('gatePanelCreate').classList.toggle('hidden', tab !== 'create');
  }

  async function connectToCloudStudy({ studyCode, pin, authorName, silent }) {
    const cleanPin = (pin || '').trim();
    const res = await cloud.openCloudStudy({ studyCode, pin: cleanPin, authorName });
    appState.mode = 'cloud';
    appState.cloudSession = {
      studyCode: res.study.code,
      pin: cleanPin,
      authorName: authorName.trim(),
      role: res.role,
      requirePin: res.study.requirePin !== false
    };
    appState.cloudStudy = {
      ...res.study,
      records: res.records || []
    };
    appState.cloudTotalRecords = res.totalRecords || 0;
    appState.cloudNextRecordCode = res.nextRecordCode || '';
    appState.selectedRecordIds.clear();
    appState.tableAuthorFilter = 'all';

    cloud.saveActiveSession(appState.cloudSession);
    cloud.saveCloudStudyShortcut({
      code: res.study.code,
      name: res.study.name,
      role: res.role,
      authorName: authorName.trim(),
      pin: cleanPin
    });

    try {
      const url = new URL(global.location.href);
      url.searchParams.set('study', res.study.code);
      global.history.replaceState({}, '', url.toString());
    } catch (_) {}

    resetEntryForm(false);
    renderShell();
    switchTab(isAdmin() ? appState.activeTab : 'entry');

    if (!silent) {
      const roleLabel = res.study.requirePin === false ? 'Truy cập mở' : (res.role === 'admin' ? 'Quản trị viên' : 'Cộng tác viên');
      toast(`Đã mở "${res.study.name}" (${roleLabel}).`, 'success');
    }
    return res;
  }

  async function syncActiveCloudStudy(showToast) {
    if (!isCloud() || !appState.cloudSession) return;
    const btn = $('btnSyncCloud');
    if (btn) btn.disabled = true;
    try {
      const res = await cloud.openCloudStudy({
        studyCode: appState.cloudSession.studyCode,
        pin: appState.cloudSession.pin,
        authorName: appState.cloudSession.authorName
      });
      appState.cloudStudy = {
        ...res.study,
        records: res.records || []
      };
      appState.cloudTotalRecords = res.totalRecords || 0;
      appState.cloudNextRecordCode = res.nextRecordCode || '';
      if (!appState.editingRecordId) {
        $('inputRecordCode').value = appState.cloudNextRecordCode;
      }
      renderShell();
      if (appState.activeTab === 'entry') renderEntryView();
      else if (appState.activeTab === 'table') renderTableView();
      else if (appState.activeTab === 'variables') renderVariablesView();
      else if (appState.activeTab === 'stats') renderStatsView();
      else if (appState.activeTab === 'export') renderExportView();
      if (showToast) toast(`Đã đồng bộ mới nhất (${appState.cloudTotalRecords} mẫu toàn nhóm).`, 'success');
    } catch (err) {
      toast('Lỗi đồng bộ: ' + err.message, 'error');
    } finally {
      if (btn) btn.disabled = false;
    }
  }

  function openShareModal(newPins) {
    const study = getActiveStudy();
    if (!study) return;
    const shareUrl = cloud.buildShareUrl(study.code);
    const isOpenStudy = study.requirePin === false;

    $('shareCodeInput').value = study.code;
    $('shareUrlInput').value = shareUrl;
    $('shareIntroText').innerHTML = isOpenStudy
      ? 'Nghiên cứu này ở chế độ <strong>Truy cập mở (không mật khẩu)</strong>. Mọi người chỉ cần mở đường dẫn bên dưới, điền Họ tên và nhập liệu ngay!'
      : 'Gửi đường dẫn riêng của nghiên cứu này kèm <strong>Mã Cộng tác viên</strong> cho nhóm nhập liệu. Mọi bản ghi họ nhập sẽ tự động đổ về bảng dữ liệu chung.';

    $('shareLocalhostWarning').innerHTML = isOpenStudy
      ? 'Link công khai (GitHub Pages) — cộng tác viên mở link và nhập Họ tên là dùng được ngay.'
      : 'Link công khai (GitHub Pages) — cộng tác viên mở link, điền Họ tên và Mã Cộng tác viên để nhập liệu.';

    const pinsBox = $('shareNewPinsBox');
    if (newPins && !isOpenStudy) {
      pinsBox.classList.remove('hidden');
      $('shareCreatedAdminPin').textContent = newPins.adminPin;
      $('shareCreatedEntryPin').textContent = newPins.entryPin;
      appState.lastCreatedPins = newPins;
    } else {
      pinsBox.classList.add('hidden');
    }
    openModal('shareModalBackdrop');
  }

  function copyText(text, okMsg) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => toast(okMsg, 'success')).catch(() => fallbackCopy(text, okMsg));
    } else {
      fallbackCopy(text, okMsg);
    }
  }

  function fallbackCopy(text, okMsg) {
    const ta = document.createElement('textarea');
    ta.value = text;
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); toast(okMsg, 'success'); } catch (_) {}
    document.body.removeChild(ta);
  }

  /* ==========================================================================
     SMART FILE RESULTS IMPORTER & CONVERTER MODAL
     ========================================================================== */
  function openImportModal() {
    if (!getActiveStudy()) {
      toast('Hãy mở hoặc tạo một nghiên cứu trước khi nhập file.', 'warning');
      return;
    }
    appState.importParsed = null;
    appState.importSheetIdx = 0;
    appState.importAnalysis = null;
    appState.importColConfigs = [];

    $('importFileInput').value = '';
    $('importPasteTextarea').value = '';
    $('importMappingSection').classList.add('hidden');
    $('btnImportEditRawText').classList.add('hidden');
    $('btnConfirmImport').disabled = true;
    $('importFooterHint').textContent = 'Chọn file Excel (.xlsx), Word (.docx), PDF (.pdf), Ảnh chụp hoặc dán dữ liệu để xem trước chuyển đổi.';
    refreshAiIndicators();
    setImportTab('file');
    openModal('importModalBackdrop');
  }

  function setImportTab(tab) {
    document.querySelectorAll('.gate-tab[data-import-tab]').forEach(b => b.classList.toggle('active', b.dataset.importTab === tab));
    $('importSourceFilePanel').classList.toggle('hidden', tab !== 'file');
    $('importSourcePastePanel').classList.toggle('hidden', tab !== 'paste');
  }

  function loadParsedImportData(parsed) {
    appState.importParsed = parsed;
    appState.importSheetIdx = 0;

    const sheetSel = $('importSheetSelect');
    if (parsed.sheets.length > 1) {
      sheetSel.classList.remove('hidden');
      sheetSel.innerHTML = parsed.sheets.map((sh, i) =>
        `<option value="${i}">${esc(sh.name)} (${Math.max(0, sh.matrix.length - 1)} dòng)</option>`
      ).join('');
    } else {
      sheetSel.classList.add('hidden');
    }
    $('btnImportEditRawText').classList.toggle('hidden', !parsed.rawText);
    analyzeSelectedImportSheet();
  }

  function analyzeSelectedImportSheet() {
    const study = getActiveStudy();
    const sheet = appState.importParsed.sheets[appState.importSheetIdx];
    const analysis = importer.analyzeSheetForStudy(sheet.matrix, study);
    appState.importAnalysis = analysis;

    // If collaborator (non-admin), default unmatched columns to 'skip' instead of 'create'
    appState.importColConfigs = analysis.columns.map(col => ({
      ...col,
      targetAction: (!isAdmin() && col.targetAction === 'create') ? 'skip' : col.targetAction
    }));

    $('importFileSummary').textContent = `${appState.importParsed.fileName}`;
    $('importRowColCount').textContent = `${analysis.dataRows.length} dòng dữ liệu × ${analysis.columns.length} cột`;
    $('importMappingSection').classList.remove('hidden');
    renderImportMappingTable();
    renderImportConvertedPreview();
  }

  function renderImportMappingTable() {
    const study = getActiveStudy();
    const existingVars = (study && study.variables) || [];
    const allowCreate = isAdmin();

    const tbody = $('importMappingBody');
    tbody.innerHTML = appState.importColConfigs.map((cfg, idx) => {
      const sampleText = cfg.sampleValues.join(', ') || '—';
      const actionOptions = [
        `<option value="skip" ${cfg.targetAction === 'skip' ? 'selected' : ''}>— Bỏ qua cột này —</option>`,
        `<option value="recordCode" ${cfg.targetAction === 'recordCode' ? 'selected' : ''}>Dùng làm Mã bản ghi (Ma_Ban_Ghi)</option>`,
        allowCreate ? `<option value="create" ${cfg.targetAction === 'create' ? 'selected' : ''}>+ Tự tạo biến mới (${esc(cfg.suggestedCode)})</option>` : '',
        ...existingVars.map(v =>
          `<option value="existing:${esc(v.code)}" ${cfg.targetAction === 'existing:' + v.code ? 'selected' : ''}>Khớp biến: ${esc(v.label)} (${esc(v.code)})</option>`
        )
      ].join('');

      const isCreating = cfg.targetAction === 'create';
      const typeSelect = isCreating ? `
        <select class="select-control compact-select import-type-sel" data-col-idx="${idx}">
          <option value="number" ${cfg.inferredType === 'number' ? 'selected' : ''}>Số${cfg.inferredUnit ? ' (' + esc(cfg.inferredUnit) + ')' : ''}</option>
          <option value="single" ${cfg.inferredType === 'single' ? 'selected' : ''}>Định tính chọn 1 (mã hóa số)</option>
          <option value="boolean" ${cfg.inferredType === 'boolean' ? 'selected' : ''}>Có / Không (0/1)</option>
          <option value="date" ${cfg.inferredType === 'date' ? 'selected' : ''}>Ngày tháng</option>
          <option value="text" ${cfg.inferredType === 'text' ? 'selected' : ''}>Văn bản</option>
        </select>` : `<span class="muted" style="font-size:12px;">${cfg.targetAction === 'recordCode' ? 'Định danh dòng' : (cfg.targetAction === 'skip' ? 'Không nhập' : 'Theo biến đã có')}</span>`;

      return `
        <tr>
          <td><strong>${esc(cfg.header)}</strong></td>
          <td class="muted" style="font-size:12px; max-width:180px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;" title="${esc(sampleText)}">${esc(sampleText)}</td>
          <td>
            <select class="select-control compact-select import-action-sel" data-col-idx="${idx}" style="max-width:270px;">
              ${actionOptions}
            </select>
          </td>
          <td>${typeSelect}</td>
        </tr>`;
    }).join('');
  }

  function renderImportConvertedPreview() {
    const study = getActiveStudy();
    const { newVariables, records } = importer.buildConvertedPayload(appState.importAnalysis, appState.importColConfigs, study);

    const activeVarCodes = [];
    appState.importColConfigs.forEach(cfg => {
      if (cfg.targetAction.startsWith('existing:')) activeVarCodes.push(cfg.targetAction.slice('existing:'.length));
    });
    newVariables.forEach(v => activeVarCodes.push(v.code));

    const previewEl = $('importConvertedPreview');
    if (!activeVarCodes.length || !records.length) {
      previewEl.innerHTML = `<div class="empty-state" style="padding:20px;">Chưa có cột nào được chọn để nhập. Hãy chọn cột khớp hoặc "+ Tự tạo biến mới".</div>`;
      $('btnConfirmImport').disabled = true;
      $('importFooterHint').textContent = 'Cần chọn ít nhất 1 cột dữ liệu để chuyển đổi.';
      return;
    }

    const sampleRows = records.slice(0, 5);
    const thead = `<thead><tr><th>Ma_Ban_Ghi</th>${activeVarCodes.map(c => `<th class="mono">${esc(c)}</th>`).join('')}</tr></thead>`;
    const tbody = `<tbody>` + sampleRows.map((rec, i) => `
      <tr>
        <td class="mono" style="font-weight:700;">${esc(rec.recordCode || '(Tự sinh #' + (i + 1) + ')')}</td>
        ${activeVarCodes.map(c => {
          const v = rec.values[c];
          const txt = Array.isArray(v) ? v.join(';') : (v !== undefined && v !== null ? String(v) : '');
          return `<td>${esc(txt)}</td>`;
        }).join('')}
      </tr>`).join('') + `</tbody>`;

    previewEl.innerHTML = `<table class="data-table">${thead}${tbody}</table>`;
    $('btnConfirmImport').disabled = false;
    $('btnConfirmImport').textContent = `Chuyển đổi & Nhập ${records.length} bản ghi`;
    $('importFooterHint').innerHTML =
      `Sẽ nhập <strong>${records.length} bản ghi</strong>` +
      (newVariables.length > 0 ? ` và tự tạo thêm <strong>${newVariables.length} biến mới</strong> vào nghiên cứu.` : ' khớp vào bộ biến hiện tại.');
  }

  async function executeSmartImport() {
    const study = getActiveStudy();
    if (!study || !appState.importAnalysis) return;

    const { newVariables, records } = importer.buildConvertedPayload(appState.importAnalysis, appState.importColConfigs, study);
    if (!records.length) return;

    $('btnConfirmImport').disabled = true;
    $('btnConfirmImport').textContent = 'Đang chuyển đổi & lưu...';

    try {
      // 1. Add auto-created variables first (if any)
      if (newVariables.length > 0 && isAdmin()) {
        const mergedVars = [...(study.variables || []), ...newVariables];
        await syncStudyVariablesToBackend(mergedVars);
      }

      // 2. Import converted records into Cloud or Local
      if (isCloud()) {
        const res = await cloud.bulkImportCloudRecords({
          studyCode: appState.cloudSession.studyCode,
          pin: appState.cloudSession.pin,
          records,
          authorName: appState.cloudSession.authorName
        });
        await syncActiveCloudStudy(false);
        toast(
          `Đã tự động chuyển đổi & nhập ${res.importedCount} bản ghi` +
          (newVariables.length ? ` (+${newVariables.length} biến mới)` : '') + ' lên Cloud!',
          'success'
        );
      } else {
        const now = new Date().toISOString();
        records.forEach(r => {
          const code = r.recordCode || storage.generateNextRecordCode(study);
          study.records.push({
            id: ResData.uid('rec'),
            recordCode: code,
            enteredBy: getCurrentAuthorName(),
            createdAt: now,
            updatedAt: now,
            values: r.values
          });
        });
        persistLocal();
        renderShell();
        toast(
          `Đã tự động chuyển đổi & nhập ${records.length} bản ghi` +
          (newVariables.length ? ` (+${newVariables.length} biến mới)` : '') + '!',
          'success'
        );
      }

      closeModal('importModalBackdrop');
      switchTab('table');
    } catch (err) {
      toast('Lỗi nhập file: ' + err.message, 'error');
    } finally {
      $('btnConfirmImport').disabled = false;
      $('btnConfirmImport').textContent = 'Chuyển đổi & Nhập số liệu';
    }
  }

  /* ==========================================================================
     CRF / QUESTIONNAIRE -> VARIABLE TABLE GENERATOR MODAL
     ========================================================================== */
  function openCrfModal() {
    if (!getActiveStudy() || !isAdmin()) {
      toast('Chỉ Quản trị viên mới có quyền tạo hoặc chỉnh sửa bảng biến.', 'warning');
      return;
    }
    appState.crfExtractedVars = [];
    appState.crfRawText = '';
    appState.crfFileName = '';

    $('crfFileInput').value = '';
    $('crfPasteTextarea').value = '';
    $('crfResultSection').classList.add('hidden');
    $('btnCrfEditRaw').classList.add('hidden');
    $('btnConfirmCrfVars').disabled = true;
    $('crfFooterHint').textContent = 'Tải file Bệnh án / Phiếu thu thập (.docx, .pdf) hoặc dán nội dung để tự sinh bảng biến.';

    // Default to "replace" if current study has 0 vars or only placeholder Bien_1..N
    const curVars = (getActiveStudy().variables || []);
    const allPlaceholders = curVars.length === 0 || curVars.every(v => /^Bien_\d+$/i.test(v.code));
    $('crfApplyMode').value = allPlaceholders ? 'replace' : 'append';
    refreshAiIndicators();
    setCrfTab('file');
    openModal('crfModalBackdrop');
  }

  function setCrfTab(tab) {
    document.querySelectorAll('.gate-tab[data-crf-tab]').forEach(b => b.classList.toggle('active', b.dataset.crfTab === tab));
    $('crfSourceFilePanel').classList.toggle('hidden', tab !== 'file');
    $('crfSourcePastePanel').classList.toggle('hidden', tab !== 'paste');
  }

  function formatVarDetailForInline(v) {
    if (v.type === 'number') return v.unit || '';
    if (v.options && v.options.length) return v.options.map(o => `${o.code}=${o.label}`).join('; ');
    return '';
  }

  function parseInlineDetailToVar(v, rawStr) {
    const s = String(rawStr || '').trim();
    if (v.type === 'number') {
      v.unit = s;
      delete v.options;
      return;
    }
    if (v.type === 'single' || v.type === 'likert' || v.type === 'multi' || v.type === 'boolean') {
      const parts = s.split(/[;\n]/).map(x => x.trim()).filter(Boolean);
      if (parts.length) {
        v.options = parts.map((p, idx) => {
          const eq = p.indexOf('=');
          if (eq > 0) return { code: p.slice(0, eq).trim(), label: p.slice(eq + 1).trim() };
          return { code: String(idx + 1), label: p };
        });
      } else if (v.type === 'boolean') {
        v.options = [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
      } else {
        v.options = [{ code: '1', label: 'Mức 1' }, { code: '2', label: 'Mức 2' }];
      }
      delete v.unit;
    }
  }

  function loadCrfExtractionResult(result) {
    appState.crfFileName = result.fileName || '';
    appState.crfRawText = result.rawText || '';
    appState.crfExtractedVars = (result.variables || []).map(v => ({ ...v, selected: true }));

    $('btnCrfEditRaw').classList.toggle('hidden', !appState.crfRawText);
    if (!appState.crfExtractedVars.length) {
      $('crfResultSection').classList.add('hidden');
      $('btnConfirmCrfVars').disabled = true;
      if (appState.crfRawText) {
        $('crfPasteTextarea').value = appState.crfRawText;
        setCrfTab('paste');
      }
      toast('Chưa nhận diện được câu hỏi/biến rõ ràng. Đã mở văn bản gốc để bạn chỉnh lại mỗi biến 1 dòng (kèm dấu ":" hoặc "....").', 'warning');
      return;
    }

    $('crfSummaryTitle').textContent = appState.crfFileName;
    $('crfResultSection').classList.remove('hidden');
    renderCrfVarsTable();
  }

  function renderCrfVarsTable() {
    const list = appState.crfExtractedVars;
    const selectedCount = list.filter(v => v.selected).length;

    $('crfSummaryCount').textContent = `Nhận diện được ${list.length} biến số (đang chọn ${selectedCount})`;
    $('chkCrfSelectAll').checked = list.length > 0 && selectedCount === list.length;

    const tbody = $('crfVarsBody');
    tbody.innerHTML = list.map((v, idx) => {
      const detailPlaceholder = v.type === 'number'
        ? 'Đơn vị (mmHg, kg...)'
        : ((v.type === 'single' || v.type === 'likert' || v.type === 'multi' || v.type === 'boolean') ? '1=Nam; 2=Nữ' : '—');
      const detailVal = formatVarDetailForInline(v);
      const detailDisabled = (v.type === 'text' || v.type === 'textarea' || v.type === 'date') ? 'disabled' : '';

      return `
        <tr>
          <td><input type="checkbox" class="crf-row-chk" data-crf-idx="${idx}" ${v.selected ? 'checked' : ''} /></td>
          <td><input type="text" class="input-control crf-inp-section" data-crf-idx="${idx}" value="${esc(v.section || '')}" style="padding:5px 8px; font-size:12.5px;" /></td>
          <td><input type="text" class="input-control crf-inp-label" data-crf-idx="${idx}" value="${esc(v.label)}" style="padding:5px 8px; font-size:12.5px;" /></td>
          <td><input type="text" class="input-control mono crf-inp-code" data-crf-idx="${idx}" value="${esc(v.code)}" style="padding:5px 8px; font-size:12px;" /></td>
          <td>
            <select class="select-control compact-select crf-inp-type" data-crf-idx="${idx}" style="font-size:12.5px; padding:5px 8px;">
              <option value="number" ${v.type === 'number' ? 'selected' : ''}>Số</option>
              <option value="single" ${v.type === 'single' ? 'selected' : ''}>Chọn 1</option>
              <option value="boolean" ${v.type === 'boolean' ? 'selected' : ''}>Có / Không</option>
              <option value="multi" ${v.type === 'multi' ? 'selected' : ''}>Chọn nhiều</option>
              <option value="likert" ${v.type === 'likert' ? 'selected' : ''}>Likert</option>
              <option value="date" ${v.type === 'date' ? 'selected' : ''}>Ngày tháng</option>
              <option value="text" ${v.type === 'text' ? 'selected' : ''}>Văn bản</option>
              <option value="textarea" ${v.type === 'textarea' ? 'selected' : ''}>Ghi chú</option>
            </select>
          </td>
          <td><input type="text" class="input-control crf-inp-detail" data-crf-idx="${idx}" value="${esc(detailVal)}" placeholder="${detailPlaceholder}" ${detailDisabled} style="padding:5px 8px; font-size:12px;" /></td>
        </tr>`;
    }).join('');

    $('btnConfirmCrfVars').disabled = selectedCount === 0;
    $('btnConfirmCrfVars').textContent = `Áp dụng ${selectedCount} biến số vào Nghiên cứu`;
    $('crfFooterHint').innerHTML = `Đã chọn <strong>${selectedCount}/${list.length}</strong> biến số để đưa vào biểu mẫu nhập liệu &amp; bảng dữ liệu.`;
  }

  async function applyCrfVariablesToStudy() {
    const study = getActiveStudy();
    if (!study || !isAdmin()) return;

    const chosen = appState.crfExtractedVars.filter(v => v.selected);
    if (!chosen.length) return;

    const mode = $('crfApplyMode').value; // 'replace' | 'append'
    if (mode === 'replace' && (study.records || []).length > 0) {
      if (!confirm('Thay thế toàn bộ bảng biến hiện tại? (Các bản ghi cũ vẫn được giữ lại nhưng cột không khớp mã biến mới sẽ ẩn đi). Tiếp tục?')) return;
    }

    const baseVars = mode === 'replace' ? [] : (study.variables || []).map(v => ({ ...v }));
    const usedCodes = new Set(baseVars.map(v => v.code.toLowerCase()));

    const cleanedNewVars = chosen.map(v => {
      const baseCode = ResData.slugifyVarCode(v.code || v.label);
      let code = baseCode;
      let n = 2;
      while (usedCodes.has(code.toLowerCase())) code = `${baseCode}_${n++}`;
      usedCodes.add(code.toLowerCase());

      const out = {
        id: ResData.uid('v'),
        code,
        label: (v.label || code).trim(),
        section: (v.section || 'Thông tin nghiên cứu').trim(),
        type: v.type || 'text',
        required: false
      };
      if (out.type === 'number') {
        out.unit = v.unit || '';
        out.decimals = 2;
      } else if (out.type === 'boolean') {
        out.options = (v.options && v.options.length) ? v.options : [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
      } else if (out.type === 'single' || out.type === 'likert' || out.type === 'multi') {
        out.options = (v.options && v.options.length) ? v.options : [{ code: '1', label: 'Nhóm 1' }, { code: '2', label: 'Nhóm 2' }];
      }
      return out;
    });

    const finalVars = [...baseVars, ...cleanedNewVars];

    $('btnConfirmCrfVars').disabled = true;
    $('btnConfirmCrfVars').textContent = 'Đang lưu bảng biến...';
    try {
      await syncStudyVariablesToBackend(finalVars);
      closeModal('crfModalBackdrop');
      renderVariablesView();
      switchTab('variables');
      toast(`Đã tạo thành công ${cleanedNewVars.length} biến số từ Bệnh án / Phiếu thu thập!`, 'success');
    } catch (err) {
      toast('Lỗi lưu bảng biến: ' + err.message, 'error');
    } finally {
      $('btnConfirmCrfVars').disabled = false;
    }
  }

  /* ==========================================================================
     VIEW 1: DATA ENTRY FORM
     ========================================================================== */
  function resetEntryForm(preserveCode) {
    appState.editingRecordId = null;
    appState.draftValues = {};
    appState.draftErrors = {};
    appState.draftWarnings = {};

    $('editBanner').classList.add('hidden');
    $('btnSaveAndNext').textContent = 'Lưu & Nhập tiếp';
    $('btnSaveAndTable').textContent = 'Lưu & Xem bảng';

    if (!preserveCode) {
      $('inputRecordCode').value = getNextRecordCode();
    }
    renderEntryFields();
    updateEntryProgress();
  }

  function loadRecordForEditing(recordId) {
    const study = getActiveStudy();
    if (!study) return;
    const rec = (study.records || []).find(r => r.id === recordId);
    if (!rec) return;

    appState.editingRecordId = rec.id;
    appState.draftValues = JSON.parse(JSON.stringify(rec.values || {}));
    appState.draftErrors = {};
    appState.draftWarnings = {};

    $('inputRecordCode').value = rec.recordCode || '';
    $('editBannerCode').textContent = rec.recordCode || '';
    $('editBanner').classList.remove('hidden');
    $('btnSaveAndNext').textContent = 'Cập nhật bản ghi';
    $('btnSaveAndTable').textContent = 'Cập nhật & Xem bảng';

    switchTab('entry');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function renderEntryView() {
    renderShell();
    if (!getActiveStudy()) return;
    if (!appState.editingRecordId && !$('inputRecordCode').value) {
      $('inputRecordCode').value = getNextRecordCode();
    }
    renderEntryFields();
    updateEntryProgress();
    renderRecentRecords();
  }

  function groupVariablesBySection(variables) {
    const sections = [];
    const map = new Map();
    (variables || []).forEach(v => {
      const sec = (v.section || 'Thông tin nghiên cứu').trim();
      if (!map.has(sec)) {
        const group = { title: sec, vars: [] };
        map.set(sec, group);
        sections.push(group);
      }
      map.get(sec).vars.push(v);
    });
    return sections;
  }

  function renderEntryFields() {
    const study = getActiveStudy();
    const container = $('entrySectionsContainer');
    if (!study) { container.innerHTML = ''; return; }
    const vars = study.variables || [];

    if (!vars.length) {
      container.innerHTML = `
        <div class="card empty-state">
          <h4>Nghiên cứu chưa có biến số nào</h4>
          <p>${isAdmin() ? 'Bạn có thể tự thiết kế biến số hoặc tải lên file kết quả Excel/CSV để tự động sinh toàn bộ bộ biến &amp; số liệu.' : 'Trưởng nhóm chưa thiết lập danh sách biến số cho nghiên cứu này.'}</p>
          ${isAdmin() ? `
            <div style="display:flex; justify-content:center; gap:10px; margin-top:14px; flex-wrap:wrap;">
              <button type="button" class="btn btn-primary" id="btnEmptyEntryCrf">&#128203; Tạo bảng biến từ Bệnh án / Phiếu (Word / PDF)</button>
              <button type="button" class="btn btn-secondary" id="btnGoDesignVars">Tự thiết kế biến</button>
              <button type="button" class="btn btn-secondary" id="btnEmptyEntryImport">&#8679; Nhập số liệu từ File kết quả</button>
            </div>` : ''}
        </div>`;
      const crfBtn = $('btnEmptyEntryCrf');
      if (crfBtn) crfBtn.addEventListener('click', openCrfModal);
      const btn = $('btnGoDesignVars');
      if (btn) btn.addEventListener('click', () => switchTab('variables'));
      const impBtn = $('btnEmptyEntryImport');
      if (impBtn) impBtn.addEventListener('click', openImportModal);
      return;
    }

    const sections = groupVariablesBySection(vars);
    container.innerHTML = sections.map(sec => {
      const fieldsHtml = sec.vars.map(v => renderSingleField(v)).join('');
      return `
        <div class="card section-card">
          <div class="card-header">
            <h3>${esc(sec.title)}</h3>
            <span class="muted" style="font-size:12px;">${sec.vars.length} biến</span>
          </div>
          <div class="section-fields-grid">${fieldsHtml}</div>
        </div>`;
    }).join('');
  }

  function renderSingleField(v) {
    const val = appState.draftValues[v.code];
    const err = appState.draftErrors[v.code];
    const warn = appState.draftWarnings[v.code];
    const isFullWidth = v.type === 'likert' || v.type === 'textarea' || v.type === 'multi' || ((v.options || []).length > 4);
    const spanClass = isFullWidth ? ' field-span-2' : '';

    const labelHtml = `
      <label for="fld_${esc(v.code)}">
        <span>${esc(v.label)}${v.required ? ' <span class="req">*</span>' : ''}</span>
        <span class="var-code-tag">${esc(v.code)}</span>
        ${v.formula ? '<span class="auto-calc-tag">Tự tính</span>' : ''}
      </label>`;

    let controlHtml = '';
    if (v.type === 'number') {
      const invalidCls = err ? ' is-invalid' : (warn ? ' is-warning' : '');
      const rangeHint = [];
      if (v.min !== undefined && v.min !== '' && v.min !== null) rangeHint.push('Min: ' + v.min);
      if (v.max !== undefined && v.max !== '' && v.max !== null) rangeHint.push('Max: ' + v.max);
      const placeholder = rangeHint.length ? rangeHint.join(' – ') : 'Nhập số...';
      const numStr = (val !== undefined && val !== null) ? String(val) : '';
      const inputEl = `<input type="number" step="any" id="fld_${esc(v.code)}" data-var="${esc(v.code)}" class="input-control${invalidCls}" value="${esc(numStr)}" placeholder="${esc(placeholder)}" />`;
      controlHtml = v.unit ? `<div class="input-with-unit">${inputEl}<span class="input-unit">${esc(v.unit)}</span></div>` : inputEl;
    } else if (v.type === 'single' || v.type === 'boolean') {
      const opts = v.options && v.options.length ? v.options : [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
      controlHtml = `<div class="choice-pills" data-choice-group="${esc(v.code)}">` +
        opts.map(opt => {
          const selected = String(val) === String(opt.code);
          return `
            <label class="choice-pill${selected ? ' selected' : ''}">
              <input type="radio" name="fld_${esc(v.code)}" data-var="${esc(v.code)}" value="${esc(opt.code)}" ${selected ? 'checked' : ''} />
              <span class="choice-code">${esc(opt.code)}</span>
              <span>${esc(opt.label)}</span>
            </label>`;
        }).join('') + `</div>`;
    } else if (v.type === 'likert') {
      const opts = v.options && v.options.length ? v.options : [
        { code: '1', label: '1' }, { code: '2', label: '2' }, { code: '3', label: '3' }, { code: '4', label: '4' }, { code: '5', label: '5' }
      ];
      controlHtml = `<div class="likert-scale" data-choice-group="${esc(v.code)}">` +
        opts.map(opt => {
          const selected = String(val) === String(opt.code);
          return `
            <button type="button" class="likert-btn${selected ? ' selected' : ''}" data-likert-var="${esc(v.code)}" data-val="${esc(opt.code)}">
              <span class="likert-num">${esc(opt.code)}</span>
              <span class="likert-lbl">${esc(opt.label)}</span>
            </button>`;
        }).join('') + `</div>`;
    } else if (v.type === 'multi') {
      const selectedArr = Array.isArray(val) ? val.map(String) : [];
      controlHtml = `<div class="multi-choices" data-multi-group="${esc(v.code)}">` +
        (v.options || []).map(opt => {
          const checked = selectedArr.includes(String(opt.code));
          return `
            <label class="multi-chip${checked ? ' selected' : ''}">
              <input type="checkbox" data-multi-var="${esc(v.code)}" value="${esc(opt.code)}" ${checked ? 'checked' : ''} />
              <span class="choice-code">${esc(opt.code)}</span>
              <span>${esc(opt.label)}</span>
            </label>`;
        }).join('') + `</div>`;
    } else if (v.type === 'date') {
      const invalidCls = err ? ' is-invalid' : (warn ? ' is-warning' : '');
      const minAttr = v.minDate ? ` min="${esc(v.minDate)}"` : '';
      const maxAttr = v.maxDate ? ` max="${esc(v.maxDate)}"` : (v.noFutureDate ? ` max="${esc(stats.getTodayIso())}"` : '');
      controlHtml = `
        <div class="input-with-unit">
          <input type="date" id="fld_${esc(v.code)}" data-var="${esc(v.code)}" class="input-control${invalidCls}" value="${esc(val || '')}"${minAttr}${maxAttr} />
          <button type="button" class="input-unit" style="cursor:pointer;" data-set-today="${esc(v.code)}" title="Điền ngày hôm nay">Hôm nay</button>
        </div>`;
    } else if (v.type === 'textarea') {
      const invalidCls = err ? ' is-invalid' : '';
      controlHtml = `<textarea id="fld_${esc(v.code)}" data-var="${esc(v.code)}" class="input-control${invalidCls}" rows="2" placeholder="Nhập ghi chú...">${esc(val || '')}</textarea>`;
    } else {
      const invalidCls = err ? ' is-invalid' : '';
      controlHtml = `<input type="text" id="fld_${esc(v.code)}" data-var="${esc(v.code)}" class="input-control${invalidCls}" value="${esc(val || '')}" placeholder="Nhập thông tin..." />`;
    }

    const helpHtml = v.helpText ? `<div class="field-help">${esc(v.helpText)}</div>` : '';
    const errHtml = err ? `<div class="field-msg-error" data-msg-for="${esc(v.code)}">✕ ${esc(err)}</div>` : `<div class="field-msg-error hidden" data-msg-for="${esc(v.code)}"></div>`;
    const warnHtml = warn ? `<div class="field-msg-warn" data-warn-for="${esc(v.code)}">⚠ ${esc(warn)}</div>` : `<div class="field-msg-warn hidden" data-warn-for="${esc(v.code)}"></div>`;

    return `<div class="field-group${spanClass}" data-field-wrap="${esc(v.code)}">${labelHtml}${controlHtml}${helpHtml}${errHtml}${warnHtml}</div>`;
  }

  function recomputeFormulas(changedVarCode) {
    const study = getActiveStudy();
    if (!study) return;
    (study.variables || []).forEach(v => {
      if (!v.formula || v.code === changedVarCode) return;
      const res = stats.evaluateFormula(v.formula, appState.draftValues);
      if (res !== null) {
        const dec = typeof v.decimals === 'number' ? v.decimals : 2;
        const rounded = Number(res.toFixed(dec));
        appState.draftValues[v.code] = rounded;
        const inputEl = $('fld_' + v.code);
        if (inputEl) {
          inputEl.value = rounded;
          checkLiveSingleValidation(v);
        }
      }
    });
  }

  function checkLiveSingleValidation(variable) {
    const val = appState.draftValues[variable.code];
    delete appState.draftErrors[variable.code];
    delete appState.draftWarnings[variable.code];

    const inputEl = $('fld_' + variable.code);
    const errEl = document.querySelector(`[data-msg-for="${variable.code}"]`);
    const warnEl = document.querySelector(`[data-warn-for="${variable.code}"]`);

    if (!stats.isEmptyValue(val)) {
      const issue = stats.auditCellValue(variable, val);
      if (issue) {
        if (issue.severity === 'error') appState.draftErrors[variable.code] = issue.message;
        else appState.draftWarnings[variable.code] = issue.message;
      }
    }

    if (inputEl) {
      inputEl.classList.toggle('is-invalid', !!appState.draftErrors[variable.code]);
      inputEl.classList.toggle('is-warning', !appState.draftErrors[variable.code] && !!appState.draftWarnings[variable.code]);
    }
    if (errEl) {
      if (appState.draftErrors[variable.code]) { errEl.textContent = '✕ ' + appState.draftErrors[variable.code]; errEl.classList.remove('hidden'); }
      else errEl.classList.add('hidden');
    }
    if (warnEl) {
      if (appState.draftWarnings[variable.code]) { warnEl.textContent = '⚠ ' + appState.draftWarnings[variable.code]; warnEl.classList.remove('hidden'); }
      else warnEl.classList.add('hidden');
    }
  }

  function updateEntryProgress() {
    const study = getActiveStudy();
    const vars = (study && study.variables) || [];
    if (!vars.length) {
      $('entryProgressText').textContent = '0%';
      $('entryProgressFill').style.width = '0%';
      return;
    }
    let filled = 0;
    vars.forEach(v => { if (!stats.isEmptyValue(appState.draftValues[v.code])) filled++; });
    const pct = Math.round((filled / vars.length) * 100);
    $('entryProgressText').textContent = `${filled}/${vars.length} (${pct}%)`;
    $('entryProgressFill').style.width = pct + '%';
  }

  async function saveCurrentEntry(goToTable) {
    if (appState.isBusy) return;
    const study = getActiveStudy();
    if (!study) return;

    const recordCode = $('inputRecordCode').value.trim();
    if (!recordCode) {
      toast('Vui lòng nhập Mã định danh bản ghi.', 'error');
      $('inputRecordCode').focus();
      return;
    }

    const cleanValues = {};
    (study.variables || []).forEach(v => {
      const raw = appState.draftValues[v.code];
      if (stats.isEmptyValue(raw)) cleanValues[v.code] = v.type === 'multi' ? [] : '';
      else if (v.type === 'number') {
        const n = stats.toNumber(raw);
        cleanValues[v.code] = Number.isFinite(n) ? n : raw;
      } else cleanValues[v.code] = raw;
    });

    const check = stats.validateRecord(study, cleanValues);
    appState.draftErrors = check.errors;
    appState.draftWarnings = check.warnings;

    if (!check.isValid) {
      renderEntryFields();
      const firstErrCode = Object.keys(check.errors)[0];
      const el = document.querySelector(`[data-field-wrap="${firstErrCode}"]`);
      if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      toast(`Còn ${Object.keys(check.errors).length} trường bắt buộc chưa nhập hoặc chưa hợp lệ.`, 'error');
      return;
    }

    appState.isBusy = true;
    $('btnSaveAndNext').disabled = true;
    $('btnSaveAndTable').disabled = true;

    try {
      if (isCloud()) {
        const res = await cloud.upsertCloudRecord({
          studyCode: appState.cloudSession.studyCode,
          pin: appState.cloudSession.pin,
          recordId: appState.editingRecordId,
          recordCode,
          values: cleanValues,
          authorName: appState.cloudSession.authorName
        });
        if (appState.editingRecordId) {
          const idx = study.records.findIndex(r => r.id === appState.editingRecordId);
          if (idx !== -1) study.records[idx] = res.record;
          toast(`Đã cập nhật bản ghi ${res.record.recordCode} lên Cloud.`, 'success');
        } else {
          study.records.push(res.record);
          toast(`Đã lưu bản ghi ${res.record.recordCode} lên Cloud!`, check.hasWarnings ? 'warning' : 'success');
        }
        appState.cloudTotalRecords = res.totalRecords;
        appState.cloudNextRecordCode = res.nextRecordCode;
      } else {
        const dup = (study.records || []).find(r =>
          r.recordCode.toLowerCase() === recordCode.toLowerCase() && r.id !== appState.editingRecordId
        );
        if (dup) {
          toast(`Mã bản ghi "${recordCode}" đã tồn tại. Vui lòng chọn mã khác.`, 'error');
          $('inputRecordCode').focus();
          return;
        }
        const now = new Date().toISOString();
        if (appState.editingRecordId) {
          const idx = study.records.findIndex(r => r.id === appState.editingRecordId);
          if (idx !== -1) study.records[idx] = { ...study.records[idx], recordCode, updatedAt: now, values: cleanValues };
          persistLocal();
          toast(`Đã cập nhật bản ghi ${recordCode}.`, 'success');
        } else {
          study.records.push({
            id: ResData.uid('rec'),
            recordCode,
            enteredBy: getCurrentAuthorName(),
            createdAt: now,
            updatedAt: now,
            values: cleanValues
          });
          persistLocal();
          toast(`Đã lưu bản ghi ${recordCode} thành công!`, check.hasWarnings ? 'warning' : 'success');
        }
      }

      resetEntryForm(false);
      renderShell();
      renderRecentRecords();

      if (goToTable) switchTab('table');
      else {
        window.scrollTo({ top: 0, behavior: 'smooth' });
        const firstInput = document.querySelector('#entrySectionsContainer input, #entrySectionsContainer textarea');
        if (firstInput) firstInput.focus();
      }
    } catch (err) {
      toast('Lỗi lưu bản ghi: ' + err.message, 'error');
    } finally {
      appState.isBusy = false;
      $('btnSaveAndNext').disabled = false;
      $('btnSaveAndTable').disabled = false;
    }
  }

  function renderRecentRecords() {
    const study = getActiveStudy();
    const records = (study && study.records) || [];
    $('recentCountBadge').textContent = records.length;

    const container = $('recentRecordsList');
    if (!records.length) {
      container.innerHTML = `<div class="muted" style="padding:18px 10px; text-align:center; font-size:12.5px;">Chưa có bản ghi nào. Hãy nhập mẫu đầu tiên hoặc tải file kết quả!</div>`;
      return;
    }

    const recent = records.slice(-6).reverse();
    const previewVars = (study.variables || []).slice(0, 2);

    container.innerHTML = recent.map(rec => {
      const q = stats.getRecordQuality(study, rec);
      const summaryText = previewVars.map(v => {
        const formatted = stats.formatCellDisplay(v, rec.values ? rec.values[v.code] : '', 'label');
        return formatted ? `${v.code}: ${formatted}` : null;
      }).filter(Boolean).join(' • ') || `${q.filled}/${q.total} biến`;

      return `
        <div class="recent-item">
          <div style="min-width:0;">
            <div class="recent-item-code">${esc(rec.recordCode)}</div>
            <div class="recent-item-sub" title="${esc(summaryText)}">${esc(rec.enteredBy ? rec.enteredBy + ' • ' : '')}${esc(summaryText)}</div>
          </div>
          <div class="recent-item-actions">
            <button type="button" class="btn-icon" data-recent-edit="${esc(rec.id)}" title="Chỉnh sửa">&#9998;</button>
            <button type="button" class="btn-icon" data-recent-dup="${esc(rec.id)}" title="Nhân bản">&#10064;</button>
          </div>
        </div>`;
    }).join('');
  }

  async function duplicateRecord(recordId) {
    const study = getActiveStudy();
    const rec = (study.records || []).find(r => r.id === recordId);
    if (!rec) return;
    try {
      if (isCloud()) {
        const res = await cloud.upsertCloudRecord({
          studyCode: appState.cloudSession.studyCode,
          pin: appState.cloudSession.pin,
          recordId: null,
          recordCode: appState.cloudNextRecordCode || '',
          values: JSON.parse(JSON.stringify(rec.values || {})),
          authorName: appState.cloudSession.authorName
        });
        study.records.push(res.record);
        appState.cloudTotalRecords = res.totalRecords;
        appState.cloudNextRecordCode = res.nextRecordCode;
        toast(`Đã nhân bản ${rec.recordCode} thành ${res.record.recordCode}.`, 'success');
      } else {
        const now = new Date().toISOString();
        const newCode = storage.generateNextRecordCode(study);
        study.records.push({
          id: ResData.uid('rec'),
          recordCode: newCode,
          enteredBy: getCurrentAuthorName(),
          createdAt: now,
          updatedAt: now,
          values: JSON.parse(JSON.stringify(rec.values || {}))
        });
        persistLocal();
        toast(`Đã nhân bản ${rec.recordCode} thành ${newCode}.`, 'success');
      }
      renderShell();
      if (appState.activeTab === 'table') renderTableView();
      else renderRecentRecords();
    } catch (err) {
      toast('Lỗi nhân bản: ' + err.message, 'error');
    }
  }

  /* ==========================================================================
     VIEW 2: DATA TABLE
     ========================================================================== */
  function renderTableView() {
    renderShell();
    const study = getActiveStudy();
    if (!study) return;
    const vars = study.variables || [];
    const records = study.records || [];

    const authorSelect = $('tableAuthorFilter');
    const authors = Array.from(new Set(records.map(r => (r.enteredBy || '').trim()).filter(Boolean))).sort();
    const prevAuthor = appState.tableAuthorFilter;
    authorSelect.innerHTML = `<option value="all">Tất cả người nhập (${authors.length})</option>` +
      authors.map(a => `<option value="${esc(a)}" ${a === prevAuthor ? 'selected' : ''}>${esc(a)}</option>`).join('');

    const studyAudit = stats.auditStudy(study);
    const auditBanner = $('tableAuditBanner');
    if (auditBanner) {
      if (studyAudit.recordsWithIssues > 0) {
        auditBanner.classList.remove('hidden');
        const allErrActive = appState.tableQualityFilter === 'has_issues' && !appState.tableErrorVarFilter;
        const pillsHtml = [
          `<button type="button" class="audit-pill${allErrActive ? ' active' : ''}" data-audit-filter="all_issues">Tất cả mẫu lỗi (${studyAudit.recordsWithIssues})</button>`,
          ...studyAudit.variableSummaries.map(vs => {
            const active = appState.tableErrorVarFilter === vs.varCode;
            return `<button type="button" class="audit-pill${active ? ' active' : ''}" data-audit-var="${esc(vs.varCode)}" title="${esc(vs.varLabel)}">${esc(vs.varCode)}: ${vs.count} lỗi</button>`;
          }),
          (appState.tableErrorVarFilter || appState.tableQualityFilter !== 'all')
            ? `<button type="button" class="btn btn-xs btn-secondary" data-audit-filter="reset">Hiện lại tất cả</button>`
            : ''
        ].join('');

        auditBanner.innerHTML = `
          <div class="audit-strip-header">
            <div><strong>&#9888; Phát hiện ${studyAudit.recordsWithIssues} mẫu có sai lệch so với thiết kế nghiên cứu</strong> (${studyAudit.totalIssues} lỗi chi tiết — bấm vào tên biến bên dưới để lọc ngay):</div>
          </div>
          <div class="audit-var-pills">${pillsHtml}</div>`;
      } else {
        auditBanner.classList.add('hidden');
        appState.tableErrorVarFilter = '';
      }
    }

    const qLower = appState.tableSearch.trim().toLowerCase();
    let filtered = records.filter(rec => {
      const q = stats.auditRecord(study, rec);
      const f = appState.tableQualityFilter;
      if (f === 'has_issues' && !q.hasIssues) return false;
      if (f === 'out_of_range' && q.rangeWarnings === 0) return false;
      if (f === 'date_issues' && q.dateIssues === 0) return false;
      if (f === 'required_missing' && q.missingRequired === 0) return false;
      if (f === 'invalid_option' && q.optionIssues === 0) return false;
      if (f === 'partial' && q.status !== 'partial') return false;
      if (f === 'complete' && q.status !== 'complete') return false;
      if (appState.tableErrorVarFilter && !q.issueByVar[appState.tableErrorVarFilter]) return false;

      if (appState.tableAuthorFilter !== 'all' && (rec.enteredBy || '') !== appState.tableAuthorFilter) return false;
      if (!qLower) return true;
      if (String(rec.recordCode || '').toLowerCase().includes(qLower)) return true;
      if (String(rec.enteredBy || '').toLowerCase().includes(qLower)) return true;
      return vars.some(v => stats.formatCellDisplay(v, rec.values ? rec.values[v.code] : '', 'both').toLowerCase().includes(qLower));
    });

    const col = appState.tableSortCol;
    const dir = appState.tableSortDir === 'asc' ? 1 : -1;
    filtered.sort((a, b) => {
      if (col === 'recordCode') return (a.recordCode || '').localeCompare(b.recordCode || '', 'vi', { numeric: true }) * dir;
      if (col === 'enteredBy') return (a.enteredBy || '').localeCompare(b.enteredBy || '', 'vi') * dir;
      const vObj = vars.find(v => v.code === col);
      const va = a.values ? a.values[col] : '';
      const vb = b.values ? b.values[col] : '';
      if (vObj && (vObj.type === 'number' || vObj.type === 'likert')) {
        const na = stats.toNumber(va);
        const nb = stats.toNumber(vb);
        if (!Number.isFinite(na) && !Number.isFinite(nb)) return 0;
        if (!Number.isFinite(na)) return 1;
        if (!Number.isFinite(nb)) return -1;
        return (na - nb) * dir;
      }
      return String(va || '').localeCompare(String(vb || ''), 'vi', { numeric: true }) * dir;
    });

    const validSelected = new Set([...appState.selectedRecordIds].filter(id => records.some(r => r.id === id)));
    appState.selectedRecordIds = validSelected;
    $('selectedCount').textContent = validSelected.size;
    $('btnDeleteSelected').classList.toggle('hidden', validSelected.size === 0);

    const wrapper = $('dataTableWrapper');
    if (!records.length) {
      wrapper.innerHTML = `
        <div class="empty-state">
          <h4>${isCloud() && !isAdmin() ? 'Bạn chưa nhập bản ghi nào trong nghiên cứu này' : 'Chưa có dữ liệu nào được nhập'}</h4>
          <p>Bạn có thể nhập thủ công hoặc tải lên file kết quả Excel/CSV để hệ thống tự chuyển đổi.</p>
          <div style="display:flex; justify-content:center; gap:10px; margin-top:12px; flex-wrap:wrap;">
            <button type="button" class="btn btn-primary" id="btnEmptyGoEntry">+ Nhập mẫu đầu tiên</button>
            <button type="button" class="btn btn-secondary" id="btnEmptyTableImport">&#8679; Nhập từ File kết quả (.xlsx / .csv)</button>
          </div>
        </div>`;
      const btn = $('btnEmptyGoEntry');
      if (btn) btn.addEventListener('click', () => { resetEntryForm(false); switchTab('entry'); });
      const impBtn = $('btnEmptyTableImport');
      if (impBtn) impBtn.addEventListener('click', openImportModal);
      $('dataTableFooter').textContent = '0 bản ghi';
      return;
    }

    const allChecked = filtered.length > 0 && filtered.every(r => validSelected.has(r.id));
    const sortArrow = (c) => appState.tableSortCol === c ? (appState.tableSortDir === 'asc' ? ' ▲' : ' ▼') : '';

    const thead = `
      <thead>
        <tr>
          <th class="sticky-col-left" style="width:36px;">
            <input type="checkbox" id="chkSelectAllRows" ${allChecked ? 'checked' : ''} aria-label="Chọn tất cả" />
          </th>
          <th class="sortable" data-sort="recordCode" style="min-width:105px;">
            Mã bản ghi${sortArrow('recordCode')}<span class="th-sub">Ma_Ban_Ghi</span>
          </th>
          <th class="sortable" data-sort="enteredBy" style="min-width:130px;">
            Người nhập${sortArrow('enteredBy')}<span class="th-sub">Nguoi_Nhap</span>
          </th>
          <th style="min-width:110px;">Trạng thái</th>
          ${vars.map(v => `
            <th class="sortable" data-sort="${esc(v.code)}" title="${esc(v.label)}">
              ${esc(v.label)}${sortArrow(v.code)}
              <span class="th-sub">${esc(v.code)}${v.unit ? ' (' + esc(v.unit) + ')' : ''}</span>
            </th>`).join('')}
          <th class="sticky-col-right" style="min-width:115px; text-align:right;">Thao tác</th>
        </tr>
      </thead>`;

    const statusMeta = {
      complete: { cls: 'q-complete', text: 'Đầy đủ' },
      partial: { cls: 'q-partial', text: 'Còn ô trống' },
      warning: { cls: 'q-warning', text: 'Cảnh báo ngưỡng' },
      incomplete: { cls: 'q-incomplete', text: 'Thiếu bắt buộc' }
    };

    const tbody = filtered.length ? `<tbody>` + filtered.map(rec => {
      const q = stats.auditRecord(study, rec);
      const st = statusMeta[q.status] || statusMeta.complete;
      const statusText = q.hasIssues ? `⚠ ${q.issueCount} lỗi` : st.text;
      const statusTitle = q.hasIssues ? q.issues.map(i => `• ${i.varCode}: ${i.message}`).join('\n') : st.text;
      const checked = validSelected.has(rec.id);

      const cells = vars.map(v => {
        const raw = rec.values ? rec.values[v.code] : undefined;
        const empty = stats.isEmptyValue(raw);
        const formatted = empty ? '—' : stats.formatCellDisplay(v, raw, appState.tableDisplayMode);
        const cellIssue = q.issueByVar[v.code];
        let cls = [];
        if (v.type === 'number') cls.push('num-cell');
        if (empty) cls.push('cell-missing');
        if (cellIssue) {
          cls.push(cellIssue.severity === 'error' ? 'cell-error' : 'cell-warn');
        }
        const tip = cellIssue ? `⚠ ${cellIssue.message} (Giá trị: ${formatted})` : formatted;
        return `<td class="${cls.join(' ')}" style="white-space:nowrap; max-width:220px; overflow:hidden; text-overflow:ellipsis;" title="${esc(tip)}">${esc(formatted)}</td>`;
      }).join('');

      return `
        <tr data-row-id="${esc(rec.id)}">
          <td class="sticky-col-left"><input type="checkbox" class="row-select-chk" data-rec-id="${esc(rec.id)}" ${checked ? 'checked' : ''} /></td>
          <td class="mono" style="font-weight:700; white-space:nowrap;">${esc(rec.recordCode)}</td>
          <td style="white-space:nowrap;">${esc(rec.enteredBy || '—')}</td>
          <td><span class="quality-badge ${st.cls}" title="${esc(statusTitle)}">${esc(statusText)}</span></td>
          ${cells}
          <td class="sticky-col-right" style="text-align:right; white-space:nowrap;">
            <button type="button" class="btn-icon" data-row-edit="${esc(rec.id)}" title="Chỉnh sửa">&#9998;</button>
            <button type="button" class="btn-icon" data-row-dup="${esc(rec.id)}" title="Nhân bản">&#10064;</button>
            <button type="button" class="btn-icon danger" data-row-del="${esc(rec.id)}" title="Xóa">&#128465;</button>
          </td>
        </tr>`;
    }).join('') + `</tbody>` : `<tbody><tr><td colspan="${vars.length + 5}" class="empty-state">Không tìm thấy bản ghi nào khớp với bộ lọc hiện tại.</td></tr></tbody>`;

    wrapper.innerHTML = `<table class="data-table">${thead}${tbody}</table>`;
    $('dataTableFooter').innerHTML = `
      <span>Hiển thị <strong>${filtered.length}</strong> / ${records.length} bản ghi</span>
      <span>Mẹo: Chuyển giữa <strong>Nhãn chữ</strong> và <strong>Mã số SPSS</strong> ở thanh công cụ phía trên.</span>`;
  }

  async function deleteRecordIds(ids) {
    const study = getActiveStudy();
    if (!study || !ids.length) return;
    try {
      if (isCloud()) {
        const res = await cloud.deleteCloudRecords({
          studyCode: appState.cloudSession.studyCode,
          pin: appState.cloudSession.pin,
          recordIds: ids,
          authorName: appState.cloudSession.authorName
        });
        const idSet = new Set(ids);
        study.records = study.records.filter(r => !idSet.has(r.id));
        appState.cloudTotalRecords = res.totalRecords;
        appState.cloudNextRecordCode = res.nextRecordCode;
        toast(`Đã xóa ${res.deletedCount} bản ghi trên Cloud.`, 'success');
      } else {
        const idSet = new Set(ids);
        study.records = study.records.filter(r => !idSet.has(r.id));
        persistLocal();
        toast(`Đã xóa ${ids.length} bản ghi.`, 'success');
      }
      ids.forEach(id => appState.selectedRecordIds.delete(id));
      renderTableView();
    } catch (err) {
      toast('Lỗi xóa bản ghi: ' + err.message, 'error');
    }
  }

  /* ==========================================================================
     VIEW 3: VARIABLE DESIGNER / CODEBOOK (ADMIN ONLY)
     ========================================================================== */
  function renderVariablesView() {
    renderShell();
    const study = getActiveStudy();
    if (!study) return;
    const vars = study.variables || [];

    $('currentVarCountLabel').textContent = vars.length;
    $('inputTargetVarCount').value = vars.length;

    const wrapper = $('variablesTableWrapper');
    if (!vars.length) {
      wrapper.innerHTML = `
        <div class="empty-state">
          <h4>Chưa có biến số nào</h4>
          <p>Nhập <strong>Tổng số biến</strong> ở thanh phía trên rồi bấm <strong>Áp dụng</strong>, hoặc tải lên file kết quả Excel/CSV để tự động sinh biến.</p>
        </div>`;
      return;
    }

    const rowsHtml = vars.map((v, idx) => {
      const tInfo = ResData.VARIABLE_TYPES[v.type] || { short: v.type, badge: 'text' };
      let detail = '';
      if (v.type === 'number') {
        const parts = [];
        if (v.unit) parts.push(`Đơn vị: ${v.unit}`);
        if (v.min !== undefined && v.min !== '' && v.min !== null) parts.push(`Min: ${v.min}`);
        if (v.max !== undefined && v.max !== '' && v.max !== null) parts.push(`Max: ${v.max}`);
        if (v.formula) parts.push(`Công thức: ${v.formula}`);
        detail = parts.join(' • ') || 'Số tự do';
      } else if (v.type === 'date') {
        const parts = [];
        if (v.minDate) parts.push(`Từ ${v.minDate}`);
        if (v.maxDate) parts.push(`Đến ${v.maxDate}`);
        if (v.noFutureDate) parts.push('Không quá hôm nay');
        detail = parts.join(' • ') || 'Ngày tự do';
      } else if (v.options && v.options.length) {
        detail = v.options.map(o => `${o.code}=${o.label}`).join('; ');
      } else {
        detail = v.helpText || '—';
      }

      return `
        <tr>
          <td class="mono muted" style="width:42px;">${idx + 1}</td>
          <td class="mono" style="font-weight:700; color:var(--primary);">${esc(v.code)}</td>
          <td>
            <div style="font-weight:600;">${esc(v.label)}</div>
            <div class="muted" style="font-size:11.5px;">${esc(v.section || 'Thông tin chung')}</div>
          </td>
          <td><span class="type-badge tb-${tInfo.badge}">${esc(tInfo.short)}</span></td>
          <td>${v.required ? '<span class="quality-badge q-incomplete">Bắt buộc</span>' : '<span class="muted">Tùy chọn</span>'}</td>
          <td><div class="code-preview-list">${esc(detail)}</div></td>
          <td style="text-align:right; white-space:nowrap;">
            <button type="button" class="btn-icon" data-var-up="${idx}" ${idx === 0 ? 'disabled' : ''} title="Di chuyển lên">&#8593;</button>
            <button type="button" class="btn-icon" data-var-down="${idx}" ${idx === vars.length - 1 ? 'disabled' : ''} title="Di chuyển xuống">&#8595;</button>
            <button type="button" class="btn-icon" data-var-edit="${esc(v.id)}" title="Chỉnh sửa">&#9998;</button>
            <button type="button" class="btn-icon danger" data-var-del="${esc(v.id)}" title="Xóa biến">&#128465;</button>
          </td>
        </tr>`;
    }).join('');

    wrapper.innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>#</th>
            <th>Mã biến (SPSS)</th>
            <th>Nhãn biến &amp; Phân nhóm</th>
            <th>Loại biến</th>
            <th>Yêu cầu</th>
            <th>Mã hóa giá trị / Ngưỡng hợp lệ</th>
            <th style="text-align:right;">Thao tác</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>`;
  }

  async function applyTargetVariableCount() {
    const study = getActiveStudy();
    if (!study) return;
    const target = parseInt($('inputTargetVarCount').value, 10);
    if (!Number.isFinite(target) || target < 0 || target > 2000) {
      toast('Tổng số biến cần nằm trong khoảng 0 đến 2000.', 'error');
      return;
    }

    const current = (study.variables || []).length;
    if (target === current) {
      toast(`Nghiên cứu đang có đúng ${current} biến.`, 'success');
      return;
    }

    let nextVars;
    if (target > current) {
      const toAdd = generatePlaceholderVariables(target - current, study.variables);
      nextVars = [...(study.variables || []), ...toAdd];
    } else {
      const diff = current - target;
      if (!confirm(`Giảm từ ${current} xuống ${target} biến sẽ xóa ${diff} biến cuối cùng trong bảng. Tiếp tục?`)) return;
      nextVars = (study.variables || []).slice(0, target);
    }

    $('btnApplyVarCount').disabled = true;
    try {
      await syncStudyVariablesToBackend(nextVars);
      renderVariablesView();
      toast(`Đã cập nhật tổng số biến thành ${target} biến.`, 'success');
    } catch (err) {
      toast('Lỗi cập nhật số biến: ' + err.message, 'error');
    } finally {
      $('btnApplyVarCount').disabled = false;
    }
  }

  async function syncStudyVariablesToBackend(newVariables, renameFrom, renameTo) {
    const study = getActiveStudy();
    if (isCloud()) {
      const res = await cloud.updateCloudStudy({
        studyCode: appState.cloudSession.studyCode,
        adminPin: appState.cloudSession.pin,
        variables: newVariables,
        renameVarFrom: renameFrom,
        renameVarTo: renameTo
      });
      study.variables = res.study.variables;
      if (renameFrom && renameTo && renameFrom !== renameTo) {
        (study.records || []).forEach(rec => {
          if (rec.values && renameFrom in rec.values) {
            rec.values[renameTo] = rec.values[renameFrom];
            delete rec.values[renameFrom];
          }
        });
      }
    } else {
      study.variables = newVariables;
      if (renameFrom && renameTo && renameFrom !== renameTo) {
        (study.records || []).forEach(rec => {
          if (rec.values && renameFrom in rec.values) {
            rec.values[renameTo] = rec.values[renameFrom];
            delete rec.values[renameFrom];
          }
        });
      }
      persistLocal();
    }
  }

  function openVariableModal(varId) {
    const study = getActiveStudy();
    const v = varId ? (study.variables || []).find(item => item.id === varId) : null;
    appState.editingVarId = v ? v.id : null;
    appState.varCodeManuallyEdited = !!v;

    $('varModalTitle').textContent = v ? `Chỉnh sửa biến: ${v.code}` : 'Thêm biến số mới';
    $('varLabel').value = v ? v.label : '';
    $('varCode').value = v ? v.code : '';
    $('varType').value = v ? v.type : 'number';
    $('varSection').value = v ? (v.section || '') : (study.variables.length ? study.variables[study.variables.length - 1].section || 'Thông tin chung' : 'Thông tin nghiên cứu');
    $('varUnit').value = v ? (v.unit || '') : '';
    $('varMin').value = (v && v.min !== undefined && v.min !== null) ? v.min : '';
    $('varMax').value = (v && v.max !== undefined && v.max !== null) ? v.max : '';
    $('varDecimals').value = (v && v.decimals !== undefined) ? v.decimals : 2;
    $('varFormula').value = v ? (v.formula || '') : '';
    $('varMinDate').value = v ? (v.minDate || '') : '';
    $('varMaxDate').value = v ? (v.maxDate || '') : '';
    $('varNoFutureDate').checked = v ? !!v.noFutureDate : true;
    $('varHelp').value = v ? (v.helpText || '') : '';
    $('varRequired').checked = v ? !!v.required : false;

    const opts = v && v.options && v.options.length
      ? v.options
      : [{ code: '1', label: 'Lựa chọn 1' }, { code: '2', label: 'Lựa chọn 2' }];
    renderOptionEditorRows(opts);
    toggleVariableTypePanels();
    openModal('variableModalBackdrop');
    setTimeout(() => $('varLabel').focus(), 40);
  }

  function toggleVariableTypePanels() {
    const t = $('varType').value;
    const isNum = t === 'number';
    const isDate = t === 'date';
    const hasOpts = t === 'single' || t === 'likert' || t === 'multi' || t === 'boolean';
    $('varNumberSettings').classList.toggle('hidden', !isNum);
    $('varDateSettings').classList.toggle('hidden', !isDate);
    $('varOptionsSettings').classList.toggle('hidden', !hasOpts);

    if (t === 'boolean' && !appState.editingVarId) {
      renderOptionEditorRows([{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }]);
    } else if (t === 'likert' && !appState.editingVarId && $('varOptionsList').children.length <= 2) {
      renderOptionEditorRows([
        { code: '1', label: 'Rất không đồng ý' },
        { code: '2', label: 'Không đồng ý' },
        { code: '3', label: 'Trung lập' },
        { code: '4', label: 'Đồng ý' },
        { code: '5', label: 'Rất đồng ý' }
      ]);
    }
  }

  function renderOptionEditorRows(options) {
    $('varOptionsList').innerHTML = options.map(opt => `
      <div class="option-editor-row">
        <input type="text" class="input-control mono opt-code-input" value="${esc(opt.code)}" placeholder="Mã (1)" />
        <input type="text" class="input-control opt-label-input" value="${esc(opt.label)}" placeholder="Nhãn hiển thị" />
        <button type="button" class="btn-icon danger btn-remove-opt" title="Xóa lựa chọn" ${options.length <= 1 ? 'disabled' : ''}>&times;</button>
      </div>`).join('');
  }

  async function saveVariableFromModal(e) {
    e.preventDefault();
    const study = getActiveStudy();
    const label = $('varLabel').value.trim();
    const code = ResData.slugifyVarCode($('varCode').value.trim() || label);
    const type = $('varType').value;

    if (!label) { toast('Vui lòng nhập Nhãn biến.', 'error'); return; }
    const dup = (study.variables || []).find(v => v.code.toLowerCase() === code.toLowerCase() && v.id !== appState.editingVarId);
    if (dup) { toast(`Mã biến "${code}" đã tồn tại. Vui lòng chọn mã khác.`, 'error'); $('varCode').focus(); return; }

    const varData = {
      id: appState.editingVarId || ResData.uid('v'),
      code, label, type,
      section: $('varSection').value.trim() || 'Thông tin chung',
      required: $('varRequired').checked,
      helpText: $('varHelp').value.trim()
    };

    if (type === 'number') {
      varData.unit = $('varUnit').value.trim();
      varData.min = $('varMin').value !== '' ? Number($('varMin').value) : '';
      varData.max = $('varMax').value !== '' ? Number($('varMax').value) : '';
      varData.decimals = $('varDecimals').value !== '' ? parseInt($('varDecimals').value, 10) : 2;
      varData.formula = $('varFormula').value.trim();
    } else if (type === 'date') {
      varData.minDate = $('varMinDate').value || '';
      varData.maxDate = $('varMaxDate').value || '';
      varData.noFutureDate = $('varNoFutureDate').checked;
    } else if (type === 'single' || type === 'likert' || type === 'multi' || type === 'boolean') {
      const rows = Array.from($('varOptionsList').querySelectorAll('.option-editor-row'));
      const opts = rows.map(row => ({
        code: row.querySelector('.opt-code-input').value.trim(),
        label: row.querySelector('.opt-label-input').value.trim()
      })).filter(o => o.code !== '' || o.label !== '');
      if (!opts.length) { toast('Vui lòng thêm ít nhất 1 lựa chọn mã hóa.', 'error'); return; }
      varData.options = opts.map((o, idx) => ({ code: o.code || String(idx + 1), label: o.label || ('Mức ' + (o.code || idx + 1)) }));
    }

    const nextVars = study.variables.map(v => ({ ...v }));
    let renameFrom = null, renameTo = null;
    if (appState.editingVarId) {
      const idx = nextVars.findIndex(v => v.id === appState.editingVarId);
      if (idx !== -1) {
        if (nextVars[idx].code !== varData.code) { renameFrom = nextVars[idx].code; renameTo = varData.code; }
        nextVars[idx] = varData;
      }
    } else nextVars.push(varData);

    $('btnSaveVariable').disabled = true;
    try {
      await syncStudyVariablesToBackend(nextVars, renameFrom, renameTo);
      closeModal('variableModalBackdrop');
      renderVariablesView();
      toast(appState.editingVarId ? `Đã cập nhật biến ${varData.code}.` : `Đã thêm biến mới ${varData.code}.`, 'success');
    } catch (err) {
      toast('Lỗi lưu biến: ' + err.message, 'error');
    } finally {
      $('btnSaveVariable').disabled = false;
    }
  }

  /* ==========================================================================
     VIEW 4: DESCRIPTIVE STATISTICS & VIEW 5: EXPORT EXCEL
     ========================================================================== */
  function renderStatsView() {
    renderShell();
    const study = getActiveStudy();
    if (!study) return;
    const summary = stats.computeStudySummary(study);
    const audit = stats.auditStudy(study);
    const targetN = Number(study.targetSampleSize) || 0;
    const samplePct = targetN > 0 ? Math.min(100, Math.round((summary.recordCount / targetN) * 100)) : 0;

    $('statsKpiGrid').innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Tiến độ cỡ mẫu (N)</div>
        <div class="kpi-value">${summary.recordCount}${targetN > 0 ? ` <span style="font-size:16px; font-weight:600; color:var(--text-muted);">/ ${targetN}</span>` : ''}</div>
        ${targetN > 0
          ? `<div class="progress-track" style="margin-top:8px; height:7px;"><div class="progress-fill" style="width:${samplePct}%"></div></div><div class="kpi-sub">Đạt ${samplePct}% cỡ mẫu mục tiêu</div>`
          : `<div class="kpi-sub">Chưa đặt cỡ mẫu mục tiêu (cài trong Thiết lập)</div>`}
      </div>
      <div class="kpi-card"><div class="kpi-label">Tỷ lệ hoàn thiện dữ liệu</div><div class="kpi-value" style="color:var(--primary);">${summary.completionRate}%</div><div class="kpi-sub">Trên tổng số ${summary.recordCount * summary.variableCount} ô dữ liệu</div></div>
      <div class="kpi-card"><div class="kpi-label">Tổng số biến số</div><div class="kpi-value">${summary.variableCount}</div><div class="kpi-sub">${summary.numericSummaries.length} định lượng/thang điểm • ${summary.categoricalSummaries.length} định tính</div></div>
      <div class="kpi-card"><div class="kpi-label">Mẫu sai thiết kế / Cần sửa</div><div class="kpi-value" style="color:${audit.recordsWithIssues > 0 ? 'var(--warning)' : 'var(--success)'};">${audit.recordsWithIssues}</div><div class="kpi-sub">${audit.totalIssues} lỗi chi tiết trên ${audit.variableSummaries.length} biến</div></div>`;

    // Render Data Quality Audit Card
    $('statsAuditCountBadge').textContent = audit.totalIssues > 0
      ? `${audit.recordsWithIssues} mẫu • ${audit.totalIssues} lỗi`
      : 'Hợp lệ 100%';
    const auditContent = $('statsAuditContent');
    if (audit.totalIssues === 0) {
      auditContent.innerHTML = `<div class="audit-clean-box">&#10004; Tất cả ${summary.recordCount} bản ghi đều hợp lệ 100% theo quy tắc thiết kế nghiên cứu (ngưỡng Min–Max, khoảng ngày tháng, mã hóa và trường bắt buộc).</div>`;
    } else {
      const varPills = audit.variableSummaries.map(vs =>
        `<button type="button" class="audit-pill" data-stats-jump-var="${esc(vs.varCode)}">${esc(vs.varCode)} (${esc(vs.varLabel)}): ${vs.count} lỗi</button>`
      ).join('');
      const detailRows = [];
      audit.recordAudits.forEach(({ record, audit: recAudit }) => {
        recAudit.issues.forEach(iss => {
          const valStr = Array.isArray(iss.rawValue) ? iss.rawValue.join(';') : (iss.rawValue !== undefined && iss.rawValue !== null && iss.rawValue !== '' ? String(iss.rawValue) : '(Trống)');
          detailRows.push(`
            <tr>
              <td class="mono" style="font-weight:700;">${esc(record.recordCode)}</td>
              <td>${esc(record.enteredBy || '—')}</td>
              <td><code style="font-weight:700;">${esc(iss.varCode)}</code> <span class="muted">${esc(iss.varLabel)}</span></td>
              <td class="mono">${esc(valStr)}</td>
              <td><span class="quality-badge ${iss.severity === 'error' ? 'q-incomplete' : 'q-warning'}">${esc(iss.message)}</span></td>
              <td style="text-align:right;"><button type="button" class="btn btn-xs btn-secondary" data-audit-edit="${esc(record.id)}">Sửa ngay</button></td>
            </tr>`);
        });
      });

      auditContent.innerHTML = `
        <div style="padding:12px 18px; border-bottom:1px solid var(--border); background:#fffbeb;">
          <div style="font-size:12.5px; font-weight:600; color:#92400e; margin-bottom:7px;">Các biến đang phát sinh lỗi (bấm để lọc trực tiếp trên Bảng dữ liệu):</div>
          <div class="audit-var-pills">${varPills}</div>
        </div>
        <div class="table-wrapper" style="max-height:300px;">
          <table class="data-table">
            <thead><tr><th>Mã mẫu</th><th>Người nhập</th><th>Biến bị lỗi</th><th>Giá trị đã nhập</th><th>Chi tiết sai lệch</th><th style="text-align:right;">Xử lý</th></tr></thead>
            <tbody>${detailRows.join('')}</tbody>
          </table>
        </div>`;
    }

    const numWrap = $('numericStatsWrapper');
    if (!summary.numericSummaries.length) {
      numWrap.innerHTML = `<div class="empty-state">Không có biến định lượng hoặc thang điểm nào trong nghiên cứu này.</div>`;
    } else {
      numWrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>Biến số</th><th class="num-cell" style="text-align:right;">N hợp lệ</th><th class="num-cell" style="text-align:right;">Thiếu</th><th class="num-cell" style="text-align:right;">Mean</th><th class="num-cell" style="text-align:right;">SD</th><th class="num-cell" style="text-align:right;">Median</th><th class="num-cell" style="text-align:right;">Q1 – Q3</th><th class="num-cell" style="text-align:right;">Min – Max</th></tr></thead>
          <tbody>
            ${summary.numericSummaries.map(item => {
              const s = item.stats;
              return `<tr>
                <td><strong>${esc(item.variable.label)}</strong><span class="th-sub">${esc(item.variable.code)}${item.variable.unit ? ' (' + esc(item.variable.unit) + ')' : ''}</span></td>
                <td class="num-cell">${s.n}</td><td class="num-cell ${s.missing > 0 ? 'muted' : ''}">${s.missing}</td>
                <td class="num-cell" style="font-weight:700; color:var(--primary);">${stats.fmtNum(s.mean, 2)}</td>
                <td class="num-cell">${stats.fmtNum(s.sd, 2)}</td><td class="num-cell">${stats.fmtNum(s.median, 2)}</td>
                <td class="num-cell">${s.q1 !== null ? `${stats.fmtNum(s.q1, 2)} – ${stats.fmtNum(s.q3, 2)}` : '—'}</td>
                <td class="num-cell">${s.min !== null ? `${s.min} – ${s.max}` : '—'}</td>
              </tr>`;
            }).join('')}
          </tbody>
        </table>`;
    }

    const catGrid = $('categoricalStatsGrid');
    if (!summary.categoricalSummaries.length) {
      catGrid.innerHTML = `<div class="muted">Không có biến định tính nào trong nghiên cứu này.</div>`;
    } else {
      catGrid.innerHTML = summary.categoricalSummaries.map(item => {
        const st = item.stats;
        const bars = st.items.map(opt => `
          <div class="freq-row">
            <div class="freq-row-head"><span><code>${esc(opt.code)}</code> ${esc(opt.label)}</span><strong>${opt.count} <span class="muted">(${opt.pct.toFixed(1)}%)</span></strong></div>
            <div class="freq-bar-track"><div class="freq-bar-fill" style="width:${Math.min(100, opt.pct).toFixed(1)}%"></div></div>
          </div>`).join('');
        return `<div class="cat-stat-box"><div class="cat-stat-title">${esc(item.variable.label)}</div><div class="cat-stat-meta"><code>${esc(item.variable.code)}</code> • Hợp lệ: ${st.validN} • Khuyết: ${st.missing}</div>${bars}</div>`;
      }).join('');
    }
  }

  function getExportOptionsFromUI() {
    const formatRadio = document.querySelector('input[name="exportFormat"]:checked');
    return {
      filename: $('exportFilename').value.trim(),
      formatMode: formatRadio ? formatRadio.value : 'both',
      includeCodebook: $('optIncludeCodebook').checked,
      includeStats: $('optIncludeStats').checked,
      includeAudit: $('optIncludeAudit') ? $('optIncludeAudit').checked : true,
      expandMultiChoice: $('optExpandMulti').checked,
      includeMetadata: $('optIncludeMeta').checked,
      missingValue: $('optMissingValue').value
    };
  }

  function renderExportView() {
    renderShell();
    const study = getActiveStudy();
    if (!study) return;
    const codePrefix = study.code ? ResData.slugifyVarCode(study.code) + '_' : '';
    const defaultName = `${codePrefix}${ResData.slugifyVarCode(study.name)}_${new Date().toISOString().slice(0, 10)}`;
    if (!$('exportFilename').dataset.studyKey || $('exportFilename').dataset.studyKey !== (study.id || study.code)) {
      $('exportFilename').value = defaultName;
      $('exportFilename').dataset.studyKey = study.id || study.code;
    }
    renderExportPreview();
  }

  function renderExportPreview() {
    const study = getActiveStudy();
    if (!study) return;
    const opts = getExportOptionsFromUI();
    const sheets = exporter.buildExportSheets(study, opts);
    if (appState.previewSheetIdx >= sheets.length) appState.previewSheetIdx = 0;

    $('previewSheetCount').textContent = `${sheets.length} sheet`;
    $('previewSheetTabs').innerHTML = sheets.map((sh, i) => `
      <button type="button" class="sheet-tab-btn${i === appState.previewSheetIdx ? ' active' : ''}" data-preview-sheet="${i}">${esc(sh.name)}</button>`).join('');

    const activeSheet = sheets[appState.previewSheetIdx];
    const maxPreviewRows = 25;
    const rows = activeSheet.rows.slice(0, maxPreviewRows);
    const htmlRows = rows.map(row => {
      if (row.length === 0) return `<tr><td colspan="12" style="height:12px; background:var(--surface-subtle);"></td></tr>`;
      return `<tr>` + row.map(cell => {
        const isObj = cell && typeof cell === 'object' && 'v' in cell;
        const val = isObj ? cell.v : cell;
        const st = isObj ? cell.s : 0;
        if (st === 1) return `<th style="background:#15803d; color:#fff; font-weight:700; white-space:nowrap;">${esc(val)}</th>`;
        if (st === 5) return `<td style="background:#e0f2fe; color:#0369a1; font-weight:700;">${esc(val)}</td>`;
        const isNum = typeof val === 'number';
        return `<td class="${isNum ? 'num-cell' : ''}" style="${st === 6 || st === 7 ? 'font-weight:600;' : ''}">${esc(val)}</td>`;
      }).join('') + `</tr>`;
    }).join('');

    $('previewTableWrapper').innerHTML = `<table class="data-table"><tbody>${htmlRows}</tbody></table>`;
    $('previewFooterNote').textContent =
      `Sheet "${activeSheet.name}": ${activeSheet.rows.length} dòng × ${(activeSheet.rows[0] || []).length} cột` +
      (activeSheet.rows.length > maxPreviewRows ? ` (đang xem trước ${maxPreviewRows} dòng đầu tiên).` : ' (hiển thị toàn bộ).');
  }

  function triggerExcelExport(customOpts) {
    const study = getActiveStudy();
    if (!study) return;
    const opts = customOpts || getExportOptionsFromUI();
    const res = exporter.exportToExcel(study, opts);
    const kb = Math.max(1, Math.round(res.sizeBytes / 1024));
    toast(`Đã xuất file ${res.filename} (${res.sheetCount} sheets, ${kb} KB)!`, 'success');
  }

  /* ==========================================================================
     EDIT STUDY SETTINGS MODAL
     ========================================================================== */
  function openEditStudyModal() {
    const study = getActiveStudy();
    if (!study || !isAdmin()) return;
    $('editStudyName').value = study.name || '';
    $('editStudyCode').value = study.code || '';
    $('editStudyPrefix').value = study.idPrefix || 'NC';
    $('editStudyTargetN').value = Number(study.targetSampleSize) || 0;
    $('editStudyDesc').value = study.description || '';
    $('editNewEntryPin').value = '';
    $('editNewAdminPin').value = '';

    const reqPin = study.requirePin !== false;
    $('editRequirePinChk').checked = reqPin;
    $('editPinInputsRow').classList.toggle('hidden', !reqPin);
    $('btnDeleteStudy').disabled = !isCloud() && appState.localData.studies.length <= 1;
    openModal('editStudyModalBackdrop');
  }

  /* ==========================================================================
     EVENT WIRING
     ========================================================================== */
  function bindEvents() {
    document.querySelectorAll('.nav-item').forEach(btn => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });
    $('btnMobileMenu').addEventListener('click', () => $('sidebar').classList.toggle('open'));

    // Study Switcher
    $('studySelect').addEventListener('change', async (e) => {
      if (isCloud()) {
        const idx = parseInt(e.target.value, 10);
        const saved = cloud.loadSavedCloudStudies();
        const target = saved[idx];
        if (!target) return;
        try {
          await connectToCloudStudy({ studyCode: target.code, pin: target.pin, authorName: target.authorName });
        } catch (err) {
          toast('Không thể mở nghiên cứu này: ' + err.message, 'error');
          openCloudGate('join', target.code);
        }
      } else {
        appState.localData.activeStudyId = e.target.value;
        appState.selectedRecordIds.clear();
        persistLocal();
        resetEntryForm(false);
        switchTab(appState.activeTab);
        toast(`Đã chuyển sang nghiên cứu: ${getActiveStudy().name}`, 'success');
      }
    });

    // "+ Tạo / Mở" button: if in Local mode, opens directly on Create tab with Local selected!
    $('btnOpenGate').addEventListener('click', () => openCloudGate(isCloud() ? 'create' : 'create', '', isCloud() ? 'cloud' : 'local'));
    $('btnSwitchAccount').addEventListener('click', () => openCloudGate('join'));
    $('btnShareStudy').addEventListener('click', () => openShareModal(null));
    $('btnTopShare').addEventListener('click', () => openShareModal(null));
    $('btnEditStudy').addEventListener('click', openEditStudyModal);
    $('sidebarSampleGoalBox').addEventListener('click', () => { if (isAdmin()) openEditStudyModal(); });
    $('btnSyncCloud').addEventListener('click', () => syncActiveCloudStudy(true));

    // AI Settings modal triggers
    ['btnOpenAiSettings', 'btnCrfConfigAi', 'btnImportConfigAi'].forEach(id => {
      const el = $(id);
      if (el) el.addEventListener('click', openAiSettingsModal);
    });

    $('chkCrfUseAi').addEventListener('change', (e) => {
      if (e.target.checked && !aiParser.isReady()) {
        e.target.checked = false;
        openAiSettingsModal();
        toast('Hãy nhập Gemini API Key miễn phí để bật chế độ đọc bằng AI.', 'warning');
      }
    });
    $('chkImportUseAi').addEventListener('change', (e) => {
      if (e.target.checked && !aiParser.isReady()) {
        e.target.checked = false;
        openAiSettingsModal();
        toast('Hãy nhập Gemini API Key miễn phí để bật chế độ đọc bằng AI.', 'warning');
      }
    });

    document.querySelectorAll('input[name="aiProviderMode"]').forEach(r => r.addEventListener('change', updateAiProviderUi));

    $('btnTestAiKey').addEventListener('click', async () => {
      const provider = (document.querySelector('input[name="aiProviderMode"]:checked') || {}).value || 'shared';
      const key = $('aiApiKeyInput').value.trim();
      const model = $('aiModelSelect').value;
      const box = $('aiTestResultBox');
      if (provider === 'personal' && !key) {
        box.style.color = 'var(--danger)';
        box.textContent = '✕ Vui lòng dán Gemini API Key cá nhân trước.';
        return;
      }
      $('btnTestAiKey').disabled = true;
      box.style.color = 'var(--sky-dark)';
      box.textContent = provider === 'shared'
        ? 'Đang kiểm tra kết nối AI dùng chung qua Supabase Edge Function...'
        : 'Đang kiểm tra kết nối trực tiếp tới Google Gemini...';
      try {
        await aiParser.testConnection({ provider, apiKey: key, model, authContext: getAiAuthContext() });
        box.style.color = 'var(--success)';
        box.textContent = `✓ Kết nối thành công với ${model}! Bấm "Lưu cấu hình AI" để sử dụng.`;
        refreshAiIndicators();
      } catch (err) {
        box.style.color = 'var(--danger)';
        box.textContent = '✕ ' + err.message;
      } finally {
        $('btnTestAiKey').disabled = false;
      }
    });

    $('btnClearAiKey').addEventListener('click', () => {
      aiParser.saveConfig({ provider: 'shared', apiKey: '', model: 'gemini-3.5-flash-lite', enabled: true });
      $('aiApiKeyInput').value = '';
      refreshAiIndicators();
      closeModal('aiSettingsBackdrop');
      toast('Đã xóa API Key cá nhân và chuyển về chế độ AI Dùng chung.', 'success');
    });

    $('aiSettingsForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const provider = (document.querySelector('input[name="aiProviderMode"]:checked') || {}).value || 'shared';
      const key = $('aiApiKeyInput').value.trim();
      const model = $('aiModelSelect').value;
      aiParser.saveConfig({ provider, apiKey: key, model, enabled: true });
      refreshAiIndicators();
      closeModal('aiSettingsBackdrop');
      toast(`Đã lưu cấu hình AI (${provider === 'shared' ? 'Dùng chung Supabase' : 'Key cá nhân'} — ${model})!`, 'success');
    });

    // Open Smart Importer buttons (everywhere!)
    ['btnTopImportFile', 'btnSideImportFile', 'btnTableImportFile', 'btnVarsImportFile', 'btnExportOpenImporter'].forEach(id => {
      const el = $(id);
      if (el) el.addEventListener('click', openImportModal);
    });

    $('btnTopNewRecord').addEventListener('click', () => { resetEntryForm(false); switchTab('entry'); });
    $('btnTopExport').addEventListener('click', () => switchTab('export'));
    $('btnSidebarQuickExport').addEventListener('click', () => {
      triggerExcelExport({ formatMode: 'both', includeCodebook: true, includeStats: true, expandMultiChoice: true, includeMetadata: true, missingValue: 'blank' });
    });
    $('btnStatsExportExcel').addEventListener('click', () => switchTab('export'));

    /* ----- Study Portal (Join / Create Cloud or Local) ----- */
    document.querySelectorAll('.gate-tab[data-gate-tab]').forEach(btn => {
      btn.addEventListener('click', () => setGateTab(btn.dataset.gateTab));
    });
    document.querySelectorAll('input[name="createStorageMode"]').forEach(r => r.addEventListener('change', updateCreateFormVisibility));
    document.querySelectorAll('input[name="createRequirePin"]').forEach(r => r.addEventListener('change', updateCreateFormVisibility));

    $('savedCloudStudiesList').addEventListener('click', async (e) => {
      const rmBtn = e.target.closest('[data-remove-saved]');
      if (rmBtn) {
        e.stopPropagation();
        const idx = parseInt(rmBtn.dataset.removeSaved, 10);
        const saved = cloud.loadSavedCloudStudies();
        if (saved[idx]) { cloud.removeCloudStudyShortcut(saved[idx].code, saved[idx].role); openCloudGate('join'); }
        return;
      }
      const itemEl = e.target.closest('[data-saved-idx]');
      if (!itemEl) return;
      const saved = cloud.loadSavedCloudStudies();
      const target = saved[parseInt(itemEl.dataset.savedIdx, 10)];
      if (!target) return;
      try {
        await connectToCloudStudy({ studyCode: target.code, pin: target.pin, authorName: target.authorName });
        closeModal('cloudGateBackdrop');
      } catch (err) { toast(err.message, 'error'); }
    });

    $('btnFillDemoAdmin').addEventListener('click', () => {
      $('joinStudyCode').value = 'NC-THA-2026';
      $('joinAuthorName').value = 'TS. Nguyễn Minh Anh';
      $('joinStudyPin').value = 'ADMIN2026';
    });
    $('btnFillDemoCollab').addEventListener('click', () => {
      $('joinStudyCode').value = 'NC-THA-2026';
      $('joinAuthorName').value = 'BS. Trần Lan';
      $('joinStudyPin').value = 'NHAP2026';
    });

    $('joinStudyForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const studyCode = $('joinStudyCode').value.trim();
      const authorName = $('joinAuthorName').value.trim();
      const pin = $('joinStudyPin').value.trim();
      if (!studyCode || !authorName) {
        toast('Vui lòng nhập Mã nghiên cứu và Họ tên của bạn.', 'error');
        return;
      }
      $('btnJoinSubmit').disabled = true;
      $('btnJoinSubmit').textContent = 'Đang mở...';
      try {
        await connectToCloudStudy({ studyCode, pin, authorName });
        closeModal('cloudGateBackdrop');
      } catch (err) {
        toast(err.message, 'error');
      } finally {
        $('btnJoinSubmit').disabled = false;
        $('btnJoinSubmit').textContent = 'Mở nghiên cứu';
      }
    });

    $('btnSwitchToLocalMode').addEventListener('click', () => {
      appState.mode = 'local';
      appState.localData = storage.loadState();
      closeModal('cloudGateBackdrop');
      resetEntryForm(false);
      renderShell();
      switchTab('entry');
      toast('Đã chuyển sang chế độ Cục bộ (Offline trên máy này).', 'success');
    });

    $('newStudyName').addEventListener('input', (e) => {
      if (!$('newStudyCode').dataset.touched) {
        const slug = ResData.slugifyVarCode(e.target.value).replace(/_/g, '-').toUpperCase().slice(0, 20);
        $('newStudyCode').value = slug ? `${slug}-${new Date().getFullYear()}` : '';
      }
    });
    $('newStudyCode').addEventListener('input', () => { $('newStudyCode').dataset.touched = '1'; });

    $('createStudyForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const storageMode = (document.querySelector('input[name="createStorageMode"]:checked') || {}).value || 'cloud';
      const name = $('newStudyName').value.trim();
      const code = $('newStudyCode').value.trim();
      const idPrefix = $('newStudyPrefix').value.trim() || 'NC';
      const targetSampleSize = Math.max(0, parseInt($('newStudyTargetN').value || '0', 10) || 0);
      const description = $('newStudyDesc').value.trim();
      const varCount = Math.max(0, Math.min(2000, parseInt($('newStudyVarCount').value || '0', 10) || 0));
      const initialVars = generatePlaceholderVariables(varCount, []);

      if (storageMode === 'local') {
        if (!appState.localData) appState.localData = storage.loadState();
        const now = new Date().toISOString();
        const newLocal = {
          id: ResData.uid('study'),
          name,
          code: code || ('NC-' + new Date().getFullYear()),
          description,
          idPrefix,
          targetSampleSize,
          createdAt: now,
          updatedAt: now,
          variables: initialVars,
          records: []
        };
        appState.mode = 'local';
        appState.localData.studies.push(newLocal);
        appState.localData.activeStudyId = newLocal.id;
        persistLocal();
        closeModal('cloudGateBackdrop');
        $('createStudyForm').reset();
        $('newStudyVarCount').value = 5;
        delete $('newStudyCode').dataset.touched;
        resetEntryForm(false);
        renderShell();
        switchTab(varCount > 0 ? 'variables' : 'entry');
        toast(`Đã tạo nghiên cứu cục bộ "${newLocal.name}" (${varCount} biến)!`, 'success');
        return;
      }

      // Create new CLOUD study (Open or Password-protected)
      const creatorName = $('newStudyCreator').value.trim();
      const requirePin = ((document.querySelector('input[name="createRequirePin"]:checked') || {}).value === 'true');
      const adminPin = requirePin ? $('newAdminPin').value.trim() : '';
      const entryPin = requirePin ? $('newEntryPin').value.trim() : '';

      if (requirePin && adminPin === entryPin) {
        toast('Mã Quản trị và Mã Cộng tác viên phải khác nhau.', 'error');
        return;
      }

      $('btnCreateStudySubmit').disabled = true;
      $('btnCreateStudySubmit').textContent = 'Đang khởi tạo trên Supabase...';
      try {
        const created = await cloud.createCloudStudy({
          name, code, description, idPrefix,
          variables: initialVars,
          requirePin,
          adminPin,
          entryPin,
          creatorName,
          initialRecords: [],
          targetSampleSize
        });

        await connectToCloudStudy({
          studyCode: created.study.code,
          pin: adminPin,
          authorName: creatorName,
          silent: true
        });
        closeModal('cloudGateBackdrop');
        $('createStudyForm').reset();
        $('newStudyVarCount').value = 5;
        delete $('newStudyCode').dataset.touched;
        switchTab(varCount > 0 ? 'variables' : 'entry');
        toast(`Đã tạo nghiên cứu Cloud "${created.study.name}" (${varCount} biến)!`, 'success');
        openShareModal(requirePin ? { adminPin, entryPin } : null);
      } catch (err) {
        toast('Lỗi tạo nghiên cứu: ' + err.message, 'error');
      } finally {
        $('btnCreateStudySubmit').disabled = false;
        updateCreateFormVisibility();
      }
    });

    /* ----- Smart Importer Modal Events ----- */
    document.querySelectorAll('.gate-tab[data-import-tab]').forEach(btn => {
      btn.addEventListener('click', () => setImportTab(btn.dataset.importTab));
    });

    const dropzone = $('importDropzone');
    const fileInput = $('importFileInput');
    $('btnPickImportFile').addEventListener('click', (e) => { e.stopPropagation(); fileInput.click(); });
    dropzone.addEventListener('click', () => fileInput.click());
    dropzone.addEventListener('dragover', (e) => { e.preventDefault(); dropzone.classList.add('drag-over'); });
    dropzone.addEventListener('dragleave', () => dropzone.classList.remove('drag-over'));
    dropzone.addEventListener('drop', async (e) => {
      e.preventDefault();
      dropzone.classList.remove('drag-over');
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) await handleImportFileSelected(file);
    });
    fileInput.addEventListener('change', async (e) => {
      const file = e.target.files[0];
      if (file) await handleImportFileSelected(file);
      e.target.value = '';
    });

    async function handleImportFileSelected(file) {
      const titleEl = $('importDropzoneTitle');
      const prevTitle = titleEl ? titleEl.textContent : '';
      const useAi = $('chkImportUseAi') && $('chkImportUseAi').checked && aiParser.isReady();
      const isImage = /\.(jpg|jpeg|png|webp)$/i.test(file.name || '');

      if (isImage && !useAi) {
        toast('Để đọc ảnh chụp phiếu kết quả, hãy bật "Dùng AI Gemini" và nhập API Key miễn phí.', 'warning');
        openAiSettingsModal();
        return;
      }

      if (titleEl) {
        titleEl.textContent = useAi
          ? `✨ AI Gemini đang đọc & đối chiếu "${file.name}" vào bộ biến...`
          : `Đang đọc & trích xuất dữ liệu từ "${file.name}"...`;
      }
      try {
        const parsed = useAi
          ? await aiParser.extractRecordsWithAI({ file, study: getActiveStudy(), authContext: getAiAuthContext() })
          : await importer.parseUploadedFile(file);
        loadParsedImportData(parsed);
        toast(
          useAi
            ? `✨ AI Gemini đã trích xuất ${parsed.sheets[0].matrix.length - 1} bản ghi từ "${file.name}"!`
            : `Đã đọc file "${file.name}" (${parsed.sheets[0].matrix.length - 1} dòng, ${parsed.sheets.length} bảng).`,
          'success'
        );
      } catch (err) {
        if (err && err.extractedRawText) {
          $('importPasteTextarea').value = err.extractedRawText;
          setImportTab('paste');
          toast(err.message, 'warning');
        } else {
          toast('Lỗi đọc file: ' + err.message, 'error');
        }
      } finally {
        if (titleEl) titleEl.textContent = prevTitle;
      }
    }

    $('btnImportEditRawText').addEventListener('click', () => {
      if (appState.importParsed && appState.importParsed.rawText) {
        $('importPasteTextarea').value = appState.importParsed.rawText;
        setImportTab('paste');
        toast('Đã đưa văn bản trích xuất sang tab Dán bảng để bạn chỉnh sửa nhanh.', 'success');
      }
    });

    $('btnParsePastedData').addEventListener('click', async () => {
      const txt = $('importPasteTextarea').value.trim();
      if (!txt) { toast('Vui lòng dán dữ liệu kết quả trước.', 'error'); return; }
      const useAi = $('chkImportUseAi') && $('chkImportUseAi').checked && aiParser.isReady();
      const btn = $('btnParsePastedData');
      btn.disabled = true;
      btn.textContent = useAi ? '✨ AI Gemini đang đọc...' : 'Đang phân tích...';
      try {
        const parsed = useAi
          ? await aiParser.extractRecordsWithAI({ rawText: txt, study: getActiveStudy(), authContext: getAiAuthContext() })
          : importer.parsePastedText(txt);
        loadParsedImportData(parsed);
        toast(`Đã phân tích ${parsed.sheets[0].matrix.length - 1} dòng dữ liệu.`, 'success');
      } catch (err) {
        toast(err.message, 'error');
      } finally {
        btn.disabled = false;
        btn.textContent = 'Phân tích & Chuyển đổi dữ liệu';
      }
    });

    $('importSheetSelect').addEventListener('change', (e) => {
      appState.importSheetIdx = parseInt(e.target.value, 10) || 0;
      analyzeSelectedImportSheet();
    });

    $('btnImportAutoCreateAll').addEventListener('click', () => {
      appState.importColConfigs.forEach(cfg => {
        if (cfg.targetAction === 'skip') cfg.targetAction = 'create';
      });
      renderImportMappingTable();
      renderImportConvertedPreview();
    });

    $('btnImportMatchOnly').addEventListener('click', () => {
      appState.importColConfigs.forEach(cfg => {
        if (cfg.targetAction === 'create') cfg.targetAction = 'skip';
      });
      renderImportMappingTable();
      renderImportConvertedPreview();
    });

    $('importMappingBody').addEventListener('change', (e) => {
      const idx = parseInt(e.target.dataset.colIdx, 10);
      if (!Number.isFinite(idx)) return;
      if (e.target.classList.contains('import-action-sel')) {
        appState.importColConfigs[idx].targetAction = e.target.value;
        renderImportMappingTable();
        renderImportConvertedPreview();
      } else if (e.target.classList.contains('import-type-sel')) {
        appState.importColConfigs[idx].inferredType = e.target.value;
        renderImportConvertedPreview();
      }
    });

    $('btnConfirmImport').addEventListener('click', executeSmartImport);

    /* ----- Share Modal Events ----- */
    $('btnCopyShareCode').addEventListener('click', () => copyText($('shareCodeInput').value, 'Đã sao chép Mã nghiên cứu.'));
    $('btnCopyShareUrl').addEventListener('click', () => copyText($('shareUrlInput').value, 'Đã sao chép đường dẫn nghiên cứu.'));
    $('btnCopyInviteMessage').addEventListener('click', () => {
      const study = getActiveStudy();
      const url = $('shareUrlInput').value;
      const isOpen = study.requirePin === false;
      const lines = [
        `Mời bạn tham gia nhập dữ liệu nghiên cứu: "${study.name}"`,
        `• Link nhập liệu: ${url}`,
        `• Mã nghiên cứu: ${study.code}`
      ];
      if (isOpen) {
        lines.push('• Mật khẩu: Không cần mật khẩu (Truy cập mở — chỉ cần điền Họ tên là nhập được ngay).');
      } else {
        const pinNote = appState.lastCreatedPins && !$('shareNewPinsBox').classList.contains('hidden')
          ? appState.lastCreatedPins.entryPin
          : '<Nhập Mã Cộng tác viên của nghiên cứu>';
        lines.push(`• Mã Cộng tác viên: ${pinNote}`);
      }
      copyText(lines.join('\n'), 'Đã sao chép lời mời gửi Zalo/Email!');
    });

    /* ----- Data Entry Form Events ----- */
    const entryContainer = $('entrySectionsContainer');
    entryContainer.addEventListener('input', (e) => {
      const varCode = e.target.dataset.var;
      if (!varCode) return;
      appState.draftValues[varCode] = e.target.value;
      const v = (getActiveStudy().variables || []).find(item => item.code === varCode);
      if (v) checkLiveSingleValidation(v);
      recomputeFormulas(varCode);
      updateEntryProgress();
    });

    entryContainer.addEventListener('change', (e) => {
      if (e.target.type === 'radio' && e.target.dataset.var) {
        const varCode = e.target.dataset.var;
        appState.draftValues[varCode] = e.target.value;
        const group = e.target.closest('.choice-pills');
        if (group) group.querySelectorAll('.choice-pill').forEach(p => p.classList.toggle('selected', p.querySelector('input').checked));
        const v = (getActiveStudy().variables || []).find(item => item.code === varCode);
        if (v) checkLiveSingleValidation(v);
        updateEntryProgress();
      }
      if (e.target.type === 'checkbox' && e.target.dataset.multiVar) {
        const varCode = e.target.dataset.multiVar;
        const group = e.target.closest('.multi-choices');
        appState.draftValues[varCode] = Array.from(group.querySelectorAll('input:checked')).map(i => i.value);
        e.target.closest('.multi-chip').classList.toggle('selected', e.target.checked);
        updateEntryProgress();
      }
    });

    entryContainer.addEventListener('click', (e) => {
      const likertBtn = e.target.closest('[data-likert-var]');
      if (likertBtn) {
        const varCode = likertBtn.dataset.likertVar;
        const val = likertBtn.dataset.val;
        appState.draftValues[varCode] = appState.draftValues[varCode] === val ? '' : val;
        likertBtn.closest('.likert-scale').querySelectorAll('.likert-btn').forEach(b => b.classList.toggle('selected', b.dataset.val === appState.draftValues[varCode]));
        const v = (getActiveStudy().variables || []).find(item => item.code === varCode);
        if (v) checkLiveSingleValidation(v);
        updateEntryProgress();
        return;
      }
      const todayBtn = e.target.closest('[data-set-today]');
      if (todayBtn) {
        const varCode = todayBtn.dataset.setToday;
        const today = new Date().toISOString().slice(0, 10);
        appState.draftValues[varCode] = today;
        const inp = $('fld_' + varCode);
        if (inp) inp.value = today;
        updateEntryProgress();
      }
    });

    $('entryForm').addEventListener('submit', (e) => { e.preventDefault(); saveCurrentEntry(false); });
    $('btnSaveAndTable').addEventListener('click', () => saveCurrentEntry(true));
    $('btnClearForm').addEventListener('click', () => { resetEntryForm(false); toast('Đã xóa trắng biểu mẫu.', 'success'); });
    $('btnCancelEdit').addEventListener('click', () => { resetEntryForm(false); toast('Đã hủy chỉnh sửa.', 'success'); });

    document.addEventListener('keydown', (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && appState.activeTab === 'entry') {
        if (document.querySelectorAll('.modal-backdrop:not(.hidden)').length === 0) {
          e.preventDefault();
          saveCurrentEntry(false);
        }
      }
      if (e.key === 'Escape') {
        document.querySelectorAll('.modal-backdrop:not(.hidden)').forEach(m => {
          if (m.id === 'cloudGateBackdrop' && !getActiveStudy()) return;
          m.classList.add('hidden');
        });
      }
    });

    $('recentRecordsList').addEventListener('click', (e) => {
      const editBtn = e.target.closest('[data-recent-edit]');
      if (editBtn) { loadRecordForEditing(editBtn.dataset.recentEdit); return; }
      const dupBtn = e.target.closest('[data-recent-dup]');
      if (dupBtn) duplicateRecord(dupBtn.dataset.recentDup);
    });

    /* ----- Data Table Events ----- */
    $('tableSearch').addEventListener('input', (e) => { appState.tableSearch = e.target.value; renderTableView(); });
    $('tableQualityFilter').addEventListener('change', (e) => {
      appState.tableQualityFilter = e.target.value;
      if (e.target.value === 'all') appState.tableErrorVarFilter = '';
      renderTableView();
    });
    $('tableAuditBanner').addEventListener('click', (e) => {
      const varPill = e.target.closest('[data-audit-var]');
      if (varPill) {
        const vc = varPill.dataset.auditVar;
        appState.tableErrorVarFilter = appState.tableErrorVarFilter === vc ? '' : vc;
        appState.tableQualityFilter = appState.tableErrorVarFilter ? 'has_issues' : 'all';
        $('tableQualityFilter').value = appState.tableQualityFilter;
        renderTableView();
        return;
      }
      const filtBtn = e.target.closest('[data-audit-filter]');
      if (filtBtn) {
        const action = filtBtn.dataset.auditFilter;
        appState.tableErrorVarFilter = '';
        appState.tableQualityFilter = action === 'all_issues' ? 'has_issues' : 'all';
        $('tableQualityFilter').value = appState.tableQualityFilter;
        renderTableView();
      }
    });
    $('statsAuditContent').addEventListener('click', (e) => {
      const jumpBtn = e.target.closest('[data-stats-jump-var]');
      if (jumpBtn) {
        appState.tableErrorVarFilter = jumpBtn.dataset.statsJumpVar;
        appState.tableQualityFilter = 'has_issues';
        $('tableQualityFilter').value = 'has_issues';
        switchTab('table');
        return;
      }
      const editBtn = e.target.closest('[data-audit-edit]');
      if (editBtn) loadRecordForEditing(editBtn.dataset.auditEdit);
    });
    $('tableAuthorFilter').addEventListener('change', (e) => { appState.tableAuthorFilter = e.target.value; renderTableView(); });
    $('displayModeControl').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      appState.tableDisplayMode = btn.dataset.mode;
      $('displayModeControl').querySelectorAll('.seg-btn').forEach(b => b.classList.toggle('active', b === btn));
      renderTableView();
    });
    $('btnDeleteSelected').addEventListener('click', () => {
      const ids = Array.from(appState.selectedRecordIds);
      if (!ids.length) return;
      if (!confirm(`Bạn có chắc muốn xóa ${ids.length} bản ghi đã chọn?`)) return;
      deleteRecordIds(ids);
    });

    $('dataTableWrapper').addEventListener('click', (e) => {
      const th = e.target.closest('th.sortable');
      if (th) {
        const col = th.dataset.sort;
        if (appState.tableSortCol === col) appState.tableSortDir = appState.tableSortDir === 'asc' ? 'desc' : 'asc';
        else { appState.tableSortCol = col; appState.tableSortDir = 'asc'; }
        renderTableView();
        return;
      }
      const editBtn = e.target.closest('[data-row-edit]');
      if (editBtn) { loadRecordForEditing(editBtn.dataset.rowEdit); return; }
      const dupBtn = e.target.closest('[data-row-dup]');
      if (dupBtn) { duplicateRecord(dupBtn.dataset.rowDup); return; }
      const delBtn = e.target.closest('[data-row-del]');
      if (delBtn) {
        const recId = delBtn.dataset.rowDel;
        const rec = (getActiveStudy().records || []).find(r => r.id === recId);
        if (!rec) return;
        if (!confirm(`Xóa bản ghi "${rec.recordCode}"?`)) return;
        deleteRecordIds([recId]);
      }
    });

    $('dataTableWrapper').addEventListener('change', (e) => {
      if (e.target.id === 'chkSelectAllRows') {
        const checked = e.target.checked;
        document.querySelectorAll('.row-select-chk').forEach(chk => {
          if (checked) appState.selectedRecordIds.add(chk.dataset.recId);
          else appState.selectedRecordIds.delete(chk.dataset.recId);
        });
        renderTableView();
      } else if (e.target.classList.contains('row-select-chk')) {
        const id = e.target.dataset.recId;
        if (e.target.checked) appState.selectedRecordIds.add(id);
        else appState.selectedRecordIds.delete(id);
        $('selectedCount').textContent = appState.selectedRecordIds.size;
        $('btnDeleteSelected').classList.toggle('hidden', appState.selectedRecordIds.size === 0);
      }
    });

    /* ----- Variable Designer & Total Variable Count Events ----- */
    $('btnAddVariable').addEventListener('click', () => openVariableModal(null));
    $('btnApplyVarCount').addEventListener('click', applyTargetVariableCount);
    $('btnVarsFromCrf').addEventListener('click', openCrfModal);

    /* ----- CRF Variable Generator Modal Events ----- */
    document.querySelectorAll('.gate-tab[data-crf-tab]').forEach(btn => {
      btn.addEventListener('click', () => setCrfTab(btn.dataset.crfTab));
    });
    const crfDropzone = $('crfDropzone');
    const crfFileInput = $('crfFileInput');
    $('btnPickCrfFile').addEventListener('click', (e) => { e.stopPropagation(); crfFileInput.click(); });
    crfDropzone.addEventListener('click', () => crfFileInput.click());
    crfDropzone.addEventListener('dragover', (e) => { e.preventDefault(); crfDropzone.classList.add('drag-over'); });
    crfDropzone.addEventListener('dragleave', () => crfDropzone.classList.remove('drag-over'));
    crfDropzone.addEventListener('drop', async (e) => {
      e.preventDefault();
      crfDropzone.classList.remove('drag-over');
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) await handleCrfFileSelected(file);
    });
    crfFileInput.addEventListener('change', async (e) => {
      const file = e.target.files[0];
      if (file) await handleCrfFileSelected(file);
      e.target.value = '';
    });

    async function handleCrfFileSelected(file) {
      const titleEl = $('crfDropzoneTitle');
      const prevTitle = titleEl ? titleEl.textContent : '';
      const useAi = $('chkCrfUseAi') && $('chkCrfUseAi').checked && aiParser.isReady();
      const isImage = /\.(jpg|jpeg|png|webp)$/i.test(file.name || '');

      if (isImage && !useAi) {
        toast('Để đọc ảnh chụp bệnh án/phiếu giấy, hãy bật "Dùng AI Gemini" và nhập API Key miễn phí.', 'warning');
        openAiSettingsModal();
        return;
      }

      if (titleEl) {
        titleEl.textContent = useAi
          ? `✨ AI Gemini đang đọc hiểu cấu trúc Bệnh án "${file.name}" (khoảng 5–15 giây)...`
          : `Đang đọc & phân tích Bệnh án "${file.name}"...`;
      }
      try {
        const result = useAi
          ? await aiParser.extractVariablesWithAI({ file, authContext: getAiAuthContext() })
          : await crfParser.parseCrfFile(file);
        loadCrfExtractionResult(result);
        if (result.variables.length) {
          toast(
            useAi
              ? `✨ AI Gemini đã trích xuất ${result.variables.length} biến số từ "${file.name}"!`
              : `Đã nhận diện ${result.variables.length} biến số từ "${file.name}"!`,
            'success'
          );
        }
      } catch (err) {
        toast('Lỗi đọc file: ' + err.message, 'error');
      } finally {
        if (titleEl) titleEl.textContent = prevTitle;
      }
    }

    $('btnParseCrfText').addEventListener('click', async () => {
      const text = $('crfPasteTextarea').value.trim();
      if (!text) { toast('Vui lòng dán nội dung Bệnh án / Phiếu thu thập trước.', 'error'); return; }
      const useAi = $('chkCrfUseAi') && $('chkCrfUseAi').checked && aiParser.isReady();
      const btn = $('btnParseCrfText');
      btn.disabled = true;
      btn.textContent = useAi ? '✨ AI Gemini đang phân tích...' : 'Đang phân tích...';
      try {
        const result = useAi
          ? await aiParser.extractVariablesWithAI({ rawText: text, authContext: getAiAuthContext() })
          : crfParser.parseCrfText(text);
        loadCrfExtractionResult(result);
        if (result.variables.length) toast(`Đã nhận diện ${result.variables.length} biến số!`, 'success');
      } catch (err) {
        toast('Lỗi phân tích: ' + err.message, 'error');
      } finally {
        btn.disabled = false;
        btn.textContent = 'Phân tích & Sinh bảng biến';
      }
    });

    $('btnCrfEditRaw').addEventListener('click', () => {
      if (appState.crfRawText) {
        $('crfPasteTextarea').value = appState.crfRawText;
        setCrfTab('paste');
      }
    });

    $('chkCrfSelectAll').addEventListener('change', (e) => {
      const checked = e.target.checked;
      appState.crfExtractedVars.forEach(v => (v.selected = checked));
      renderCrfVarsTable();
    });

    $('crfVarsBody').addEventListener('input', (e) => {
      const idx = parseInt(e.target.dataset.crfIdx, 10);
      if (!Number.isFinite(idx) || !appState.crfExtractedVars[idx]) return;
      const v = appState.crfExtractedVars[idx];
      if (e.target.classList.contains('crf-inp-section')) v.section = e.target.value;
      else if (e.target.classList.contains('crf-inp-label')) v.label = e.target.value;
      else if (e.target.classList.contains('crf-inp-code')) v.code = e.target.value;
      else if (e.target.classList.contains('crf-inp-detail')) parseInlineDetailToVar(v, e.target.value);
    });

    $('crfVarsBody').addEventListener('change', (e) => {
      const idx = parseInt(e.target.dataset.crfIdx, 10);
      if (!Number.isFinite(idx) || !appState.crfExtractedVars[idx]) return;
      const v = appState.crfExtractedVars[idx];
      if (e.target.classList.contains('crf-row-chk')) {
        v.selected = e.target.checked;
        renderCrfVarsTable();
      } else if (e.target.classList.contains('crf-inp-type')) {
        v.type = e.target.value;
        if (v.type === 'boolean' && (!v.options || v.options.length !== 2)) {
          v.options = [{ code: '0', label: 'Không' }, { code: '1', label: 'Có' }];
        } else if (v.type === 'likert' && (!v.options || v.options.length < 3)) {
          v.options = [
            { code: '1', label: 'Rất không đồng ý' }, { code: '2', label: 'Không đồng ý' },
            { code: '3', label: 'Trung lập' }, { code: '4', label: 'Đồng ý' }, { code: '5', label: 'Rất đồng ý' }
          ];
        } else if ((v.type === 'single' || v.type === 'multi') && (!v.options || !v.options.length)) {
          v.options = [{ code: '1', label: 'Lựa chọn 1' }, { code: '2', label: 'Lựa chọn 2' }];
        }
        renderCrfVarsTable();
      }
    });

    $('btnConfirmCrfVars').addEventListener('click', applyCrfVariablesToStudy);

    $('variablesTableWrapper').addEventListener('click', async (e) => {
      const study = getActiveStudy();
      const upBtn = e.target.closest('[data-var-up]');
      if (upBtn) {
        const idx = parseInt(upBtn.dataset.varUp, 10);
        if (idx > 0) {
          const nextVars = study.variables.slice();
          const tmp = nextVars[idx - 1]; nextVars[idx - 1] = nextVars[idx]; nextVars[idx] = tmp;
          try { await syncStudyVariablesToBackend(nextVars); renderVariablesView(); } catch (err) { toast(err.message, 'error'); }
        }
        return;
      }
      const downBtn = e.target.closest('[data-var-down]');
      if (downBtn) {
        const idx = parseInt(downBtn.dataset.varDown, 10);
        if (idx < study.variables.length - 1) {
          const nextVars = study.variables.slice();
          const tmp = nextVars[idx + 1]; nextVars[idx + 1] = nextVars[idx]; nextVars[idx] = tmp;
          try { await syncStudyVariablesToBackend(nextVars); renderVariablesView(); } catch (err) { toast(err.message, 'error'); }
        }
        return;
      }
      const editBtn = e.target.closest('[data-var-edit]');
      if (editBtn) { openVariableModal(editBtn.dataset.varEdit); return; }
      const delBtn = e.target.closest('[data-var-del]');
      if (delBtn) {
        const vid = delBtn.dataset.varDel;
        const v = study.variables.find(item => item.id === vid);
        if (!v) return;
        if (!confirm(`Xóa biến "${v.label} (${v.code})"?`)) return;
        const nextVars = study.variables.filter(item => item.id !== vid);
        try { await syncStudyVariablesToBackend(nextVars); renderVariablesView(); toast(`Đã xóa biến ${v.code}.`, 'success'); }
        catch (err) { toast(err.message, 'error'); }
      }
    });

    $('varLabel').addEventListener('input', (e) => { if (!appState.varCodeManuallyEdited) $('varCode').value = ResData.slugifyVarCode(e.target.value); });
    $('varCode').addEventListener('input', () => { appState.varCodeManuallyEdited = true; });
    $('varType').addEventListener('change', toggleVariableTypePanels);
    $('variableForm').addEventListener('submit', saveVariableFromModal);

    $('btnAddOptionRow').addEventListener('click', () => {
      const list = $('varOptionsList');
      const nextCode = list.children.length + 1;
      const row = document.createElement('div');
      row.className = 'option-editor-row';
      row.innerHTML = `<input type="text" class="input-control mono opt-code-input" value="${nextCode}" placeholder="Mã" /><input type="text" class="input-control opt-label-input" value="" placeholder="Nhãn hiển thị" /><button type="button" class="btn-icon danger btn-remove-opt" title="Xóa lựa chọn">&times;</button>`;
      list.appendChild(row);
      list.querySelectorAll('.btn-remove-opt').forEach(b => (b.disabled = list.children.length <= 1));
      row.querySelector('.opt-label-input').focus();
    });
    $('varOptionsList').addEventListener('click', (e) => {
      const rmBtn = e.target.closest('.btn-remove-opt');
      if (!rmBtn) return;
      const list = $('varOptionsList');
      if (list.children.length <= 1) return;
      rmBtn.closest('.option-editor-row').remove();
      list.querySelectorAll('.btn-remove-opt').forEach(b => (b.disabled = list.children.length <= 1));
    });
    $('btnPresetLikert5').addEventListener('click', () => renderOptionEditorRows([
      { code: '1', label: 'Rất không đồng ý' }, { code: '2', label: 'Không đồng ý' }, { code: '3', label: 'Trung lập' }, { code: '4', label: 'Đồng ý' }, { code: '5', label: 'Rất đồng ý' }
    ]));
    $('btnPresetLikert7').addEventListener('click', () => renderOptionEditorRows([
      { code: '1', label: 'Hoàn toàn không đồng ý' }, { code: '2', label: 'Không đồng ý' }, { code: '3', label: 'Hơi không đồng ý' }, { code: '4', label: 'Trung lập' }, { code: '5', label: 'Hơi đồng ý' }, { code: '6', label: 'Đồng ý' }, { code: '7', label: 'Hoàn toàn đồng ý' }
    ]));

    /* ----- Export & Backup Events ----- */
    ['exportFormatRadios', 'optIncludeCodebook', 'optIncludeStats', 'optIncludeAudit', 'optExpandMulti', 'optIncludeMeta', 'optMissingValue'].forEach(id => {
      const el = $(id);
      if (el) el.addEventListener('change', renderExportPreview);
    });
    $('previewSheetTabs').addEventListener('click', (e) => {
      const btn = e.target.closest('[data-preview-sheet]');
      if (!btn) return;
      appState.previewSheetIdx = parseInt(btn.dataset.previewSheet, 10);
      renderExportPreview();
    });
    $('btnDownloadXlsx').addEventListener('click', () => triggerExcelExport());
    $('btnDownloadCsvCoded').addEventListener('click', () => { toast(`Đã xuất file ${exporter.exportToCSV(getActiveStudy(), 'coded', getExportOptionsFromUI())}`, 'success'); });
    $('btnDownloadCsvLabeled').addEventListener('click', () => { toast(`Đã xuất file ${exporter.exportToCSV(getActiveStudy(), 'labeled', getExportOptionsFromUI())}`, 'success'); });
    $('btnBackupJson').addEventListener('click', () => { storage.exportProjectJSON(getActiveStudy()); toast('Đã tải xuống file sao lưu dự án (.json).', 'success'); });
    $('btnRestoreJson').addEventListener('click', () => $('fileRestoreJson').click());
    $('fileRestoreJson').addEventListener('change', (e) => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        try {
          const parsed = JSON.parse(reader.result);
          const importedStudy = parsed.study || parsed;
          if (!importedStudy || !Array.isArray(importedStudy.variables)) throw new Error('File JSON không hợp lệ.');
          importedStudy.id = ResData.uid('study');
          importedStudy.name = (importedStudy.name || 'Nghiên cứu khôi phục') + ' (Khôi phục)';
          appState.localData.studies.push(importedStudy);
          appState.localData.activeStudyId = importedStudy.id;
          persistLocal();
          resetEntryForm(false);
          switchTab('table');
          toast(`Đã khôi phục "${importedStudy.name}".`, 'success');
        } catch (err) { toast('Lỗi đọc JSON: ' + err.message, 'error'); }
        e.target.value = '';
      };
      reader.readAsText(file, 'utf-8');
    });

    /* ----- Edit Study Settings Events ----- */
    $('editRequirePinChk').addEventListener('change', (e) => {
      $('editPinInputsRow').classList.toggle('hidden', !e.target.checked);
    });

    $('editStudyForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const study = getActiveStudy();
      const name = $('editStudyName').value.trim() || study.name;
      const idPrefix = $('editStudyPrefix').value.trim() || 'NC';
      const targetSampleSize = Math.max(0, parseInt($('editStudyTargetN').value || '0', 10) || 0);
      const description = $('editStudyDesc').value.trim();

      $('btnSaveStudySettings').disabled = true;
      try {
        if (isCloud()) {
          const requirePin = $('editRequirePinChk').checked;
          const newEntryPin = requirePin ? ($('editNewEntryPin').value.trim() || null) : null;
          const newAdminPin = requirePin ? ($('editNewAdminPin').value.trim() || null) : null;
          const res = await cloud.updateCloudStudy({
            studyCode: appState.cloudSession.studyCode,
            adminPin: appState.cloudSession.pin,
            name, description, idPrefix,
            targetSampleSize,
            requirePin,
            newEntryPin,
            newAdminPin
          });
          study.name = res.study.name;
          study.description = res.study.description;
          study.idPrefix = res.study.idPrefix;
          study.targetSampleSize = res.study.targetSampleSize;
          study.requirePin = res.study.requirePin;
          if (!requirePin) {
            appState.cloudSession.pin = '';
            appState.cloudSession.requirePin = false;
            cloud.saveActiveSession(appState.cloudSession);
          } else if (newAdminPin) {
            appState.cloudSession.pin = newAdminPin;
            appState.cloudSession.requirePin = true;
            cloud.saveActiveSession(appState.cloudSession);
          }
          cloud.saveCloudStudyShortcut({
            code: study.code, name: study.name, role: 'admin',
            authorName: appState.cloudSession.authorName, pin: appState.cloudSession.pin
          });
        } else {
          study.name = name;
          study.idPrefix = idPrefix;
          study.targetSampleSize = targetSampleSize;
          study.description = description;
          persistLocal();
        }
        closeModal('editStudyModalBackdrop');
        renderShell();
        if (appState.activeTab === 'stats') renderStatsView();
        toast('Đã cập nhật thiết lập nghiên cứu.', 'success');
      } catch (err) {
        toast('Lỗi cập nhật: ' + err.message, 'error');
      } finally {
        $('btnSaveStudySettings').disabled = false;
      }
    });

    $('btnDeleteStudy').addEventListener('click', async () => {
      const study = getActiveStudy();
      if (!study) return;
      if (!confirm(`Xóa vĩnh viễn nghiên cứu "${study.name}" (${study.code}) cùng toàn bộ dữ liệu?`)) return;
      try {
        if (isCloud()) {
          await cloud.deleteCloudStudy({ studyCode: appState.cloudSession.studyCode, adminPin: appState.cloudSession.pin });
          cloud.removeCloudStudyShortcut(study.code);
          cloud.saveActiveSession(null);
          appState.cloudSession = null;
          appState.cloudStudy = null;
          closeModal('editStudyModalBackdrop');
          renderShell();
          toast('Đã xóa nghiên cứu trên Cloud.', 'success');
          openCloudGate('join');
        } else {
          if (appState.localData.studies.length <= 1) return;
          appState.localData.studies = appState.localData.studies.filter(s => s.id !== study.id);
          appState.localData.activeStudyId = appState.localData.studies[0].id;
          persistLocal();
          closeModal('editStudyModalBackdrop');
          resetEntryForm(false);
          switchTab('entry');
          toast('Đã xóa nghiên cứu cục bộ.', 'success');
        }
      } catch (err) {
        toast('Lỗi xóa nghiên cứu: ' + err.message, 'error');
      }
    });

    document.querySelectorAll('[data-close]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (btn.dataset.close === 'cloudGateBackdrop' && !getActiveStudy()) return;
        closeModal(btn.dataset.close);
      });
    });
    document.querySelectorAll('.modal-backdrop').forEach(backdrop => {
      backdrop.addEventListener('click', (e) => {
        if (e.target === backdrop) {
          if (backdrop.id === 'cloudGateBackdrop' && !getActiveStudy()) return;
          backdrop.classList.add('hidden');
        }
      });
    });
  }

  /* ---------- Bootstrap ---------- */
  async function init() {
    bindEvents();
    refreshAiIndicators();
    aiParser.checkSharedServerStatus().then(() => refreshAiIndicators());
    const urlCode = cloud.getStudyCodeFromUrl();
    const savedSession = cloud.loadActiveSession();

    if (urlCode && (!savedSession || savedSession.studyCode.toLowerCase() !== urlCode.toLowerCase())) {
      renderShell();
      openCloudGate('join', urlCode);
      return;
    }

    if (savedSession && savedSession.studyCode) {
      try {
        await connectToCloudStudy({
          studyCode: savedSession.studyCode,
          pin: savedSession.pin || '',
          authorName: savedSession.authorName || 'Người dùng',
          silent: true
        });
        return;
      } catch (_) {}
    }

    renderShell();
    openCloudGate('join', urlCode || 'NC-THA-2026');
  }

  document.addEventListener('DOMContentLoaded', init);
})(window);
