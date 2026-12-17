/* ==========================================================================
   ResData Studio — Supabase Cloud RPC Client & Multi-Study Session Manager
   Uses Supabase Publishable Key + PIN-verified Postgres RPCs (zero service_role)
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});

  const SUPABASE_URL = 'https://lonszmhkwtewkuhsiulq.supabase.co';
  const SUPABASE_PUBLISHABLE_KEY = 'sb_publishable_feV9dFBZuN01pXpSnYOr_w_j8eBiTHR';
  const SAVED_STUDIES_KEY = 'resdata_cloud_saved_studies_v1';
  const ACTIVE_SESSION_KEY = 'resdata_cloud_active_session_v1';

  async function callRpc(fnName, params) {
    const url = `${SUPABASE_URL}/rest/v1/rpc/${fnName}`;
    let res;
    try {
      res = await fetch(url, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'apikey': SUPABASE_PUBLISHABLE_KEY,
          'Authorization': 'Bearer ' + SUPABASE_PUBLISHABLE_KEY
        },
        body: JSON.stringify(params || {})
      });
    } catch (netErr) {
      throw new Error('Không thể kết nối máy chủ Supabase. Vui lòng kiểm tra kết nối mạng.');
    }

    const text = await res.text();
    let payload = null;
    try {
      payload = text ? JSON.parse(text) : null;
    } catch (_) {
      payload = { message: text };
    }

    if (!res.ok) {
      const msg = (payload && (payload.message || payload.details || payload.hint)) ||
        `Lỗi máy chủ (${res.status})`;
      throw new Error(msg);
    }
    return payload;
  }

  /* ---------- Saved Cloud Study Shortcuts (per browser) ---------- */
  function loadSavedCloudStudies() {
    try {
      const raw = global.localStorage.getItem(SAVED_STUDIES_KEY);
      const parsed = raw ? JSON.parse(raw) : [];
      return Array.isArray(parsed) ? parsed : [];
    } catch (_) {
      return [];
    }
  }

  function saveCloudStudyShortcut(entry) {
    // entry: { code, name, role, authorName, pin }
    const list = loadSavedCloudStudies().filter(
      item => !(item.code.toLowerCase() === entry.code.toLowerCase() && item.role === entry.role)
    );
    list.unshift({
      code: entry.code,
      name: entry.name,
      role: entry.role,
      authorName: entry.authorName,
      pin: entry.pin,
      lastOpened: new Date().toISOString()
    });
    try {
      global.localStorage.setItem(SAVED_STUDIES_KEY, JSON.stringify(list.slice(0, 20)));
    } catch (_) {}
  }

  function removeCloudStudyShortcut(code, role) {
    const list = loadSavedCloudStudies().filter(
      item => !(item.code.toLowerCase() === code.toLowerCase() && (!role || item.role === role))
    );
    try {
      global.localStorage.setItem(SAVED_STUDIES_KEY, JSON.stringify(list));
    } catch (_) {}
  }

  function saveActiveSession(session) {
    try {
      if (!session) global.localStorage.removeItem(ACTIVE_SESSION_KEY);
      else global.localStorage.setItem(ACTIVE_SESSION_KEY, JSON.stringify(session));
    } catch (_) {}
  }

  function loadActiveSession() {
    try {
      const raw = global.localStorage.getItem(ACTIVE_SESSION_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (_) {
      return null;
    }
  }

  function getStudyCodeFromUrl() {
    try {
      const params = new URLSearchParams(global.location.search);
      return (params.get('study') || '').trim();
    } catch (_) {
      return '';
    }
  }

  const PUBLIC_APP_URL = 'https://drtranquy.github.io/resdata-studio/';

  function buildShareUrl(studyCode) {
    try {
      const isLocal = /127\.0\.0\.1|localhost|^file:/i.test(global.location.href);
      const base = isLocal ? PUBLIC_APP_URL : (global.location.origin + global.location.pathname);
      const url = new URL(base);
      url.searchParams.set('study', studyCode);
      return url.toString();
    } catch (_) {
      return `${PUBLIC_APP_URL}?study=${encodeURIComponent(studyCode)}`;
    }
  }

  /* ---------- High-Level Cloud Operations ---------- */
  async function createCloudStudy({
    name, code, description, idPrefix, variables, requirePin, adminPin, entryPin, creatorName, initialRecords, targetSampleSize
  }) {
    return callRpc('rpc_create_study', {
      p_name: name,
      p_code: code,
      p_description: description || '',
      p_id_prefix: idPrefix || 'NC',
      p_variables: variables || [],
      p_require_pin: requirePin !== false,
      p_admin_pin: adminPin || '',
      p_entry_pin: entryPin || '',
      p_creator_name: creatorName || '',
      p_initial_records: initialRecords || [],
      p_target_sample_size: Number.isFinite(Number(targetSampleSize)) ? Math.max(0, parseInt(targetSampleSize, 10)) : 0
    });
  }

  async function openCloudStudy({ studyCode, pin, authorName }) {
    return callRpc('rpc_open_study', {
      p_study_code: studyCode,
      p_pin: pin,
      p_author_name: authorName || ''
    });
  }

  async function upsertCloudRecord({ studyCode, pin, recordId, recordCode, values, authorName }) {
    return callRpc('rpc_upsert_record', {
      p_study_code: studyCode,
      p_pin: pin,
      p_record_id: recordId || null,
      p_record_code: recordCode || '',
      p_values: values || {},
      p_author_name: authorName || 'Ẩn danh'
    });
  }

  async function deleteCloudRecords({ studyCode, pin, recordIds, authorName }) {
    return callRpc('rpc_delete_records', {
      p_study_code: studyCode,
      p_pin: pin,
      p_record_ids: recordIds || [],
      p_author_name: authorName || ''
    });
  }

  async function bulkImportCloudRecords({ studyCode, pin, records, authorName }) {
    return callRpc('rpc_bulk_import_records', {
      p_study_code: studyCode,
      p_pin: pin,
      p_records: records || [],
      p_author_name: authorName || 'Ẩn danh'
    });
  }

  async function updateCloudStudy({
    studyCode, adminPin, name, description, idPrefix, variables, renameVarFrom, renameVarTo, requirePin, newEntryPin, newAdminPin, targetSampleSize
  }) {
    return callRpc('rpc_update_study', {
      p_study_code: studyCode,
      p_admin_pin: adminPin || '',
      p_name: name !== undefined ? name : null,
      p_description: description !== undefined ? description : null,
      p_id_prefix: idPrefix !== undefined ? idPrefix : null,
      p_variables: variables !== undefined ? variables : null,
      p_rename_var_from: renameVarFrom || null,
      p_rename_var_to: renameVarTo || null,
      p_require_pin: requirePin !== undefined ? requirePin : null,
      p_new_entry_pin: newEntryPin || null,
      p_new_admin_pin: newAdminPin || null,
      p_target_sample_size: targetSampleSize !== undefined && targetSampleSize !== null ? Math.max(0, parseInt(targetSampleSize, 10) || 0) : null
    });
  }

  async function deleteCloudStudy({ studyCode, adminPin }) {
    return callRpc('rpc_delete_study', {
      p_study_code: studyCode,
      p_admin_pin: adminPin
    });
  }

  ResData.cloud = {
    SUPABASE_URL,
    loadSavedCloudStudies,
    saveCloudStudyShortcut,
    removeCloudStudyShortcut,
    saveActiveSession,
    loadActiveSession,
    getStudyCodeFromUrl,
    buildShareUrl,
    createCloudStudy,
    openCloudStudy,
    upsertCloudRecord,
    deleteCloudRecords,
    bulkImportCloudRecords,
    updateCloudStudy,
    deleteCloudStudy
  };
})(window);
