/* ==========================================================================
   ResData Studio — LocalStorage Persistence & Study State Manager
   ========================================================================== */
(function (global) {
  'use strict';

  const ResData = (global.ResData = global.ResData || {});
  const STORAGE_KEY = 'resdata_studio_state_v1';

  function loadState() {
    try {
      const raw = global.localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.studies) && parsed.studies.length > 0) {
          return parsed;
        }
      }
    } catch (err) {
      console.warn('Could not load saved state:', err);
    }

    const demoStudy = ResData.templates.clinical.create();
    const initial = {
      version: 1,
      activeStudyId: demoStudy.id,
      studies: [demoStudy]
    };
    saveState(initial);
    return initial;
  }

  function saveState(state) {
    try {
      global.localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
      return true;
    } catch (err) {
      console.error('Failed to save state:', err);
      return false;
    }
  }

  function generateNextRecordCode(study) {
    const prefix = (study.idPrefix || 'NC').trim();
    let maxNum = 0;
    const regex = new RegExp('^' + prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '-?(\\d+)$', 'i');

    (study.records || []).forEach(r => {
      const m = String(r.recordCode || '').match(regex);
      if (m) {
        const num = parseInt(m[1], 10);
        if (num > maxNum) maxNum = num;
      }
    });

    const next = Math.max(maxNum + 1, (study.records || []).length + 1);
    return prefix + '-' + String(next).padStart(3, '0');
  }

  function exportProjectJSON(study) {
    const payload = {
      format: 'ResDataStudioProject',
      version: 1,
      exportedAt: new Date().toISOString(),
      study: study
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const filename = ResData.slugifyVarCode(study.name) + '_backup_' + new Date().toISOString().slice(0, 10) + '.json';
    triggerDownload(blob, filename);
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 1000);
  }

  ResData.storage = {
    loadState,
    saveState,
    generateNextRecordCode,
    exportProjectJSON,
    triggerDownload
  };
})(window);
