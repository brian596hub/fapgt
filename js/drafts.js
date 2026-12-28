/*
 * 多案件草稿匣模組(純本機 localStorage 管理，100% 向下相容舊版單檔儲存)
 */
(function () {
  const CORE = window.FAPGT_CORE;
  if (!CORE) return;

  const INDEX_KEY = 'aiGuide.v36.draftIndex';
  const ITEM_PREFIX = 'aiGuide.v36.draft.';
  const $ = (s, r = document) => r.querySelector(s);

  function genId() {
    return 'd_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);
  }

  function readIndex() {
    try {
      const raw = localStorage.getItem(INDEX_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.items)) return parsed;
      }
    } catch (_e) { /* ignore */ }
    return { activeId: null, items: [] };
  }

  function writeIndex(idx) {
    try {
      localStorage.setItem(INDEX_KEY, JSON.stringify(idx));
      return true;
    } catch (e) {
      warnStorageFull();
      return false;
    }
  }

  function warnStorageFull() {
    CORE.toast('本機暫存空間接近上限！請先點「匯出草稿」備份，或刪除不需要的舊草稿。');
  }

  function readDraftData(id) {
    try {
      const raw = localStorage.getItem(ITEM_PREFIX + id);
      return raw ? JSON.parse(raw) : null;
    } catch (_e) {
      return null;
    }
  }

  function writeDraftData(id, stateObj) {
    try {
      localStorage.setItem(ITEM_PREFIX + id, JSON.stringify(stateObj));
      return true;
    } catch (_e) {
      warnStorageFull();
      return false;
    }
  }

  function removeDraftData(id) {
    try { localStorage.removeItem(ITEM_PREFIX + id); } catch (_e) { /* ignore */ }
  }

  function summarizeState(st) {
    const N = CORE.NODES || {};
    const hist = Array.isArray(st?.history) ? st.history.filter(h => N[h]) : [];
    const curId = hist.length ? hist[hist.length - 1] : null;
    const node = curId ? N[curId] : null;
    const stage = node ? (node.type === 'outcome' ? 4 : (Number(node.stage) || 0)) : 0;

    const stageBands = { 0: [10, 25], 1: [25, 40], 2: [40, 75], 3: [75, 95] };
    let progressPct = 0;
    if (!hist.length) {
      progressPct = 0;
    } else if (node?.type === 'outcome') {
      progressPct = 100;
    } else {
      const band = stageBands[stage] || [10, 25];
      const ratio = typeof CORE.computeDraftCompletionRatio === 'function'
        ? Math.max(0, Math.min(1, Number(CORE.computeDraftCompletionRatio(st, curId)) || 0))
        : 0;
      progressPct = Math.round(band[0] + (band[1] - band[0]) * ratio);
    }
    const stepLabel = node ? (node.title || '填寫中') : '尚未開始';

    let scenario = '尚未分流';
    const sc = st?.choices?.scenario;
    if (Array.isArray(sc) && sc.length) {
      const opts = N.scenario?.options || [];
      const labels = sc.map(k => opts.find(o => o.id === k)?.set?.scenario || k);
      scenario = labels.join(' ＋ ');
    } else if (typeof sc === 'string' && sc) {
      const opts = N.scenario?.options || [];
      scenario = opts.find(o => o.id === sc)?.set?.scenario || sc;
    } else if (st?.history?.includes('ocr')) {
      scenario = 'OCR 文件辨識';
    } else if (st?.history?.includes('km1') || st?.history?.includes('km_benefit')) {
      scenario = '知識檢索';
    } else if (st?.choices?.triage && st.choices.triage !== 'ai') {
      scenario = '非 AI 轉介評估';
    }

    const trunc = (str, max = 16) => {
      const s = String(str || '').trim();
      if (!s) return '';
      return s.length > max ? s.slice(0, max) + '…' : s;
    };
    const pName = (st?.form?.projectName || '').trim();
    const aiPartSummary = trunc(st?.form?.aiPart, 16);
    const dept = (st?.form?.dept || '').trim();
    const deptSummary = dept
      ? (scenario !== '尚未分流'
          ? `${dept}・${trunc(scenario.split(' ＋ ')[0], 14)}`
          : `${dept} 提案草稿`)
      : '';
    const firstFlowStep = Array.isArray(st?.workflowSteps)
      ? trunc(st.workflowSteps.find(s => (s?.name || '').trim())?.name, 16)
      : '';
    const firstOcrDoc = trunc(
      (st?.ocr?.docs || []).find(d => (d?.name || '').trim())?.name
      || (st?.ocr?.newDocuments || []).find(d => (d?.name || '').trim())?.name
      || (st?.ocr?.previousDocuments || []).find(d => (d?.name || '').trim())?.name,
      16
    );
    const firstKmDoc = Array.isArray(st?.kmDocuments)
      ? trunc(st.kmDocuments.find(k => (k?.name || '').trim())?.name, 16)
      : '';
    const mentorTopic = trunc(st?.mentor?.courseTopic, 16);
    const timeStr = CORE.fmtTime(st?.createdAt || st?.updatedAt) || '剛建立';
    const title = pName
      || aiPartSummary
      || deptSummary
      || firstFlowStep
      || firstOcrDoc
      || firstKmDoc
      || mentorTopic
      || `未命名草稿（${timeStr}）`;

    return {
      title,
      scenario,
      progressPct,
      stepLabel,
      updatedAt: st?.updatedAt || new Date().toISOString()
    };
  }

  function hasMeaningfulContent(st) {
    if (!st) return false;
    if (Array.isArray(st.history) && st.history.length > 0) return true;
    const fm = st.form || {};
    return Boolean((fm.projectName || '').trim() || (fm.dept || '').trim() || (fm.name || '').trim() || (fm.aiPart || '').trim());
  }

  function ensureActiveDraft() {
    const idx = readIndex();
    const cur = CORE.getState();
    if (!idx.items.length) {
      const id = genId();
      const meta = summarizeState(cur);
      idx.activeId = id;
      idx.items.push({ id, customTitle: '', ...meta });
      writeDraftData(id, cur);
      writeIndex(idx);
    } else if (!idx.activeId || !idx.items.some(it => it.id === idx.activeId)) {
      idx.activeId = idx.items[0].id;
      writeIndex(idx);
    }
    updateBadge(idx);
    return idx;
  }

  function syncActiveFromCore() {
    if (CORE.isDemoMode()) return;
    const idx = ensureActiveDraft();
    const cur = CORE.getState();
    const item = idx.items.find(it => it.id === idx.activeId);
    if (!item) return;
    const meta = summarizeState(cur);
    item.title = item.customTitle || meta.title;
    item.scenario = meta.scenario;
    item.progressPct = meta.progressPct;
    item.stepLabel = meta.stepLabel;
    item.updatedAt = meta.updatedAt;
    writeDraftData(item.id, cur);
    writeIndex(idx);
    updateBadge(idx);
  }

  function updateBadge(idxOpt) {
    const idx = idxOpt || readIndex();
    const badge = $('#draftCountBadge');
    if (!badge) return;
    const count = idx.items.length;
    badge.textContent = String(count);
    badge.hidden = count <= 0;
  }

  function switchDraft(targetId) {
    if (CORE.isDemoMode() && window.FAPGT_SHOWCASE?.exit) {
      window.FAPGT_SHOWCASE.exit({ silent: true });
    }
    if (!CORE.isDemoMode()) CORE.saveNow();
    syncActiveFromCore();
    const idx = ensureActiveDraft();
    const target = idx.items.find(it => it.id === targetId);
    if (!target) return;
    const data = readDraftData(targetId) || CORE.blankState();
    idx.activeId = targetId;
    writeIndex(idx);
    CORE.setState(data, { introMode: !(data.history && data.history.length > 0), scrollTop: true });
    closeDrawer();
    CORE.toast(`已切換至草稿「${target.customTitle || target.title}」`);
  }

  function createDraft(baseData = null, label = '') {
    if (CORE.isDemoMode() && window.FAPGT_SHOWCASE?.exit) {
      window.FAPGT_SHOWCASE.exit({ silent: true });
    }
    if (!CORE.isDemoMode()) CORE.saveNow();
    syncActiveFromCore();
    const idx = ensureActiveDraft();
    const id = genId();
    const nextState = baseData ? JSON.parse(JSON.stringify(baseData)) : CORE.blankState();
    const nowIso = new Date().toISOString();
    if (!nextState.createdAt) nextState.createdAt = nowIso;
    nextState.updatedAt = nowIso;
    if (label && !nextState.form.projectName) {
      nextState.form.projectName = '';
    }
    const meta = summarizeState(nextState);
    idx.items.unshift({
      id,
      customTitle: label || '',
      ...meta,
      title: label || meta.title
    });
    idx.activeId = id;
    if (!writeDraftData(id, nextState) || !writeIndex(idx)) return null;
    CORE.setState(nextState, { introMode: !(nextState.history && nextState.history.length > 0), scrollTop: true });
    updateBadge(idx);
    renderDrawer();
    CORE.toast(label ? `已建立草稿「${label}」` : '已新增空白草稿');
    return id;
  }

  function duplicateDraft(sourceId) {
    if (!CORE.isDemoMode()) CORE.saveNow();
    syncActiveFromCore();
    const idx = ensureActiveDraft();
    const src = idx.items.find(it => it.id === sourceId);
    if (!src) return;
    const data = readDraftData(sourceId) || CORE.blankState();
    const copyName = `${src.customTitle || src.title}(副本)`;
    createDraft(data, copyName);
  }

  function renameDraft(targetId) {
    const idx = ensureActiveDraft();
    const item = idx.items.find(it => it.id === targetId);
    if (!item) return;
    const next = prompt('請輸入新的草稿備忘名稱(留空則自動使用專案名稱)：', item.customTitle || item.title);
    if (next === null) return;
    item.customTitle = next.trim();
    if (item.customTitle) {
      item.title = item.customTitle;
    } else {
      const data = targetId === idx.activeId ? CORE.getState() : readDraftData(targetId);
      item.title = summarizeState(data).title;
    }
    writeIndex(idx);
    renderDrawer();
    CORE.toast('已更新草稿名稱');
  }

  function deleteDraft(targetId) {
    const idx = ensureActiveDraft();
    const item = idx.items.find(it => it.id === targetId);
    if (!item) return;
    if (!confirm(`確定要刪除草稿「${item.customTitle || item.title}」嗎？此動作無法復原。`)) return;
    idx.items = idx.items.filter(it => it.id !== targetId);
    removeDraftData(targetId);
    if (!idx.items.length) {
      const newId = genId();
      const fresh = CORE.blankState();
      idx.activeId = newId;
      idx.items.push({ id: newId, customTitle: '', ...summarizeState(fresh) });
      writeDraftData(newId, fresh);
      writeIndex(idx);
      CORE.setState(fresh, { introMode: true, scrollTop: true });
    } else if (idx.activeId === targetId) {
      idx.activeId = idx.items[0].id;
      writeIndex(idx);
      const nextData = readDraftData(idx.activeId) || CORE.blankState();
      CORE.setState(nextData, { introMode: !(nextData.history && nextData.history.length > 0), scrollTop: true });
    } else {
      writeIndex(idx);
    }
    updateBadge(idx);
    renderDrawer();
    CORE.toast('已刪除草稿');
  }

  function renderDrawer() {
    const body = $('#draftsDrawerBody');
    if (!body) return;
    if (!CORE.isDemoMode()) syncActiveFromCore();
    const idx = ensureActiveDraft();
    const sorted = [...idx.items].sort((a, b) => String(b.updatedAt || '').localeCompare(String(a.updatedAt || '')));

    body.innerHTML = `
      <div class="drafts-toolbar" style="margin-bottom:10px">
        <div style="font-size:13px;color:var(--muted)">
          本機共保存 <strong>${sorted.length}</strong> 份提案草稿，點選即可切換接續填寫
        </div>
      </div>
      <div class="drafts-list">
        ${sorted.map(it => {
          const active = it.id === idx.activeId;
          const displayTitle = it.customTitle || it.title || '未命名草稿';
          return `
            <div class="draft-item ${active ? 'is-active' : ''}" data-draft-id="${CORE.esc(it.id)}">
              <div class="draft-item-head">
                <div class="draft-item-title">
                  <span>${CORE.esc(displayTitle)}</span>
                  ${active ? '<span class="draft-active-tag">目前編輯中</span>' : ''}
                </div>
                <span style="font-size:12px;color:var(--muted)">${CORE.esc(CORE.fmtTime(it.updatedAt) || '剛剛')}</span>
              </div>
              <div class="draft-item-meta">
                <span>情境：${CORE.esc(it.scenario || '尚未分流')}</span>
                <span>進度：${CORE.esc(it.stepLabel || '尚未開始')}(${Number(it.progressPct) || 0}%)</span>
              </div>
              <div class="draft-progress-bar"><div class="draft-progress-fill" style="width:${Math.min(100, Math.max(0, Number(it.progressPct) || 0))}%"></div></div>
              <div class="draft-item-actions">
                ${active ? '' : `<button type="button" class="btn btn-primary" data-draft-act="switch" data-draft-id="${CORE.esc(it.id)}">切換至此草稿</button>`}
                <button type="button" class="btn btn-secondary btn-sm" data-draft-act="rename" data-draft-id="${CORE.esc(it.id)}">改名</button>
                <button type="button" class="btn btn-secondary btn-sm" data-draft-act="duplicate" data-draft-id="${CORE.esc(it.id)}">複製一份</button>
                <button type="button" class="btn btn-ghost danger" data-draft-act="delete" data-draft-id="${CORE.esc(it.id)}">刪除</button>
              </div>
            </div>`;
        }).join('')}
      </div>
    `;

    body.querySelectorAll('[data-draft-act]').forEach(btn => {
      btn.addEventListener('click', () => {
        const act = btn.dataset.draftAct;
        const id = btn.dataset.draftId;
        if (act === 'switch') switchDraft(id);
        else if (act === 'rename') renameDraft(id);
        else if (act === 'duplicate') duplicateDraft(id);
        else if (act === 'delete') deleteDraft(id);
      });
    });
  }

  function openDrawer() {
    if (!CORE.isDemoMode()) CORE.saveNow();
    const fq = $('#faqDrawer'); if (fq) fq.hidden = true;
    const sm = $('#showcaseModal'); if (sm) sm.hidden = true;
    const fb = $('#feedbackModal'); if (fb) fb.hidden = true;
    const drawer = $('#draftsDrawer');
    if (!drawer) return;
    renderDrawer();
    drawer.hidden = false;
  }

  function closeDrawer() {
    const drawer = $('#draftsDrawer');
    if (drawer) drawer.hidden = true;
  }

  // 事件接線
  $('#btnDrafts')?.addEventListener('click', openDrawer);
  document.addEventListener('click', e => {
    if (e.target.closest('[data-drafts-close]')) closeDrawer();
  });
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') closeDrawer();
  });
  document.addEventListener('fapgt:saved', () => syncActiveFromCore());
  document.addEventListener('fapgt:reset', () => syncActiveFromCore());
  document.addEventListener('fapgt:storage-error', () => warnStorageFull());

  // 啟動初始化
  ensureActiveDraft();
  if (hasMeaningfulContent(CORE.getState())) syncActiveFromCore();

  window.FAPGT_DRAFTS = {
    open: openDrawer,
    close: closeDrawer,
    list: () => readIndex().items,
    getActiveId: () => readIndex().activeId,
    create: createDraft,
    switchTo: switchDraft,
    duplicate: duplicateDraft,
    deleteById: deleteDraft
  };
})();
