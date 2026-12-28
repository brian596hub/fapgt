/*
 * 經典案例唯讀成品預覽與安全對照模式(v5.0：絕不覆寫使用者原本的正式草稿)
 */
(function () {
  const CORE = window.FAPGT_CORE;
  if (!CORE) return;

  const $ = (s, r = document) => r.querySelector(s);
  let savedSnapshot = null;
  let savedIntroMode = true;
  let activeSampleKey = null;
  let modalSelectedKey = null;

  function getShowcaseItems() {
    const presets = CORE.getSamplePresets() || {};
    return Object.entries(presets)
      .filter(([, p]) => p && p.showcase)
      .sort((a, b) => (a[1].showcase.order || 99) - (b[1].showcase.order || 99));
  }

  function applyReadonlyLock(locked) {
    document.body.classList.toggle('is-demo-readonly', Boolean(locked));
    const view = $('#view');
    if (!view) return;
    if (locked) {
      view.querySelectorAll('input, textarea, select').forEach(el => {
        el.setAttribute('data-demo-was-disabled', el.disabled ? '1' : '0');
        el.disabled = true;
      });
      view.querySelectorAll('button, [role="checkbox"], [data-opt]').forEach(el => {
        const act = el.dataset?.act || '';
        const keepActs = ['home', 'back', 'next', 'copy-page-id', 'v3-scroll-to', 'v5-jump-missing', 'pptx-preview-draft', 'pptx-blank-template', 'download-pptx', 'download-bundle', 'print', 'toggle-w-stage', 'toggle-all-w-stages', 'toggle-sec-collapse', 'toggle-all-sec', 'open-flow-inspector'];
        if (keepActs.includes(act) || el.closest('.result-actions') || el.classList.contains('v5-top-home-btn')) return;
        if (el.tagName === 'BUTTON') {
          el.setAttribute('data-demo-was-disabled', el.disabled ? '1' : '0');
          el.disabled = true;
        } else {
          el.setAttribute('aria-disabled', 'true');
          el.style.pointerEvents = 'none';
        }
      });
    }
  }

  function summarizePreset(key, preset) {
    const raw = preset.build ? preset.build() : {};
    const form = raw.form || {};
    const users = Array.isArray(raw.users) ? raw.users : [];
    const totalPeople = users.reduce((sum, u) => sum + (Number(u.count) || 0), 0);
    const rolesText = users.map(u => {
      const r = (u.role || '').trim();
      const c = Number(u.count) || 0;
      return r ? (c > 0 ? `${r}(${c}人)` : r) : '';
    }).filter(Boolean).join('、') || '作業人員';

    const highlights = [];
    if (raw.ocr && Array.isArray(raw.ocr.docs) && raw.ocr.docs.length) {
      raw.ocr.docs.slice(0, 4).forEach(d => {
        const rawVol = d.volume || d.vol;
        const vol = rawVol ? `約 ${Number(rawVol) || 0} 份／月` : '';
        highlights.push(`${d.name || '待辨識文件'}${vol ? `(${vol})` : ''}`);
      });
    } else if (Array.isArray(raw.kmDocuments) && raw.kmDocuments.length) {
      raw.kmDocuments.slice(0, 4).forEach(d => {
        const cnt = d.count ? `約 ${Number(d.count) || 0} 份` : '';
        highlights.push(`${d.name || '檢索文件'}${cnt ? `(${cnt})` : ''}`);
      });
    } else if (Array.isArray(raw.workflowSteps) && raw.workflowSteps.length) {
      raw.workflowSteps.slice(0, 4).forEach((st, idx) => {
        const aiTag = st.isAiAssisted ? '【AI 協助】' : '';
        highlights.push(`${idx + 1}. ${aiTag}${st.name || '作業步驟'}${st.aiHelp ? ` → ${st.aiHelp}` : ''}`);
      });
    }

    let benefitNote = '';
    const fteBase = (window.FLOW && window.FLOW.meta && Number(window.FLOW.meta.fteBase)) || 1612.8;
    const fmtFte = (annualHrs) => (annualHrs > 0 ? `約當 ${(annualHrs / fteBase).toFixed(2)} FTE` : '');
    if (form.benefit && String(form.benefit).trim()) {
      benefitNote = String(form.benefit).trim();
    } else if (Array.isArray(raw.benefits) && raw.benefits.length) {
      const b = raw.benefits[0] || {};
      const taskLabel = (b.task || '').trim();
      const mode = b.calcMode || 'per_person';
      const totalPeriodMap = {
        day: { txt: '日', yearly: 252 },
        week: { txt: '週', yearly: 52 },
        month: { txt: '月', yearly: 12 },
        quarter: { txt: '季', yearly: 4 },
        year: { txt: '年', yearly: 1 }
      };
      const perPersonUnitMap = {
        day: { txt: '每日', yearly: 252, monthlyMult: 21 },
        week: { txt: '每週', yearly: 52, monthlyMult: 52 / 12 },
        month: { txt: '每月', yearly: 12, monthlyMult: 1 },
        quarter: { txt: '每季', yearly: 4, monthlyMult: 1 / 3 },
        year: { txt: '每年', yearly: 1, monthlyMult: 1 / 12 }
      };
      if (mode === 'total' && Number(b.totalVolume) > 0 && Number(b.currentMinutes) > 0) {
        const pInfo = totalPeriodMap[b.totalPeriod || 'month'] || totalPeriodMap.month;
        const savedMin = Math.max(0, Number(b.currentMinutes) - (Number(b.futureMinutes) || 0));
        const annualHrs = (Number(b.totalVolume) * savedMin / 60) * pInfo.yearly;
        const fteTxt = fmtFte(annualHrs);
        benefitNote = `${taskLabel ? `${taskLabel}：` : ''}每${pInfo.txt}約 ${Number(b.totalVolume).toLocaleString('en-US')} 件，單件耗時由 ${Number(b.currentMinutes)} 分鐘縮短至 ${Number(b.futureMinutes) || 0} 分鐘(單件節省 ${savedMin} 分鐘${fteTxt ? `，${fteTxt}` : ''})。`;
      } else if (mode === 'per_person' && Number(b.peopleCount) > 0 && Number(b.currentMinutes) > 0) {
        const uInfo = perPersonUnitMap[b.frequencyUnit || 'month'] || perPersonUnitMap.month;
        const ppl = Number(b.peopleCount);
        const freqCnt = Number(b.frequencyCount) || 1;
        const monthlyCnt = Math.round(ppl * freqCnt * uInfo.monthlyMult);
        const savedMin = Math.max(0, Number(b.currentMinutes) - (Number(b.futureMinutes) || 0));
        const annualHrs = (ppl * freqCnt * uInfo.yearly * savedMin) / 60;
        const fteTxt = fmtFte(annualHrs);
        benefitNote = `${taskLabel ? `${taskLabel}：` : ''}${ppl} 人、每人${uInfo.txt} ${freqCnt} 次(每月約 ${monthlyCnt.toLocaleString('en-US')} 次)，單次耗時由 ${Number(b.currentMinutes)} 分鐘縮短至 ${Number(b.futureMinutes) || 0} 分鐘${fteTxt ? `(${fteTxt})` : ''}。`;
      } else if (mode === 'overall' && Number(b.currentHours) > 0) {
        const pInfo = totalPeriodMap[b.overallPeriod || 'month'] || totalPeriodMap.month;
        const savedHrs = Math.max(0, Number(b.currentHours) - (Number(b.futureHours) || 0));
        const fteTxt = fmtFte(savedHrs * pInfo.yearly);
        benefitNote = `${taskLabel ? `${taskLabel}：` : ''}每${pInfo.txt}整體工時由 ${Number(b.currentHours)} 小時縮短至 ${Number(b.futureHours) || 0} 小時${fteTxt ? `(${fteTxt})` : ''}。`;
      } else if (mode === 'overall_pct' && Number(b.currentHours) > 0 && Number(b.savingPct) > 0) {
        const pInfo = totalPeriodMap[b.overallPeriod || 'month'] || totalPeriodMap.month;
        const savedHrs = Number(b.currentHours) * (Number(b.savingPct) / 100);
        const fteTxt = fmtFte(savedHrs * pInfo.yearly);
        benefitNote = `${taskLabel ? `${taskLabel}：` : ''}每${pInfo.txt}現行 ${Number(b.currentHours)} 小時，預估可節省約 ${Number(b.savingPct)}%${fteTxt ? `(${fteTxt})` : ''}。`;
      }
    } else if (users.length) {
      const first = users[0];
      if (first.timeBefore && first.timeAfter) {
        benefitNote = `單件處理時間由 ${Number(first.timeBefore) || 0} 分鐘縮短至 ${Number(first.timeAfter) || 0} 分鐘。`;
      }
    }

    return {
      projectName: form.projectName || preset.showcase?.title || preset.label || '範例案件',
      unit: [form.division, form.dept, form.section].filter(Boolean).join(' ') || '示範單位',
      tag: preset.showcase?.tag || preset.label || 'AI 專案範例',
      desc: preset.showcase?.desc || '',
      rolesText,
      totalPeople,
      highlights,
      benefitNote
    };
  }

  function renderModal(selectedKey) {
    const modal = $('#showcaseModal');
    const body = $('#showcaseModalBody');
    if (!modal || !body) return;
    const items = getShowcaseItems();
    if (!items.length) return;

    const currentKey = selectedKey && items.some(([k]) => k === selectedKey) ? selectedKey : items[0][0];
    modalSelectedKey = currentKey;
    const activePair = items.find(([k]) => k === currentKey) || items[0];
    const preset = activePair[1];
    const info = summarizePreset(currentKey, preset);

    body.innerHTML = `
      <p class="v5-showcase-lead">先看填完後的成果樣貌與最終簡報，確認方向再開始填寫；所有範例皆為唯讀預覽，不會影響您自己的草稿。</p>
      <div class="v5-showcase-tabs" role="tablist" aria-label="切換範例類型">
        ${items.map(([k, p]) => `
          <button type="button" role="tab" aria-selected="${k === currentKey ? 'true' : 'false'}"
            class="v5-showcase-tab ${k === currentKey ? 'is-active' : ''}"
            data-showcase-tab="${CORE.esc(k)}">
            <span>${p.showcase.icon || '✨'}</span>
            <span>${CORE.esc(p.showcase.tag || p.label)}</span>
          </button>
        `).join('')}
      </div>

      <div class="v5-showcase-card-readonly">
        <div class="v5-showcase-card-head">
          <div class="v5-showcase-card-head-main">
            <h3 class="v5-showcase-card-title">${CORE.esc(info.projectName)}</h3>
            <div class="v5-showcase-card-meta">提案單位：${CORE.esc(info.unit)} ｜ 使用角色：${CORE.esc(info.rolesText)}</div>
          </div>
          <span class="v5-readonly-pill">唯讀成品預覽</span>
        </div>

        <p class="v5-showcase-card-desc">${CORE.esc(info.desc)}</p>

        ${info.highlights.length ? `
          <div class="v5-showcase-block">
            <div class="v5-showcase-block-title">此範例包含的主要內容</div>
            <ul class="v5-showcase-list">
              ${info.highlights.map(h => `<li>${CORE.esc(h)}</li>`).join('')}
            </ul>
          </div>
        ` : ''}

        ${info.benefitNote ? `
          <div class="v5-showcase-block is-benefit">
            <div class="v5-showcase-block-title">預期效益重點</div>
            <p style="margin:0;font-size:13.5px;line-height:1.6">${CORE.esc(info.benefitNote)}</p>
          </div>
        ` : ''}

        <div class="v5-showcase-modal-actions">
          <button type="button" class="btn btn-primary" data-showcase-download="${CORE.esc(currentKey)}">⬇ 一鍵下載此範例 PPT</button>
          <button type="button" class="btn btn-secondary" data-showcase-inspect="${CORE.esc(currentKey)}">查看唯讀填寫對照(不可修改)</button>
        </div>
      </div>
    `;

    body.querySelectorAll('[data-showcase-tab]').forEach(btn => {
      btn.addEventListener('click', () => renderModal(btn.dataset.showcaseTab));
    });

    body.querySelector('[data-showcase-download]')?.addEventListener('click', async (ev) => {
      const btn = ev.currentTarget;
      const key = btn.dataset.showcaseDownload;
      await downloadSamplePpt(key, btn);
    });

    body.querySelector('[data-showcase-inspect]')?.addEventListener('click', (ev) => {
      const key = ev.currentTarget.dataset.showcaseInspect;
      closeModal();
      enter(key, false);
    });
  }

  async function downloadSamplePpt(key, btnEl) {
    const preset = (CORE.getSamplePresets() || {})[key];
    if (!preset || typeof window.FLOW_DOWNLOAD_PPTX !== 'function') {
      CORE.toast('暫無法產生範例簡報，請先點選「查看唯讀填寫對照」後從結果頁下載');
      return;
    }
    const origText = btnEl ? btnEl.textContent : '';
    if (btnEl) { btnEl.disabled = true; btnEl.textContent = '產生範例 PPT 中…'; }

    const prevState = JSON.parse(JSON.stringify(CORE.getState()));
    const prevIntro = CORE.getIntroMode();
    const wasDemo = CORE.isDemoMode();
    try {
      CORE.setDemoMode(true);
      const raw = preset.build();
      const next = CORE.stateFromObject(raw);
      next.history = [...(raw.history || []), preset.resultNode].filter(Boolean);
      CORE.setState(next, { introMode: false, noSave: true, scrollTop: false });
      await window.FLOW_DOWNLOAD_PPTX();
      CORE.toast(`已下載範例簡報：「${preset.showcase?.title || preset.label}」`);
    } catch (err) {
      console.error('範例 PPT 下載失敗：', err);
      CORE.toast('範例簡報產生失敗，請稍後再試');
    } finally {
      CORE.setDemoMode(wasDemo);
      CORE.setState(prevState, { introMode: prevIntro, noSave: true, scrollTop: false });
      if (btnEl) { btnEl.disabled = false; btnEl.textContent = origText; }
    }
  }

  function openModal(defaultKey) {
    const dd = $('#draftsDrawer'); if (dd) dd.hidden = true;
    const fq = $('#faqDrawer'); if (fq) fq.hidden = true;
    const fb = $('#feedbackModal'); if (fb) fb.hidden = true;
    const modal = $('#showcaseModal');
    if (!modal) return;
    renderModal(defaultKey || modalSelectedKey);
    modal.hidden = false;
  }

  function closeModal() {
    const modal = $('#showcaseModal');
    if (modal) modal.hidden = true;
  }

  function renderBanner() {
    const banner = $('#demoBanner');
    if (!banner) return;
    if (!CORE.isDemoMode() || !activeSampleKey) {
      banner.hidden = true;
      banner.innerHTML = '';
      document.body.classList.remove('is-demo-readonly');
      return;
    }
    const preset = (CORE.getSamplePresets() || {})[activeSampleKey];
    const title = preset?.showcase?.title || preset?.label || '範例案件';
    banner.innerHTML = `
      <div class="demo-banner-left">
        <span>正在瀏覽「<strong>${CORE.esc(title)}</strong>」— 此畫面已鎖定為<strong>唯讀(不可修改)</strong>，不會影響您原本的正式草稿。</span>
      </div>
      <div class="demo-banner-actions">
        <span class="demo-banner-badge">唯讀範例對照</span>
        <button type="button" class="btn-demo-jump" data-demo-act="goto-edit">看填寫對照</button>
        <button type="button" class="btn-demo-jump" data-demo-act="goto-result">看成果與下載頁</button>
        <button type="button" class="btn-demo-exit" data-demo-act="exit">✕ 結束預覽(還原我的草稿)</button>
      </div>
    `;
    banner.hidden = false;

    banner.querySelector('[data-demo-act="goto-edit"]')?.addEventListener('click', () => enter(activeSampleKey, false));
    banner.querySelector('[data-demo-act="goto-result"]')?.addEventListener('click', () => enter(activeSampleKey, true));
    banner.querySelector('[data-demo-act="exit"]')?.addEventListener('click', () => exit());
    applyReadonlyLock(true);
  }

  function enter(key, goToResult = false) {
    const preset = (CORE.getSamplePresets() || {})[key];
    if (!preset) return;
    if (!CORE.isDemoMode()) {
      savedSnapshot = JSON.parse(JSON.stringify(CORE.getState()));
      savedIntroMode = CORE.getIntroMode();
    }
    CORE.setDemoMode(true);
    activeSampleKey = key;

    const raw = preset.build();
    const next = CORE.stateFromObject(raw);
    if (goToResult) {
      next.history = [...(raw.history || []), preset.resultNode].filter(Boolean);
    } else {
      const idx = (raw.history || []).indexOf(preset.editNode);
      next.history = idx >= 0 ? raw.history.slice(0, idx + 1) : [preset.editNode];
    }
    CORE.setState(next, { introMode: false, noSave: true, scrollTop: true });
    renderBanner();
    CORE.toast(`已進入唯讀範例對照：「${preset.showcase?.title || preset.label}」`);
  }

  function exit(opts = {}) {
    if (!CORE.isDemoMode()) return;
    CORE.setDemoMode(false);
    activeSampleKey = null;
    document.body.classList.remove('is-demo-readonly');
    renderBanner();
    if (savedSnapshot) {
      const restore = savedSnapshot;
      const restoreIntro = savedIntroMode;
      savedSnapshot = null;
      CORE.setState(restore, { introMode: restoreIntro, noSave: true, scrollTop: true });
    } else {
      CORE.setIntroMode(true);
      CORE.render(true);
    }
    if (!opts.silent) {
      CORE.toast('已結束範例預覽，您的正式草稿完整保留');
    }
  }

  function injectIntroShowcase(view) {
    if (!view || view.querySelector('#btnOpenShowcase')) return;
    const host = view.querySelector('#v5ShowcaseEntryWrap') || view.querySelector('.hero');
    if (!host) return;
    const items = getShowcaseItems();
    if (!items.length) return;

    const btn = document.createElement('button');
    btn.type = 'button';
    btn.id = 'btnOpenShowcase';
    btn.className = 'v5-showcase-entry-btn';
    btn.innerHTML = `<span>👀 先看完成後長什麼樣子？(${items.length} 個範例預覽)</span>`;
    btn.addEventListener('click', () => openModal());
    host.appendChild(btn);
  }

  document.addEventListener('click', e => {
    if (e.target.closest('[data-showcase-close]')) closeModal();
  });
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') closeModal();
  });

  document.addEventListener('fapgt:render', e => {
    const { introMode, view } = e.detail || {};
    if (introMode) injectIntroShowcase(view);
    renderBanner();
  });
  document.addEventListener('fapgt:demo-exit', () => {
    activeSampleKey = null;
    savedSnapshot = null;
    document.body.classList.remove('is-demo-readonly');
    renderBanner();
  });

  if (CORE.getIntroMode()) injectIntroShowcase($('#view'));

  window.FAPGT_SHOWCASE = { openModal, closeModal, enter, exit, isActive: () => CORE.isDemoMode() };
})();
