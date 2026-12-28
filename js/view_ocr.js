/* ==========================================================================
   FAPGT — OCR 快速檢核畫面渲染模組（免建置純靜態，支援 file:// 直接開啟）
   v3.13.0：依 6 段式引導重排（➊新案/擴充 ➔ ❷技術快篩 ➔ ❸快篩總結
            ➔ ❹流程分組串接 ➔ ❺成本與全案效益 ➔ ❻獨立頁 P3-OCR-2 驗測欄位）
   ========================================================================== */
(function (global) {
  'use strict';
  global.FAPGT_MODS = global.FAPGT_MODS || {};
  global.FAPGT_MODS.createViewOcr = function (ctx) {
    const {
      N, $, $$, esc, fmtN, getWEntering, openDetailsSet, current, renderSidebarOutline,
      head, navBar, usersHtml, benefitHtml,
      MAX_OCR_DOC_VOL, isStrictPositiveIntStr, totalUserFte,
      ocrDocUnitCost, totalOcrCost, docPass, ocrDocCategory, ocrDocCompletionInfo, ocrEval
    } = ctx;
    const uiFoldHtml = typeof ctx.userInterfaceFoldHtml === 'function' ? ctx.userInterfaceFoldHtml : () => '';
    const S = new Proxy({}, {
      get: (_, p) => ctx.getState()[p],
      set: (_, p, v) => { ctx.getState()[p] = v; return true; },
      has: (_, p) => p in ctx.getState(),
      ownKeys: () => Reflect.ownKeys(ctx.getState()),
      getOwnPropertyDescriptor: (_, p) => Reflect.getOwnPropertyDescriptor(ctx.getState(), p)
    });

  const OCR_TRANSFER_METHODS = [
    'API 即時串接',
    'SFTP／批次檔案拋轉',
    '共用資料夾交換',
    '系統自動排程匯入／匯出',
    '人工上傳／下載',
    '待與智金處／IT 確認'
  ];

  function renderOcrApiCostBoxHtml(opts = {}) {
    const hideTitle = Boolean(opts && (opts.hideInnerTitle || opts.hideHeader));
    return `
      <div class="ocr-api-cost-box">
        <div class="ocr-api-cost-row">
          <div class="field" style="margin-bottom:0">
            <label class="lbl">${hideTitle ? '評估狀態' : '系統 API 串接費用 <span class="badge-opt">選填</span>'}</label>
            <div class="v5-seg-group" role="radiogroup" aria-label="系統 API 串接費用">
              <label class="v5-seg-opt ${S.ocr.apiCostStatus !== 'amount' ? 'is-active' : ''}">
                <input type="radio" name="ocrApiCostStatus" data-ocr-field="apiCostStatus" value="pending" ${S.ocr.apiCostStatus !== 'amount' ? 'checked' : ''}>
                <span>待評估(尚未確認)</span>
              </label>
              <label class="v5-seg-opt ${S.ocr.apiCostStatus === 'amount' ? 'is-active' : ''}">
                <input type="radio" name="ocrApiCostStatus" data-ocr-field="apiCostStatus" value="amount" ${S.ocr.apiCostStatus === 'amount' ? 'checked' : ''}>
                <span>已確認／預估金額</span>
              </label>
            </div>
          </div>
          <div class="field" style="margin-bottom:0">
            <label class="lbl">預估金額(元)與計價週期${S.ocr.apiCostStatus === 'amount' ? '<span class="req">*</span>' : '<span class="badge-opt">免填</span>'}</label>
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
              <input type="number" min="0" step="1" class="compact-num-input" style="flex:0 0 150px;min-width:120px" data-ocr-field="apiCostAmount" value="${esc(S.ocr.apiCostAmount ?? '')}" placeholder="${S.ocr.apiCostStatus === 'amount' ? '例：300000' : '待評估免填'}" ${S.ocr.apiCostStatus === 'amount' ? '' : 'disabled'}>
              <div class="v5-seg-group v5-seg-compact ${S.ocr.apiCostStatus === 'amount' ? '' : 'is-disabled'}" role="radiogroup" aria-label="API 串接費計價週期">
                ${[
                  ['once', '一次性建置費'],
                  ['monthly', '每月'],
                  ['yearly', '每年'],
                  ['pending', '週期待確認']
                ].map(([val, lbl]) => {
                  const cur = (S.ocr.apiCostPeriod || 'once') === val;
                  return `<label class="v5-seg-opt ${cur ? 'is-active' : ''}"><input type="radio" name="ocrApiCostPeriod" data-ocr-field="apiCostPeriod" value="${val}" ${cur ? 'checked' : ''} ${S.ocr.apiCostStatus === 'amount' ? '' : 'disabled'}><span>${lbl}</span></label>`;
                }).join('')}
              </div>
            </div>
          </div>
        </div>
        <div class="ocr-api-cost-note">
          <b>提醒：</b>API 串接費用由需求單位負擔(未確認先選「待評估」，實際費用與計價週期依系統評估為準)。
        </div>
      </div>`;
  }

  /* ---------- 既有案件擴充輔助 ---------- */
  function expansionDocsComplete(docs, kind) {
    if (!Array.isArray(docs) || !docs.length) return kind === 'new';
    if (kind === 'new') {
      return docs.every(doc => ocrDocCompletionInfo(doc).isComplete);
    }
    return docs.every(doc => {
      const hasName = Boolean(String(doc.name || '').trim());
      const allFieldsValid = Array.isArray(doc.fieldItems) && doc.fieldItems.length > 0 &&
        doc.fieldItems.every(field => String(field.name || '').trim() &&
          (field.change !== '修改' || String(field.newName || '').trim()));
      const targetFieldsValid = (doc.targetFields || []).every(tf => {
        const hasOther = Boolean(String(tf.hasPii || '').trim() || String(tf.maskedContent || '').trim() || String(tf.exampleAnswer || '').trim() || String(tf.notes || '').trim());
        return !hasOther || Boolean(String(tf.name || '').trim());
      });
      return hasName && allFieldsValid && targetFieldsValid;
    });
  }

  function expansionDocsText(docs, kind = 'new') {
    if (kind === 'new') {
      const started = (docs || []).filter(doc => String(doc.name || '').trim() || doc.isOcr || doc.volume || doc.targetFields?.some(f => f.name));
      if (!started.length) return '';
      return started.map(doc => {
        const tFields = (doc.targetFields || []).filter(f => f.name && f.name.trim()).map(f => f.name.trim());
        const statusLabel = docPass(doc)
          ? `${doc.volume || '?'}件/月`
          : (doc.isOcr === '否' ? '非OCR・不納入本次擴充' : (doc.clear === '否' ? '建議改善品質・不納入本次擴充' : '另案評估・不納入本次擴充'));
        return `${doc.name || '未填文件名稱'}(${statusLabel}${tFields.length ? `；欄位：${tFields.join('、')}` : ''})`;
      }).join('、');
    }
    return (docs || []).filter(doc => doc.name || doc.fieldItems?.some(field => field.name) || doc.targetFields?.some(field => field.name))
      .map(doc => {
        const fields = (doc.fieldItems || []).filter(field => field.name).map(field =>
          `${field.name}(${field.change || '保留'}${field.change === '修改' ? ` → ${field.newName || '未填'}` : ''})`);
        return `${doc.name || '未填文件名稱'}(欄位：${fields.join('、') || '未填'})`;
      }).join('、');
  }

  function ocrExpansionFteText() {
    const prior = S.ocr.previousFte === '' ? null : Number(S.ocr.previousFte);
    const priorValid = prior !== null && Number.isFinite(prior) && prior >= 0;
    const added = S.ocr.hasNewFte === '是' && totalUserFte().validRows ? totalUserFte().totalFte : null;
    const change = S.ocr.hasNewFte === '否' ? '本次沒有新增 FTE'
      : added !== null ? `本次新增 ${fmtN(added, 2)} FTE` : '本次新增 FTE 尚未填妥';
    return `${priorValid ? `前案 ${fmtN(prior, 2)} FTE；` : '前案 FTE 未提供；'}${change}${priorValid && (S.ocr.hasNewFte === '否' || added !== null)
      ? `；全案合計 ${fmtN(prior + (added || 0), 2)} FTE` : ''}`;
  }

  function needsOcrVerifyStep() {
    const o = S.ocr || {};
    if (o.isExpansion === '是') {
      if (o.expansionMode === 'cross_unit') {
        return (o.newDocuments || []).some(docPass);
      }
      return true;
    }
    return (o.docs || []).some(docPass);
  }

  /* ---------- 卡片狀態短文案（與右側看板／快篩膠囊一致，避免重複長文） ---------- */
  function shortOcrDocStatusText(info) {
    if (!info) return '待填寫';
    switch (info.state) {
      case 'ready': return '✓ 符合';
      case 'tech_pass_pending': return '✓ 符合(待補串接)';
      case 'improve_quality': return '⚠ 建議改善品質';
      case 'unqualified': return '↗ 另案評估';
      case 'non_ocr': return info.isComplete ? '↗ 另案評估' : '↗ 另案評估(待補)';
      case 'incomplete_spec': return '待填快篩';
      default: return '待填寫';
    }
  }

  /* ---------- 驗測所需欄位表與示意圖（供 P3-OCR-2 使用） ---------- */
  function renderOcrFieldsAndLayoutHtml(targetFields, layoutImages, docIdx, kind = 'doc') {
    const fields = Array.isArray(targetFields) ? targetFields : [];
    const images = Array.isArray(layoutImages) ? layoutImages : [];
    return `
      <!-- 驗測所需欄位清單 -->
      <div class="ocr-target-fields-section">
        <div class="ocr-section-head">
          <div>
            <strong>驗測所需欄位</strong>
            ${kind === 'expPrev' ? '<span class="badge-opt">沿用免重填</span>' : '<span class="req">*</span><span class="sub-hint">至少填 1 個欲辨識欄位名稱(如日期、金額)，其餘可後補</span>'}
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap">
            ${kind === 'expPrev' ? `<button type="button" class="btn btn-secondary btn-sm" data-act="sync-exp-fields-to-target" data-exp-index="${docIdx}" title="將前頁保留、新增與修改後的欄位名稱同步至此驗測表">⇩ 同步欄位異動名單</button>` : ''}
            <button type="button" class="btn btn-secondary btn-sm" data-act="fill-ocr-sample-fields" data-doc-idx="${docIdx}" data-field-kind="${kind}" title="示範姓名、身分證(含遮蔽範例)、日期與金額的標準寫法">＋ 帶入常見欄位範例</button>
            <button type="button" class="btn btn-secondary btn-sm" data-act="add-ocr-field" data-doc-idx="${docIdx}" data-field-kind="${kind}">＋ 新增欲辨識欄位</button>
          </div>
        </div>
        <div class="v5-tier-l3">
          <details class="v5-opt-fold ocr-batch-paste-fold" style="margin-bottom:10px">
            <summary>📋 從 Excel／清單一次貼上多個欄位名稱(批次建立) <span class="badge-opt">輔助</span></summary>
            <div class="ocr-batch-paste-body" style="margin-top:8px">
              <textarea class="auto-grow-ta" rows="3" data-batch-paste-input placeholder="每行貼上一個欄位名稱，例如：&#10;權利人姓名&#10;身分證字號&#10;地號&#10;面積(平方公尺)"></textarea>
              <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-top:6px;flex-wrap:wrap">
                <span class="sub-hint">自動忽略空白行與開頭編號，採追加方式不覆蓋既有欄位</span>
                <button type="button" class="btn btn-primary btn-sm" data-act="batch-paste-ocr-fields" data-doc-list="${esc(kind)}" data-doc-index="${docIdx}">批次加入欄位</button>
              </div>
            </div>
          </details>
          <div class="ocr-tf-list">
            ${fields.map((f, fIdx) => {
              const hasMasked = Boolean(String(f.maskedContent || '').trim());
              const hasExample = Boolean(String(f.exampleAnswer || '').trim());
              const hasNotes = Boolean(String(f.notes || '').trim());
              const extraCount = (hasMasked ? 1 : 0) + (hasExample ? 1 : 0) + (hasNotes ? 1 : 0);
              const isExtraOpen = Boolean(f.hasPii === '有' || f.hasPii === '是' || hasMasked || hasExample || hasNotes);
              const extraSummary = extraCount > 0 ? `(已填 ${extraCount} 項)` : '(可後補)';
              return `
                <div class="ocr-tf-item ${isExtraOpen ? 'is-open' : ''}">
                  <div class="ocr-tf-main">
                    <span class="ocr-tf-num">${fIdx + 1}</span>
                    <input type="text" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" data-fkey="name" value="${esc(f.name)}" placeholder="欲擷取欄位名稱${kind === 'expPrev' ? '' : '(必填)'}，例：建物標示面積、身分證字號" aria-label="第 ${fIdx + 1} 個欲擷取欄位名稱">
                    <div class="v5-seg-group v5-seg-compact" role="radiogroup" aria-label="是否含機敏資料(含個資)">
                      <label class="v5-seg-opt ${f.hasPii === '無' ? 'is-active' : ''}">
                        <input type="radio" name="pii_${kind}_${docIdx}_${fIdx}" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" data-fkey="hasPii" value="無" ${f.hasPii === '無' ? 'checked' : ''}>
                        <span>無機敏資料</span>
                      </label>
                      <label class="v5-seg-opt ${f.hasPii === '有' ? 'is-active' : ''}">
                        <input type="radio" name="pii_${kind}_${docIdx}_${fIdx}" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" data-fkey="hasPii" value="有" ${f.hasPii === '有' ? 'checked' : ''}>
                        <span>需遮蔽</span>
                      </label>
                      <label class="v5-seg-opt ${f.hasPii === '有_不需遮蔽' ? 'is-active' : ''}">
                        <input type="radio" name="pii_${kind}_${docIdx}_${fIdx}" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" data-fkey="hasPii" value="有_不需遮蔽" ${f.hasPii === '有_不需遮蔽' ? 'checked' : ''}>
                        <span>不需遮蔽</span>
                      </label>
                    </div>
                    <button type="button" class="btn btn-secondary btn-sm ocr-tf-more-btn" data-act="toggle-ocr-tf-extra">補充${extraSummary}</button>
                    ${fields.length > 1
                      ? `<button type="button" class="btn-icon" data-act="del-ocr-field" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" title="刪除此欄位" aria-label="刪除第 ${fIdx + 1} 個欄位">✕</button>`
                      : '<span aria-hidden="true"></span>'}
                  </div>
                  <div class="ocr-tf-extra">
                    <div class="u-field">
                      <label class="u-field-lbl">需遮蔽內容 <span class="badge-opt">可後補</span></label>
                      <textarea class="auto-grow-ta" rows="1" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" data-fkey="maskedContent" placeholder="${f.hasPii === '有' ? '例：王○明、遮蔽身分證字號' : (f.hasPii === '有_不需遮蔽' ? '無須遮蔽' : '選「需遮蔽」時填寫')}" ${f.hasPii === '有' ? '' : 'disabled'}>${esc(f.maskedContent)}</textarea>
                    </div>
                    <div class="u-field">
                      <label class="u-field-lbl">正確答案範例 <span class="badge-opt">可後補</span></label>
                      <input type="text" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" data-fkey="exampleAnswer" value="${esc(f.exampleAnswer)}" placeholder="例：25.5 坪">
                    </div>
                    <div class="u-field">
                      <label class="u-field-lbl">備註說明 <span class="badge-opt">可後補</span></label>
                      <textarea class="auto-grow-ta" rows="1" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-fidx="${fIdx}" data-fkey="notes" placeholder="例：首頁第二列，民國年轉西元年">${esc(f.notes)}</textarea>
                    </div>
                  </div>
                </div>
              `;
            }).join('')}
          </div>
        </div>
      </div>

      <!-- 擷取欄位位置示意圖(選填摺疊) -->
      <details class="v5-opt-fold ocr-layout-fold" ${images.length ? 'open' : ''} style="margin-top:12px">
        <summary>擷取欄位位置示意圖(選填)${images.length ? `｜已上傳 ${images.length} 張` : ''}</summary>
        <div class="ocr-layout-section v5-tier-l3" style="margin-top:8px">
          <div class="ocr-section-head">
            <div>
              <span class="sub-hint">上傳文件標註圖，若欄位位置不固定，可提供代表性範例並備註欄位會依版面變動</span>
            </div>
            <label class="btn btn-secondary btn-sm attachment-upload">
              ＋ 上傳位置示意圖
              <input type="file" data-ocr-layout-upload="${docIdx}" data-layout-kind="${kind}" accept="image/png,image/jpeg,.png,.jpg,.jpeg" hidden>
            </label>
          </div>
          <div class="ocr-layout-gallery">
            ${images.length ? images.map((img, imgIdx) => `
              <div class="ocr-layout-card">
                <div class="ocr-layout-thumb-wrap">
                  <img data-preview-image="${esc(img.id)}" alt="${esc(img.name)}" class="ocr-layout-thumb">
                </div>
                <div class="ocr-layout-info">
                  <span class="ocr-layout-name" title="${esc(img.name)}">${esc(img.name)}</span>
                  <button type="button" class="btn-icon" data-act="del-ocr-layout-img" data-field-kind="${kind}" data-doc-idx="${docIdx}" data-img-idx="${imgIdx}" title="刪除示意圖">✕</button>
                </div>
              </div>
            `).join('') : '<div class="ocr-layout-empty">尚未上傳示意圖(可上傳 PNG / JPG 格式截圖)</div>'}
          </div>
        </div>
      </details>
    `;
  }

  /* ---------- 串接步驟（共用於流程分組與擴充新增文件） ---------- */
  function renderInlineTransferSelect(obj, idx, mode, dk, customPlaceholder, disabled = false) {
    const rawVal = disabled ? '' : String(obj[dk] || '').trim();
    const isStandard = OCR_TRANSFER_METHODS.includes(rawVal);
    const isCustom = Boolean(rawVal && !isStandard && rawVal !== '無');
    const selectVal = isStandard ? rawVal : (isCustom ? '__other__' : '');
    const isFlowGroup = mode === 'flowGroup';
    const selAttrs = isFlowGroup
      ? `data-flow-group="${idx}" data-fg-key="${dk}" data-fg-transfer="1"`
      : `data-doc-list="${mode}" data-doc="${idx}" data-dk="${dk}" data-transfer-select="1"`;
    const customAttrs = isFlowGroup
      ? `data-flow-group="${idx}" data-fg-custom="${dk}"`
      : `data-doc-list="${mode}" data-doc-custom="${idx}" data-dk-custom="${dk}"`;
    return `<span class="ocr-gs-control">
      <select class="ocr-gs-select" ${selAttrs} ${disabled ? 'disabled' : ''}>
        <option value="">▾ 選擇傳輸方式…</option>
        ${OCR_TRANSFER_METHODS.map(opt => `<option value="${esc(opt)}" ${selectVal === opt ? 'selected' : ''}>${esc(opt)}</option>`).join('')}
        <option value="__other__" ${selectVal === '__other__' ? 'selected' : ''}>其他(自行輸入)</option>
      </select>
      <input type="text" class="ocr-gs-input ocr-transfer-custom-input" ${customAttrs} value="${isCustom ? esc(rawVal) : ''}" placeholder="${esc(customPlaceholder || '請自行輸入傳輸方式')}" ${(!isCustom || disabled) ? 'hidden' : ''} ${disabled ? 'disabled' : ''}>
    </span>`;
  }

  function computeOcrSysStepStates(d) {
    const step1 = Boolean(String(d.sourceA || '').trim() && String(d.transferAB2 || '').trim() && String(d.storageB2 || '').trim());
    const step2 = Boolean(String(d.transferB2C || '').trim() && String(d.transferCD || '').trim() && String(d.storageD || '').trim());
    const activeStep = !step1 ? 1 : (!step2 ? 2 : 0);
    return { step1, step2, activeStep };
  }

  function updateOcrGuidedStepDom(panel, obj) {
    if (!panel || !obj) return;
    const st = computeOcrSysStepStates(obj);
    const gsWrap = panel.querySelector('.ocr-guided-steps');
    const prefix = (gsWrap && gsWrap.dataset.gsPrefix !== undefined)
      ? gsWrap.dataset.gsPrefix
      : (panel.dataset.stepPrefix !== undefined ? panel.dataset.stepPrefix : '4');
    [1, 2].forEach(num => {
      const item = panel.querySelector(`[data-gs-step="${num}"]`);
      if (!item) return;
      const done = st[`step${num}`];
      const isCur = st.activeStep === num;
      item.classList.toggle('is-done', done);
      item.classList.toggle('is-current', isCur);
      const numEl = item.querySelector('.ocr-gs-num');
      if (numEl) numEl.textContent = done ? '✓' : (prefix ? `${prefix}.${num}` : String(num));
      const tagEl = item.querySelector('.ocr-gs-status');
      if (tagEl) {
        tagEl.textContent = done ? '✓ 已完成' : '待填寫';
      }
    });
  }

  function renderGuidedStepsBodyHtml(obj, idx, mode, stepPrefix = '4') {
    const isFlowGroup = mode === 'flowGroup';
    const st = computeOcrSysStepStates(obj);
    const stepClass = (num) => (st[`step${num}`] ? 'is-done' : (st.activeStep === num ? 'is-current' : ''));
    const stepStatus = (num) => (st[`step${num}`] ? '✓ 已完成' : '待填寫');
    const stepNumLabel = (num) => (stepPrefix ? `${stepPrefix}.${num}` : String(num));

    const inpAttrs = (dk) => isFlowGroup
      ? `data-flow-group="${idx}" data-fg-key="${dk}"`
      : `data-doc-list="${mode}" data-doc="${idx}" data-dk="${dk}"`;
    const chipBtn = (dk, text) => isFlowGroup
      ? `<button type="button" class="ocr-gs-chip" data-act="ocr-fg-chip" data-fg-idx="${idx}" data-dk="${dk}" data-val="${esc(text)}">＋ ${esc(text)}</button>`
      : `<button type="button" class="ocr-gs-chip" data-act="ocr-sys-chip" data-doc-list="${mode}" data-doc-idx="${idx}" data-dk="${dk}" data-val="${esc(text)}">＋ ${esc(text)}</button>`;
    const presetAct = isFlowGroup ? 'apply-ocr-fg-preset' : 'apply-ocr-sys-preset';
    const presetTarget = isFlowGroup ? `data-fg-idx="${idx}"` : `data-doc-list="${mode}" data-doc-idx="${idx}"`;
    const tempToggleAttrs = isFlowGroup
      ? `data-fg-temp-toggle="${idx}"`
      : `data-doc-list="${mode}" data-doc-temp-toggle="${idx}"`;
    const hasTemp = Boolean(obj.hasTempStorage || String(obj.tempStorage || '').trim());

    return `
      <div class="ocr-sys-preset-bar" role="group" aria-label="常見串接情境快速套用">
        <button type="button" class="v3-chip" data-act="${presetAct}" data-preset="api" ${presetTarget}>🏢 系統自動 API 串接</button>
        <button type="button" class="v3-chip" data-act="${presetAct}" data-preset="folder" ${presetTarget}>📂 共用資料夾／批次交換</button>
        <button type="button" class="v3-chip" data-act="${presetAct}" data-preset="unsure" ${presetTarget}>❓ 還不確定技術串接(待 IT 確認)</button>
      </div>

      <div class="ocr-guided-steps" data-gs-prefix="${esc(stepPrefix)}">
        <div class="ocr-gs-item ${stepClass(1)}" data-gs-step="1">
          <div class="ocr-gs-head">
            <div class="ocr-gs-head-left">
              <span class="ocr-gs-num">${st.step1 ? '✓' : esc(stepNumLabel(1))}</span>
              <span class="ocr-gs-title">進件取得與儲存(As-Is)</span>
            </div>
            <span class="u-hint-tag ocr-gs-status ${st.step1 ? 'is-ok' : 'is-info'}">${stepStatus(1)}</span>
          </div>
          <div class="v5-tier-l3">
            <div class="u-grid-3" style="margin-top:8px">
              <div class="u-field">
                <label class="u-field-lbl">文件來源 (A)<span class="req">*</span></label>
                <input type="text" ${inpAttrs('sourceA')} value="${esc(obj.sourceA)}" placeholder="例：臨櫃紙本掃描" aria-label="文件來源 A">
              </div>
              <div class="u-field">
                <label class="u-field-lbl">文件儲存系統 (B)<span class="req">*</span></label>
                <input type="text" ${inpAttrs('storageB2')} value="${esc(obj.storageB2)}" placeholder="例：行內影像歸檔庫、共用資料夾" aria-label="文件儲存系統 B">
              </div>
              <div class="u-field">
                <label class="u-field-lbl">登打資訊系統<span class="u-opt">選填</span></label>
                <input type="text" ${inpAttrs('entrySystem')} value="${esc(obj.entrySystem || '')}" placeholder="例：信託核心系統、徵審系統" aria-label="登打資訊系統">
              </div>
            </div>
            <div class="u-grid-2" style="margin-top:8px">
              <div class="u-field">
                <label class="u-field-lbl">進件傳送方式 (A→B)<span class="req">*</span></label>
                ${renderInlineTransferSelect(obj, idx, mode, 'transferAB2', '請輸入 A→B 傳送方式')}
              </div>
              <div class="u-field ocr-temp-toggle-field">
                <label class="u-field-lbl">中繼暫存區<span class="u-opt">選填</span></label>
                <label class="ocr-temp-check-lbl">
                  <input type="checkbox" ${tempToggleAttrs} ${hasTemp ? 'checked' : ''}>
                  <span>流程中需經過中繼暫存位置(非主流情境再勾選)</span>
                </label>
              </div>
            </div>
            ${hasTemp ? `
              <div class="u-grid-2" style="margin-top:8px">
                <div class="u-field">
                  <label class="u-field-lbl">中繼暫存位置<span class="u-opt">選填</span></label>
                  <input type="text" ${inpAttrs('tempStorage')} value="${esc(obj.tempStorage || '')}" placeholder="例：掃描平台暫存區、SFTP 中繼資料夾" aria-label="中繼暫存位置">
                </div>
              </div>
            ` : ''}
            <div class="ocr-gs-chips" style="margin-top:6px">
              <span class="ocr-gs-chip-label">A 快選：</span>
              ${chipBtn('sourceA', '臨櫃收件掃描')}${chipBtn('sourceA', '客戶網銀／App 上傳')}${chipBtn('sourceA', 'Email 收到 PDF')}
              <span class="ocr-gs-chip-sep">｜</span>
              <span class="ocr-gs-chip-label">B 快選：</span>
              ${chipBtn('storageB2', '行內影像歸檔庫')}${chipBtn('storageB2', '部門共用資料夾')}${chipBtn('storageB2', '待與 IT 規劃')}
            </div>
          </div>
        </div>

        <div class="ocr-gs-item ${stepClass(2)}" data-gs-step="2">
          <div class="ocr-gs-head">
            <div class="ocr-gs-head-left">
              <span class="ocr-gs-num">${st.step2 ? '✓' : esc(stepNumLabel(2))}</span>
              <span class="ocr-gs-title">OCR 辨識與處理(To-Be)</span>
            </div>
            <span class="u-hint-tag ocr-gs-status ${st.step2 ? 'is-ok' : 'is-info'}">${stepStatus(2)}</span>
          </div>
          <div class="v5-tier-l3">
            <div class="ocr-tobe-flow-row" style="margin-top:8px">
              <div class="u-field">
                <label class="u-field-lbl">OCR 系統文件取得方式 (B→C)<span class="req">*</span></label>
                ${renderInlineTransferSelect(obj, idx, mode, 'transferB2C', '請輸入 B→C 取得方式')}
              </div>
              <div class="ocr-tobe-arrow" aria-hidden="true">→</div>
              <div class="u-field">
                <label class="u-field-lbl">OCR 辨識處理系統 (C)<span class="u-opt">系統固定</span></label>
                <div class="ocr-fixed-sys-box">智金處 OCR 辨識系統</div>
              </div>
              <div class="ocr-tobe-arrow" aria-hidden="true">→</div>
              <div class="u-field">
                <label class="u-field-lbl">OCR 辨識結果輸出方式 (C→D)<span class="req">*</span></label>
                ${renderInlineTransferSelect(obj, idx, mode, 'transferCD', '請輸入 C→D 輸出方式')}
              </div>
              <div class="ocr-tobe-arrow" aria-hidden="true">→</div>
              <div class="u-field">
                <label class="u-field-lbl">OCR 辨識結果儲存位置 (D)<span class="req">*</span></label>
                <input type="text" ${inpAttrs('storageD')} value="${esc(obj.storageD)}" placeholder="例：信託核心系統" aria-label="OCR 辨識結果儲存位置 D">
              </div>
            </div>
            <div class="ocr-gs-chips" style="margin-top:6px">
              <span class="ocr-gs-chip-label">D 儲存快選：</span>
              ${chipBtn('storageD', '寫回既有業務系統')}${chipBtn('storageD', '產出 Excel 放共用資料夾')}${chipBtn('storageD', '於網頁平台檢視下載')}
            </div>
          </div>
        </div>
      </div>
    `;
  }

  function renderOcrDocSystemsHtml(d, i, listKind = 'expNew') {
    const isNonOcr = d.isOcr === '否';
    const panelId = `ocr-expnew-systems-panel-${i}`;
    return `
      <div class="ocr-systems-panel" id="${panelId}" data-step-prefix="2" ${isNonOcr ? 'hidden' : ''}>
        <div class="ocr-systems-panel-head">
          <div>
            <strong>辨識文件輸入與輸出(從哪來、去哪裡) <span class="req">*</span></strong>
          </div>
          ${i > 0 ? `<button type="button" class="btn btn-secondary btn-sm" data-act="copy-first-ocr-sys" data-doc-list="${listKind}" data-doc-idx="${i}">套用第 1 項新增文件的輸入輸出設定</button>` : ''}
        </div>
        ${renderGuidedStepsBodyHtml(d, i, listKind, '2')}
      </div>
    `;
  }

  /* ---------- ❷ 精簡版快篩卡片（新案專用：只含基本規格快篩，不含串接/成本/驗測表） ---------- */
  function renderScreeningDocCardHtml(d, i, totalCount = 1) {
    const isCollapsed = totalCount > 1 && i < totalCount - 1 && d._collapsed !== false;
    const stInfo = ocrDocCompletionInfo(d);
    const cat = ocrDocCategory(d);
    return `
      <div class="ocr-doc-card ${isCollapsed ? 'is-collapsed' : ''}" id="ocr-doc-card-${i}" data-doc-index="${i}" data-doc-list="doc">
        <div class="ocr-doc-card-head" data-act="toggle-ocr-card" data-doc-list="doc" data-card-idx="${i}" style="cursor:pointer" title="點擊展開／收合此文件卡片">
          <div class="ocr-doc-badge">
            <span class="ocr-doc-num">${i + 1}</span>
            <strong class="ocr-doc-title-preview" id="ocr-doc-title-${i}">${esc(d.name || '(尚未填寫文件名稱)')}</strong>
            <span class="ocr-doc-vol-pill" id="ocr-doc-vol-${i}" ${d.volume ? '' : 'hidden'}>${esc(d.volume || '')} 件/月</span>
            <span class="${stInfo.cls}" id="docst-${i}">${esc(shortOcrDocStatusText(stInfo))}</span>
          </div>
          <div class="ocr-doc-actions" onclick="event.stopPropagation()">
            <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-ocr-card" data-doc-list="doc" data-card-idx="${i}">
              ${isCollapsed ? '展開' : '收合'}
            </button>
            <button type="button" class="btn-icon" data-act="move-ocr-doc" data-doc-list="doc" data-doc-index="${i}" data-direction="-1" aria-label="將第 ${i + 1} 份文件上移" ${i === 0 ? 'disabled' : ''}>↑</button>
            <button type="button" class="btn-icon" data-act="move-ocr-doc" data-doc-list="doc" data-doc-index="${i}" data-direction="1" aria-label="將第 ${i + 1} 份文件下移" ${i === totalCount - 1 ? 'disabled' : ''}>↓</button>
            ${totalCount > 1 ? `<button type="button" class="btn-icon" data-deldoc="${i}" title="刪除此文件" aria-label="刪除第 ${i + 1} 份文件">✕</button>` : ''}
          </div>
        </div>

        <div class="ocr-doc-card-body" ${isCollapsed ? 'hidden' : ''}>
          <div class="v5-doc-q-grid">
            <div class="field" style="margin-bottom:0">
              <label class="lbl">1. 文件名稱 <span class="req">*</span></label>
              <input type="text" data-doc-list="doc" data-doc="${i}" data-dk="name" value="${esc(d.name)}" placeholder="例：建物登記謄本、薪資證明">
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">2. 每月文件數量 <span class="req">*</span></label>
              <div class="v5-unit-input">
                <input type="number" min="1" step="1" data-doc-list="doc" data-doc="${i}" data-dk="volume" value="${esc(d.volume)}" placeholder="例：400">
                <span class="v5-unit-suffix">份／月</span>
              </div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">3. 是否僅需辨識文件欄位？ <span class="req">*</span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="是否僅需辨識文件欄位">
                <label class="v5-seg-opt ${d.isOcr === '是' ? 'is-active' : ''}">
                  <input type="radio" name="doc_isOcr_${i}" data-doc-list="doc" data-doc="${i}" data-dk="isOcr" value="是" ${d.isOcr === '是' ? 'checked' : ''}>
                  <span>是</span>
                </label>
                <label class="v5-seg-opt ${d.isOcr === '否' ? 'is-active' : ''}">
                  <input type="radio" name="doc_isOcr_${i}" data-doc-list="doc" data-doc="${i}" data-dk="isOcr" value="否" ${d.isOcr === '否' ? 'checked' : ''}>
                  <span>否</span>
                </label>
              </div>
              <div class="v5-field-subhint">若另需辨識圖像或人臉，請選否。</div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">4. 文件的手寫比例 <span class="req">*</span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="文件的手寫比例">
                <label class="v5-seg-opt ${d.printed === '是' ? 'is-active' : ''}">
                  <input type="radio" name="doc_printed_${i}" data-doc-list="doc" data-doc="${i}" data-dk="printed" value="是" ${d.printed === '是' ? 'checked' : ''}>
                  <span>純印刷體</span>
                </label>
                <label class="v5-seg-opt ${d.printed === '少量手寫' ? 'is-active' : ''}">
                  <input type="radio" name="doc_printed_${i}" data-doc-list="doc" data-doc="${i}" data-dk="printed" value="少量手寫" ${d.printed === '少量手寫' ? 'checked' : ''}>
                  <span>少量手寫</span>
                </label>
                <label class="v5-seg-opt ${d.printed === '否' ? 'is-active' : ''}">
                  <input type="radio" name="doc_printed_${i}" data-doc-list="doc" data-doc="${i}" data-dk="printed" value="否" ${d.printed === '否' ? 'checked' : ''}>
                  <span>大量手寫</span>
                </label>
              </div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">5. 版面複雜度 <span class="req">*</span><span class="inline-tip-wrap"><button type="button" class="inline-tip-btn" aria-label="查看難度範例">?</button><span class="inline-tip-pop"><b>簡單：</b>401 申報表、身分證<br><b>中等：</b>發票、土地建物謄本<br><b>較複雜：</b>自編財報、稅務簽證報告</span></span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="版面複雜度">
                <label class="v5-seg-opt ${d.complexity === '低' ? 'is-active' : ''}">
                  <input type="radio" name="doc_comp_${i}" data-doc-list="doc" data-doc="${i}" data-dk="complexity" value="低" ${d.complexity === '低' ? 'checked' : ''}>
                  <span>簡單</span>
                </label>
                <label class="v5-seg-opt ${d.complexity === '中' ? 'is-active' : ''}">
                  <input type="radio" name="doc_comp_${i}" data-doc-list="doc" data-doc="${i}" data-dk="complexity" value="中" ${d.complexity === '中' ? 'checked' : ''}>
                  <span>中等</span>
                </label>
                <label class="v5-seg-opt ${d.complexity === '高' ? 'is-active' : ''}">
                  <input type="radio" name="doc_comp_${i}" data-doc-list="doc" data-doc="${i}" data-dk="complexity" value="高" ${d.complexity === '高' ? 'checked' : ''}>
                  <span>較複雜</span>
                </label>
              </div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">6. 文件影像是否清晰？ <span class="req">*</span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="文件影像是否清晰">
                <label class="v5-seg-opt ${d.clear === '是' ? 'is-active' : ''}">
                  <input type="radio" name="doc_clear_${i}" data-doc-list="doc" data-doc="${i}" data-dk="clear" value="是" ${d.clear === '是' ? 'checked' : ''}>
                  <span>清晰</span>
                </label>
                <label class="v5-seg-opt ${d.clear === '否' ? 'is-active' : ''}">
                  <input type="radio" name="doc_clear_${i}" data-doc-list="doc" data-doc="${i}" data-dk="clear" value="否" ${d.clear === '否' ? 'checked' : ''}>
                  <span>不清晰</span>
                </label>
              </div>
              <div class="v5-field-subhint">請留意模糊、反光或印章遮擋。建議掃描解析度 ≥ 300 DPI。</div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">7. 預計辨識時間 <span class="badge-opt">選填</span></label>
              <div class="v5-unit-input">
                <input type="number" min="0" step="any" data-doc-list="doc" data-doc="${i}" data-dk="expectedSeconds" data-doc-field="expectedSeconds" value="${esc(d.expectedSeconds ?? '')}" placeholder="例：5">
                <span class="v5-unit-suffix">秒／份</span>
              </div>
            </div>
          </div>

          ${cat === 'improve_quality' ? `
            <div class="notice warn" style="margin:10px 0 0 0;font-size:12.5px;background:#fffbeb;border-color:#fcd34d;color:#92400e">
              ⚠ <b>建議改善文件品質後再提案</b>：本文件清晰度不足(或有影印失真／印章覆蓋)，將不列入本次 OCR 快速申請與成本試算。
            </div>` : (cat === 'other_eval' ? `
            <div class="notice warn" style="margin:10px 0 0 0;font-size:12.5px;background:#fef2f2;border-color:#fca5a5;color:#991b1b">
              ↗ <b>另案評估</b>：${d.isOcr === '否' ? '非文件辨識技術需求' : '大量手寫'}，將不列入本次 OCR 快速申請表(可另填一般需求申請表評估)。
            </div>` : '')}
        </div>
      </div>
    `;
  }

  /* ---------- 擴充案：新增全新文件卡片（含串接與成本；驗測表移至 P3-OCR-2） ---------- */
  function renderExpNewDocCardHtml(d, i, totalCount = 1) {
    const isCollapsed = totalCount > 1 && i < totalCount - 1 && d._collapsed !== false;
    const stInfo = ocrDocCompletionInfo(d);
    const cat = ocrDocCategory(d);
    return `
      <div class="ocr-doc-card ${isCollapsed ? 'is-collapsed' : ''}" id="ocr-expnew-card-${i}" data-doc-index="${i}" data-doc-list="expNew">
        <div class="ocr-doc-card-head" data-act="toggle-ocr-card" data-doc-list="expNew" data-card-idx="${i}" style="cursor:pointer" title="點擊展開／收合此文件卡片">
          <div class="ocr-doc-badge">
            <span class="ocr-doc-num">${i + 1}</span>
            <strong class="ocr-doc-title-preview" id="ocr-expnew-doc-title-${i}">${esc(d.name || '(尚未填寫文件名稱)')}</strong>
            <span class="ocr-doc-vol-pill" id="ocr-expnew-doc-vol-${i}" ${d.volume ? '' : 'hidden'}>${esc(d.volume || '')} 件/月</span>
            <span class="${stInfo.cls}" id="expnew-docst-${i}">${esc(shortOcrDocStatusText(stInfo))}</span>
          </div>
          <div class="ocr-doc-actions" onclick="event.stopPropagation()">
            <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-ocr-card" data-doc-list="expNew" data-card-idx="${i}">
              ${isCollapsed ? '展開' : '收合'}
            </button>
            <button type="button" class="btn-icon" data-act="move-ocr-doc" data-doc-list="expNew" data-doc-index="${i}" data-direction="-1" aria-label="上移" ${i === 0 ? 'disabled' : ''}>↑</button>
            <button type="button" class="btn-icon" data-act="move-ocr-doc" data-doc-list="expNew" data-doc-index="${i}" data-direction="1" aria-label="下移" ${i === totalCount - 1 ? 'disabled' : ''}>↓</button>
            <button type="button" class="btn-icon" data-act="del-exp-doc" data-exp-doc="new" data-exp-index="${i}" title="刪除此新增文件" aria-label="刪除第 ${i + 1} 份本次新增文件">✕</button>
          </div>
        </div>

        <div class="ocr-doc-card-body" ${isCollapsed ? 'hidden' : ''}>
          <div class="v5-doc-q-grid">
            <div class="field" style="margin-bottom:0">
              <label class="lbl">1. 文件名稱 <span class="req">*</span></label>
              <input type="text" data-doc-list="expNew" data-doc="${i}" data-dk="name" value="${esc(d.name)}" placeholder="例：建物登記謄本、薪資證明">
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">2. 每月文件數量 <span class="req">*</span></label>
              <div class="v5-unit-input">
                <input type="number" min="1" step="1" data-doc-list="expNew" data-doc="${i}" data-dk="volume" value="${esc(d.volume)}" placeholder="例：400">
                <span class="v5-unit-suffix">份／月</span>
              </div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">3. 是否僅需辨識文件欄位？ <span class="req">*</span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="是否僅需辨識文件欄位">
                <label class="v5-seg-opt ${d.isOcr === '是' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_isOcr_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="isOcr" value="是" ${d.isOcr === '是' ? 'checked' : ''}>
                  <span>是</span>
                </label>
                <label class="v5-seg-opt ${d.isOcr === '否' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_isOcr_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="isOcr" value="否" ${d.isOcr === '否' ? 'checked' : ''}>
                  <span>否</span>
                </label>
              </div>
              <div class="v5-field-subhint">若另需辨識圖像或人臉，請選否。</div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">4. 文件的手寫比例 <span class="req">*</span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="文件的手寫比例">
                <label class="v5-seg-opt ${d.printed === '是' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_printed_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="printed" value="是" ${d.printed === '是' ? 'checked' : ''}>
                  <span>純印刷體</span>
                </label>
                <label class="v5-seg-opt ${d.printed === '少量手寫' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_printed_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="printed" value="少量手寫" ${d.printed === '少量手寫' ? 'checked' : ''}>
                  <span>少量手寫</span>
                </label>
                <label class="v5-seg-opt ${d.printed === '否' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_printed_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="printed" value="否" ${d.printed === '否' ? 'checked' : ''}>
                  <span>大量手寫</span>
                </label>
              </div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">5. 版面複雜度 <span class="req">*</span><span class="inline-tip-wrap"><button type="button" class="inline-tip-btn" aria-label="查看難度範例">?</button><span class="inline-tip-pop"><b>簡單：</b>401 申報表、身分證<br><b>中等：</b>發票、土地建物謄本<br><b>較複雜：</b>自編財報、稅務簽證報告</span></span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="版面複雜度">
                <label class="v5-seg-opt ${d.complexity === '低' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_comp_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="complexity" value="低" ${d.complexity === '低' ? 'checked' : ''}>
                  <span>簡單</span>
                </label>
                <label class="v5-seg-opt ${d.complexity === '中' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_comp_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="complexity" value="中" ${d.complexity === '中' ? 'checked' : ''}>
                  <span>中等</span>
                </label>
                <label class="v5-seg-opt ${d.complexity === '高' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_comp_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="complexity" value="高" ${d.complexity === '高' ? 'checked' : ''}>
                  <span>較複雜</span>
                </label>
              </div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">6. 文件影像是否清晰？ <span class="req">*</span></label>
              <div class="v5-seg-group" role="radiogroup" aria-label="文件影像是否清晰">
                <label class="v5-seg-opt ${d.clear === '是' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_clear_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="clear" value="是" ${d.clear === '是' ? 'checked' : ''}>
                  <span>清晰</span>
                </label>
                <label class="v5-seg-opt ${d.clear === '否' ? 'is-active' : ''}">
                  <input type="radio" name="expNew_clear_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="clear" value="否" ${d.clear === '否' ? 'checked' : ''}>
                  <span>不清晰</span>
                </label>
              </div>
              <div class="v5-field-subhint">請留意模糊、反光或印章遮擋。建議掃描解析度 ≥ 300 DPI。</div>
            </div>
            <div class="field" style="margin-bottom:0">
              <label class="lbl">7. 預計辨識時間 <span class="badge-opt">選填</span></label>
              <div class="v5-unit-input">
                <input type="number" min="0" step="any" data-doc-list="expNew" data-doc="${i}" data-dk="expectedSeconds" data-doc-field="expectedSeconds" value="${esc(d.expectedSeconds ?? '')}" placeholder="例：5">
                <span class="v5-unit-suffix">秒／份</span>
              </div>
            </div>
          </div>

          ${renderOcrDocSystemsHtml(d, i, 'expNew')}

          <details class="v5-opt-fold ocr-expnew-cost-fold" ${Boolean(String(d.avgPages ?? '').trim() || String(d.unitCostPerPage ?? '').trim()) ? 'open' : ''} style="margin-top:10px">
            <summary>每份頁數與 OCR 辨識參考成本(選填)${ocrDocUnitCost(d) > 0 ? `｜$${fmtN(ocrDocUnitCost(d), 0)} 元／份` : ''}</summary>
            <div class="ocr-cost-box" style="margin-top:8px">
              <div class="ocr-cost-grid">
                <div class="field" style="margin-bottom:0">
                  <label class="lbl">每份平均頁數(單面) <span class="badge-opt">選填</span></label>
                  <input type="number" min="1" step="1" data-doc-list="expNew" data-doc="${i}" data-dk="avgPages" value="${esc(d.avgPages ?? '')}" placeholder="例：5(雙面 1 張填 2)">
                </div>
                <div class="field" style="margin-bottom:0">
                  <label class="lbl">每頁辨識參考單價 <span class="badge-opt">選填</span></label>
                  <div class="v5-seg-group" role="radiogroup" aria-label="每頁辨識參考單價">
                    <label class="v5-seg-opt ${String(d.unitCostPerPage) === '1' ? 'is-active' : ''}">
                      <input type="radio" name="expNew_ucp_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="unitCostPerPage" value="1" ${String(d.unitCostPerPage) === '1' ? 'checked' : ''}>
                      <span>印刷體(1 元/頁)</span>
                    </label>
                    <label class="v5-seg-opt ${String(d.unitCostPerPage) === '3' ? 'is-active' : ''}">
                      <input type="radio" name="expNew_ucp_${i}" data-doc-list="expNew" data-doc="${i}" data-dk="unitCostPerPage" value="3" ${String(d.unitCostPerPage) === '3' ? 'checked' : ''}>
                      <span>手寫／複雜表(3 元/頁)</span>
                    </label>
                  </div>
                </div>
                <div class="ocr-cost-calc-display" id="ocr-expnew-doc-cost-${i}">
                  <span class="ocr-cost-label">每份辨識參考成本</span>
                  <strong>${ocrDocUnitCost(d) > 0 ? `$${fmtN(ocrDocUnitCost(d), 0)} 元／份` : '—'}</strong>
                  <small>${(ocrDocUnitCost(d) > 0 && isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL)) ? `月估參考 $${fmtN(Math.round(ocrDocUnitCost(d) * Number(d.volume)), 0)} 元` : '填頁數與單價試算'}</small>
                </div>
              </div>
              <div class="ocr-cost-tip">※ 依單面頁數試算，實際單價以驗測為準</div>
            </div>
          </details>
          ${cat === 'improve_quality' ? `
            <div class="notice warn" style="margin:10px 0 0 0;font-size:12.5px;background:#fffbeb;border-color:#fcd34d;color:#92400e">
              ⚠ 建議改善文件品質後再提案(本文件不列入本次擴充)。
            </div>` : (cat === 'other_eval' ? `
            <div class="notice warn" style="margin:10px 0 0 0;font-size:12.5px;background:#fef2f2;border-color:#fca5a5;color:#991b1b">
              ↗ 建議另案評估(本文件不列入本次擴充)。
            </div>` : '')}
        </div>
      </div>
    `;
  }

  function expansionDocsInputTable(kind, title, docs, isCrossUnit = false) {
    if (kind === 'new') {
      const newCards = (docs || []).map((doc, i) => renderExpNewDocCardHtml(doc, i, docs.length)).join('');
      return `<section class="ocr-expansion-docs">
        <div class="ocr-expansion-docs-head"><label class="lbl">${title} <span class="badge-opt">選填</span> <span class="sub-hint">(僅新增全新文件類型時填寫)</span></label><button type="button" class="btn btn-secondary btn-sm" data-act="add-exp-doc" data-exp-doc="new">＋ 新增全新文件</button></div>
        <div class="ocr-docs-container v5-tier-l3">${newCards || '<div class="ocr-exp-doc-empty">無新增全新文件</div>'}</div>
      </section>`;
    }
    const cards = docs.map((doc, i) => `<div class="ocr-exp-doc-card">
      <div class="ocr-exp-doc-title"><label for="ocr-${kind}-doc-${i}">文件 ${i + 1} 名稱<span class="req">*</span></label>
        ${docs.length > 1 ? `<button type="button" class="btn btn-secondary btn-sm" data-act="del-exp-doc" data-exp-doc="${kind}" data-exp-index="${i}" aria-label="刪除第 ${i + 1} 份${title}">刪除文件</button>` : ''}</div>
      <input id="ocr-${kind}-doc-${i}" type="text" data-exp-doc="${kind}" data-exp-index="${i}" data-exp-key="name" value="${esc(doc.name)}" placeholder="${isCrossUnit ? '例：原單位已上線且本單位欲共用之文件名稱(如：建物權狀謄本)' : '例：建物權狀謄本'}">
      <div class="ocr-exp-field-heading">
        <span>${isCrossUnit ? '共用文件之辨識欄位設定 <span class="req">*</span>(保留共用欄位，或新增／修改本單位所需欄位)' : '辨識欄位異動 <span class="req">*</span>(每欄一列，將完整輸出至簡報欄位異動明細表)'}</span>
        <div style="display:flex;gap:6px;flex-wrap:wrap">
          <button type="button" class="btn btn-secondary btn-sm" data-act="add-exp-field" data-exp-doc="${kind}" data-exp-index="${i}">＋ 新增欄位</button>
        </div>
      </div>
      <div class="ocr-exp-field-list">${doc.fieldItems.map((field, fieldIndex) => `<div class="ocr-exp-field-row">
        <span class="ocr-exp-field-number">${fieldIndex + 1}</span>
        <input type="text" data-exp-doc="${kind}" data-exp-index="${i}" data-exp-field="${fieldIndex}" data-exp-key="name" value="${esc(field.name)}" placeholder="例：權利人" aria-label="第 ${i + 1} 份文件第 ${fieldIndex + 1} 個辨識欄位">
        <div class="v5-seg-group v5-seg-compact" role="radiogroup" aria-label="第 ${i + 1} 份文件第 ${fieldIndex + 1} 個欄位異動">
          ${['保留', '新增', '刪除', '修改'].map(change => `<label class="v5-seg-opt ${field.change === change ? 'is-active' : ''}"><input type="radio" name="expChg_${kind}_${i}_${fieldIndex}" data-exp-doc="${kind}" data-exp-index="${i}" data-exp-field="${fieldIndex}" data-exp-key="change" value="${change}" ${field.change === change ? 'checked' : ''}><span>${change}</span></label>`).join('')}
        </div>
        ${field.change === '修改' ? `<input type="text" data-exp-doc="${kind}" data-exp-index="${i}" data-exp-field="${fieldIndex}" data-exp-key="newName" value="${esc(field.newName)}" placeholder="修改後欄位名稱(必填)" aria-label="第 ${i + 1} 份文件第 ${fieldIndex + 1} 個修改後欄位名稱">` : ''}
        ${doc.fieldItems.length > 1 ? `<button type="button" class="btn-icon" data-act="del-exp-field" data-exp-doc="${kind}" data-exp-index="${i}" data-exp-field="${fieldIndex}" aria-label="刪除第 ${i + 1} 份文件第 ${fieldIndex + 1} 個欄位">✕</button>` : ''}
      </div>`).join('')}</div>
    </div>`).join('');
    const buttonText = isCrossUnit ? '＋ 新增共用文件' : '＋ 新增既有文件';
    return `<section class="ocr-expansion-docs">
      <div class="ocr-expansion-docs-head"><label class="lbl">${title}<span class="req">*</span></label><button type="button" class="btn btn-secondary btn-sm" data-act="add-exp-doc" data-exp-doc="${kind}">${buttonText}</button></div>
      ${isCrossUnit ? '<div class="notice info" style="margin:0 0 10px;font-size:12.5px">ℹ <b>跨單位共用說明：</b>如為共用其他單位已上線文件(含新增本單位所需欄位)，僅須於上方標註欄位設定，<b>不須再次填寫 OCR 驗測所需欄位與範例示意</b>。</div>' : ''}
      <div class="ocr-exp-doc-list">${cards}</div>
    </section>`;
  }

  /* ---------- ❹ 辨識文件輸入與輸出（從哪來、去哪裡）（依技術符合文件分組） ---------- */
  function renderFlowSectionHtml(e) {
    const ocrNewCol = (S._secCollapsed && S._secCollapsed.ocrNew) || {};
    const flowCol = !!ocrNewCol.newFlow;
    const qualifiedIndices = e.qualifiedIndices || [];
    if (!qualifiedIndices.length) {
      return `
        <section class="form-section-card ocr-step-card v5-collapsible-sec ${flowCol ? 'is-collapsed' : ''}" id="v3-ocr-flows" data-sec-group="ocrNew" data-sec-key="newFlow">
          <div class="v5-sec-head-bar">
            <h3 class="v5-step-title"><span class="num-badge">4</span>辨識文件輸入與輸出(從哪來、去哪裡)</h3>
            <div class="v5-sec-head-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrNew" data-sec-key="newFlow">${flowCol ? '展開' : '收合'}</button>
            </div>
          </div>
          <div class="v5-collapsible-summary">完成第 2 區技術快篩後將自動帶出技術符合文件與輸入輸出設定</div>
          <div class="v5-collapsible-body v5-tier-l2" style="margin-top:8px">
            <div class="ocr-flow-empty">完成上方「第 2 區 文件辨識需求評估」並至少有 1 種「技術符合」文件後，此區將自動帶出文件並設定辨識文件輸入與輸出。</div>
            ${(S.ocr || {}).isExpansion === '否' ? uiFoldHtml() : ''}
          </div>
        </section>`;
    }

    const o = S.ocr;
    const sameAll = o.sameFlowForAll !== false;
    const groups = Array.isArray(o.flowGroups) && o.flowGroups.length ? o.flowGroups : [];
    const docLabel = (di) => {
      const d = o.docs[di];
      return (d?.name || '').trim() || `第 ${di + 1} 項文件`;
    };
    const docSysMeta = (di) => {
      const d = o.docs[di] || {};
      const src = String(d.storageB2 || d.sourceA || '').trim();
      const dst = String(d.storageD || '').trim();
      if (src && dst) return `${src} → ${dst}`;
      if (src || dst) return src || dst;
      return '待填串接系統';
    };

    const qualifiedChips = qualifiedIndices.map(di =>
      `<span class="ocr-qualified-chip">✓ ${esc(docLabel(di))} <small class="ocr-chip-sys">(${esc(docSysMeta(di))})</small></span>`
    ).join('');
    const summaryNames = qualifiedIndices.map(di => `${docLabel(di)}(${docSysMeta(di)})`).join('、');

    // 多流程模式下檢查是否有尚未指定流程的技術符合文件
    let uncoveredHtml = '';
    if (!sameAll) {
      const covered = new Set();
      groups.forEach(g => (g.docIndices || []).forEach(di => { if (qualifiedIndices.includes(di)) covered.add(di); }));
      const uncovered = qualifiedIndices.filter(di => !covered.has(di));
      if (uncovered.length) {
        uncoveredHtml = `<div class="notice warn" style="margin:8px 0;font-size:12.5px">⚠ 尚有 <b>${uncovered.length} 種</b>技術符合文件未指定輸入與輸出流程：${uncovered.map(di => `<b>${esc(docLabel(di))}</b>`).join('、')}，請於下方勾選歸屬。</div>`;
      }
    }

    const visibleGroups = sameAll ? (groups.length ? [groups[0]] : []) : groups;
    const groupsHtml = visibleGroups.map((g, gi) => {
      const gIdx = groups.indexOf(g);
      const assigned = new Set(sameAll ? qualifiedIndices : (g.docIndices || []).filter(di => qualifiedIndices.includes(di)));
      const selectorHtml = (!sameAll && qualifiedIndices.length > 1) ? `
        <div class="ocr-fg-doc-picker">
          <span class="ocr-fg-picker-label">勾選適用此輸入與輸出流程的文件：</span>
          <div class="ocr-fg-checkboxes">
            ${qualifiedIndices.map(di => `
              <label class="ocr-fg-doc-check ${assigned.has(di) ? 'is-checked' : ''}">
                <input type="checkbox" data-fg-assign="${gIdx}" data-fg-doc-idx="${di}" ${assigned.has(di) ? 'checked' : ''}>
                <span>${esc(docLabel(di))}</span>
              </label>
            `).join('')}
          </div>
        </div>` : '';

      return `
        <div class="ocr-systems-panel ocr-flow-group-card" id="ocr-fg-panel-${gIdx}" data-step-prefix="4">
          <div class="ocr-systems-panel-head">
            <div>
              <strong>${sameAll ? '共用輸入與輸出流程' : `輸入與輸出流程 ${gi + 1}`} <span class="req">*</span></strong>
            </div>
            ${(!sameAll && visibleGroups.length > 1) ? `<button type="button" class="btn btn-secondary btn-sm" data-act="del-ocr-flow-group" data-fg-idx="${gIdx}">刪除此流程</button>` : ''}
          </div>
          ${selectorHtml}
          ${renderGuidedStepsBodyHtml(g, gIdx, 'flowGroup', '4')}
        </div>`;
    }).join('');

    return `
      <section class="form-section-card ocr-step-card v5-collapsible-sec ${flowCol ? 'is-collapsed' : ''}" id="v3-ocr-flows" data-sec-group="ocrNew" data-sec-key="newFlow">
        <div class="v5-sec-head-bar">
          <h3 class="v5-step-title"><span class="num-badge">4</span>辨識文件輸入與輸出(從哪來、去哪裡)</h3>
          <div class="v5-sec-head-actions">
            <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrNew" data-sec-key="newFlow">${flowCol ? '展開' : '收合'}</button>
          </div>
        </div>
        <div class="v5-collapsible-summary">${esc(summaryNames)}</div>
        <div class="v5-collapsible-body v5-tier-l2" style="margin-top:8px">
          <div class="ocr-qualified-bar">
            <span class="ocr-qualified-bar-label">技術符合文件與串接系統：</span>
            <div class="ocr-qualified-chips">${qualifiedChips}</div>
          </div>
          ${qualifiedIndices.length > 1 ? `
            <div class="ocr-flow-mode-row">
              <span class="ocr-flow-mode-q">這 <b>${qualifiedIndices.length}</b> 種文件是否共用同一套輸入與輸出流程？ <span class="req">*</span></span>
              <div class="v5-seg-group" role="radiogroup" aria-label="是否共用同一套輸入與輸出流程" style="margin:0">
                <label class="v5-seg-opt ${sameAll ? 'is-active' : ''}"><input type="radio" name="sameFlowForAll" value="yes" ${sameAll ? 'checked' : ''}><span>是，共用同一流程</span></label>
                <label class="v5-seg-opt ${!sameAll ? 'is-active' : ''}"><input type="radio" name="sameFlowForAll" value="no" ${!sameAll ? 'checked' : ''}><span>否，有不同流程</span></label>
              </div>
            </div>
          ` : ''}
          ${uncoveredHtml}
          <div class="ocr-flow-groups-wrap">${groupsHtml}</div>
          ${(!sameAll) ? `<button type="button" class="btn btn-secondary btn-sm" data-act="add-ocr-flow-group" style="margin-top:10px">＋ 新增輸入與輸出流程</button>` : ''}
          ${o.isExpansion === '否' ? uiFoldHtml() : ''}
        </div>
      </section>`;
  }

  /* ---------- ❺-1 各文件頁數與 OCR 辨識成本統整表（併入效益評估區） ---------- */
  function renderOcrCostTableHtml(e) {
    const qualifiedIndices = e.qualifiedIndices || [];
    if (!qualifiedIndices.length) {
      return `<div class="ocr-flow-empty" style="margin-bottom:12px">待上方出現「技術符合」文件後，將自動列出各文件頁數與 OCR 辨識成本試算。</div>`;
    }
    const o = S.ocr;
    const cost = totalOcrCost();
    const rows = qualifiedIndices.map(di => {
      const d = o.docs[di];
      const uc = ocrDocUnitCost(d);
      const validVol = isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL);
      const monthly = (uc > 0 && validVol) ? Math.round(uc * Number(d.volume)) : 0;
      const name = (d.name || '').trim() || `第 ${di + 1} 項文件`;
      return `
        <tr>
          <td>
            <strong>${esc(name)}</strong>
            <div class="ocr-cost-subvol">${validVol ? `${fmtN(Number(d.volume), 0)} 件／月` : '尚未填寫月件數'}</div>
          </td>
          <td>
            <input type="number" min="1" step="1" class="compact-num-input" data-doc-list="doc" data-doc="${di}" data-dk="avgPages" value="${esc(d.avgPages ?? '')}" placeholder="例：4">
          </td>
          <td>
            <select data-doc-list="doc" data-doc="${di}" data-dk="unitCostPerPage">
              <option value="">請選擇單價</option>
              <option value="1" ${String(d.unitCostPerPage) === '1' ? 'selected' : ''}>印刷體(1 元/頁)</option>
              <option value="3" ${String(d.unitCostPerPage) === '3' ? 'selected' : ''}>手寫／複雜表(3 元/頁)</option>
            </select>
          </td>
          <td class="ocr-cost-cell-val" id="ocr-doc-cost-${di}">
            <strong>${uc > 0 ? `$${fmtN(uc, 0)} 元／份` : '—'}</strong>
            <small>${monthly > 0 ? `月估 $${fmtN(monthly, 0)} 元` : '填頁數與單價試算'}</small>
          </td>
        </tr>`;
    }).join('');

    return `
      <div class="ocr-cost-summary-card">
        <div class="ocr-cost-summary-head">
          <div>
            <span class="sub-hint">已自動帶出 ${qualifiedIndices.length} 種技術符合文件</span>
          </div>
          <div class="ocr-cost-total-pill" id="ocrTotalCostPill">
            ${cost.yearly > 0
              ? `全案參考：<b>$${fmtN(Math.round(cost.monthly), 0)} 元／月</b>(年估 $${fmtN(Math.round(cost.yearly), 0)} 元)`
              : '填寫單面頁數與單價即時換算'}
          </div>
        </div>
        <div class="ocr-cost-table-wrap">
          <table class="ocr-cost-table">
            <thead>
              <tr>
                <th style="width:28%">技術符合文件</th>
                <th style="width:18%">平均頁數(單面)</th>
                <th style="width:32%">每頁參考單價</th>
                <th style="width:22%">每份／月估成本</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
        <div class="ocr-cost-tip" style="margin-top:8px">※ 依單面頁數試算，實際單價以驗測為準</div>
      </div>`;
  }

  /* ---------- 藍底樣本準備提醒框（預設收合，按鈕文字統一為「展開／收合」） ---------- */
  function renderSampleGuideBlueBoxHtml() {
    return `
      <details class="ocr-blue-reminder">
        <summary>
          <strong>開始前準備與樣本規範：送件前先備妥 5 份樣本(派案後寄給窗口)、核准後補齊 30 份(≥300 DPI)</strong>
          <span class="btn btn-secondary btn-sm ocr-blue-toggle-btn" aria-hidden="true"></span>
        </summary>
        <ol class="ocr-blue-list">
          <li><b>待辨識文件規格與串接位置：</b>文件名稱、每月件數、印刷體／手寫比例、清晰度(建議 ≥300 DPI)、複雜度、單面頁數，以及提供／取回端串接系統與儲存位置。</li>
          <li><b>欲擷取欄位與輸出規則：</b>每種待驗測新文件至少填寫 1 個欲辨識欄位(如日期、金額)、範例答案、機敏資料(含個資)是否需遮蔽；若有特定格式規則(例：民國年轉西元年 YYYY/MM/DD)可填於欄位備註。</li>
          <li><b>代表性樣本與量化效益：</b>樣本不可後補——填表／送件前每種文件須先備妥至少 <b>5 份代表性樣本</b>(派案後以信件寄給負責窗口)，全案經核准後須補齊 <b>30 份具代表性樣本</b>並附標準答案；量化效益為必填。</li>
        </ol>
      </details>`;
  }

  /* ---------- P3-OCR 主畫面（➊ ～ ❺） ---------- */
  function viewOcr(node) {
    const o = S.ocr;
    const isCrossUnit = o.expansionMode === 'cross_unit';
    const eInit = ocrEval();
    S._secCollapsed = S._secCollapsed || {};
    if ((typeof getWEntering === 'function' && getWEntering()) || !S._secCollapsed.ocrNew) {
      S._secCollapsed.ocrNew = { newDocs: true, newSummary: true, newFlow: true, newBenefit: true };
    }
    if ((typeof getWEntering === 'function' && getWEntering()) || !S._secCollapsed.ocrExp) {
      S._secCollapsed.ocrExp = { expDocs: true, expBenefit: true };
    }
    const colNew = S._secCollapsed.ocrNew;
    const colExp = S._secCollapsed.ocrExp;
    const newUpperAllCol = !!(colNew.newDocs && colNew.newSummary && colNew.newFlow);
    const totBen = totalUserFte();
    const benSummaryTxt = totBen.validRows
      ? `預估年度效益：${fmtN(totBen.totalFte, 2)} FTE(每月 ${fmtN(totBen.totalMonthly)} 小時)`
      : '尚未填寫使用者與量化效益';

    const qualifiedDocs = (eInit.qualifiedIndices || []).map(di => o.docs[di]).filter(Boolean);
    const hasAnyCostInput = qualifiedDocs.some(d => String(d.avgPages ?? '').trim() !== '' || String(d.unitCostPerPage ?? '').trim() !== '');
    const ocrCostInit = totalOcrCost();
    const totalCostText = ocrCostInit.yearly > 0
      ? `月估 $${fmtN(Math.round(ocrCostInit.monthly), 0)} 元(年估 $${fmtN(Math.round(ocrCostInit.yearly), 0)} 元)`
      : '尚未估算(點此展開填頁數與單價)';

    const apiPeriodLabels = { once: '一次性建置費', monthly: '每月', yearly: '每年', pending: '週期待確認' };
    const apiCostSummaryText = o.apiCostStatus === 'amount'
      ? (String(o.apiCostAmount ?? '').trim() !== ''
          ? `預估 $${fmtN(Number(o.apiCostAmount), 0)} 元(${apiPeriodLabels[o.apiCostPeriod || 'once'] || '一次性建置費'})`
          : '已選預估金額(請補填金額)')
      : '待評估(尚未確認)';

    const cards = o.docs.map((d, i) => renderScreeningDocCardHtml(d, i, o.docs.length)).join('');
    const crossUnitNoNewDocs = o.isExpansion === '是' && isCrossUnit && !(o.newDocuments || []).some(docPass);
    const nextLabel = '下一步 →';

    return head(node) + `
      <div class="v3-section-studio" style="margin-bottom:14px">
        <div class="v3-section-studio-left">
          <section class="form-section-card ocr-step-card ocr-type-card" id="v3-ocr-type" role="region" aria-label="OCR 案件類型選擇" style="margin-top:0;margin-bottom:0">
            <div class="v5-sec-head-bar" style="margin-bottom:10px">
              <h3 class="v5-step-title"><span class="num-badge">1</span>選擇案件類型</h3>
            </div>
            <div class="v5-tier-l2">
              <div class="v5-seg-group" role="tablist" aria-label="選擇新案或既有案件擴充">
                <button type="button" role="tab" aria-selected="${o.isExpansion === '否' ? 'true' : 'false'}" class="v5-seg-opt ${o.isExpansion === '否' ? 'is-active' : ''}" data-act="set-ocr-expansion" data-ocr-exp="否">
                  <span>新案啟動</span>
                </button>
                <button type="button" role="tab" aria-selected="${o.isExpansion === '是' ? 'true' : 'false'}" class="v5-seg-opt ${o.isExpansion === '是' ? 'is-active' : ''}" data-act="set-ocr-expansion" data-ocr-exp="是">
                  <span>既有 OCR 案件擴充(含跨單位共用／新增欄位)</span>
                </button>
              </div>
            </div>
          </section>
        </div>
        <aside class="v3-section-studio-right" aria-hidden="true"></aside>
      </div>
      ${!o.isExpansion ? '<div class="notice info" style="margin-bottom:14px">請先於上方選擇「新案啟動」或「既有 OCR 案件擴充」，以展開對應評估表單。</div>' : ''}
      <section class="ocr-expansion-panel" ${o.isExpansion === '是' ? '' : 'hidden'}>
        <div id="ocrExpansionFields" class="ocr-expansion-fields-wrap">
          <!-- 擴充案上半工作室：原案資訊、前次／共用文件與本次新增文件 ➔ 右側即時對照看板 -->
          <div class="v3-section-studio">
            <div class="v3-section-studio-left form-section-card v5-collapsible-sec ${colExp.expDocs ? 'is-collapsed' : ''}" data-sec-group="ocrExp" data-sec-key="expDocs" style="margin-top:0">
              <div class="v5-sec-head-bar">
                <h3 class="v5-step-title"><span class="num-badge">2</span>擴充案基本資訊與文件清單</h3>
                <div class="v5-sec-head-actions">
                  <a class="btn btn-secondary btn-sm v5-head-expand-only" href="OCR批次匯入範本.xlsx" download="OCR批次匯入範本.xlsx">⬇ 下載範本</a>
                  <button type="button" class="btn btn-primary btn-sm v5-head-expand-only" id="btnTriggerOcrExcelExpansion">📤 上傳 Excel</button>
                  <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrExp" data-sec-key="expDocs">${colExp.expDocs ? '展開' : '收合'}</button>
                </div>
              </div>
              <div class="v5-collapsible-summary">${o.previousCaseNo ? `原案：${esc(o.previousCaseNo)}` : '尚未填寫原案編號與擴充文件清單'}</div>
              <div class="v5-collapsible-body v5-tier-l2 ocr-expansion-fields" style="margin-top:10px">
                <p class="v5-sub-guide-line" style="grid-column:1 / -1">辨識文件數量較多時，可點選右上角下載範本並以 Excel 批次匯入；數量較少時，可直接於下方逐一填寫。</p>
                <div class="ocr-exp-mode-box">
                  <label class="lbl" style="margin-bottom:6px">擴充情境類型 <span class="req">*</span></label>
                  <div class="v5-seg-group" role="radiogroup" aria-label="擴充情境類型" style="margin-bottom:4px">
                    <label class="v5-seg-opt ${!isCrossUnit ? 'is-active' : ''}"><input type="radio" name="expansionMode" value="self" ${!isCrossUnit ? 'checked' : ''}><span>本單位既有案件擴充</span></label>
                    <label class="v5-seg-opt ${isCrossUnit ? 'is-active' : ''}"><input type="radio" name="expansionMode" value="cross_unit" ${isCrossUnit ? 'checked' : ''}><span>跨單位共用既有文件擴充</span></label>
                  </div>
                </div>
                ${isCrossUnit ? `
                  <div class="field"><label class="lbl">原上線單位名稱 <span class="req">*</span></label><input type="text" data-ocr-field="sourceOwnerUnit" value="${esc(o.sourceOwnerUnit)}" placeholder="例：消金審查處 徵審科"></div>
                ` : ''}
                <div class="field"><label class="lbl">${isCrossUnit ? '原上線案件編號或名稱' : '案件編號或名稱'} <span class="req">*</span></label><input type="text" data-ocr-field="previousCaseNo" value="${esc(o.previousCaseNo)}" placeholder="${isCrossUnit ? '原上線案號、專案或共用文件名稱' : '前次案號或專案名稱'}"></div>
                <div class="field"><label class="lbl">前案效益 FTE <span class="badge-opt">選填</span></label><input type="number" min="0" step="0.01" class="compact-num-input" data-ocr-field="previousFte" value="${esc(o.previousFte)}" placeholder="例：0.5"></div>
                ${expansionDocsInputTable('previous', isCrossUnit ? '欲共用之已上線文件' : '前次辨識文件', o.previousDocuments, isCrossUnit)}
                ${expansionDocsInputTable('new', '本次新增文件', o.newDocuments, isCrossUnit)}
              </div>
            </div>
            <aside class="v3-section-studio-right">
              <div class="live-panel-card v3-sticky-preview ${colExp.expDocs ? 'is-panel-collapsed' : ''}" id="ocrExpDocsPanel" aria-live="polite"></div>
            </aside>
          </div>

          <!-- 擴充案下半工作室：系統 API 串接費用與本次新增 FTE ➔ 右側即時效益與全案 FTE 結算 -->
          <div class="v3-section-studio v3-benefit-studio">
            <div class="v3-section-studio-left form-section-card v5-collapsible-sec ${colExp.expBenefit ? 'is-collapsed' : ''}" data-sec-group="ocrExp" data-sec-key="expBenefit" style="margin-top:0">
              <div class="v5-sec-head-bar">
                <h3 class="v5-step-title"><span class="num-badge">3</span>效益與 API 費用評估</h3>
                <div class="v5-sec-head-actions">
                  <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrExp" data-sec-key="expBenefit">${colExp.expBenefit ? '展開' : '收合'}</button>
                </div>
              </div>
              <div class="v5-collapsible-summary">${o.hasNewFte === '否' ? '沿用前案(本次無新增 FTE)' : esc(benSummaryTxt)}</div>
              <div class="v5-collapsible-body v5-tier-l2" style="margin-top:12px">
                <div class="ocr-expansion-fte">
                  <div class="v5-subsec-head" style="margin-top:0">
                    <h4 class="ocr-sub-heading" style="margin:0"><span class="v5-subsec-code">3-1</span> 新增 FTE 效益評估 <span class="req">*</span></h4>
                  </div>
                  <div class="v5-tier-l3">
                    <div class="v5-seg-group" role="radiogroup" aria-label="本次是否新增工時節省">
                      <label class="v5-seg-opt ${o.hasNewFte === '是' ? 'is-active' : ''}"><input type="radio" name="hasNewFte" value="是" ${o.hasNewFte === '是' ? 'checked' : ''}><span>有新增</span></label>
                      <label class="v5-seg-opt ${o.hasNewFte === '否' ? 'is-active' : ''}"><input type="radio" name="hasNewFte" value="否" ${o.hasNewFte === '否' ? 'checked' : ''}><span>沒有新增(沿用前案)</span></label>
                    </div>
                    ${o.hasNewFte === '是' ? `
                      <div class="ocr-new-fte-fields">
                        <div class="v5-subsec-head">
                          <h4 class="ocr-sub-heading" style="margin:0">${S.form?.allBankStaff ? '使用角色與人數（全行人員）' : `使用角色與人數(共 ${S.users.length} 種)`} <span class="req">*</span></h4>
                          ${S.form?.allBankStaff ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
                        </div>
                        ${usersHtml({ hideHeader: true })}
                        <div class="v5-subsec-head">
                          <h4 class="ocr-sub-heading" style="margin:0">預期效益(量化必填) <span class="req">*</span></h4>
                          <button type="button" class="btn btn-secondary btn-sm" data-act="addbenefit">＋ 新增工作項目</button>
                        </div>
                        ${benefitHtml(true, { isOcr: true, hideHeader: true, hideApiCost: true })}
                      </div>` : ''}
                    ${o.hasNewFte === '否' ? '<div class="notice info ocr-no-new-fte">簡報將標示「沿用前案(本次無新增 FTE)」。</div>' : ''}
                  </div>
                </div>
                <div id="ocrExpansionFteSection" style="margin-top:14px">
                  <details class="v5-opt-fold v5-ocr-api-fold" ${o.apiCostStatus === 'amount' ? 'open' : ''}>
                    <summary><span class="v5-subsec-code">3-2</span> 系統 API 串接費用(選填)｜${esc(apiCostSummaryText)}</summary>
                    <div class="v5-tier-l3" style="margin-top:10px">
                      ${renderOcrApiCostBoxHtml({ hideInnerTitle: true })}
                    </div>
                  </details>
                  ${o.isExpansion === '是' ? uiFoldHtml() : ''}
                </div>
                ${crossUnitNoNewDocs ? `
                  <label class="ocr-sample-ack-box ${o.sampleAck ? 'is-checked' : ''}" id="ocrSampleAckWrap" style="margin-top:14px">
                    <input type="checkbox" id="ocrSampleAck" ${o.sampleAck ? 'checked' : ''}>
                    <span><strong>送件前必勾確認：</strong>本案為跨單位共用已上線文件(免重填 OCR 驗測欄位與範例示意)，如後續涉及新增欄位驗測將配合提供代表性樣本。</span>
                  </label>
                ` : ''}
              </div>
            </div>
            <aside class="v3-section-studio-right">
              <div class="live-panel-card v3-sticky-preview ${colExp.expBenefit ? 'is-panel-collapsed' : ''}" id="ocrExpBenefitPanel" aria-live="polite"></div>
            </aside>
          </div>
        </div>
      </section>

      <div id="ocrNewCaseContent" ${o.isExpansion === '否' ? '' : 'hidden'}>
        <!-- 上半工作室：❷ 文件辨識需求評估 ＋ ❸ 需辨識文件總結 ＋ ❹ 文件傳遞路徑與系統串接 -->
        <div class="v3-section-studio">
          <div class="v3-section-studio-left" id="v3-ocr-docs">
            <section class="form-section-card ocr-step-card v5-collapsible-sec ${colNew.newDocs ? 'is-collapsed' : ''}" data-sec-group="ocrNew" data-sec-key="newDocs" style="margin-top:0">
              <div class="v5-sec-head-bar">
                <h3 class="v5-step-title"><span class="num-badge">2</span>文件辨識需求評估</h3>
                <div class="v5-sec-head-actions">
                  <a class="btn btn-secondary btn-sm v5-head-expand-only" href="OCR批次匯入範本.xlsx" download="OCR批次匯入範本.xlsx">⬇ 下載範本</a>
                  <button type="button" class="btn btn-primary btn-sm v5-head-expand-only" id="btnTriggerOcrExcel">📤 上傳 Excel</button>
                  <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrNew" data-sec-key="newDocs">${colNew.newDocs ? '展開' : '收合'}</button>
                </div>
              </div>
              <div class="v5-collapsible-summary">共 ${eInit.totalCount} 種文件(技術符合 ${eInit.qualifiedCount} 種、待補 ${eInit.incompleteCount} 種)</div>
              <div class="v5-collapsible-body v5-tier-l2" style="margin-top:10px">
                <input type="file" id="ocrExcelImportInput" accept=".xlsx" hidden>
                <p class="v5-sub-guide-line">辨識文件數量較多時，可點選右上角下載範本並以 Excel 批次匯入；數量較少時，可直接於下方逐一填寫。</p>
                <div class="ocr-docs-container">
                  ${cards}
                </div>
                <button type="button" class="btn btn-secondary btn-sm" data-act="adddoc" style="margin-bottom:4px">＋ 新增辨識文件</button>
              </div>
            </section>

            <!-- ❸ 需辨識文件(快篩結果總結) -->
            <section class="form-section-card ocr-step-card v5-collapsible-sec ${colNew.newSummary ? 'is-collapsed' : ''}" id="v3-ocr-summary-sec" data-sec-group="ocrNew" data-sec-key="newSummary">
              <div class="v5-sec-head-bar">
                <h3 class="v5-step-title"><span class="num-badge">3</span>需辨識文件(快篩總結)</h3>
                <div class="v5-sec-head-actions">
                  <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrNew" data-sec-key="newSummary">${colNew.newSummary ? '展開' : '收合'}</button>
                </div>
              </div>
              <div class="v5-collapsible-summary">共 ${eInit.totalCount} 種：技術符合 ${eInit.qualifiedCount} 種・另案評估 ${eInit.otherEvalCount} 種・建議改善品質 ${eInit.improveQualityCount} 種</div>
              <div class="v5-collapsible-body v5-tier-l2" style="margin-top:8px">
                <div class="ocr-summary-inline" id="ocrSummaryBar" style="margin-bottom:8px">
                  <span class="ocr-summary-total">共 <b>${eInit.totalCount}</b> 種</span>
                  <span class="ocr-status-pill is-pass">技術符合 ${eInit.qualifiedCount} 種</span>
                  <span class="ocr-status-pill is-warn">另案評估 ${eInit.otherEvalCount} 種</span>
                  <span class="ocr-status-pill is-quality">建議改善品質 ${eInit.improveQualityCount} 種</span>
                  ${eInit.incompleteCount > 0 ? `<span class="ocr-status-pill is-muted">尚未勾選完成 ${eInit.incompleteCount} 種</span>` : ''}
                </div>
                <div id="ocrSummary"></div>
              </div>
            </section>

            <!-- ❹ 文件傳遞路徑與系統串接(技術符合 N 種文件分組) -->
            <div id="ocrFlowSectionWrap">
              ${renderFlowSectionHtml(eInit)}
            </div>
          </div>
          <aside class="v3-section-studio-right">
            <div class="live-panel-card v3-sticky-preview ${newUpperAllCol ? 'is-panel-collapsed' : ''}" id="ocrLiveDocsPanel" aria-live="polite"></div>
          </aside>
        </div>

        <!-- 下半工作室：❺ 使用者與效益評估(各文件頁數／OCR 成本 ＋ 全案量化效益) -->
        <div class="v3-section-studio v3-benefit-studio">
          <div class="v3-section-studio-left" id="v3-ocr-benefit">
            <div class="form-section-card v5-collapsible-sec ${colNew.newBenefit ? 'is-collapsed' : ''}" data-sec-group="ocrNew" data-sec-key="newBenefit" style="margin-top:0">
              <div class="v5-sec-head-bar">
                <h3 class="v5-step-title"><span class="num-badge">5</span>使用者與效益評估</h3>
                <div class="v5-sec-head-actions">
                  <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrNew" data-sec-key="newBenefit">${colNew.newBenefit ? '展開' : '收合'}</button>
                </div>
              </div>
              <div class="v5-collapsible-summary ${totBen.validRows ? 'is-ok' : ''}">${esc(benSummaryTxt)}</div>
              <div class="v5-collapsible-body v5-tier-l2" style="margin-top:10px">
                <div class="v5-subsec-head" style="margin-top:0">
                  <h4 class="ocr-sub-heading" style="margin:0"><span class="v5-subsec-code">5-1</span> ${S.form?.allBankStaff ? '使用角色與人數（全行人員）' : `使用角色與人數(共 ${S.users.length} 種)`} <span class="req">*</span></h4>
                  ${S.form?.allBankStaff ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
                </div>
                <div class="v5-tier-l3">
                  ${usersHtml({ hideHeader: true })}
                </div>
                <div class="v5-subsec-head">
                  <h4 class="ocr-sub-heading" style="margin:0"><span class="v5-subsec-code">5-2</span> 預期效益(量化必填) <span class="req">*</span></h4>
                  <button type="button" class="btn btn-secondary btn-sm" data-act="addbenefit">＋ 新增工作項目</button>
                </div>
                <div class="v5-tier-l3">
                  ${benefitHtml(true, { isOcr: true, hideHeader: true, hideApiCost: true })}
                </div>
                <div class="v5-subsec-head">
                  <h4 class="ocr-sub-heading" style="margin:0"><span class="v5-subsec-code">5-3</span> 預估費用與成本(選填，未確認可略過)</h4>
                </div>
                <div class="v5-tier-l3">
                  ${renderOcrApiCostBoxHtml({ hideHeader: false })}
                  <details class="v5-opt-fold v5-ocr-cost-fold" ${hasAnyCostInput ? 'open' : ''} style="margin-top:10px">
                    <summary>各文件頁數與 OCR 辨識參考成本(選填)｜<span id="ocrCostFoldSummary">${esc(totalCostText)}</span></summary>
                    <div id="ocrCostTableWrap" style="margin-top:10px">
                      ${renderOcrCostTableHtml(eInit)}
                    </div>
                  </details>
                </div>
              </div>
            </div>
          </div>
          <aside class="v3-section-studio-right">
            <div class="live-panel-card v3-sticky-preview ${colNew.newBenefit ? 'is-panel-collapsed' : ''}" id="ocrLiveBenefitPanel" aria-live="polite"></div>
          </aside>
        </div>
      </div>
      ${crossUnitNoNewDocs ? '' : `<div style="margin-top:14px">${renderSampleGuideBlueBoxHtml()}</div>`}
      ` + navBar(nextLabel);
  }

  /* ---------- P3-OCR-2 獨立頁：❻ OCR 驗測所需欄位之填寫及範例示意 ---------- */
  function viewOcrVerify(node) {
    const o = S.ocr;
    const isExp = o.isExpansion === '是';
    const isCrossUnit = isExp && o.expansionMode === 'cross_unit';

    const verifyItems = [];
    if (isExp) {
      if (!isCrossUnit) {
        (o.previousDocuments || []).forEach((doc, idx) => {
          verifyItems.push({
            doc, idx, kind: 'expPrev',
            title: (doc.name || '').trim() || `前次文件 ${idx + 1}`
          });
        });
      }
      (o.newDocuments || []).forEach((doc, idx) => {
        if (docPass(doc)) {
          verifyItems.push({
            doc, idx, kind: 'expNew',
            title: (doc.name || '').trim() || `新增文件 ${idx + 1}`
          });
        }
      });
    } else {
      (o.docs || []).forEach((doc, idx) => {
        if (docPass(doc)) {
          verifyItems.push({
            doc, idx, kind: 'doc',
            title: (doc.name || '').trim() || `第 ${idx + 1} 項文件`
          });
        }
      });
    }

    const cardsHtml = verifyItems.length ? verifyItems.map((it, orderIdx) => {
      const filledFields = (it.doc.targetFields || []).filter(f => String(f.name || '').trim()).length;
      const imgCount = (it.doc.layoutImages || []).length;
      const isPrevExempt = it.kind === 'expPrev';
      const isCollapsed = verifyItems.length > 1 && orderIdx > 0 && it.doc._verifyCollapsed !== false;
      return `
        <div class="ocr-doc-card ${isCollapsed ? 'is-collapsed' : ''}" id="ocr-verify-card-${it.kind}-${it.idx}">
          <div class="ocr-doc-card-head" data-act="toggle-ocr-verify-card" data-field-kind="${it.kind}" data-doc-idx="${it.idx}" style="cursor:pointer" title="點擊展開／收合此文件驗測設定">
            <div class="ocr-doc-badge">
              <span class="ocr-doc-num">${orderIdx + 1}</span>
              <strong class="ocr-doc-title-preview">${esc(it.title)}</strong>
              <span class="ocr-doc-vol-pill">${isPrevExempt && filledFields === 0 ? '沿用既有欄位(免重填)' : `已填 ${filledFields} 個欄位`}${imgCount ? ` ｜ ${imgCount} 張示意圖` : ''}</span>
            </div>
            <div class="ocr-doc-actions" onclick="event.stopPropagation()">
              <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-ocr-verify-card" data-field-kind="${it.kind}" data-doc-idx="${it.idx}">
                ${isCollapsed ? '展開' : '收合'}
              </button>
            </div>
          </div>
          <div class="ocr-doc-card-body" ${isCollapsed ? 'hidden' : ''}>
            ${isPrevExempt
              ? '<div class="notice info" style="margin:0 0 10px">ℹ <b>既有文件免重填：</b>本文件沿用原上線辨識欄位，若無異動可免重複填寫；僅於本次新增或調整欄位時補充即可。</div>'
              : ''}
            ${renderOcrFieldsAndLayoutHtml(it.doc.targetFields, it.doc.layoutImages, it.idx, it.kind)}
          </div>
        </div>`;
    }).join('') : `
      <div class="notice info">目前沒有需要填寫 OCR 驗測欄位的技術符合文件，您可直接勾選下方確認並前往下一步。</div>
    `;

    S._secCollapsed = S._secCollapsed || {};
    if ((typeof getWEntering === 'function' && getWEntering()) || !S._secCollapsed.ocrVerify) {
      S._secCollapsed.ocrVerify = { 1: true };
    }
    const vCol = !!S._secCollapsed.ocrVerify[1];

    return head(node) + `
      <div class="v3-section-studio">
        <div class="v3-section-studio-left">
          <div class="form-section-card v5-collapsible-sec ${vCol ? 'is-collapsed' : ''}" data-sec-group="ocrVerify" data-sec-key="1" style="margin-top:0">
            <div class="v5-sec-head-bar">
              <h3 class="v5-step-title"><span class="num-badge">1</span>OCR 驗測所需欄位之填寫及範例示意</h3>
              <div class="v5-sec-head-actions">
                <a class="btn btn-secondary btn-sm v5-head-expand-only" href="OCR批次匯入範本.xlsx" download="OCR批次匯入範本.xlsx">⬇ 下載範本</a>
                <button type="button" class="btn btn-primary btn-sm v5-head-expand-only" id="btnTriggerOcrExcel">📤 上傳 Excel</button>
                <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="ocrVerify" data-sec-key="1">${vCol ? '展開' : '收合'}</button>
              </div>
            </div>
            <div class="v5-collapsible-summary">共 ${verifyItems.length} 種待驗測文件(可線上填寫或上傳 Excel 驗測表)</div>
            <div class="v5-collapsible-body v5-tier-l2" style="margin-top:10px">
              <input type="file" id="ocrExcelImportInput" accept=".xlsx" hidden>
              <p class="v5-sub-guide-line">欄位較多或習慣用 Excel 整理時，可點選右上角下載範本並上傳批次寫入；亦可直接於下方逐一填寫。</p>
              ${isCrossUnit ? `
                <div class="notice info" style="margin:0 0 10px">
                  ℹ <b>跨單位共用已上線文件免重填：</b>您前頁勾選之共用既有文件不須重複填寫驗測欄位；下方僅列出本次額外新增的全新技術符合文件。
                </div>` : ''}

              <div class="ocr-docs-container" style="margin-top:8px">
                ${cardsHtml}
              </div>
            </div>
            <div class="v5-tier-l2" style="margin-top:12px">
              <label class="ocr-sample-ack-box ${o.sampleAck ? 'is-checked' : ''}" id="ocrSampleAckWrap">
                <input type="checkbox" id="ocrSampleAck" ${o.sampleAck ? 'checked' : ''}>
                <span><strong>送件前必勾確認：</strong>我了解送件前每種文件須先備妥至少 <b>5 份代表性樣本</b>(派案後寄給負責窗口)，核准後補齊 <b>30 份代表性樣本</b>(建議 ≥300 DPI)。</span>
              </label>
            </div>
          </div>
        </div>
        <aside class="v3-section-studio-right">
          <div class="live-panel-card v3-sticky-preview ${vCol ? 'is-panel-collapsed' : ''}" id="ocrLiveVerifyPanel" aria-live="polite"></div>
        </aside>
      </div>
      ` + navBar('下一步 →', '← 上一步');
  }

  /* ---------- 即時 DOM 更新 ---------- */
  function updateSingleDocCardDom(d, i, listKind = 'doc') {
    const isExpNew = listKind === 'expNew';
    const td = $(isExpNew ? `#expnew-docst-${i}` : `#docst-${i}`);
    const info = ocrDocCompletionInfo(d);
    if (td) {
      td.className = info.cls;
      td.textContent = shortOcrDocStatusText(info);
    }
    if (isExpNew) {
      const sysPanel = $(`#ocr-expnew-systems-panel-${i}`);
      if (sysPanel) sysPanel.hidden = (d.isOcr === '否');
    }
    const costBox = $(isExpNew ? `#ocr-expnew-doc-cost-${i}` : `#ocr-doc-cost-${i}`);
    if (costBox) {
      const uc = ocrDocUnitCost(d);
      const validVol = isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL);
      if (isExpNew) {
        costBox.innerHTML = `<span class="ocr-cost-label">每份辨識參考成本</span><strong>${uc > 0 ? `$${fmtN(uc, 0)} 元／份` : '—'}</strong><small>${uc > 0 && validVol ? `月估參考 $${fmtN(Math.round(uc * Number(d.volume)), 0)} 元` : '填頁數與單價試算'}</small>`;
      } else {
        const monthly = (uc > 0 && validVol) ? Math.round(uc * Number(d.volume)) : 0;
        costBox.innerHTML = `<strong>${uc > 0 ? `$${fmtN(uc, 0)} 元／份` : '—'}</strong><small>${monthly > 0 ? `月估 $${fmtN(monthly, 0)} 元` : '填頁數與單價試算'}</small>`;
      }
    }
  }

  function updateOcrStatus() {
    (S.ocr.docs || []).forEach((d, i) => updateSingleDocCardDom(d, i, 'doc'));
    (S.ocr.newDocuments || []).forEach((d, i) => updateSingleDocCardDom(d, i, 'expNew'));
    renderSidebarOutline(N[current()]);

    const totalPill = $('#ocrTotalCostPill');
    const costFoldSum = $('#ocrCostFoldSummary');
    if (totalPill || costFoldSum) {
      const cost = totalOcrCost();
      if (totalPill) {
        totalPill.innerHTML = cost.yearly > 0
          ? `全案參考：<b>$${fmtN(Math.round(cost.monthly), 0)} 元／月</b>(年估 $${fmtN(Math.round(cost.yearly), 0)} 元)`
          : '填寫單面頁數與單價即時換算';
      }
      if (costFoldSum) {
        costFoldSum.textContent = cost.yearly > 0
          ? `月估 $${fmtN(Math.round(cost.monthly), 0)} 元(年估 $${fmtN(Math.round(cost.yearly), 0)} 元)`
          : '尚未估算(點此展開填頁數與單價)';
      }
    }

    const nextBtn = $('[data-act="next"]');
    if (nextBtn && current() === 'ocr') {
      nextBtn.textContent = '下一步 →';
    }

    const e = ocrEval();
    const bar = $('#ocrSummaryBar');
    if (bar) {
      bar.innerHTML = `<span class="ocr-summary-total">共 <b>${e.totalCount}</b> 種</span>
        <span class="ocr-status-pill is-pass">技術符合 ${e.qualifiedCount} 種</span>
        <span class="ocr-status-pill is-warn">另案評估 ${e.otherEvalCount} 種</span>
        <span class="ocr-status-pill is-quality">建議改善品質 ${e.improveQualityCount} 種</span>
        ${e.incompleteCount > 0 ? `<span class="ocr-status-pill is-muted">尚未勾選完成 ${e.incompleteCount} 種</span>` : ''}`;
    }

    const box = $('#ocrSummary');
    if (!box) return;
    if (!e.docs.length) {
      box.innerHTML = '';
      return;
    }
    if (e.incompleteCount > 0) {
      box.innerHTML = `<div class="notice warn" style="background:#fffbeb;border-color:#fde68a;color:#92400e">尚有 <b>${e.incompleteCount} 種</b>文件未完成快篩選項，請補齊後繼續。</div>`;
    } else if (!e.ocrDocs.length) {
      box.innerHTML = `<div class="notice bad">
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px">
          <div><b>本次清單未包含文件辨識項目，建議改填一般需求申請表。</b></div>
          <button type="button" class="btn btn-primary btn-sm" data-act="switch-standard">轉填 一般需求申請表 (5W1H) →</button>
        </div>
      </div>`;
    } else if (e.qualifiedCount === 0) {
      box.innerHTML = `<div class="notice bad">
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px">
          <div>
            <h4 style="margin:0 0 4px;color:#991b1b">⚠ 目前無「技術符合」之文件辨識項目</h4>
            <p style="margin:0;font-size:13px;color:#7f1d1d">建議改善文件品質後再提案，或改填一般需求申請表由智金處評估。</p>
          </div>
          <button type="button" class="btn btn-primary btn-sm" data-act="switch-standard" style="background:#b91c1c;border-color:#b91c1c">轉填 一般需求申請表 (5W1H) →</button>
        </div>
      </div>`;
    } else if (e.otherEvalCount === 0 && e.improveQualityCount === 0) {
      box.innerHTML = `<div class="notice ok">
        <p style="margin:0">所有文件皆符合 OCR 條件，請繼續於下方設定「第 4 區 辨識文件輸入與輸出」與「第 5 區 使用者與效益評估」。</p>
      </div>`;
    } else {
      box.innerHTML = `<div class="notice warn">
        <p style="margin:0">技術符合文件(${e.qualifiedCount} 種)請繼續於下方設定「第 4 區 辨識文件輸入與輸出」、成本試算與驗測欄位；其餘文件不納入本次快速申請。</p>
      </div>`;
    }
  }

    return {
      renderOcrApiCostBoxHtml,
      expansionDocsComplete,
      expansionDocsText,
      ocrExpansionFteText,
      updateOcrGuidedStepDom,
      needsOcrVerifyStep,
      viewOcr,
      viewOcrVerify,
      updateOcrStatus
    };
  };
})(window);
