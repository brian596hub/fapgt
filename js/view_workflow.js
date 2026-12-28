/* ==========================================================================
   FAPGT — 一般需求(人事時地物／As-Is To-Be 流程圖)與 KM2.0 效益畫面模組
   免建置純靜態，支援 file:// 直接開啟
   ========================================================================== */
(function (global) {
  'use strict';
  global.FAPGT_MODS = global.FAPGT_MODS || {};
  global.FAPGT_MODS.createViewWorkflow = function (ctx) {
    const {
      F, $, $$, esc, fmtN, blankUser, blankWorkflowStep,
      isBranchEnabled, getBranchOwner, computeWorkflowPainMap, flattenWorkflowSteps, formatWorkflowSummaryText, syncWorkflowToState,
      save, render, head, navBar, metaInfoInnerHtml, usersHtml, dataSourcesHtml, benefitHtml, toast,
      totalUserFte, userRowsMissing, selectedKmSources, kmSourceLabel, isValidExternalUrl, kmDocumentsValid, wEval, lampText
    } = ctx;
    const MENTOR_MAT_OPTS = ctx.MENTOR_MATERIAL_OPTIONS || ['對話音檔', '對話逐字稿', '教育訓練簡報', '學員話術評分規則', '其他'];
    const hasMentorFn = ctx.hasMentorScenario || (st => {
      const sc = st?.choices?.scenario;
      return Array.isArray(sc) ? sc.includes('roleplay') : sc === 'roleplay';
    });
    const isMentorExclFn = ctx.isMentorExclusive || (st => {
      const sc = st?.choices?.scenario;
      return Array.isArray(sc) && sc.length === 1 && sc[0] === 'roleplay';
    });
    const mentorStudentBenFn = ctx.mentorStudentBenefit || (st => {
      const m = st?.mentor || {};
      const vals = [m.trainFreqYearly, m.trainPeoplePerPeriod, m.trainTimesPerPerson, m.trainAvgMinutes];
      const hasAnyInput = vals.some(v => String(v ?? '').trim() !== '');
      const nums = vals.map(v => Number(String(v ?? '').trim()));
      const ok = hasAnyInput && vals.every((v, idx) => String(v ?? '').trim() !== '' && Number.isFinite(nums[idx]) && nums[idx] > 0);
      if (!ok) return { hasAnyInput, isValid: false, isPartial: hasAnyInput, yearlyHours: 0, monthlyHours: 0, fte: 0 };
      const yearlyHours = (nums[0] * nums[1] * nums[2] * nums[3]) / 60;
      const base = F?.meta?.fteBase || 1612.8;
      return { hasAnyInput: true, isValid: true, isPartial: false, yearlyHours, monthlyHours: yearlyHours / 12, fte: yearlyHours / base };
    });
    const mentorEvalFn = ctx.mentorEval || (st => {
      const m = st?.mentor || {};
      const mats = Array.isArray(m.materialTypes) ? m.materialTypes : [];
      const sOk = [m.stage1Goal, m.stage2Materials, m.stage3Training, m.stage4Review].every(v => String(v || '').trim().length >= 2);
      const cnt = Number(String(m.courseCount ?? '').trim());
      const cOk = String(m.courseTopic || '').trim().length >= 2
        && Number.isInteger(cnt) && cnt >= 1 && cnt <= 1000
        && mats.length > 0
        && (!mats.includes('其他') || String(m.materialOther || '').trim().length >= 1);
      return { stagesOk: sOk, courseOk: cOk, isComplete: isMentorExclFn(st) ? (sOk && cOk) : cOk };
    });
    const S = new Proxy({}, {
      get: (_, p) => ctx.getState()[p],
      set: (_, p, v) => { ctx.getState()[p] = v; return true; },
      has: (_, p) => p in ctx.getState(),
      ownKeys: () => Reflect.ownKeys(ctx.getState()),
      getOwnPropertyDescriptor: (_, p) => Reflect.getOwnPropertyDescriptor(ctx.getState(), p)
    });
  /* ---------- 人事時地物 ---------- */
  function kmDocumentsHtml() {
    const sources = selectedKmSources();
    const defaultSrcId = S.choices.kmUserScope === 'dept'
      ? 'dept_private'
      : (S.choices.kmDocType === 'docs_with_web' ? 'external_web' : (sources[0]?.id || 'bank_docs'));
    S.kmDocuments.forEach(row => {
      if (!row.source && defaultSrcId) row.source = defaultSrcId;
    });
    const cards = S.kmDocuments.map((row, i) => {
      const privateSource = row.source === 'dept_private';
      const externalWeb = row.source === 'external_web';
      const rawCount = String(row.count ?? '').trim();
      const countOk = externalWeb
        ? (!rawCount || (Number.isInteger(Number(rawCount)) && Number(rawCount) > 0))
        : (Number.isInteger(Number(rawCount)) && Number(rawCount) > 0);
      const rawLoc = String(row.location || '').trim();
      const locOk = externalWeb ? isValidExternalUrl(rawLoc) : Boolean(rawLoc);
      const urlFormatError = externalWeb && Boolean(rawLoc) && !locOk;
      const baseOk = Boolean((row.name || '').trim() && (row.source || '').trim() && locOk && countOk);
      const privOk = !privateSource || Boolean((row.owner || '').trim() && (row.audience || '').trim() && (row.frequency || '').trim());
      const isDone = baseOk && privOk;

      const sourceCtrl = `<select class="ocr-gs-select" data-km-doc="${i}" data-km-doc-key="source" aria-label="第 ${i + 1} 筆資料來源">
            <option value="">▾ 選擇來源…</option>
            ${sources.map(source => `<option value="${esc(source.id)}" ${row.source === source.id ? 'selected' : ''}>${esc(kmSourceLabel(source.id))}</option>`).join('')}
          </select>`;

      return `<div class="km-doc-card ${isDone ? 'is-done' : ''}" data-km-doc-card="${i}">
        <div class="ocr-gs-head">
          <div class="ocr-gs-head-left">
            <span class="ocr-gs-num">${isDone ? '✓' : `${i + 1}`}</span>
            <span class="ocr-gs-title">檢索文件</span>
          </div>
          <div style="display:flex;align-items:center;gap:8px">
            <span class="u-hint-tag ${isDone ? 'is-ok' : ''}">${isDone ? '✓ 已填妥' : '填寫中'}</span>
            ${S.kmDocuments.length > 1 ? `<button type="button" class="btn-icon" data-act="del-km-doc" data-km-doc-index="${i}" aria-label="移除第 ${i + 1} 筆文件" title="移除此文件">✕</button>` : ''}
          </div>
        </div>
        <div class="u-grid-2" style="margin-top:8px">
          <div class="u-field">
            <label class="u-field-lbl">${externalWeb ? '網站／資料名稱' : '文件名稱／種類'}<span class="req">*</span></label>
            <textarea class="auto-grow-ta" rows="1" data-km-doc="${i}" data-km-doc-key="name" placeholder="${externalWeb ? '例：理財學院投資專欄' : '例：授信作業手冊(不必逐一列檔名)'}" aria-label="第 ${i + 1} 筆檢索文件名稱">${esc(row.name)}</textarea>
          </div>
          <div class="u-field">
            <label class="u-field-lbl">資料來源<span class="req">*</span></label>
            ${sourceCtrl}
          </div>
        </div>
        <div class="u-grid-2" style="margin-top:8px">
          <div class="u-field">
            <label class="u-field-lbl">${externalWeb ? '網站網址(URL)' : '存放位置'}<span class="req">*</span></label>
            <textarea class="auto-grow-ta ${urlFormatError ? 'invalid' : ''}" rows="1" data-km-doc="${i}" data-km-doc-key="location" placeholder="${externalWeb ? '例：https://example.com(須以 http:// 或 https:// 開頭)' : (privateSource ? '例：SharePoint 網站／授信專區' : '例：內部文件庫／授信專區')}" aria-label="第 ${i + 1} 筆${externalWeb ? '網站網址' : '存放位置'}">${esc(row.location)}</textarea>
            ${externalWeb ? `<div class="km-url-err" data-km-url-err="${i}" ${urlFormatError ? '' : 'hidden'} style="margin-top:4px;font-size:11.5px;color:#be123c;font-weight:600">請輸入完整網址(須以 http:// 或 https:// 開頭，例：https://example.com)</div>` : `<div class="km-loc-quick-bar" style="margin-top:4px;display:flex;align-items:center;gap:4px;flex-wrap:wrap;font-size:11px;color:#64748b">
              <span>快選：</span>
              ${['EIP 文件庫', '銀行文件庫', 'SharePoint', 'Mail／M+', '個人電腦／共用槽'].map(loc => `<button type="button" class="step-mini-link" data-act="km-pick-loc" data-km-doc="${i}" data-val="${esc(loc)}">＋${esc(loc)}</button>`).join('')}
            </div>`}
          </div>
          <div class="u-field">
            <label class="u-field-lbl">${externalWeb ? '預估頁面／文件份數 <span class="badge-opt">選填</span>' : '預估文件份數(份)<span class="req">*</span>'}</label>
            <input type="number" min="1" step="1" inputmode="numeric" data-km-doc="${i}" data-km-doc-key="count" value="${esc(row.count)}" placeholder="${externalWeb ? '選填，無法估算可留空' : '例：100'}" aria-label="第 ${i + 1} 筆文件筆數">
          </div>
        </div>
        ${externalWeb ? `
          <div class="u-field" style="margin-top:8px">
            <label class="u-field-lbl">登入／授權限制 <span class="badge-opt">選填</span></label>
            <input type="text" data-km-doc="${i}" data-km-doc-key="authNote" value="${esc(row.authNote || '')}" placeholder="例：公開免登入／需行內帳號登入／需付費授權(無限制可留空)" aria-label="第 ${i + 1} 筆網站登入或授權限制">
          </div>
        ` : ''}
        ${privateSource ? `
          <div class="u-step-sec" style="margin-top:10px">
            <div class="u-step-sec-head" style="margin-bottom:6px"><span class="u-step-sec-title">處部內部資料權限與更新設定<span class="req">*</span></span>${S.choices.kmUserScope === 'all' ? '<span class="sub-hint" style="margin-left:8px">(含限閱資料，系統將一併安排權限訪談確認)</span>' : ''}</div>
            <div class="u-grid-3">
              <div class="u-field">
                <label class="u-field-lbl">文件管理者<span class="req">*</span></label>
                <input type="text" data-km-doc="${i}" data-km-doc-key="owner" value="${esc(row.owner)}" placeholder="例：林科長 #2345" aria-label="第 ${i + 1} 筆文件管理者">
              </div>
              <div class="u-field">
                <label class="u-field-lbl">誰可以看到這份資料<span class="req">*</span></label>
                <input type="text" data-km-doc="${i}" data-km-doc-key="audience" value="${esc(row.audience)}" placeholder="例：授信經辦／投資部同仁" aria-label="第 ${i + 1} 筆誰可以看到這份資料">
              </div>
              <div class="u-field">
                <label class="u-field-lbl">更新頻率<span class="req">*</span></label>
                <select data-km-doc="${i}" data-km-doc-key="frequency" aria-label="第 ${i + 1} 筆更新頻率">
                  <option value="">請選擇頻率</option>
                  ${['每日', '每週', '每月', '不定期', '不再更新'].map(x => `<option value="${x}" ${row.frequency === x ? 'selected' : ''}>${x}</option>`).join('')}
                </select>
              </div>
            </div>
          </div>
        ` : ''}
      </div>`;
    }).join('');
    return `<div class="km-doc-cards-list">${cards}</div>`;
  }
  function kmInterfaceHtml() {
    const chosenInterface = S.form.kmInterface || 'KM 知識檢索平台';
    return `<div class="field km-interface-confirmed" style="background:#f7f6f3;border:1px solid #e5e3df;border-radius:10px;padding:12px 16px;margin:12px 0 16px;display:flex;align-items:center;justify-content:space-between;gap:12px">
      <div>
        <div style="font-size:12px;color:#64748b;font-weight:600">預計使用介面</div>
        <div style="font-size:15px;font-weight:700;color:#0f172a;margin-top:2px">${esc(chosenInterface)}</div>
      </div>
      <span class="badge info" style="font-size:12px;padding:4px 10px;border-radius:6px;background:#e0f2fe;color:#0369a1;font-weight:600">✓ 已帶入評估表</span>
    </div>`;
  }
  function viewKmBenefit(node) {
    S._secCollapsed = S._secCollapsed || {};
    if (ctx.getWEntering() || !S._secCollapsed.km) {
      S._secCollapsed.km = { 1: false, 2: true };
    }
    const kmCol = S._secCollapsed.km;
    const km1Col = !!kmCol[1];
    const km2Col = !!kmCol[2];
    const docsFilled = (S.kmDocuments || []).filter(d => (d.name || '').trim()).length;
    const docsOk = kmDocumentsValid();
    const tot = totalUserFte();
    const benOk = tot.validRows > 0 || (S.form.benefit || '').trim().length >= 10;
    const benSummary = tot.validRows
      ? `預估年度效益：${fmtN(tot.totalFte, 2)} FTE(每月 ${fmtN(tot.totalMonthly)} 小時)`
      : ((S.form.benefit || '').trim() ? '已填寫質化效益說明' : '尚未填寫使用角色與效益');
    return head(node) + `
      <div class="v3-section-studio" id="v3-km-docs">
        <div class="v3-section-studio-left">
          <div class="form-section-card v5-collapsible-sec ${km1Col ? 'is-collapsed' : ''}" data-sec-group="km" data-sec-key="1" style="margin-top:0">
            <div class="v5-sec-head-bar">
              <h3 id="kmDocumentsTitle" class="v5-step-title"><span class="num-badge">1</span>檢索文件清單</h3>
              <div class="v5-sec-head-actions">
                ${docsOk ? '<span class="v5-stage-ok-txt">✓ 已填妥</span>' : ''}
                <button type="button" class="btn btn-secondary btn-sm v5-head-expand-only" data-act="add-km-doc">＋ 新增文件</button>
                <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="km" data-sec-key="1">${km1Col ? '展開' : '收合'}</button>
              </div>
            </div>
            <div class="v5-collapsible-summary ${docsOk ? 'is-ok' : ''}">
              ${docsFilled ? `已建立 ${docsFilled} 類檢索文件(介面：${esc(S.form.kmInterface || 'KM 知識檢索平台')})` : '尚未填寫檢索文件清單'}
            </div>
            <div class="v5-collapsible-body" style="margin-top:10px">
              <div class="v5-tier-l2">
                ${kmDocumentsHtml()}
                <details class="v5-opt-fold" ${(S.form.kmCurrentPain || '').trim() ? 'open' : ''} style="margin:12px 0 0">
                  <summary>＋ 補充現行查找方式與主要痛點 <span class="badge-opt">選填，可略過</span></summary>
                  <div class="field" style="margin:8px 0 0">
                    <textarea class="auto-grow-ta" rows="1" data-k="kmCurrentPain" placeholder="例：現行分散在 EIP／Mail／各 PM 電腦，每次查找耗時 15–30 分鐘且常需致電總行詢問">${esc(S.form.kmCurrentPain || '')}</textarea>
                  </div>
                </details>
              </div>
            </div>
          </div>
        </div>
        <aside class="v3-section-studio-right">
          <div class="live-panel-card v3-sticky-preview ${km1Col ? 'is-panel-collapsed' : ''}" id="kmLiveDocsPanel" aria-live="polite"></div>
        </aside>
      </div>
      <div class="v3-section-studio v3-benefit-studio" id="v3-km-benefit">
        <div class="v3-section-studio-left">
          <div class="form-section-card v5-collapsible-sec ${km2Col ? 'is-collapsed' : ''}" data-sec-group="km" data-sec-key="2" style="margin-top:0">
            <div class="v5-sec-head-bar">
              <h3 class="v5-step-title"><span class="num-badge">2</span>使用角色與效益</h3>
              <div class="v5-sec-head-actions">
                ${benOk ? '<span class="v5-stage-ok-txt">✓ 已填妥</span>' : ''}
                <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-sec-collapse" data-sec-group="km" data-sec-key="2">${km2Col ? '展開' : '收合'}</button>
              </div>
            </div>
            <div class="v5-collapsible-summary ${benOk ? 'is-ok' : ''}">${esc(benSummary)}</div>
            <div class="v5-collapsible-body" style="margin-top:10px">
              <div class="v5-tier-l2">
                <div class="v5-subsec-head">
                  <span class="v5-subsec-title"><span class="v5-subsec-code">2-1</span> ${S.form?.allBankStaff ? '使用角色與人數（全行人員）' : `使用角色與人數 (共 ${(S.users || []).length} 種)`}<span class="req">*</span></span>
                  ${S.form?.allBankStaff ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
                </div>
                <div class="v5-tier-l3">
                  ${usersHtml({ hideHeader: true })}
                </div>
                <div class="v5-subsec-head">
                  <span class="v5-subsec-title"><span class="v5-subsec-code">2-2</span> 預期效益<span class="req">*</span></span>
                  <button type="button" class="btn btn-secondary btn-sm" data-act="addbenefit">＋ 新增工作項目</button>
                </div>
                <div class="v5-tier-l3">
                  ${benefitHtml(true, { isKm: true, hideHeader: true })}
                </div>
              </div>
            </div>
          </div>
        </div>
        <aside class="v3-section-studio-right">
          <div class="live-panel-card v3-sticky-preview ${km2Col ? 'is-panel-collapsed' : ''}" id="kmLiveBenefitPanel" aria-live="polite"></div>
        </aside>
      </div>
    ` + navBar(node.nextLabel || '下一步 →');
  }

  function situationsHtml() {
    const rows = S.situations.map((row, i) => `<tr>
      <td data-label="發生情境"><textarea data-situation="${i}" data-situation-key="situation" placeholder="例：分行來客詢問規章；或新案啟動時需登打謄本" aria-label="第 ${i + 1} 筆發生情境">${esc(row.situation)}</textarea></td>
      <td data-label="作業發生頻率與尖峰情境"><textarea data-situation="${i}" data-situation-key="frequency" placeholder="例：平日每日處理，月底案件量增加" aria-label="第 ${i + 1} 筆作業發生頻率與尖峰情境">${esc(row.frequency)}</textarea></td>
      <td class="resource-remove"><button type="button" class="btn-icon" data-act="del-situation" data-situation-index="${i}" aria-label="移除第 ${i + 1} 筆情境" ${S.situations.length === 1 ? 'disabled' : ''}>✕</button></td>
    </tr>`).join('');
    return `<div class="situation-block">
      <div class="situation-intro"><p class="help">每個情境填一列，寫明何時發生及頻率；人工耗時與次數仍在下方效益評估填寫。</p><button type="button" class="btn btn-secondary btn-sm" data-act="add-situation">＋ 新增情境</button></div>
      <div class="table-wrap"><table class="resource-table situation-table"><thead><tr><th>發生情境</th><th>作業發生頻率與尖峰情境</th><th><span class="sr-only">移除</span></th></tr></thead><tbody>${rows}</tbody></table></div>
    </div>`;
  }

  function attachmentsHtml() {
    const items = S.attachments.map((item, i) => `<div class="attachment-item" data-attachment-item="${esc(item.id)}">
      <div class="attachment-item-head"><label class="lbl" for="attachment-title-${esc(item.id)}">附件項目 ${i + 1} 名稱</label><button class="btn-icon" type="button" data-act="del-attachment-item" data-attachment-id="${esc(item.id)}" aria-label="移除附件項目 ${i + 1}">✕</button></div>
      <input id="attachment-title-${esc(item.id)}" type="text" data-attachment-title="${esc(item.id)}" value="${esc(item.title)}" placeholder="例：預期 AI 產出畫面">
      <p class="help">每張圖片會各新增一頁「附件－${esc(item.title || '項目名稱')}」簡報。</p>
      <div class="attachment-images">${item.images.map((img, j) => `<div class="attachment-image"><img data-preview-image="${esc(img.id)}" alt="${esc(item.title || '附件項目')}的第 ${j + 1} 張圖片預覽"><span>${esc(img.name)}<small>${fmtN(img.size / 1024 / 1024, 1)} MB</small></span><button class="btn-icon" type="button" data-act="del-attachment-image" data-attachment-id="${esc(item.id)}" data-image-id="${esc(img.id)}" aria-label="移除${esc(img.name)}">✕</button></div>`).join('')}</div>
      <label class="btn btn-secondary btn-sm attachment-upload">＋ 插入圖片<input type="file" data-attachment-upload="${esc(item.id)}" accept="image/png,image/jpeg,.png,.jpg,.jpeg" multiple hidden></label>
    </div>`).join('');
    const hasAnyAttachment = (S.attachments || []).some(item => (item.title && item.title.trim()) || (item.images && item.images.length));
    return `<details class="optional-details-box" ${hasAnyAttachment ? 'open' : ''}>
      <summary><span>附件圖片 <span class="badge-opt">選填</span></span><span style="font-size:12.5px;font-weight:500;color:var(--muted)">有相關資料再補充</span></summary>
      <section class="attachments-block" aria-label="附件圖片" style="margin-top:0;border:none;padding:0;background:none">
        <div class="attachments-head"><span class="help" style="margin:0">每張 PNG 或 JPG 圖片會各佔一頁附在簡報之後(單張上限 5 MB)。</span><button type="button" class="btn btn-secondary btn-sm" data-act="add-attachment-item">＋ 新增附件項目</button></div>
        ${items}
      </section>
    </details>`;
  }

  function availableRolePillsHtml(step, idx) {
    if (S.form?.allBankStaff) return '';
    const userRoles = S.users.map(u => (u.role || '').trim()).filter(Boolean);
    if (!userRoles.length) {
      return `<div class="role-pills-empty">上方「1. 誰做這件事」尚未填寫角色名稱，您可先在上方新增，或點下方「＋ 其他角色」手動填寫。</div>`;
    }
    const stepRoles = Array.isArray(step.roles) ? step.roles : [];
    const pills = userRoles.map(role => {
      const isSelected = stepRoles.includes(role);
      return `<button type="button" class="role-pill ${isSelected ? 'is-selected' : ''}" data-act="toggle-step-role" data-step-idx="${idx}" data-role="${esc(role)}">
        ${isSelected ? '✓ ' : '＋ '}${esc(role)}
      </button>`;
    }).join('');
    return `<div class="role-pills-bar">${pills}</div>`;
  }

  /* ---------- 統一階層編號引擎：2.1 / 2.1.1 / 2.1.2 / 2.2(A) / 2.2(A).1 ---------- */
  function computeWorkflowOutlineNumbers(steps, entryBranch, branchOn) {
    let seq = 1;
    let entryBranchNo = null;
    if (branchOn && entryBranch && Array.isArray(entryBranch.paths) && entryBranch.paths.length) {
      entryBranchNo = `2.${seq++}`;
    }
    const stepNos = [];
    const stepBranchNos = [];
    (steps || []).forEach((s, i) => {
      stepNos[i] = `2.${seq++}`;
      if (branchOn && s && s.branch && Array.isArray(s.branch.paths) && s.branch.paths.length) {
        stepBranchNos[i] = `2.${seq++}`;
      } else {
        stepBranchNos[i] = null;
      }
    });
    return { entryBranchNo, stepNos, stepBranchNos };
  }

  function entryBranchBlockHtml(outlineMap) {
    if (!isBranchEnabled()) return '';
    if (!S.workflowEntryBranch || !Array.isArray(S.workflowEntryBranch.paths)) {
      return `
        <div class="entry-branch-add-bar">
          <button type="button" class="step-mini-link branch-add-btn" data-act="add-entry-branch">＋ 流程一開始有不同入口嗎？(選填，例：線上／紙本)</button>
        </div>`;
    }
    return renderBranchEditorBox(S.workflowEntryBranch, -1, outlineMap?.entryBranchNo || '2.1');
  }

  function workflowStepsHtml() {
    const branchOn = isBranchEnabled();
    const outlineMap = computeWorkflowOutlineNumbers(S.workflowSteps || [], S.workflowEntryBranch, branchOn);
    const painMap = computeWorkflowPainMap(S.workflowSteps || [], S.workflowEntryBranch);
    const stepsHtml = (S.workflowSteps || []).map((step, idx) => {
      const stepNo = outlineMap.stepNos[idx] || `2.${idx + 1}`;
      const brNo = outlineMap.stepBranchNos[idx] || null;
      const isTobeOnly = step.stage === 'tobe_only';
      const isOmitted = step.stage === 'asis_only';
      const pNum = painMap.byStep.get(step) || 0;
      const stepDone = isTobeOnly
        ? Boolean((step.name || '').trim())
        : Boolean((step.name || '').trim() && (isOmitted || !step.isAiAssisted || (step.aiHelp || '').trim()));

      if (isTobeOnly) {
        return `
        <div class="workflow-step-card pro-step-card is-tobe-only ${stepDone ? 'is-done' : ''}" data-step-card-idx="${idx}">
          <div class="workflow-step-header">
            <div class="workflow-step-title-group">
              <span class="u-outline-num is-tobe-num">${esc(stepNo)}</span><span class="req" title="必填">*</span>
              <input type="text" class="workflow-step-name-input" data-step-idx="${idx}" data-step-field="name" value="${esc(step.name)}" placeholder="${esc(stepNo)} 步驟名稱 (必填，例：AI OCR 解析憑證、先掃描成電子檔)" aria-label="步驟 ${esc(stepNo)} 名稱">
            </div>
            <div class="workflow-step-actions">
              <span class="u-hint-tag is-info">僅 AI 後新增</span>
              <span class="u-hint-tag ${stepDone ? 'is-ok' : ''}">${stepDone ? '✓ 已填妥' : '填寫中'}</span>
              <button type="button" class="btn-icon" data-act="step-move-up" data-step-idx="${idx}" ${idx === 0 ? 'disabled' : ''} title="上移步驟">↑</button>
              <button type="button" class="btn-icon" data-act="step-move-down" data-step-idx="${idx}" ${idx === S.workflowSteps.length - 1 ? 'disabled' : ''} title="下移步驟">↓</button>
              <button type="button" class="btn-icon" data-act="step-del" data-step-idx="${idx}" ${S.workflowSteps.length === 1 ? 'disabled' : ''} title="刪除此步驟">✕</button>
            </div>
          </div>
          <div class="workflow-step-body">
            <div class="u-step-sec is-tobe">
              <div class="u-step-sec-head">
                <span class="u-step-sec-title"><span class="u-outline-sub is-tobe">${esc(stepNo)}.1</span>導入 AI 後新增步驟(只顯示於 To-Be)</span>
                <div class="step-ai-choice" role="group" aria-label="新增步驟執行方式">
                  <button type="button" class="step-ai-opt ${step.isAiAssisted ? 'is-active' : ''}" data-act="set-step-ai" data-step-idx="${idx}" data-val="1">由 AI／系統執行</button>
                  <button type="button" class="step-ai-opt ${step.isAiAssisted ? '' : 'is-active'}" data-act="set-step-ai" data-step-idx="${idx}" data-val="0">人工前置／覆核</button>
                </div>
              </div>
              <div class="u-role-inline">
                <span class="u-role-inline-lbl">誰來做 <span class="badge-opt">選填</span>：</span>
                ${availableRolePillsHtml(step, idx)}
                <details class="role-custom-toggle" ${step.roleCustom ? 'open' : ''}><summary>＋ 其他角色</summary><input type="text" class="workflow-role-custom-input" data-step-idx="${idx}" data-step-field="roleCustom" value="${esc(step.roleCustom || '')}" placeholder="例：系統自動／經辦" aria-label="其他協辦角色"></details>
              </div>
              <div class="u-grid-3">
                <div class="u-field">
                  <label class="u-field-lbl">使用系統／平台<span class="u-opt">選填</span></label>
                  <input type="text" data-step-idx="${idx}" data-step-field="system" value="${esc(step.system)}" placeholder="例：AI OCR 平台" aria-label="第 ${idx + 1} 步驟使用系統">
                </div>
                <div class="u-field">
                  <label class="u-field-lbl">新增作業內容<span class="req">*</span></label>
                  <textarea class="auto-grow-ta" rows="1" data-step-idx="${idx}" data-step-field="aiHelp" placeholder="例：自動解析憑證欄位並產出結構化 Excel" aria-label="第 ${idx + 1} 步驟新增內容">${esc(step.aiHelp)}</textarea>
                </div>
                <div class="u-field">
                  <label class="u-field-lbl">同仁覆核／確認<span class="u-opt">選填</span></label>
                  <textarea class="auto-grow-ta" rows="1" data-step-idx="${idx}" data-step-field="manualWork" placeholder="例：確認無誤、或無須人工" aria-label="第 ${idx + 1} 步驟人員工作">${esc(step.manualWork)}</textarea>
                </div>
              </div>
            </div>
            ${stepBranchBlockHtml(step, idx, brNo)}
          </div>
        </div>`;
      }

      return `
      <div class="workflow-step-card pro-step-card ${isOmitted ? 'is-omitted-step' : ''} ${stepDone ? 'is-done' : ''}" data-step-card-idx="${idx}">
        <div class="workflow-step-header">
          <div class="workflow-step-title-group">
            <span class="u-outline-num">${esc(stepNo)}</span><span class="req" title="必填">*</span>
            <input type="text" class="workflow-step-name-input" data-step-idx="${idx}" data-step-field="name" value="${esc(step.name)}" placeholder="${esc(stepNo)} 步驟名稱 (必填，例：審查申請文件)" aria-label="步驟 ${esc(stepNo)} 名稱">
          </div>
          <div class="workflow-step-actions">
            ${pNum ? `<span class="u-hint-tag is-pain">● 痛點 ${pNum}</span>` : ''}
            <span class="u-hint-tag ${stepDone ? 'is-ok' : ''}">${stepDone ? '✓ 已填妥' : '填寫中'}</span>
            <button type="button" class="btn-icon" data-act="step-move-up" data-step-idx="${idx}" ${idx === 0 ? 'disabled' : ''} title="上移步驟">↑</button>
            <button type="button" class="btn-icon" data-act="step-move-down" data-step-idx="${idx}" ${idx === S.workflowSteps.length - 1 ? 'disabled' : ''} title="下移步驟">↓</button>
            <button type="button" class="btn-icon" data-act="step-del" data-step-idx="${idx}" ${S.workflowSteps.length === 1 ? 'disabled' : ''} title="刪除此步驟">✕</button>
          </div>
        </div>

        <div class="workflow-step-body">
          <div class="u-step-sec">
            <div class="u-step-sec-head">
              <span class="u-step-sec-title"><span class="u-outline-sub">${esc(stepNo)}.1</span>填寫現況(As-Is)</span>
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">
                ${idx > 0 ? `<button type="button" class="step-mini-link" data-act="step-copy-role" data-step-idx="${idx}">角色沿用上一步</button>` : ''}
                ${idx > 0 ? `<button type="button" class="step-mini-link" data-act="step-copy-freq" data-step-idx="${idx}">頻率沿用上一步</button>` : ''}
                ${(S.workflowSteps || []).length > 1 ? `<button type="button" class="step-mini-link" data-act="step-apply-freq-all" data-step-idx="${idx}">頻率套用全部</button>` : ''}
              </div>
            </div>
            <div class="u-role-inline">
              <span class="u-role-inline-lbl">誰來做 <span class="badge-opt">選填</span>：</span>
              ${availableRolePillsHtml(step, idx)}
              <details class="role-custom-toggle" ${step.roleCustom ? 'open' : ''}><summary>＋ 其他角色</summary><input type="text" class="workflow-role-custom-input" data-step-idx="${idx}" data-step-field="roleCustom" value="${esc(step.roleCustom || '')}" placeholder="例：跨部門經辦" aria-label="其他協辦角色"></details>
            </div>
            <div class="u-grid-2" style="margin-bottom:8px">
              <div class="u-field">
                <label class="u-field-lbl">使用系統／資料源<span class="u-opt">選填</span></label>
                <input type="text" data-step-idx="${idx}" data-step-field="system" value="${esc(step.system)}" placeholder="例：徵審系統、SharePoint" aria-label="第 ${idx + 1} 步驟使用系統">
              </div>
              <div class="u-field">
                <label class="u-field-lbl">發生頻率<span class="u-opt">選填</span></label>
                <input type="text" data-step-idx="${idx}" data-step-field="frequency" value="${esc(step.frequency)}" placeholder="例：每日、每月約 200 件" aria-label="第 ${idx + 1} 步驟頻率">
              </div>
            </div>
            <div class="u-grid-2">
              <div class="u-field">
                <label class="u-field-lbl">目前怎麼做(補充說明)<span class="u-opt">選填</span></label>
                <textarea class="auto-grow-ta" rows="1" data-step-idx="${idx}" data-step-field="action" placeholder="若步驟名稱已說明清楚可留空" aria-label="第 ${idx + 1} 步驟現行做法">${esc(step.action)}</textarea>
              </div>
              <div class="u-field">
                <div class="u-field-head">
                  <label class="u-field-lbl">遇到的困難／痛點<span class="u-opt">選填</span></label>
                  <label class="u-inline-check ${step.pain === '無明顯痛點' ? 'is-active' : ''}">
                    <input type="checkbox" data-act="step-no-pain" data-step-idx="${idx}" ${step.pain === '無明顯痛點' ? 'checked' : ''}>
                    無明顯痛點
                  </label>
                </div>
                <textarea class="auto-grow-ta" rows="1" data-step-idx="${idx}" data-step-field="pain" placeholder="有填痛點將自動標註「痛點 1、2」" aria-label="第 ${idx + 1} 步驟痛點" ${step.pain === '無明顯痛點' ? 'readonly' : ''}>${esc(step.pain)}</textarea>
              </div>
            </div>
            <div class="u-field" style="margin-top:8px">
              <label class="u-field-lbl">現行人員覆核／把關<span class="u-opt">選填</span></label>
              <textarea class="auto-grow-ta" rows="1" data-step-idx="${idx}" data-step-field="asIsReview" placeholder="例：主管覆核無誤後才公告(有填將顯示在 As-Is 卡片與 PPT 以便左右對照)" aria-label="第 ${idx + 1} 步驟現行人員覆核">${esc(step.asIsReview || '')}</textarea>
            </div>
          </div>
          ${stepAiBlockHtml(step, idx, stepNo)}
          ${stepBranchBlockHtml(step, idx, brNo)}
        </div>
      </div>`;
    }).join('');

    const sCount = (S.workflowSteps || []).length;
    const sCountBtns = [1, 2, 3, 4, 5].map(n =>
      `<button type="button" class="v3-count-btn ${sCount === n ? 'is-active' : ''}" data-act="set-step-count" data-count="${n}">${n} 步</button>`
    ).join('');
    return `
      <div class="v3-frame-bar">
        <div class="v3-frame-q">如果去掉「開始」和「結束」，這個流程共有幾個步驟？</div>
        <div class="v3-frame-controls">
          ${sCountBtns}
          <label class="v3-count-custom">自訂 <input type="number" min="1" max="12" value="${sCount}" data-v3-count="steps" aria-label="自訂步驟數"> 步</label>
        </div>
      </div>
      ${entryBranchBlockHtml(outlineMap)}
      <div class="workflow-step-list">
        ${stepsHtml}
      </div>
      <div class="workflow-add-bar">
        <button type="button" class="btn btn-secondary btn-sm" data-act="add-workflow-step">＋ 新增現行步驟</button>
        <button type="button" class="btn btn-secondary btn-sm is-tobe-add-btn" data-act="add-tobe-step">＋ 新增「AI 後多出來」的步驟</button>
      </div>
    `;
  }

  // B 方案：AI 協助直接寫在區塊 2 的每張步驟卡，現況與改善放在一起(支援 AI 協助 / 維持人工 / AI 後省略)
  function stepAiBlockHtml(step, idx, stepNo) {
    const numStr = stepNo || `2.${idx + 1}`;
    const isOmitted = step.stage === 'asis_only';
    const on = !isOmitted && !!step.isAiAssisted;
    const noPain = step.pain === '無明顯痛點';
    return `
          <div class="u-step-sec is-tobe step-ai-block ${on ? 'is-on' : ''} ${isOmitted ? 'is-omitted' : ''}" data-tobe-idx="${idx}">
            <div class="u-step-sec-head" style="margin-bottom:${(on || isOmitted || (noPain && !isOmitted)) ? '8px' : '0'}">
              <span class="u-step-sec-title"><span class="u-outline-sub is-tobe">${esc(numStr)}.2</span>選擇導入 AI 後怎麼變 (To-Be)<span class="req">*</span></span>
              <div class="step-ai-choice" role="group" aria-label="步驟 ${esc(numStr)} 導入 AI 後的變化">
                <button type="button" class="step-ai-opt ${on ? 'is-active' : ''}" data-act="set-step-ai" data-step-idx="${idx}" data-val="1" data-mode="both" aria-pressed="${on}">要，請 AI 協助</button>
                <button type="button" class="step-ai-opt ${(!on && !isOmitted) ? 'is-active' : ''}" data-act="set-step-ai" data-step-idx="${idx}" data-val="0" data-mode="both" aria-pressed="${!on && !isOmitted}">維持現況做法</button>
                <button type="button" class="step-ai-opt is-omit-opt ${isOmitted ? 'is-active' : ''}" data-act="set-step-ai" data-step-idx="${idx}" data-val="0" data-mode="asis_only" aria-pressed="${isOmitted}">AI 後省略</button>
              </div>
            </div>
            ${noPain && !isOmitted ? '<div class="tobe-nopain-hint">此步驟標記為「無明顯痛點」，通常維持現況做法即可；若仍希望 AI 協助，可照常選擇。</div>' : ''}
            ${isOmitted ? `<div class="tobe-omit-hint"><span>✓ 導入 AI 後將省略或整併此步驟(右側「AI 介入後」會自動移除)。</span><button type="button" class="step-mini-link" data-act="duplicate-step-tobe" data-step-idx="${idx}">↗ 只是改順序？複製一張到 AI 後新增</button></div>` : ''}
            ${on ? `<div class="u-grid-2">
              <div class="u-field">
                <label class="u-field-lbl">希望 AI 怎麼協助<span class="req">*</span></label>
                <textarea class="auto-grow-ta" rows="1" data-step-idx="${idx}" data-step-field="aiHelp" placeholder="例：列出兩份表單的差異、標示原文位置，由經辦確認後送出" aria-label="第 ${idx + 1} 步驟 AI 協助方式">${esc(step.aiHelp)}</textarea>
              </div>
              <div class="u-field">
                <label class="u-field-lbl">同仁覆核／確認方式<span class="u-opt">選填</span></label>
                <textarea class="auto-grow-ta" rows="1" data-step-idx="${idx}" data-step-field="manualWork" placeholder="例：人工覆核低信心欄位與最終確認" aria-label="第 ${idx + 1} 步驟人員覆核工作">${esc(step.manualWork)}</textarea>
              </div>
            </div>` : ''}
          </div>`;
  }

  function renderBranchEditorBox(branch, ownerKey, branchNo, depth = 1) {
    const keyStr = String(ownerKey);
    const isEntry = keyStr === '-1';
    const baseNo = branchNo || (isEntry ? '2.1' : `2.${Number(keyStr) + 2}`);
    const maxPaths = F.features?.maxBranchPaths || 3;
    const paths = branch.paths || [];
    const isParallel = branch.kind === 'parallel';
    const pathsHtml = paths.map((p, pi) => {
      const letter = String.fromCharCode(65 + pi);
      const trackCode = `${baseNo}(${letter})`;
      const bSteps = Array.isArray(p.steps) && p.steps.length ? p.steps : [blankWorkflowStep()];
      let subSeq = 0;
      const bStepsHtml = bSteps.map((bs, bi) => {
        subSeq += 1;
        const bCode = `${trackCode}.${subSeq}`;
        const bStepAttr = `${keyStr}|${pi}|${bi}`;
        const subOwnerKey = `${keyStr}:${pi}:${bi}`;
        const isOmit = bs.stage === 'asis_only';
        const isNewTobe = bs.stage === 'tobe_only';
        const on = !isOmit && !!bs.isAiAssisted;
        let subBranchHtml = '';
        if (depth < 2) {
          if (bs.branch && Array.isArray(bs.branch.paths) && bs.branch.paths.length) {
            subSeq += 1;
            const subBrNo = `${trackCode}.${subSeq}`;
            subBranchHtml = `<div class="sub-branch-wrap">${renderBranchEditorBox(bs.branch, subOwnerKey, subBrNo, depth + 1)}</div>`;
          } else {
            subBranchHtml = `
              <div class="sub-branch-add-bar">
                <button type="button" class="step-mini-link branch-add-btn is-sub-btn" data-act="add-sub-branch" data-bkey="${esc(subOwnerKey)}">＋ 在 ${esc(bCode)} 後加入子分支(依條件分流 / 同時進行)</button>
              </div>`;
          }
        }
        return `
          <div class="branch-step-item ${isOmit ? 'is-omitted' : ''} ${isNewTobe ? 'is-tobe-only' : ''}">
            <div class="branch-step-head">
              <span class="u-outline-sub">${esc(bCode)}</span>
              <input type="text" class="branch-step-name" data-b-step="${esc(bStepAttr)}" data-b-field="name" value="${esc(bs.name || '')}" placeholder="${esc(bCode)} 步驟名稱(例：通知補件)">
              ${bSteps.length > 1 ? `<button type="button" class="btn-icon" data-act="del-branch-step" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" data-bstep-idx="${bi}" title="刪除此支線步驟">✕</button>` : ''}
            </div>
            <div class="u-grid-3" style="margin-top:6px">
              <div class="u-field">
                <label class="u-field-lbl">負責角色<span class="u-opt">選填</span></label>
                <input type="text" data-b-step="${esc(bStepAttr)}" data-b-field="roleCustom" value="${esc(bs.roleCustom || (bs.roles || []).join('、') || '')}" placeholder="例：法務人員">
              </div>
              <div class="u-field">
                <label class="u-field-lbl">頻率<span class="u-opt">選填</span></label>
                <input type="text" data-b-step="${esc(bStepAttr)}" data-b-field="frequency" value="${esc(bs.frequency || '')}" placeholder="例：每月300件">
              </div>
              <div class="u-field">
                <label class="u-field-lbl">使用系統<span class="u-opt">選填</span></label>
                <input type="text" data-b-step="${esc(bStepAttr)}" data-b-field="system" value="${esc(bs.system || '')}" placeholder="例：合約系統">
              </div>
            </div>
            ${isNewTobe ? '' : `<div class="u-grid-2" style="margin-top:6px">
              <div class="u-field">
                <label class="u-field-lbl">這一步怎麼做？<span class="u-opt">選填</span></label>
                <textarea class="auto-grow-ta" rows="1" data-b-step="${esc(bStepAttr)}" data-b-field="action" placeholder="簡述現行做法">${esc(bs.action || '')}</textarea>
              </div>
              <div class="u-field">
                <label class="u-field-lbl">遇到困難／痛點<span class="u-opt">選填</span></label>
                <textarea class="auto-grow-ta" rows="1" data-b-step="${esc(bStepAttr)}" data-b-field="pain" placeholder="簡述痛點">${esc(bs.pain || '')}</textarea>
              </div>
            </div>`}
            <div class="branch-step-ai-row" style="margin-top:8px">
              <span class="branch-ai-lbl">AI 後變化：</span>
              <button type="button" class="step-ai-opt ${(on && !isNewTobe) ? 'is-active' : ''}" data-act="set-branch-step-ai" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" data-bstep-idx="${bi}" data-val="1" data-mode="both">要，請 AI 協助</button>
              <button type="button" class="step-ai-opt ${(!on && !isOmit && !isNewTobe) ? 'is-active' : ''}" data-act="set-branch-step-ai" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" data-bstep-idx="${bi}" data-val="0" data-mode="both">維持現況做法</button>
              <button type="button" class="step-ai-opt is-omit-opt ${isOmit ? 'is-active' : ''}" data-act="set-branch-step-ai" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" data-bstep-idx="${bi}" data-val="0" data-mode="asis_only">AI 後省略</button>
              <button type="button" class="step-ai-opt ${isNewTobe ? 'is-active' : ''}" data-act="set-branch-step-ai" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" data-bstep-idx="${bi}" data-val="1" data-mode="tobe_only">AI 後新增</button>
            </div>
            ${on ? `
              <div class="u-grid-2" style="margin-top:6px">
                <div class="u-field">
                  <label class="u-field-lbl">希望 AI 如何協助<span class="req">*</span></label>
                  <textarea class="auto-grow-ta" rows="1" data-b-step="${esc(bStepAttr)}" data-b-field="aiHelp" placeholder="例：列出兩份表單的差異、標示原文位置，產出核對清單">${esc(bs.aiHelp || '')}</textarea>
                </div>
                <div class="u-field">
                  <label class="u-field-lbl">人員覆核作業 <span class="badge-opt">選填</span></label>
                  <textarea class="auto-grow-ta" rows="1" data-b-step="${esc(bStepAttr)}" data-b-field="manualWork" placeholder="例：由經辦確認差異與原文位置無誤後送出">${esc(bs.manualWork || '')}</textarea>
                </div>
              </div>
            ` : ''}
            ${subBranchHtml}
          </div>`;
      }).join('');

      const lblPlaceholder = isParallel
        ? (isEntry ? `入口 ${letter}(例：線上申請／紙本進件)` : `項目 ${letter}(例：法務審查／風控查核)`)
        : (pi === 0 ? '情境 A(例：一般件、金額 ≥ 100萬、通過)' : (pi === 1 ? '情境 B(例：急件、金額 < 100萬、退件)' : `情境 ${letter}(例：特殊件)`));

      return `
        <div class="branch-path-card" data-branch-path="${esc(keyStr)}|${pi}">
          <div class="branch-path-head">
            <span class="u-outline-num">${esc(trackCode)}</span>
            <input type="text" class="branch-path-label-input" data-branch-label="${esc(keyStr)}|${pi}" value="${esc(p.label || '')}" placeholder="${lblPlaceholder}">
            <label class="branch-ends-toggle" title="勾選後，此支線走完將直接標示完成，不接回下一步">
              <input type="checkbox" data-act="toggle-branch-ends" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" ${p.endsFlow ? 'checked' : ''}>
              <span>走完直接結束</span>
            </label>
            ${paths.length > 2 ? `<button type="button" class="btn-icon" data-act="del-branch-path" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" title="移除此支線">✕</button>` : ''}
          </div>
          <div class="branch-path-steps">${bStepsHtml}</div>
          <button type="button" class="step-mini-link" data-act="add-branch-step" data-bkey="${esc(keyStr)}" data-path-idx="${pi}">＋ 新增 ${esc(trackCode)} 步驟</button>
        </div>`;
    }).join('');

    const presetBarHtml = !isParallel ? `
      <div class="branch-preset-bar">
        <span class="branch-preset-lbl">常見情境快選：</span>
        <button type="button" class="branch-preset-pill" data-act="apply-branch-preset" data-bkey="${esc(keyStr)}" data-preset="通過|不通過">通過 / 不通過</button>
        <button type="button" class="branch-preset-pill" data-act="apply-branch-preset" data-bkey="${esc(keyStr)}" data-preset="一般件|急件">一般件 / 急件</button>
        <button type="button" class="branch-preset-pill" data-act="apply-branch-preset" data-bkey="${esc(keyStr)}" data-preset="新戶|既有戶">新戶 / 既有戶</button>
        <button type="button" class="branch-preset-pill" data-act="apply-branch-preset" data-bkey="${esc(keyStr)}" data-preset="是|否">是 / 否</button>
      </div>` : '';

    return `
      <div class="workflow-branch-box ${isParallel ? 'is-parallel-box' : ''} ${isEntry ? 'is-entry-branch' : ''} ${depth >= 2 ? 'is-sub-branch-box' : ''}" data-branch-box="${esc(keyStr)}">
        <div class="workflow-branch-head">
          <div class="workflow-branch-cond-wrap">
            <span class="branch-diamond-tag ${isParallel ? 'is-parallel' : ''}">${esc(baseNo)} ${isParallel ? '∥ 同時進行' : '◇ 依條件分流'}</span>
            <input type="text" class="branch-cond-input" data-branch-cond="${esc(keyStr)}" value="${esc(branch.condition || '')}" placeholder="${isParallel ? '同時要做哪些事／有哪些入口？(例：線上與紙本同時進件)' : '判斷什麼條件？(例：案件類型？或 金額是否超過 100 萬？)'}">
          </div>
          <div class="workflow-branch-head-actions">
            <div class="branch-kind-switch" role="group" aria-label="分支類型">
              <button type="button" class="branch-kind-btn ${!isParallel ? 'is-active' : ''}" data-act="set-branch-kind" data-bkey="${esc(keyStr)}" data-kind="decision">◇ 依條件分流</button>
              <button type="button" class="branch-kind-btn ${isParallel ? 'is-active' : ''}" data-act="set-branch-kind" data-bkey="${esc(keyStr)}" data-kind="parallel">∥ 同時進行</button>
            </div>
            ${paths.length < maxPaths ? `<button type="button" class="step-mini-link" data-act="add-branch-path" data-bkey="${esc(keyStr)}">＋ 新增(${paths.length}/${maxPaths})</button>` : ''}
            <button type="button" class="step-mini-link is-danger" data-act="del-step-branch" data-bkey="${esc(keyStr)}">移除</button>
          </div>
        </div>
        ${presetBarHtml}
        <div class="branch-paths-list">${pathsHtml}</div>
      </div>`;
  }

  function stepBranchBlockHtml(step, idx, brNo) {
    if (!isBranchEnabled()) return '';
    if (!step.branch || !Array.isArray(step.branch.paths)) {
      return `
        <div class="step-branch-add-bar">
          <button type="button" class="step-mini-link branch-add-btn" data-act="add-step-branch" data-step-idx="${idx}">＋ 在此步驟後加入分支(依條件分流 / 同時進行，最多 ${F.features?.maxBranchPaths || 3} 條)</button>
        </div>`;
    }
    return renderBranchEditorBox(step.branch, idx, brNo);
  }

  function workflowToBeHtml() {
    const flat = flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch);
    const label = x => `步驟 ${x.code}(${esc(x.step.name || '待填寫')})`;
    const aiSteps = flat.filter(x => x.step.isAiAssisted && x.step.stage !== 'asis_only');
    const omittedSteps = flat.filter(x => x.step.stage === 'asis_only');
    const manualSteps = flat.filter(x => !x.step.isAiAssisted && x.step.stage !== 'asis_only');
    const pickSummary = (aiSteps.length || omittedSteps.length)
      ? `<div class="v3-manual-summary">${aiSteps.length ? `<b>AI 協助：</b>${aiSteps.map(label).join('、')}` : ''}${omittedSteps.length ? `${aiSteps.length ? '<br>' : ''}<b>AI 後省略：</b>${omittedSteps.map(label).join('、')}` : ''}${manualSteps.length ? `<br><b>維持現況做法：</b>${manualSteps.map(label).join('、')}` : ''}</div>`
      : `<div class="v3-ai-empty-hint">尚未有步驟選擇 AI 協助。請在上方區塊 2 的步驟卡中，選擇「要，請 AI 協助」或「AI 後省略」。</div>`;

    return `
      <div class="v4-sec3-guide-box">※ <strong>何時需要填寫？</strong>每次提案都會印入簡報總結頁，幫助評估單位快速了解「最後要交付什麼成品」(此欄為必填；資料來源與參考附件為選填；操作介面請於第 4 區「＋ 使用者操作介面（選填）」補充)。</div>
      ${pickSummary}
      <div class="workflow-tobe-overall" style="margin-top:10px">
        <div class="workflow-field-group" data-field="output" style="margin:0">
          <label class="lbl">希望 AI 最後交出什麼成果？<span class="req">*</span><span class="v3-dual-sub">(產出格式與內容)</span><span class="minimum-hint">(至少 6 字)</span></label>
          <textarea class="auto-grow-ta" rows="2" data-k="output" data-w="1" placeholder="例：自動產出標準欄位 Excel 文件與檢核異常報告">${esc(S.form.output || '')}</textarea>
        </div>
      </div>
    `;
  }

  function flowScopeNoticeHtml() {
    return `
      <details class="flow-scope-details">
        <summary>ℹ 流程圖支援範圍與複雜圖說明(點此展開)</summary>
        <div class="flow-scope-body">
          <div class="flow-scope-grid">
            <div class="flow-scope-col is-ok">
              <strong>✓ 系統可自動畫出</strong>
              <ul>
                <li>依序執行的多步驟(支援導入 AI 後<strong>新增</strong>或<strong>省略</strong>步驟)</li>
                <li>單層「◇ 依條件分流」或「∥ 同時進行」(含開頭多入口、支線直接結束)</li>
                <li>自動標註「痛點 1、2」編號與 To-Be 改善對應</li>
              </ul>
            </div>
            <div class="flow-scope-col is-limit">
              <strong>✕ 系統暫不支援(複雜圖形)</strong>
              <ul>
                <li>多層「判斷完再判斷」的巢狀分支</li>
                <li>往回繞的「退件重做」迴圈箭頭</li>
                <li>多條支線互相交叉合併、或旁支斜插進入的複雜架構</li>
              </ul>
            </div>
          </div>
          <div class="flow-scope-tip">
            <strong>💡 遇到複雜流程怎麼辦？</strong> 先在此填出主要流程骨架即可；<strong>下載提案簡報(PPTX)後，主頁流程圖皆為可編輯的 PowerPoint 原生方塊與箭頭，可直接在 PPT 裡拖曳微調</strong>。
          </div>
        </div>
      </details>`;
  }

  function fitWorkflowPreviewScale() {
    const wrap = $('#flowDiagramPreviewWrap');
    if (!wrap) return;
    const vp = wrap.querySelector('.v3-flow-fit-viewport');
    const canvas = wrap.querySelector('.v3-flow-fit-canvas');
    if (!vp || !canvas) return;
    canvas.style.transform = '';
    canvas.style.marginLeft = '';
    canvas.style.width = '';
    vp.style.height = '';
    const availW = vp.clientWidth;
    if (!availW) return;
    const natW = canvas.scrollWidth;
    const natH = canvas.scrollHeight;
    if (!natW || !natH) return;
    // v3.14.4：不再為了硬塞進單一螢幕高度而整張縮小(避免左右大片留白與字體過小)。
    // 永遠以 100% 滿寬清晰顯示；僅在極窄螢幕水平超出時才微幅配合寬度縮放，高度超出時自然提供直向捲動。
    if (natW > availW + 2) {
      const scaleW = Math.max(0.65, availW / natW);
      canvas.style.transform = `scale(${scaleW.toFixed(4)})`;
      canvas.style.transformOrigin = 'top left';
      canvas.style.width = `${natW}px`;
      vp.style.height = '';
    }
  }
  window.FAPGT_FIT_FLOW_PREVIEW = fitWorkflowPreviewScale;

  function openFlowFullscreenModal() {
    let modal = document.getElementById('flowFullscreenModal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'flowFullscreenModal';
      modal.className = 'flow-fs-modal';
      modal.setAttribute('role', 'dialog');
      modal.setAttribute('aria-modal', 'true');
      modal.setAttribute('aria-label', '流程圖完整檢視');
      modal.addEventListener('click', (e) => {
        if (e.target === modal || e.target.closest('[data-fs-close]')) {
          modal.hidden = true;
          return;
        }
        const editCard = e.target.closest('[data-flow-edit="1"]');
        if (editCard) {
          modal.hidden = true;
          openFlowStepEditor({
            stepIdx: Number(editCard.dataset.stepIdx),
            pathIdx: Number(editCard.dataset.pathIdx ?? -1),
            bStepIdx: Number(editCard.dataset.bstepIdx ?? -1)
          });
        }
      });
      document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape' && modal && !modal.hidden) modal.hidden = true;
      });
      document.body.appendChild(modal);
    }
    modal.innerHTML = `
      <div class="flow-fs-dialog">
        <div class="flow-fs-head">
          <div>
            <strong>流程圖完整檢視(100% 原始清晰度)</strong>
            <span class="diagram-sub" style="margin-left:8px">可逐字核對痛點、角色、系統與覆核說明｜點擊任一步驟卡可直接編輯</span>
          </div>
          <button type="button" class="btn btn-secondary btn-sm" data-fs-close="1">✕ 關閉</button>
        </div>
        <div class="flow-fs-body">
          ${flowScopeNoticeHtml()}
          ${renderWorkflowDiagramPreview({ detail: true })}
        </div>
      </div>`;
    modal.hidden = false;
  }
  window.FAPGT_OPEN_FLOW_FULLSCREEN = openFlowFullscreenModal;
  if (!window._fapgtFlowFsBound) {
    window._fapgtFlowFsBound = true;
    document.addEventListener('click', (e) => {
      if (e.target.closest('[data-act="open-flow-fullscreen"]')) {
        window.FAPGT_OPEN_FLOW_FULLSCREEN?.();
      }
    });
  }

  function updateWorkflowDiagramPreview() {
    const wrap = $('#flowDiagramPreviewWrap');
    if (!wrap) return;
    const header = $('.workflow-diagram-header', wrap);
    const strip = $('#wFlowScenarioStrip', wrap);
    const headerHtml = header ? header.outerHTML : '';
    const stripHtml = strip ? strip.outerHTML : '<div id="wFlowScenarioStrip" class="live-scenario-strip" hidden></div>';
    wrap.innerHTML = headerHtml + stripHtml + renderWorkflowDiagramPreview({ detail: false });
    if (typeof requestAnimationFrame === 'function') requestAnimationFrame(fitWorkflowPreviewScale);
    else fitWorkflowPreviewScale();
    const fsModal = document.getElementById('flowFullscreenModal');
    if (fsModal && !fsModal.hidden) openFlowFullscreenModal();
  }

  function renderWorkflowDiagramPreview(opts = {}) {
    const isDetail = Boolean(opts.detail);
    const steps = S.workflowSteps || [];
    const entryBranch = S.workflowEntryBranch || null;
    if (!steps.length && !entryBranch) {
      return `<div class="flow-preview-empty">請先在左側選擇流程步驟數，系統將立即繪製「開始 → 各步驟 → 結束」預覽圖。</div>`;
    }
    const mode = isDetail ? 'both' : (S._flowViewMode || 'both');
    const branchOn = isBranchEnabled();
    const outlineMap = computeWorkflowOutlineNumbers(steps, entryBranch, branchOn);
    const painMap = computeWorkflowPainMap(steps, entryBranch);

    const isFlowFirst = (S._wLayoutMode || 'flow') === 'flow';
    const selInsp = S._flowInspector || null;
    const isCardSelected = (attrsStr) => {
      if (!isFlowFirst || !selInsp || selInsp.type !== 'step') return false;
      const keyMatch = attrsStr.match(/data-owner-key="([^"]*)"/);
      const sMatch = attrsStr.match(/data-step-idx="([^"]*)"/);
      const pMatch = attrsStr.match(/data-path-idx="([^"]*)"/);
      const bMatch = attrsStr.match(/data-bstep-idx="([^"]*)"/);
      const ok = keyMatch ? keyMatch[1] : '';
      const si = sMatch ? Number(sMatch[1]) : -1;
      const pi = pMatch ? Number(pMatch[1]) : -1;
      const bi = bMatch ? Number(bMatch[1]) : -1;
      const selOk = String(selInsp.ownerKey ?? selInsp.stepIdx ?? '');
      return String(ok) === selOk && si === Number(selInsp.stepIdx) && pi === Number(selInsp.pathIdx ?? -1) && bi === Number(selInsp.bStepIdx ?? -1);
    };

    const isBirdView = !isDetail && isFlowFirst && (S._flowDensity === 'bird');
    const showRichCard = isDetail || (isFlowFirst && !isBirdView);

    const renderAsIsCard = (s, code, attrs, compact = false, delBtnHtml = '') => {
      const roles = (s.roles || []).join('、') || s.roleCustom || '';
      const hasRole = Boolean(roles);
      const stepTitle = (s.name || '').trim() || `步驟 ${code}(待填寫)`;
      const isPlaceholder = !(s.name || '').trim();
      const pNum = painMap.byStep.get(s) || 0;
      const omitTag = s.stage === 'asis_only' ? `<span class="flow-omit-tag">AI 後省略</span>` : '';
      const selectedCls = isCardSelected(attrs) ? 'is-selected' : '';
      const asIsReview = (s.asIsReview || '').trim();
      const actionTxt = (s.action || '').trim();
      const hasPainTxt = Boolean(s.pain && s.pain !== '無明顯痛點');

      if (!showRichCard) {
        const hoverTip = [
          `${code} ${stepTitle}`,
          hasRole ? `角色：${roles}` : '',
          s.system ? `系統：${s.system}` : '',
          s.frequency ? `頻率：${s.frequency}` : '',
          hasPainTxt ? `痛點${pNum ? ` ${pNum}` : ''}：${s.pain}` : '',
          asIsReview ? `現行覆核：${asIsReview}` : ''
        ].filter(Boolean).join('\n');
        const painTag = pNum ? `<span class="flow-skel-pain">● 痛點 ${pNum}</span>` : '';
        return `
          <div class="flow-step-box is-editable is-skel-card ${compact ? 'is-branch-card' : ''} ${isPlaceholder ? 'is-skeleton' : ''} ${selectedCls}" role="button" tabindex="0" title="${esc(hoverTip)}" ${attrs}>
            <div class="flow-step-top">
              <span class="flow-step-num">${esc(code)}</span>
              <span style="display:inline-flex;align-items:center;gap:4px">${omitTag}${painTag}${delBtnHtml}</span>
            </div>
            <div class="flow-step-name">${esc(stepTitle)}</div>
          </div>`;
      }

      const painBadge = pNum ? `<span class="flow-pain-badge">痛點 ${pNum}</span>` : '';
      const painHtml = hasPainTxt
        ? `<div class="flow-card-pain">${painBadge}${esc(s.pain)}</div>`
        : '';
      const metaParts = [
        hasRole ? `👤 ${esc(roles)}` : '',
        s.system ? `💻 ${esc(s.system)}` : '',
        s.frequency ? `⏱ ${esc(s.frequency)}` : ''
      ].filter(Boolean);
      const metaHtml = metaParts.length ? `<div class="flow-card-meta-line">${metaParts.join(' · ')}</div>` : '';
      // 方案 A：左右對稱單一多行主文字；相容舊草稿若同時有 name 與 action，自動智慧合併不重複顯示
      const mergedAsIsTitle = (actionTxt && actionTxt !== stepTitle)
        ? (actionTxt.startsWith(stepTitle) ? actionTxt : `${stepTitle}\n${actionTxt}`)
        : stepTitle;
      const reviewHtml = asIsReview
        ? `<div class="flow-step-manual-work is-asis-review"><strong>現行覆核：</strong>${esc(asIsReview)}</div>`
        : '';
      const topRight = isDetail
        ? `<span style="display:inline-flex;align-items:center;gap:4px">${omitTag}<span class="flow-step-edit-tag">編輯</span></span>`
        : `<span style="display:inline-flex;align-items:center;gap:4px">${omitTag}${pNum ? `<span class="flow-skel-pain">● 痛點 ${pNum}</span>` : ''}${delBtnHtml}</span>`;
      return `
        <div class="flow-step-box is-editable is-rich-card ${compact ? 'is-branch-card' : ''} ${isPlaceholder ? 'is-skeleton' : ''} ${selectedCls}" role="button" tabindex="0" title="點擊編輯此步驟" ${attrs}>
          <div class="flow-step-top">
            <span class="flow-step-num">${isDetail ? `步驟 ${esc(code)}` : esc(code)}</span>
            ${topRight}
          </div>
          <div class="flow-step-name">${esc(mergedAsIsTitle)}</div>
          ${metaHtml}
          ${painHtml}
          ${reviewHtml}
        </div>`;
    };

    const renderToBeCard = (s, code, attrs, compact = false, delBtnHtml = '') => {
      const isTobeOnly = s.stage === 'tobe_only';
      const isAi = !!s.isAiAssisted;
      const roles = (s.roles || []).join('、') || s.roleCustom || (isTobeOnly ? '系統／AI' : '');
      const aiPrimary = ((isAi || isTobeOnly) && (s.aiHelp || '').trim()) ? s.aiHelp.trim() : '';
      const stepTitle = aiPrimary || (s.name || '').trim() || `步驟 ${code}(待填寫)`;
      const isPlaceholder = !(s.name || '').trim() && !aiPrimary;
      const pNum = painMap.byStep.get(s) || 0;
      const badge = isTobeOnly
        ? (isAi
          ? '<span class="flow-step-ai-badge ai-new">AI 新增</span>'
          : '<span class="flow-step-ai-badge ai-new-manual">新增</span>')
        : (isAi
          ? '<span class="flow-step-ai-badge ai-yes">AI 協助</span>'
          : '<span class="flow-step-ai-badge ai-no">維持現況做法</span>');

      const selectedCls = isCardSelected(attrs) ? 'is-selected' : '';
      const manualTxt = (s.manualWork || '').trim();
      const asIsReview = (s.asIsReview || '').trim();

      if (!showRichCard) {
        const hoverTip = [
          `${code} ${stepTitle}`,
          (s.name && aiPrimary && s.name !== aiPrimary) ? `原步驟：${s.name}` : '',
          roles ? `角色：${roles}` : '',
          s.system ? `系統：${s.system}` : '',
          (isAi && pNum) ? `✓ 改善痛點 ${pNum}` : '',
          ((isAi || isTobeOnly) && manualTxt) ? `覆核：${manualTxt}` : ''
        ].filter(Boolean).join('\n');
        const solveMini = (isAi && pNum) ? `<div class="flow-skel-solve">✓ 改善痛點 ${pNum}</div>` : '';
        return `
          <div class="flow-step-box is-editable is-skel-card ${compact ? 'is-branch-card' : ''} ${isAi ? 'tobe-ai' : ''} ${(isTobeOnly && isAi) ? 'tobe-new' : ''} ${isPlaceholder ? 'is-skeleton' : ''} ${selectedCls}" role="button" tabindex="0" title="${esc(hoverTip)}" ${attrs}>
            <div class="flow-step-top">
              <span class="flow-step-num">${esc(code)}</span>
              <span style="display:inline-flex;align-items:center;gap:4px">${badge}${delBtnHtml}</span>
            </div>
            <div class="flow-step-name">${esc(stepTitle)}</div>
            ${solveMini}
          </div>`;
      }

      const metaParts = [
        roles ? `👤 ${esc(roles)}` : '',
        s.system ? `💻 ${esc(s.system)}` : ''
      ].filter(Boolean);
      const metaHtml = metaParts.length ? `<div class="flow-card-meta-line">${metaParts.join(' · ')}</div>` : '';
      const solveHtml = (isAi && pNum)
        ? `<div class="flow-solve-badge">✓ 改善痛點 ${pNum}</div>`
        : '';
      const reviewDisplay = (isAi || isTobeOnly)
        ? ((manualTxt && manualTxt !== '無須人工') ? `<strong>人員覆核：</strong>${esc(manualTxt)}` : '')
        : (asIsReview ? `<strong>人員覆核：</strong>${esc(asIsReview)}` : '');
      const manualHtml = reviewDisplay
        ? `<div class="flow-step-manual-work">${reviewDisplay}</div>`
        : '';
      const topRight = isDetail
        ? badge
        : `<span style="display:inline-flex;align-items:center;gap:4px">${badge}${delBtnHtml}</span>`;
      return `
        <div class="flow-step-box is-editable is-rich-card ${compact ? 'is-branch-card' : ''} ${isAi ? 'tobe-ai' : ''} ${(isTobeOnly && isAi) ? 'tobe-new' : ''} ${isPlaceholder ? 'is-skeleton' : ''} ${selectedCls}" role="button" tabindex="0" title="點擊編輯此步驟" ${attrs}>
          <div class="flow-step-top">
            <span class="flow-step-num">${isDetail ? `步驟 ${esc(code)}` : esc(code)}</span>
            ${topRight}
          </div>
          <div class="flow-step-name">${esc(stepTitle)}</div>
          ${metaHtml}
          ${solveHtml}
          ${manualHtml}
        </div>`;
    };

    const maxBranchPaths = F.features?.maxBranchPaths || 3;
    const renderInsertSlot = ({ scope = 'main', insertIdx, branchOwnerKey = '', bInsertOwner = '', bInsertPath = -1, canBranch = false, colKind = 'asis', mini = false }) => {
      if (isDetail) return `<div class="flow-down-arrow ${mini ? 'is-mini' : ''}">↓</div>`;
      return `
        <div class="flow-insert-slot ${mini ? 'is-mini-slot' : ''}">
          <span class="flow-insert-arrow" aria-hidden="true">↓</span>
          <button type="button" class="flow-insert-btn ${mini ? 'is-mini-btn' : ''}" data-flow-insert-trigger="1"
            data-insert-scope="${scope}"
            data-insert-idx="${insertIdx}"
            data-branch-owner-key="${esc(String(branchOwnerKey))}"
            data-b-insert-owner="${esc(String(bInsertOwner))}"
            data-b-insert-path="${bInsertPath}"
            data-can-branch="${canBranch ? '1' : '0'}"
            data-col-kind="${colKind}"
            title="${canBranch ? '在此處新增步驟或分支' : '在此處插入步驟'}" aria-label="在此處新增步驟或分支">＋</button>
        </div>`;
    };

    const renderBranchDiagram = (br, ownerKey, kind, brNo, depth = 1) => {
      const keyStr = String(ownerKey);
      const isParallel = br.kind === 'parallel';
      const isEntry = keyStr === '-1';
      const baseNo = brNo || (isEntry ? '2.1' : `2.${Number(keyStr) + 2}`);
      const cond = (br.condition || '').trim() || (isParallel ? (isEntry ? '不同入口同時進行' : '同時進行') : '依條件分流');
      const paths = br.paths || [];
      const anyVisibleInKind = paths.some(p => (p.steps || []).some(bs => kind === 'asis' ? bs.stage !== 'tobe_only' : bs.stage !== 'asis_only'));
      if (!anyVisibleInKind && kind === 'asis') return '';
      const compact = (mode === 'both');
      const colsHtml = paths.map((p, pi) => {
        const letter = String.fromCharCode(65 + pi);
        const trackCode = `${baseNo}(${letter})`;
        const rawLabel = (p.label || '').trim();
        const fallbackLabel = isParallel ? (isEntry ? `入口 ${letter}(待填)` : `項目 ${letter}(待填)`) : `情境 ${letter}(待填)`;
        const pLabel = rawLabel || fallbackLabel;
        const allTrackSteps = Array.isArray(p.steps) ? p.steps : [];
        const firstStepName = (allTrackSteps[0]?.name || '').trim();
        const firstStepAiHelp = (allTrackSteps[0]?.aiHelp || '').trim();
        // v5.0.12：若舊草稿或使用者把作業內容寫在軌道名稱、而底下只有 1 張空白步驟卡，直接將內容顯示在步驟卡內並隱藏多餘軌道標題
        const promoteLabelToStep = Boolean(rawLabel && allTrackSteps.length === 1 && !firstStepName && !firstStepAiHelp && !p.skipPath);
        let subSeq = 0;
        const trackPieces = [];
        let visCount = 0;
        allTrackSteps.forEach((bs, origIdx) => {
          subSeq += 1;
          const bCode = `${trackCode}.${subSeq}`;
          const hasSubBr = Boolean(depth < 2 && bs.branch && Array.isArray(bs.branch.paths) && bs.branch.paths.length);
          const subBrNo = hasSubBr ? `${trackCode}.${++subSeq}` : '';
          const visible = kind === 'asis' ? bs.stage !== 'tobe_only' : bs.stage !== 'asis_only';
          if (visible) {
            visCount += 1;
            const bAttrs = `data-flow-edit="1" data-owner-key="${esc(keyStr)}" data-step-idx="${isEntry ? -1 : Number(keyStr.split(':')[0])}" data-path-idx="${pi}" data-bstep-idx="${origIdx}" data-flow-code="${esc(bCode)}"`;
            const bDelBtn = (!isDetail && allTrackSteps.length > 1)
              ? `<button type="button" class="flow-card-del-btn" data-flow-del-step="1" data-owner-key="${esc(keyStr)}" data-step-idx="${isEntry ? -1 : Number(keyStr.split(':')[0])}" data-path-idx="${pi}" data-bstep-idx="${origIdx}" title="移除步驟 ${esc(bCode)}" aria-label="移除步驟 ${esc(bCode)}">✕</button>`
              : '';
            const renderStepObj = (promoteLabelToStep && origIdx === 0) ? Object.assign({}, bs, { name: rawLabel }) : bs;
            trackPieces.push(kind === 'asis' ? renderAsIsCard(renderStepObj, bCode, bAttrs, compact, bDelBtn) : renderToBeCard(renderStepObj, bCode, bAttrs, compact, bDelBtn));
            const subOwnerKey = `${keyStr}:${pi}:${origIdx}`;
            trackPieces.push(renderInsertSlot({
              scope: 'branch',
              insertIdx: origIdx + 1,
              branchOwnerKey: subOwnerKey,
              bInsertOwner: keyStr,
              bInsertPath: pi,
              canBranch: depth < 2 && !hasSubBr,
              colKind: kind,
              mini: true
            }));
          }
          if (hasSubBr) {
            const subOwnerKey = `${keyStr}:${pi}:${origIdx}`;
            const subHtml = renderBranchDiagram(bs.branch, subOwnerKey, kind, subBrNo, depth + 1);
            if (subHtml) trackPieces.push(subHtml);
          }
        });
        const emptyMsg = kind === 'asis' ? '(現行無此步)' : '(AI 後省略)';
        const bodyHtml = visCount
          ? trackPieces.join('')
          : `<div class="flow-branch-omitted-note">${emptyMsg}</div>${renderInsertSlot({ scope: 'branch', insertIdx: allTrackSteps.length, bInsertOwner: keyStr, bInsertPath: pi, canBranch: false, colKind: kind, mini: true })}`;
        const endHtml = p.endsFlow ? '<div class="flow-mini-finish">完成</div>' : '';
        const delPathBtn = (!isDetail && paths.length > 2)
          ? `<button type="button" class="flow-branch-path-del" data-flow-del-bpath="1" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" title="移除此支線軌道" aria-label="移除此支線軌道">✕</button>`
          : '';
        const hideTrackLbl = !rawLabel || promoteLabelToStep || (firstStepName && rawLabel === firstStepName);
        const lblHtml = hideTrackLbl
          ? (delPathBtn ? `<div class="flow-branch-label ${isParallel ? 'is-parallel' : ''} is-minimal-lbl"><span>${esc(trackCode)}</span>${delPathBtn}</div>` : '')
          : `<div class="flow-branch-label ${isParallel ? 'is-parallel' : ''} ${!isDetail ? 'is-clickable-lbl' : ''}" ${!isDetail ? `role="button" tabindex="0" data-flow-focus-label="${esc(keyStr)}|${pi}" title="點擊編輯此軌道名稱"` : ''}><span>${esc(trackCode)} ${esc(pLabel)}</span>${delPathBtn}</div>`;
        const colCls = `flow-branch-col ${p.endsFlow ? 'is-ended-col' : 'is-merge-col'}`;
        if (p.skipPath) {
          const restoreBtn = !isDetail
            ? `<button type="button" class="flow-skip-quick-btn is-restore" data-flow-toggle-skip="0" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" title="點擊在此軌道補加步驟">＋ 補加步驟</button>`
            : '';
          return `
            <div class="${colCls}">
              ${lblHtml}
              <div class="flow-align-spacer is-branch-skip" title="此軌道無須額外步驟，直接略過接下一步／完成">
                <div class="flow-align-pass-line"></div>
                ${restoreBtn}
              </div>
              ${endHtml}
            </div>`;
        }
        const isSingleBlankStep = !isDetail && allTrackSteps.length === 1 && !(allTrackSteps[0]?.name || '').trim() && !(allTrackSteps[0]?.aiHelp || '').trim();
        const quickSkipBtn = isSingleBlankStep
          ? `<button type="button" class="flow-skip-quick-btn" data-flow-toggle-skip="1" data-bkey="${esc(keyStr)}" data-path-idx="${pi}" title="若此軌道不需要任何步驟，點此改為直接略過貫穿線">↪ 改為直接略過</button>`
          : '';
        return `
          <div class="${colCls}">
            ${lblHtml}
            ${bodyHtml}
            ${quickSkipBtn}
            ${endHtml}
          </div>`;
      }).join('');

      const addPathBtn = (!isDetail && paths.length < maxBranchPaths)
        ? `<button type="button" class="flow-branch-path-add" data-flow-add-bpath="1" data-bkey="${esc(keyStr)}" title="新增一條分支(最多 ${maxBranchPaths} 條)">＋</button>`
        : '';
      const delBranchBtn = !isDetail
        ? `<button type="button" class="flow-branch-del-btn" data-flow-del-branch="1" data-bkey="${esc(keyStr)}" title="${depth >= 2 ? '移除此子分支' : '移除整個分支'}" aria-label="${depth >= 2 ? '移除此子分支' : '移除整個分支'}">✕</button>`
        : '';
      const allEnded = paths.length > 0 && paths.every(p => p.endsFlow);
      const afterSlot = allEnded
        ? ''
        : (depth >= 2
            ? ''
            : renderInsertSlot({ scope: 'main', insertIdx: isEntry ? 0 : Number(keyStr) + 1, branchOwnerKey: '', canBranch: false, colKind: kind }));
      const isBrSelected = isFlowFirst && selInsp && selInsp.type === 'branch' && String(selInsp.branchKey) === keyStr;
      return `
        <div class="flow-branch-diagram ${isParallel ? 'is-parallel' : ''} ${compact ? 'is-compact' : ''} ${depth >= 2 ? 'is-depth-2' : ''}">
          <div class="flow-branch-diamond ${isParallel ? 'is-parallel' : ''} ${isBrSelected ? 'is-selected' : ''}">
            <span class="flow-branch-diamond-txt ${!isDetail ? 'is-clickable-diamond' : ''}" ${!isDetail ? `role="button" tabindex="0" data-flow-edit-branch="${esc(keyStr)}" title="點擊編輯分支條件與軌道"` : ''}>${esc(baseNo)} ${isParallel ? '∥ ' : '◇ '}${esc(cond)}</span>
            ${addPathBtn}${delBranchBtn}
          </div>
          <div class="flow-branch-cols cols-${paths.length} has-fork ${allEnded ? '' : 'has-merge'} ${isParallel ? 'is-parallel' : ''}">${colsHtml}</div>
        </div>
        ${afterSlot}
      `;
    };

    const buildColItems = (kind) => {
      const hasEntryBr = Boolean(branchOn && entryBranch && Array.isArray(entryBranch.paths) && entryBranch.paths.length);
      const items = [
        '<div class="flow-start-pill">開始</div>',
        renderInsertSlot({ scope: 'main', insertIdx: 0, branchOwnerKey: '-1', canBranch: branchOn && !hasEntryBr, colKind: kind })
      ];
      const entryAllEnded = Boolean(hasEntryBr && entryBranch.paths.every(p => p.endsFlow));
      const omittedPains = [];
      const collectBranchOmittedPains = (br) => {
        if (kind !== 'tobe' || !branchOn || !br || !Array.isArray(br.paths)) return;
        br.paths.forEach(p => (p.steps || []).forEach(bs => {
          if (bs.stage === 'asis_only') {
            const pn = painMap.byStep.get(bs);
            if (pn && !omittedPains.includes(`痛點 ${pn}`)) omittedPains.push(`痛點 ${pn}`);
          }
          if (bs.branch && Array.isArray(bs.branch.paths)) collectBranchOmittedPains(bs.branch);
        }));
      };
      if (hasEntryBr) {
        collectBranchOmittedPains(entryBranch);
        const brHtml = renderBranchDiagram(entryBranch, '-1', kind, outlineMap.entryBranchNo, 1);
        if (brHtml) items.push(brHtml);
      }
      const activeMain = entryAllEnded
        ? steps.filter(s => [s.name, s.action, s.pain, s.aiHelp].some(v => String(v || '').trim()))
        : steps;
      let lastEndedAll = entryAllEnded && activeMain.length === 0;
      activeMain.forEach((s) => {
        const idx = steps.indexOf(s);
        const stepCode = outlineMap.stepNos[idx] || `2.${idx + 1}`;
        const brNo = outlineMap.stepBranchNos[idx];
        const hasStepBr = Boolean(branchOn && s.branch && Array.isArray(s.branch.paths) && s.branch.paths.length);
        if (kind === 'asis' && s.stage === 'tobe_only') {
          if (hasStepBr) {
            const brHtml = renderBranchDiagram(s.branch, String(idx), kind, brNo, 1);
            if (brHtml) { items.push(brHtml); lastEndedAll = s.branch.paths.every(p => p.endsFlow); }
          }
          return;
        }
        if (kind === 'tobe' && s.stage === 'asis_only') {
          const pn = painMap.byStep.get(s);
          if (pn && !omittedPains.includes(`痛點 ${pn}`)) omittedPains.push(`痛點 ${pn}`);
          if (hasStepBr) {
            collectBranchOmittedPains(s.branch);
            items.push(renderBranchDiagram(s.branch, String(idx), kind, brNo, 1));
            lastEndedAll = s.branch.paths.every(p => p.endsFlow);
          }
          return;
        }
        const attrs = `data-flow-edit="1" data-owner-key="${idx}" data-step-idx="${idx}" data-path-idx="-1" data-bstep-idx="-1" data-flow-code="${esc(stepCode)}"`;
        const mainDelBtn = (!isDetail && steps.length > 1)
          ? `<button type="button" class="flow-card-del-btn" data-flow-del-step="1" data-owner-key="${idx}" data-step-idx="${idx}" data-path-idx="-1" data-bstep-idx="-1" title="移除步驟 ${esc(stepCode)}" aria-label="移除步驟 ${esc(stepCode)}">✕</button>`
          : '';
        items.push(kind === 'asis' ? renderAsIsCard(s, stepCode, attrs, false, mainDelBtn) : renderToBeCard(s, stepCode, attrs, false, mainDelBtn));
        items.push(renderInsertSlot({ scope: 'main', insertIdx: idx + 1, branchOwnerKey: String(idx), canBranch: branchOn && !hasStepBr, colKind: kind }));
        lastEndedAll = false;

        if (hasStepBr) {
          collectBranchOmittedPains(s.branch);
          const brHtml = renderBranchDiagram(s.branch, String(idx), kind, brNo, 1);
          if (brHtml) { items.push(brHtml); lastEndedAll = s.branch.paths.every(p => p.endsFlow); }
        }
      });
      if (kind === 'tobe' && omittedPains.length) {
        items.push(`<div class="flow-omitted-pain-summary">✓ 已省略原${omittedPains.join('、')}</div>`);
      }
      if (!lastEndedAll) {
        items.push('<div class="flow-finish-pill">結束</div>');
      }
      return items.join('');
    };

    const buildAlignedBothGrid = () => {
      const hasEntryBr = Boolean(branchOn && entryBranch && Array.isArray(entryBranch.paths) && entryBranch.paths.length);
      const entryAllEnded = Boolean(hasEntryBr && entryBranch.paths.every(p => p.endsFlow));
      const rows = [];

      rows.push(`
        <div class="flow-align-row is-header-row">
          <div class="flow-align-cell"><div class="flow-col-header asis-header">現行流程(As-Is)</div></div>
          <div class="flow-align-cell"><div class="flow-col-header tobe-header">AI 介入後(To-Be)</div></div>
        </div>`);

      rows.push(`
        <div class="flow-align-row is-pill-row">
          <div class="flow-align-cell">
            <div class="flow-start-pill">開始</div>
            ${renderInsertSlot({ scope: 'main', insertIdx: 0, branchOwnerKey: '-1', canBranch: branchOn && !hasEntryBr, colKind: 'asis' })}
          </div>
          <div class="flow-align-cell">
            <div class="flow-start-pill">開始</div>
            ${renderInsertSlot({ scope: 'main', insertIdx: 0, branchOwnerKey: '-1', canBranch: branchOn && !hasEntryBr, colKind: 'tobe' })}
          </div>
        </div>`);

      if (hasEntryBr) {
        const leftBr = renderBranchDiagram(entryBranch, '-1', 'asis', outlineMap.entryBranchNo, 1);
        const rightBr = renderBranchDiagram(entryBranch, '-1', 'tobe', outlineMap.entryBranchNo, 1);
        rows.push(`
          <div class="flow-align-row is-branch-row">
            <div class="flow-align-cell">${leftBr || '<div class="flow-align-pass-line"></div>'}</div>
            <div class="flow-align-cell">${rightBr || '<div class="flow-align-pass-line"></div>'}</div>
          </div>`);
      }

      const activeMain = entryAllEnded
        ? steps.filter(s => [s.name, s.action, s.pain, s.aiHelp].some(v => String(v || '').trim()))
        : steps;
      let lastEndedAll = entryAllEnded && activeMain.length === 0;

      activeMain.forEach((s) => {
        const idx = steps.indexOf(s);
        const stepCode = outlineMap.stepNos[idx] || `2.${idx + 1}`;
        const brNo = outlineMap.stepBranchNos[idx];
        const hasStepBr = Boolean(branchOn && s.branch && Array.isArray(s.branch.paths) && s.branch.paths.length);
        const attrs = `data-flow-edit="1" data-owner-key="${idx}" data-step-idx="${idx}" data-path-idx="-1" data-bstep-idx="-1" data-flow-code="${esc(stepCode)}"`;
        const mainDelBtn = (!isDetail && steps.length > 1)
          ? `<button type="button" class="flow-card-del-btn" data-flow-del-step="1" data-owner-key="${idx}" data-step-idx="${idx}" data-path-idx="-1" data-bstep-idx="-1" title="移除步驟 ${esc(stepCode)}" aria-label="移除步驟 ${esc(stepCode)}">✕</button>`
          : '';
        const pNum = painMap.byStep.get(s) || 0;
        const slotAsis = renderInsertSlot({ scope: 'main', insertIdx: idx + 1, branchOwnerKey: String(idx), canBranch: branchOn && !hasStepBr, colKind: 'asis' });
        const slotTobe = renderInsertSlot({ scope: 'main', insertIdx: idx + 1, branchOwnerKey: String(idx), canBranch: branchOn && !hasStepBr, colKind: 'tobe' });

        let leftCardHtml = '';
        let rightCardHtml = '';

        if (s.stage === 'tobe_only') {
          leftCardHtml = `
            <div class="flow-align-spacer" title="此步驟為 AI 導入後新增，現行流程無此步驟">
              <div class="flow-align-pass-line"></div>
            </div>`;
          rightCardHtml = renderToBeCard(s, stepCode, attrs, false, mainDelBtn);
        } else if (s.stage === 'asis_only') {
          leftCardHtml = renderAsIsCard(s, stepCode, attrs, false, mainDelBtn);
          rightCardHtml = `
            <div class="flow-align-spacer" title="步驟 ${esc(stepCode)} 導入 AI 後已省略／整併">
              <div class="flow-align-pass-line"></div>
            </div>`;
        } else {
          leftCardHtml = renderAsIsCard(s, stepCode, attrs, false, mainDelBtn);
          rightCardHtml = renderToBeCard(s, stepCode, attrs, false, mainDelBtn);
        }

        rows.push(`
          <div class="flow-align-row">
            <div class="flow-align-cell">${leftCardHtml}${slotAsis}</div>
            <div class="flow-align-cell">${rightCardHtml}${slotTobe}</div>
          </div>`);
        lastEndedAll = false;

        if (hasStepBr) {
          const leftBr = renderBranchDiagram(s.branch, String(idx), 'asis', brNo, 1);
          const rightBr = renderBranchDiagram(s.branch, String(idx), 'tobe', brNo, 1);
          rows.push(`
            <div class="flow-align-row is-branch-row">
              <div class="flow-align-cell">${leftBr || '<div class="flow-align-pass-line"></div>'}</div>
              <div class="flow-align-cell">${rightBr || '<div class="flow-align-pass-line"></div>'}</div>
            </div>`);
          lastEndedAll = s.branch.paths.every(p => p.endsFlow);
        }
      });

      if (!lastEndedAll) {
        rows.push(`
          <div class="flow-align-row is-pill-row">
            <div class="flow-align-cell"><div class="flow-finish-pill">結束</div></div>
            <div class="flow-align-cell"><div class="flow-finish-pill">結束</div></div>
          </div>`);
      }

      return `<div class="flow-wysiwyg-grid mode-both is-row-aligned">${rows.join('')}</div>`;
    };

    const gridHtml = mode === 'both'
      ? buildAlignedBothGrid()
      : `
      <div class="flow-wysiwyg-grid mode-${mode}">
        ${mode !== 'tobe' ? `<div class="flow-wysiwyg-col">
          <div class="flow-col-header asis-header">現行流程(As-Is)</div>
          ${buildColItems('asis')}
        </div>` : ''}
        ${mode !== 'asis' ? `<div class="flow-wysiwyg-col">
          <div class="flow-col-header tobe-header">AI 介入後(To-Be)</div>
          ${buildColItems('tobe')}
        </div>` : ''}
      </div>`;

    if (isDetail) {
      return gridHtml;
    }

    return `
      <div class="v3-flow-fit-viewport">
        <div class="v3-flow-fit-canvas">
          ${gridHtml}
        </div>
      </div>
      <div class="flow-preview-footer-actions">
        <button type="button" class="btn btn-secondary btn-sm" data-act="add-workflow-step">＋ 新增現行步驟</button>
        <button type="button" class="btn btn-secondary btn-sm is-tobe-add-btn" data-act="add-tobe-step">＋ AI 後新增步驟</button>
      </div>
    `;
  }

  function openFlowStepEditor({ ownerKey, stepIdx, pathIdx = -1, bStepIdx = -1, displayCode = '' }) {
    const keyRef = (ownerKey !== undefined && ownerKey !== null && ownerKey !== '') ? ownerKey : stepIdx;
    const isEntry = String(keyRef) === '-1';
    const isBranch = pathIdx >= 0 && bStepIdx >= 0;
    const targetStep = isBranch
      ? getBranchOwner(keyRef)?.paths?.[pathIdx]?.steps?.[bStepIdx]
      : S.workflowSteps?.[stepIdx];
    if (!targetStep) return;

    const code = displayCode || (isBranch
      ? (isEntry ? `入口${String.fromCharCode(65 + pathIdx)}${bStepIdx + 1}` : `${stepIdx + 1}-${String.fromCharCode(65 + pathIdx)}${bStepIdx + 1}`)
      : String(stepIdx + 1));
    const existingRoles = (S.users || []).map(u => (u.role || '').trim()).filter(Boolean);
    const curRoles = Array.isArray(targetStep.roles) ? targetStep.roles : [];
    const curStage = targetStep.stage || 'both';

    const overlay = document.createElement('div');
    overlay.className = 'confirm-overlay';
    overlay.innerHTML = `
      <div class="confirm-modal flow-editor-modal">
        <div class="flow-editor-head">
          <h3>編輯步驟 ${esc(code)}${isBranch ? '(支線步驟)' : ''}</h3>
          <button type="button" class="btn-icon" id="feClose" aria-label="關閉">✕</button>
        </div>
        <p class="flow-editor-sub">在此修改將即時回寫左側流程圖與提案簡報。</p>
        <div class="flow-editor-body">
          <div class="field">
            <label class="lbl">步驟名稱</label>
            <input type="text" id="feName" value="${esc(targetStep.name || '')}" placeholder="例：收件與資料整理">
          </div>
          <div class="field">
            <label class="lbl">誰來做？(勾選既有角色，或下方補充新角色)</label>
            ${existingRoles.length ? `<div class="fe-role-pills">${existingRoles.map(r => `
              <label class="fe-role-chip"><input type="checkbox" name="feRoles" value="${esc(r)}" ${curRoles.includes(r) ? 'checked' : ''}> <span>${esc(r)}</span></label>
            `).join('')}</div>` : ''}
            <input type="text" id="feRoleCustom" value="${esc(targetStep.roleCustom || '')}" placeholder="補充其他角色(輸入新角色名稱將同步新增至區塊 1)" style="margin-top:6px">
          </div>
          <div class="workflow-grid-2">
            <div class="field">
              <label class="lbl">使用系統</label>
              <input type="text" id="feSystem" value="${esc(targetStep.system || '')}" placeholder="例：徵審系統">
            </div>
            <div class="field">
              <label class="lbl">發生頻率</label>
              <input type="text" id="feFreq" value="${esc(targetStep.frequency || '')}" placeholder="例：每日約 20 件">
            </div>
          </div>
          <div class="field">
            <label class="lbl">目前怎麼做？</label>
            <textarea id="feAction" rows="2" placeholder="簡述作業內容">${esc(targetStep.action || '')}</textarea>
          </div>
          <div class="field">
            <label class="lbl">遇到什麼困難／痛點？<span class="opt-tag">選填</span></label>
            <textarea id="fePain" rows="2" placeholder="例：人工逐頁翻找耗時">${esc(targetStep.pain || '')}</textarea>
          </div>
          <div class="field">
            <label class="lbl">現行人員覆核／把關(As-Is)<span class="opt-tag">選填</span></label>
            <textarea id="feAsIsReview" rows="2" placeholder="例：由主管覆核無誤後才公告">${esc(targetStep.asIsReview || '')}</textarea>
          </div>
          <div class="field">
            <label class="lbl">導入 AI 後的變化</label>
            <div class="v5-seg-group v5-seg-grid-4" id="feStageModeGroup" role="radiogroup" aria-label="導入 AI 後的變化">
              <label class="v5-seg-opt ${(curStage === 'both' && targetStep.isAiAssisted) ? 'is-active' : ''}">
                <input type="radio" name="feStageMode" value="ai" ${(curStage === 'both' && targetStep.isAiAssisted) ? 'checked' : ''}>
                <span>要，請 AI 協助</span>
              </label>
              <label class="v5-seg-opt ${(curStage === 'both' && !targetStep.isAiAssisted) ? 'is-active' : ''}">
                <input type="radio" name="feStageMode" value="manual" ${(curStage === 'both' && !targetStep.isAiAssisted) ? 'checked' : ''}>
                <span>維持現況做法</span>
              </label>
              <label class="v5-seg-opt ${curStage === 'asis_only' ? 'is-active' : ''}">
                <input type="radio" name="feStageMode" value="asis_only" ${curStage === 'asis_only' ? 'checked' : ''}>
                <span>AI 後省略</span>
              </label>
              <label class="v5-seg-opt ${curStage === 'tobe_only' ? 'is-active' : ''}">
                <input type="radio" name="feStageMode" value="tobe_only" ${curStage === 'tobe_only' ? 'checked' : ''}>
                <span>AI 後新增</span>
              </label>
            </div>
          </div>
          <div id="feAiFields" class="workflow-grid-2" ${(targetStep.isAiAssisted || curStage === 'tobe_only') && curStage !== 'asis_only' ? '' : 'hidden'}>
            <div class="field">
              <label class="lbl">希望 AI 如何協助／新增作業內容</label>
              <textarea id="feAiHelp" rows="2" placeholder="例：列出兩份表單的差異、標示原文位置，產出核對清單">${esc(targetStep.aiHelp || '')}</textarea>
            </div>
            <div class="field">
              <label class="lbl">人員覆核作業</label>
              <textarea id="feManual" rows="2" placeholder="例：由經辦確認差異與原文位置無誤後送出">${esc(targetStep.manualWork || '')}</textarea>
            </div>
          </div>
        </div>
        <div class="confirm-modal-actions" style="margin-top:14px">
          <button type="button" class="btn btn-secondary" id="feCancel">取消</button>
          <button type="button" class="btn btn-primary" id="feSave">儲存並同步回左側</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);

    const close = () => overlay.remove();
    overlay.querySelector('#feClose').onclick = close;
    overlay.querySelector('#feCancel').onclick = close;
    overlay.addEventListener('click', (e) => { if (e.target === overlay) close(); });
    const aiWrap = overlay.querySelector('#feAiFields');
    const getStageVal = () => overlay.querySelector('input[name="feStageMode"]:checked')?.value || 'manual';
    overlay.querySelectorAll('input[name="feStageMode"]').forEach(r => {
      r.addEventListener('change', () => {
        overlay.querySelectorAll('#feStageModeGroup .v5-seg-opt').forEach(lbl => {
          const inp = lbl.querySelector('input');
          lbl.classList.toggle('is-active', Boolean(inp && inp.checked));
        });
        const mv = getStageVal();
        aiWrap.hidden = (mv === 'manual' || mv === 'asis_only');
      });
    });

    overlay.querySelector('#feSave').onclick = () => {
      targetStep.name = overlay.querySelector('#feName').value.trim();
      const pickedRoles = Array.from(overlay.querySelectorAll('input[name="feRoles"]:checked')).map(el => el.value);
      const customRole = overlay.querySelector('#feRoleCustom').value.trim();
      targetStep.roles = pickedRoles;
      targetStep.roleCustom = customRole;
      if (customRole && !(S.users || []).some(u => (u.role || '').trim() === customRole)) {
        const emptyUser = (S.users || []).find(u => !(u.role || '').trim() && !(u.unit || '').trim());
        if (emptyUser) {
          emptyUser.role = customRole;
        } else {
          S.users.push(Object.assign(blankUser(), { role: customRole }));
        }
        if (!targetStep.roles.includes(customRole)) targetStep.roles.push(customRole);
        targetStep.roleCustom = '';
      }
      targetStep.system = overlay.querySelector('#feSystem').value.trim();
      targetStep.frequency = overlay.querySelector('#feFreq').value.trim();
      targetStep.action = overlay.querySelector('#feAction').value.trim();
      targetStep.pain = overlay.querySelector('#fePain').value.trim();
      const feRevEl = overlay.querySelector('#feAsIsReview');
      if (feRevEl) targetStep.asIsReview = feRevEl.value.trim();
      const mv = getStageVal();
      if (mv === 'asis_only') {
        targetStep.stage = 'asis_only';
        targetStep.isAiAssisted = false;
      } else if (mv === 'tobe_only') {
        targetStep.stage = 'tobe_only';
        targetStep.isAiAssisted = true;
      } else {
        targetStep.stage = 'both';
        targetStep.isAiAssisted = (mv === 'ai');
      }
      if (!aiWrap.hidden) {
        targetStep.aiHelp = overlay.querySelector('#feAiHelp').value.trim();
        targetStep.manualWork = overlay.querySelector('#feManual').value.trim();
      }
      syncWorkflowToState();
      save();
      close();
      render();
      toast(`已更新步驟 ${code} 並同步至左側表單`);
    };
  }

  function promptBenefitImportMode(callback) {
    const overlay = document.createElement('div');
    overlay.className = 'confirm-overlay';
    overlay.innerHTML = `
      <div class="confirm-modal">
        <h3>一鍵由改善步驟帶入效益試算</h3>
        <p>目前效益評估表中已有填寫的資料，請問您希望如何處理？</p>
        <div class="confirm-modal-actions">
          <button type="button" class="btn btn-primary" id="btnImportAppend">＋ 附加新增(保留原有資料)</button>
          <button type="button" class="btn btn-secondary" id="btnImportReplace">↻ 取代現有內容</button>
          <button type="button" class="btn btn-secondary" id="btnImportCancel">取消</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    overlay.querySelector('#btnImportAppend').onclick = () => { overlay.remove(); callback('append'); };
    overlay.querySelector('#btnImportReplace').onclick = () => { overlay.remove(); callback('replace'); };
    overlay.querySelector('#btnImportCancel').onclick = () => { overlay.remove(); callback('cancel'); };
  }

  function promptPickItemsToDelete(title, desc, items, removeCount, onConfirm) {
    const overlay = document.createElement('div');
    overlay.className = 'confirm-overlay';
    const defaultStart = items.length - removeCount;
    const listHtml = items.map((item, idx) => {
      const checked = idx >= defaultStart ? 'checked' : '';
      return `<label class="v3-del-picker-item ${checked ? 'is-checked' : ''}">
        <input type="checkbox" value="${idx}" ${checked}>
        <span class="v3-del-picker-label"><strong>${esc(item.label)}</strong>${item.sub ? `<small>${esc(item.sub)}</small>` : ''}</span>
      </label>`;
    }).join('');
    overlay.innerHTML = `
      <div class="confirm-modal" style="max-width:460px;width:92vw">
        <h3 style="margin:0 0 6px">${esc(title)}</h3>
        <p style="margin:0 0 12px;font-size:13.5px;color:#475569">${esc(desc)}</p>
        <div class="v3-del-picker-list">${listHtml}</div>
        <div class="v3-del-picker-status" id="v3DelStatus">已勾選 ${removeCount}／${removeCount} 項</div>
        <div class="confirm-modal-actions" style="margin-top:14px">
          <button type="button" class="btn btn-secondary" id="btnDelPickCancel">取消</button>
          <button type="button" class="btn btn-danger" id="btnDelPickConfirm">確定刪除所選項目</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const checkboxes = Array.from(overlay.querySelectorAll('input[type="checkbox"]'));
    const statusEl = overlay.querySelector('#v3DelStatus');
    const confirmBtn = overlay.querySelector('#btnDelPickConfirm');
    const syncState = () => {
      const sel = checkboxes.filter(cb => cb.checked).map(cb => Number(cb.value));
      checkboxes.forEach(cb => cb.closest('.v3-del-picker-item')?.classList.toggle('is-checked', cb.checked));
      const ok = sel.length === removeCount;
      statusEl.textContent = ok
        ? `已勾選 ${sel.length}／${removeCount} 項，可確認刪除`
        : `請剛好勾選 ${removeCount} 項(目前已選 ${sel.length} 項)`;
      statusEl.classList.toggle('is-warn', !ok);
      confirmBtn.disabled = !ok;
    };
    checkboxes.forEach(cb => cb.addEventListener('change', syncState));
    overlay.querySelector('#btnDelPickCancel').onclick = () => { overlay.remove(); render(); };
    confirmBtn.onclick = () => {
      const sel = checkboxes.filter(cb => cb.checked).map(cb => Number(cb.value));
      if (sel.length !== removeCount) return;
      overlay.remove();
      onConfirm(sel);
    };
    syncState();
  }

  function setUserCountSafe(n) {
    if (n === S.users.length) return;
    if (n > S.users.length) {
      while (S.users.length < n) S.users.push(blankUser());
      save(); render();
      return;
    }
    const removeCount = S.users.length - n;
    const trailing = S.users.slice(n);
    const hasData = trailing.some(u => [u.unit, u.role, u.count, u.task].some(v => String(v || '').trim()));
    if (!hasData) {
      S.users = S.users.slice(0, n);
      save(); render();
      return;
    }
    const items = S.users.map((u, i) => ({
      label: `角色 ${i + 1}：${(u.role || '').trim() || '(尚未填寫名稱)'}`,
      sub: [u.unit, u.count ? `${u.count}人` : '', u.task].filter(Boolean).join('｜')
    }));
    promptPickItemsToDelete(
      `縮減為 ${n} 種角色`,
      `請勾選要刪除哪 ${removeCount} 筆角色(預設勾選最後 ${removeCount} 筆，您可改選任意角色)：`,
      items,
      removeCount,
      (indices) => {
        const drop = new Set(indices);
        S.users = S.users.filter((_, i) => !drop.has(i));
        if (!S.users.length) S.users = [blankUser()];
        save(); render();
      }
    );
  }

  function setStepCountSafe(n) {
    if (n === S.workflowSteps.length) return;
    if (n > S.workflowSteps.length) {
      while (S.workflowSteps.length < n) S.workflowSteps.push(blankWorkflowStep());
      syncWorkflowToState();
      save(); render();
      return;
    }
    const removeCount = S.workflowSteps.length - n;
    const trailing = S.workflowSteps.slice(n);
    const hasData = trailing.some(s => [s.name, s.action, s.pain, s.aiHelp].some(v => String(v || '').trim()));
    if (!hasData) {
      S.workflowSteps = S.workflowSteps.slice(0, n);
      syncWorkflowToState();
      save(); render();
      return;
    }
    const items = S.workflowSteps.map((s, i) => ({
      label: `步驟 ${i + 1}：${(s.name || '').trim() || '(尚未命名)'}`,
      sub: (s.action || s.pain || '').slice(0, 36)
    }));
    promptPickItemsToDelete(
      `縮減為 ${n} 個步驟`,
      `請勾選要刪除哪 ${removeCount} 個步驟(預設勾選最後 ${removeCount} 步，若想刪步驟 2 可直接改勾步驟 2)：`,
      items,
      removeCount,
      (indices) => {
        const drop = new Set(indices);
        S.workflowSteps = S.workflowSteps.filter((_, i) => !drop.has(i));
        if (!S.workflowSteps.length) S.workflowSteps = [blankWorkflowStep()];
        syncWorkflowToState();
        save(); render();
      }
    );
  }

  function importWorkflowToBenefits() {
    const flat = flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch)
      .filter(x => x.step.stage !== 'tobe_only' && x.step.name && x.step.name.trim());
    if (!flat.length) {
      toast('請先在上方第 2 段填寫至少一個現行步驟名稱');
      return;
    }

    const hasExistingData = (S.benefits || []).some(b =>
      (b.task && b.task.trim()) ||
      (b.currentMinutes && b.currentMinutes !== '') ||
      (b.futureMinutes && b.futureMinutes !== '')
    );

    if (hasExistingData) {
      promptBenefitImportMode(mode => {
        if (mode === 'append' || mode === 'replace') {
          doImportWorkflowToBenefits(mode);
        }
      });
    } else {
      doImportWorkflowToBenefits('replace');
    }
  }

  function doImportWorkflowToBenefits(mode) {
    const flat = flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch)
      .filter(x => x.step.stage !== 'tobe_only' && x.step.name && x.step.name.trim());
    const aiFlat = flat.filter(x => x.step.isAiAssisted || x.step.stage === 'asis_only');
    const chosenFlat = aiFlat.length ? aiFlat : flat;

    const multiRoleNotices = [];

    const newRows = chosenFlat.map(({ step: s, isBranch, branchLabel }) => {
      const stepLabelName = isBranch ? `[${branchLabel}] ${s.name}` : s.name;
      const allRoles = (s.roles || []).concat(s.roleCustom ? [s.roleCustom] : []).filter(Boolean);
      const matchedUsers = [];
      const matchedRoleNames = [];
      let totalCount = 0;
      for (const r of allRoles) {
        const u = S.users.find(u => u.role === r || r.includes(u.role) || (u.role && u.role.includes(r)));
        if (u && u.count && !matchedUsers.includes(u)) {
          matchedUsers.push(u);
          const c = Number(u.count) || 0;
          totalCount += c;
          matchedRoleNames.push(`${u.role || r} ${c}人`);
        }
      }

      let matchedCount = '';
      if (totalCount > 0) {
        matchedCount = String(totalCount);
        if (matchedUsers.length > 1) {
          multiRoleNotices.push(`「${stepLabelName}」包含多個角色(${matchedRoleNames.join('＋')}，共 ${totalCount} 人)`);
        }
      } else if (S.users.length === 1 && S.users[0].count) {
        matchedCount = String(S.users[0].count);
      }

      let freqCount = '1';
      let freqUnit = 'day';
      const f = (s.frequency || '').trim().toLowerCase();
      const matchNum = f.match(/(\d+)\s*(次|筆|回|遍|件)?/);
      const extractedCount = matchNum ? Number(matchNum[1]) : 0;

      if (f.includes('日') || f.includes('天') || f.includes('daily')) {
        freqUnit = 'day';
        freqCount = extractedCount > 0 ? String(extractedCount) : '1';
      } else if (f.includes('週') || f.includes('周') || f.includes('week')) {
        freqUnit = 'month';
        freqCount = extractedCount > 0 ? String(extractedCount * 4) : '4';
      } else if (f.includes('月') || f.includes('month')) {
        freqUnit = 'month';
        freqCount = extractedCount > 0 ? String(extractedCount) : '1';
      } else if (f.includes('季') || f.includes('quarter')) {
        freqUnit = 'quarter';
        freqCount = extractedCount > 0 ? String(extractedCount) : '1';
      } else if (f.includes('年') || f.includes('year')) {
        freqUnit = 'year';
        freqCount = extractedCount > 0 ? String(extractedCount) : '1';
      } else {
        freqUnit = 'day';
        freqCount = extractedCount > 0 ? String(extractedCount) : '1';
      }

      const isOmit = s.stage === 'asis_only';
      return {
        task: s.name + (isOmit ? '(AI後省略)' : (s.isAiAssisted ? '(AI協作)' : '')),
        peopleCount: matchedCount,
        frequencyCount: freqCount,
        frequencyUnit: freqUnit,
        currentMinutes: '',
        futureMinutes: isOmit ? '0' : '',
        legacyMonthlyVolume: ''
      };
    });

    if (mode === 'append') {
      const existing = (S.benefits || []).filter(b => b.task?.trim() || b.peopleCount || b.currentMinutes || b.futureMinutes);
      S.benefits = existing.concat(newRows);
    } else {
      S.benefits = newRows;
    }

    save();
    render();

    let toastMsg = `已成功由改善步驟帶入 ${newRows.length} 筆工作項目！請填寫現行與預計耗時完成試算。`;
    if (multiRoleNotices.length) {
      toastMsg += `\n提示：${multiRoleNotices[0]}已合計參與人數，請核對。`;
    }
    toast(toastMsg);
  }

  /* ==========================================================================
     v4.0 流程圖主導雙模式：可編輯步驟索引、基本設定快捷列、右側智慧面板(摘要＋屬性編輯)
     ========================================================================== */
  function collectFlatEditableSteps() {
    const steps = S.workflowSteps || [];
    const entryBranch = S.workflowEntryBranch || null;
    const branchOn = isBranchEnabled();
    const outlineMap = computeWorkflowOutlineNumbers(steps, entryBranch, branchOn);
    const out = [];
    const walkBr = (br, ownerKey, brNo, depth = 1) => {
      if (!br || !Array.isArray(br.paths)) return;
      const keyStr = String(ownerKey);
      const isEntry = keyStr === '-1';
      const baseNo = brNo || (isEntry ? '2.1' : `2.${Number(keyStr) + 2}`);
      const isParallel = br.kind === 'parallel';
      br.paths.forEach((p, pi) => {
        if (p.skipPath) return;
        const letter = String.fromCharCode(65 + pi);
        const trackCode = `${baseNo}(${letter})`;
        const pLabel = (p.label || '').trim() || (isParallel ? (isEntry ? `入口 ${letter}` : `項目 ${letter}`) : `情境 ${letter}`);
        let subSeq = 0;
        (p.steps || []).forEach((bs, bi) => {
          subSeq += 1;
          const bCode = `${trackCode}.${subSeq}`;
          const hasSubBr = Boolean(depth < 2 && bs.branch && Array.isArray(bs.branch.paths) && bs.branch.paths.length);
          const subBrNo = hasSubBr ? `${trackCode}.${++subSeq}` : '';
          out.push({
            step: bs,
            ownerKey: keyStr,
            stepIdx: isEntry ? -1 : Number(keyStr.split(':')[0]),
            pathIdx: pi,
            bStepIdx: bi,
            displayCode: bCode,
            isBranch: true,
            branchLabel: pLabel
          });
          if (hasSubBr) walkBr(bs.branch, `${keyStr}:${pi}:${bi}`, subBrNo, depth + 1);
        });
      });
    };
    if (branchOn && entryBranch && Array.isArray(entryBranch.paths) && entryBranch.paths.length) {
      walkBr(entryBranch, '-1', outlineMap.entryBranchNo, 1);
    }
    steps.forEach((s, idx) => {
      const code = outlineMap.stepNos[idx] || `2.${idx + 1}`;
      out.push({
        step: s,
        ownerKey: String(idx),
        stepIdx: idx,
        pathIdx: -1,
        bStepIdx: -1,
        displayCode: code,
        isBranch: false,
        branchLabel: ''
      });
      if (branchOn && s.branch && Array.isArray(s.branch.paths) && s.branch.paths.length) {
        walkBr(s.branch, String(idx), outlineMap.stepBranchNos[idx], 1);
      }
    });
    return out;
  }

  function resolveInspectorStep(sel) {
    if (!sel || sel.type !== 'step') return null;
    const keyRef = (sel.ownerKey !== undefined && sel.ownerKey !== null && sel.ownerKey !== '') ? sel.ownerKey : sel.stepIdx;
    const isBranch = Number(sel.pathIdx) >= 0 && Number(sel.bStepIdx) >= 0;
    const targetStep = isBranch
      ? getBranchOwner(keyRef)?.paths?.[Number(sel.pathIdx)]?.steps?.[Number(sel.bStepIdx)]
      : S.workflowSteps?.[Number(sel.stepIdx)];
    if (!targetStep) return null;
    const flat = collectFlatEditableSteps();
    const curIdx = flat.findIndex(x =>
      String(x.ownerKey) === String(keyRef) &&
      Number(x.stepIdx) === Number(sel.stepIdx) &&
      Number(x.pathIdx) === Number(sel.pathIdx ?? -1) &&
      Number(x.bStepIdx) === Number(sel.bStepIdx ?? -1)
    );
    return {
      step: targetStep,
      isBranch,
      ownerKey: String(keyRef),
      stepIdx: Number(sel.stepIdx),
      pathIdx: Number(sel.pathIdx ?? -1),
      bStepIdx: Number(sel.bStepIdx ?? -1),
      code: (curIdx >= 0 ? flat[curIdx].displayCode : sel.displayCode) || String(Number(sel.stepIdx) + 1),
      branchLabel: curIdx >= 0 ? flat[curIdx].branchLabel : '',
      flat,
      curIdx
    };
  }

  function renderFlowQuickSetupInnerHtml() {
    const isAllBank = Boolean(S.form?.allBankStaff);
    const validUsers = (S.users || []).filter(u => (u.role || '').trim());
    const totalPeople = validUsers.reduce((sum, u) => sum + (Number(u.count) || 0), 0);
    const s1Ok = isAllBank || (validUsers.length > 0 && validUsers.every(u => u.unit && u.role && u.count));
    const sel = S._flowInspector || null;

    const whoShort = isAllBank
      ? '全行人員'
      : (validUsers.length
          ? `${validUsers[0].role}${validUsers.length > 1 ? ` 等${validUsers.length}角` : ''}·${totalPeople}人`
          : '待填角色');
    const whoTip = isAllBank
      ? '1. 誰做這件事：全行人員（免逐一填寫角色明細）'
      : (validUsers.length
          ? `1. 誰做這件事：${validUsers.map(u => `${u.role}(${u.count || 0}人)`).join('、')}`
          : '1. 誰做這件事(執行角色)：尚未填寫，點擊前往填寫');

    return `
        <button type="button" class="v4-setup-pill ${s1Ok ? 'is-ok' : 'is-pending'} ${sel?.type === 'who' ? 'is-active' : ''}" data-act="v3-scroll-to" data-target="v3-sec-1" title="${esc(whoTip)}">
          <span class="v4-setup-num">1</span>
          <span class="v4-setup-lbl">誰做這件事</span>
          <span class="v4-setup-val">${esc(whoShort)}</span>
          <span class="v4-setup-state">${s1Ok ? '✓' : '待填'}</span>
        </button>
        <div class="v4-ppt-quick-actions">
          <button type="button" class="btn btn-secondary btn-sm v4-ppt-quick-btn" data-act="pptx-preview-draft" title="立刻依目前填寫內容產出一份 PPT 草稿，看看會印出什麼樣子">📄 下載預覽 PPT</button>
          <button type="button" class="btn btn-ghost btn-sm v4-ppt-quick-btn" data-act="pptx-blank-template" title="下載空白 PPT 提案範本，供離線自行填寫">📋 空白範本</button>
        </div>
    `;
  }

  function renderFlowQuickSetupBarHtml() {
    return `<div class="v4-quick-setup-inline" id="flowQuickSetupBar">${renderFlowQuickSetupInnerHtml()}</div>`;
  }

  function updateFlowQuickSetupBar() {
    const bar = $('#flowQuickSetupBar');
    if (bar) bar.innerHTML = renderFlowQuickSetupInnerHtml();
  }

  function renderFlowSummaryPanelHtml() {
    const validUsers = (S.users || []).filter(u => (u.role || '').trim());
    const totalPeople = validUsers.reduce((sum, u) => sum + (Number(u.count) || 0), 0);
    const flat = collectFlatEditableSteps();
    const painMap = computeWorkflowPainMap(S.workflowSteps || [], S.workflowEntryBranch);
    const aiSteps = flat.filter(x => x.step.isAiAssisted && x.step.stage !== 'asis_only');
    const omitSteps = flat.filter(x => x.step.stage === 'asis_only');
    const painSteps = flat.filter(x => painMap.byStep.get(x.step));
    const branchCount = (S.workflowEntryBranch?.paths?.length ? 1 : 0)
      + (S.workflowSteps || []).reduce((acc, s) => acc + (s.branch?.paths?.length ? 1 : 0), 0);

    const evalRes = wEval();
    const upperKeys = new Set(['who', 'what', 'when', 'where', 'thing']);
    const missingItems = evalRes.secs
      .filter(sec => upperKeys.has(sec.key) && sec.status !== 'ok')
      .flatMap(sec => (sec.missing || []).map(msg => ({ key: sec.key, msg })));

    const stepListHtml = flat.length ? flat.map(item => {
      const s = item.step;
      const rawName = (s.name || '').trim();
      const rawBrLbl = (item.branchLabel || '').trim();
      const isPromoted = Boolean(item.pathIdx >= 0 && item.bStepIdx === 0 && !rawName && !(s.aiHelp || '').trim() && rawBrLbl);
      const effectiveName = rawName || (isPromoted ? rawBrLbl : '');
      const title = effectiveName || `步驟 ${item.displayCode}(待填寫)`;
      const pNum = painMap.byStep.get(s) || 0;
      const isIncomplete = !effectiveName
        || (s.stage !== 'asis_only' && s.isAiAssisted && !(s.aiHelp || '').trim());
      const tagHtml = s.stage === 'asis_only'
        ? '<span class="v4-sum-tag is-omit">AI 後省略</span>'
        : (s.isAiAssisted ? '<span class="v4-sum-tag is-ai">AI 協助</span>' : '<span class="v4-sum-tag is-manual">維持現況做法</span>');
      const painPill = pNum ? `<span class="v4-sum-tag is-pain">痛點 ${pNum}</span>` : '';
      const showBranchSub = Boolean(rawBrLbl && !isPromoted && rawBrLbl !== effectiveName);
      return `
        <button type="button" class="v4-sum-step-item ${isIncomplete ? 'is-incomplete' : ''}"
          data-act="open-flow-inspector" data-fi-type="step"
          data-owner-key="${esc(item.ownerKey)}" data-step-idx="${item.stepIdx}" data-path-idx="${item.pathIdx}" data-bstep-idx="${item.bStepIdx}" data-flow-code="${esc(item.displayCode)}">
          <div class="v4-sum-step-top">
            <span class="v4-sum-code">${esc(item.displayCode)}</span>
            <span class="v4-sum-tags">${painPill}${tagHtml}</span>
          </div>
          <div class="v4-sum-step-name">${esc(title)}</div>
          ${showBranchSub ? `<div class="v4-sum-step-sub">支線：${esc(rawBrLbl)}</div>` : ''}
        </button>`;
    }).join('') : '<div class="lp-empty-note">尚未建立流程步驟，請點擊左側「＋ 新增現行步驟」。</div>';

    const outVal = (S.form.output || '').trim();
    const chVal = (S.form.channel || '').trim();
    const dsCount = (S.dataSources || []).filter(d => (d.name || d.type || '').trim()).length;
    const attCount = (S.attachments || []).length;
    const aiBreakdown = [
      aiSteps.length ? `協助 ${aiSteps.length}` : '',
      omitSteps.length ? `省略 ${omitSteps.length}` : ''
    ].filter(Boolean).join(' · ') || '尚未設定';

    return `
      <div class="v4-insp-head">
        <div>
          <strong>流程即時摘要</strong>
          <small>點左側卡片或下方項目即可編輯</small>
        </div>
      </div>

      <div class="v4-insp-scroll">
        <div class="v5-flow-stat-inline">
          <span>步驟 <strong>${flat.length}</strong></span>
          <span class="v5-stat-sep">｜</span>
          <span>分支 <strong>${branchCount}</strong></span>
          <span class="v5-stat-sep">｜</span>
          <span title="有填寫具體痛點文字的步驟數">痛點 <strong class="${painSteps.length ? 'is-pain' : ''}">${painSteps.length}</strong></span>
          <span class="v5-stat-sep">｜</span>
          <span title="${esc(aiBreakdown)}">AI 改善 <strong class="is-ai">${aiSteps.length + omitSteps.length}</strong></span>
        </div>
        ${(() => {
          const hints = [];
          const namedSteps = flat.filter(x => (x.step.name || '').trim());
          const tobeOnlySteps = flat.filter(x => x.step.stage === 'tobe_only');
          if (namedSteps.length >= 1 && aiSteps.length === 0 && omitSteps.length === 0 && tobeOnlySteps.length === 0) {
            hints.push('目前所有步驟皆為「維持現況做法」，建議至少標記 1 個希望 AI 協助或省略的步驟。');
          }
          if (namedSteps.length >= 3 && painSteps.length === 0) {
            hints.push('尚未填寫現行痛點，補上 1～2 個最花時間或易出錯的環節，主管更容易看懂導入價值。');
          }
          if (!hints.length && flat.length > 0 && painSteps.length === 0) {
            return '<p class="v5-muted-tip">點任一步驟填寫痛點後，畫布會自動標註「痛點 1、2」與改善對應。</p>';
          }
          return hints.length
            ? `<div class="v5-logic-hints" role="note" aria-label="填寫溫和提醒">${hints.map(h => `<div class="v5-logic-hint-item"><span aria-hidden="true">💡</span><span>${esc(h)}</span></div>`).join('')}</div>`
            : '';
        })()}

        <div class="lp-section">
          <div class="lp-section-title">
            <span>流程步驟與痛點一覽</span>
            <span class="v4-sec-hint">點擊可編輯</span>
          </div>
          <div class="v4-sum-step-list">${stepListHtml}</div>
        </div>
      </div>
    `;
  }

  function renderFlowStepInspectorHtml(sel) {
    const info = resolveInspectorStep(sel);
    if (!info) {
      S._flowInspector = null;
      return '';
    }
    const { step: targetStep, isBranch, ownerKey, stepIdx, pathIdx, bStepIdx, code, branchLabel, flat, curIdx } = info;
    if (isBranch && bStepIdx === 0 && !(targetStep.name || '').trim() && !(targetStep.aiHelp || '').trim()) {
      const parentPath = getBranchOwner(ownerKey)?.paths?.[pathIdx];
      const rawTrackLbl = (parentPath?.label || '').trim();
      if (parentPath && (parentPath.steps || []).length === 1 && rawTrackLbl) {
        targetStep.name = rawTrackLbl;
        parentPath.label = '';
      }
    }
    const prevItem = curIdx > 0 ? flat[curIdx - 1] : null;
    const nextItem = (curIdx >= 0 && curIdx < flat.length - 1) ? flat[curIdx + 1] : null;
    const existingRoles = (S.users || []).map(u => (u.role || '').trim()).filter(Boolean);
    const curRoles = Array.isArray(targetStep.roles) ? targetStep.roles : [];
    const curStage = targetStep.stage || 'both';
    const stageVal = curStage === 'asis_only' ? 'asis_only'
      : (curStage === 'tobe_only' ? 'tobe_only' : (targetStep.isAiAssisted ? 'ai' : 'manual'));
    const showAiFields = (stageVal === 'ai' || stageVal === 'tobe_only');
    const isNoPain = (targetStep.pain || '').trim() === '無明顯痛點';
    const canDelete = isBranch
      ? ((getBranchOwner(ownerKey)?.paths?.[pathIdx]?.steps?.length || 0) > 1)
      : ((S.workflowSteps || []).length > 1);

    return `
      <div class="v4-insp-head is-editing">
        <div class="v4-insp-head-top">
          <div class="v4-step-nav-btns">
            <button type="button" class="v4-step-nav-btn" ${prevItem ? `data-act="open-flow-inspector" data-fi-type="step" data-owner-key="${esc(prevItem.ownerKey)}" data-step-idx="${prevItem.stepIdx}" data-path-idx="${prevItem.pathIdx}" data-bstep-idx="${prevItem.bStepIdx}" data-flow-code="${esc(prevItem.displayCode)}"` : 'disabled'} title="上一個步驟">‹ 上一步</button>
            <button type="button" class="v4-step-nav-btn" ${nextItem ? `data-act="open-flow-inspector" data-fi-type="step" data-owner-key="${esc(nextItem.ownerKey)}" data-step-idx="${nextItem.stepIdx}" data-path-idx="${nextItem.pathIdx}" data-bstep-idx="${nextItem.bStepIdx}" data-flow-code="${esc(nextItem.displayCode)}"` : 'disabled'} title="下一個步驟">下一步 ›</button>
          </div>
          <button type="button" class="btn-icon v5-flow-modal-close" data-act="open-flow-inspector" data-fi-type="summary" aria-label="關閉編輯彈窗" title="關閉 (Esc)">✕</button>
        </div>
        <div class="v4-insp-title-row">
          <strong>步驟 ${esc(code)}${isBranch ? `(${esc(branchLabel || '支線')})` : ''}</strong>
          <small>輸入即自動同步左側流程圖與右側摘要</small>
        </div>
      </div>

      <div class="v4-insp-scroll v4-insp-form" data-fi-form="step" data-owner-key="${esc(ownerKey)}" data-step-idx="${stepIdx}" data-path-idx="${pathIdx}" data-bstep-idx="${bStepIdx}">
        ${stageVal !== 'tobe_only' ? `
        <div class="field">
          <label class="lbl">現行作業內容(As-Is)<span class="req">*</span><span class="field-hint">可按 Enter 分段</span></label>
          <textarea rows="3" data-fi-field="name" placeholder="例：資料登打&#10;1.申請書：一登傳統OCR＋二登人工校正&#10;2.證件：人工登打">${esc((() => {
            const nm = (targetStep.name || '').trim();
            const ac = (targetStep.action || '').trim();
            if (ac && ac !== nm) return ac.startsWith(nm) ? ac : (nm ? `${nm}\n${ac}` : ac);
            return targetStep.name || '';
          })())}</textarea>
        </div>
        ` : ''}

        <div class="field">
          <label class="lbl">誰來做？<span class="opt-tag">選填・外部單位可留空</span></label>
          ${existingRoles.length ? `<div class="fe-role-pills">${existingRoles.map(r => `
            <label class="fe-role-chip"><input type="checkbox" data-fi-role="${esc(r)}" ${curRoles.includes(r) ? 'checked' : ''}> <span>${esc(r)}</span></label>
          `).join('')}</div>` : '<div class="v4-mini-hint">尚未在「1. 誰做這件事」建立角色，可先在下方直接輸入。</div>'}
          <div class="v4-add-role-row">
            <input type="text" data-fi-custom-role="1" value="${esc(targetStep.roleCustom || '')}" placeholder="輸入角色或外部廠商(按加入將同步至 1. 誰做這件事)">
            <button type="button" class="btn btn-secondary btn-sm" data-fi-add-role="1">＋ 加入</button>
          </div>
        </div>

        <div class="v4-insp-grid-2">
          <div class="field">
            <label class="lbl">使用系統／資料源 <span class="opt-tag">選填</span></label>
            <input type="text" data-fi-field="system" value="${esc(targetStep.system || '')}" placeholder="例：徵審系統">
          </div>
          <div class="field">
            <label class="lbl">發生頻率 <span class="opt-tag">選填</span></label>
            <input type="text" data-fi-field="frequency" value="${esc(targetStep.frequency || '')}" placeholder="例：每月 1,500 通">
          </div>
        </div>

        ${stageVal !== 'tobe_only' ? `
          <div class="field">
            <div class="v4-lbl-row">
              <label class="lbl">遇到的困難／痛點 <span class="opt-tag">選填</span></label>
              <label class="v4-nopain-chk"><input type="checkbox" data-fi-nopain="1" ${isNoPain ? 'checked' : ''}> 無明顯痛點</label>
            </div>
            <textarea rows="2" data-fi-field="pain" placeholder="有填痛點將自動標註「痛點 1、2」與改善對應" ${isNoPain ? 'disabled' : ''}>${esc(isNoPain ? '無明顯痛點' : (targetStep.pain || ''))}</textarea>
          </div>
          <div class="field">
            <label class="lbl">現行人員覆核／把關(As-Is)<span class="opt-tag">選填</span></label>
            <textarea rows="2" data-fi-field="asIsReview" placeholder="例：由主管或經辦人工覆核無誤後公告(將顯示在左側卡片與 PPT 對照)">${esc(targetStep.asIsReview || '')}</textarea>
          </div>
        ` : ''}

        <div class="field v4-ai-stage-box">
          <label class="lbl">導入 AI 後的變化 (To-Be)<span class="req">*</span></label>
          <div class="v5-seg-group v5-seg-grid-4" role="radiogroup" aria-label="導入 AI 後的變化">
            <label class="v5-seg-opt ${stageVal === 'ai' ? 'is-active' : ''}">
              <input type="radio" name="fiStage_${esc(code)}" data-fi-stage="1" value="ai" ${stageVal === 'ai' ? 'checked' : ''}>
              <span>要，請 AI 協助</span>
            </label>
            <label class="v5-seg-opt ${stageVal === 'manual' ? 'is-active' : ''}">
              <input type="radio" name="fiStage_${esc(code)}" data-fi-stage="1" value="manual" ${stageVal === 'manual' ? 'checked' : ''}>
              <span>維持現況做法</span>
            </label>
            <label class="v5-seg-opt ${stageVal === 'asis_only' ? 'is-active' : ''}">
              <input type="radio" name="fiStage_${esc(code)}" data-fi-stage="1" value="asis_only" ${stageVal === 'asis_only' ? 'checked' : ''}>
              <span>AI 後省略</span>
            </label>
            <label class="v5-seg-opt ${stageVal === 'tobe_only' ? 'is-active' : ''}">
              <input type="radio" name="fiStage_${esc(code)}" data-fi-stage="1" value="tobe_only" ${stageVal === 'tobe_only' ? 'checked' : ''}>
              <span>AI 後新增</span>
            </label>
          </div>
        </div>

        <div class="v4-ai-detail-fields" id="fiAiDetailFields" ${showAiFields ? '' : 'hidden'}>
          <div class="field">
            <label class="lbl">${stageVal === 'tobe_only' ? '新增步驟內容(AI／系統或人員作業)' : 'AI 協助後作業內容(To-Be)'}<span class="req">*</span><span class="field-hint">可按 Enter 分段</span></label>
            <textarea rows="3" data-fi-field="aiHelp" placeholder="${stageVal === 'tobe_only' ? '例：自動產生憑證項目(如憑證編號、公司、總金額)，由經辦核對後送出' : '例：列出兩份表單的差異、標示原文位置，由經辦確認後送出'}">${esc((targetStep.aiHelp || (stageVal === 'tobe_only' ? targetStep.name : '')) || '')}</textarea>
          </div>
          <div class="field">
            <label class="lbl">人員覆核／後續作業(To-Be)<span class="opt-tag">選填・會印在卡片與 PPT</span></label>
            <textarea rows="2" data-fi-field="manualWork" placeholder="例：經辦人工覆核異常項目後送出(若無可留空或填「無須人工」)">${esc(targetStep.manualWork || '')}</textarea>
          </div>
        </div>

        <div class="v4-insp-footer">
          <button type="button" class="btn btn-primary btn-sm" data-act="open-flow-inspector" data-fi-type="summary">✓ 完成並收合</button>
          ${canDelete
            ? `<button type="button" class="btn btn-ghost btn-sm danger" data-fi-del-step="1">移除此步驟</button>`
            : (isBranch ? `<button type="button" class="btn btn-ghost btn-sm" data-fi-skip-path="1" title="此軌道不放步驟，改為直接略過貫穿線">↪ 此軌道改為直接略過</button>` : '')}
        </div>
      </div>
    `;
  }

  function renderFlowBranchInspectorHtml(sel) {
    const bKey = String(sel?.branchKey ?? '');
    const br = getBranchOwner(bKey);
    if (!br) {
      S._flowInspector = null;
      return '';
    }
    const isParallel = br.kind === 'parallel';
    const maxPaths = F.features?.maxBranchPaths || 3;
    const paths = Array.isArray(br.paths) ? br.paths : [];

    return `
      <div class="v4-insp-head is-editing">
        <div class="v4-insp-head-top">
          <strong style="font-size:15px">編輯分支設定</strong>
          <button type="button" class="btn-icon v5-flow-modal-close" data-act="open-flow-inspector" data-fi-type="summary" aria-label="關閉編輯彈窗" title="關閉 (Esc)">✕</button>
        </div>
        <div class="v4-insp-title-row">
          <small>修改條件與軌道名稱將即時更新流程圖與右側摘要</small>
        </div>
      </div>

      <div class="v4-insp-scroll v4-insp-form" data-fi-form="branch" data-bkey="${esc(bKey)}">
        <div class="field">
          <label class="lbl">分支類型</label>
          <div class="v5-seg-group v5-seg-grid-2" role="radiogroup" aria-label="分支類型">
            <label class="v5-seg-opt ${!isParallel ? 'is-active' : ''}">
              <input type="radio" name="fiBrKind_${esc(bKey)}" data-fi-br-kind="1" value="decision" ${!isParallel ? 'checked' : ''}>
              <span>◇ 依條件分流(判斷分流)</span>
            </label>
            <label class="v5-seg-opt ${isParallel ? 'is-active' : ''}">
              <input type="radio" name="fiBrKind_${esc(bKey)}" data-fi-br-kind="1" value="parallel" ${isParallel ? 'checked' : ''}>
              <span>∥ 同時進行(多軌並行)</span>
            </label>
          </div>
        </div>
        <div class="v4-sec3-guide-box" style="margin-bottom:10px">※ <strong>分支設定皆為選填</strong>：作業內容請直接點上方畫布中的各軌步驟卡(如 <code>2.5(A).1</code>)填寫，不必在此重複填寫軌道名稱。</div>
        <div class="field">
          <label class="lbl">${isParallel ? '並行說明／標題' : '判斷條件說明'} <span class="opt-tag">選填</span></label>
          <input type="text" data-fi-br-cond="1" value="${esc(br.condition || '')}" placeholder="${isParallel ? '可留空，預設顯示「同時進行」' : '可留空(例：依案件金額或客戶類型判斷)'}">
        </div>
        ${(() => {
          const anyTrackLbl = paths.some(p => (p.label || '').trim());
          const trackRowsHtml = `
          <div class="v4-br-paths-list">
            ${paths.map((p, pi) => {
              const letter = String.fromCharCode(65 + pi);
              return `
                <div class="v4-br-path-row">
                  <div class="v4-br-path-top">
                    <span class="v4-br-letter">軌道 ${letter}</span>
                    <input type="text" data-fi-br-path-label="${pi}" value="${esc(p.label || '')}" placeholder="選填情境標籤(作業步驟請填畫布卡片)">
                    ${paths.length > 2 ? `<button type="button" class="btn-icon" data-fi-br-del-path="${pi}" title="移除此軌道">✕</button>` : ''}
                  </div>
                  <label class="v4-br-end-chk">
                    <input type="checkbox" data-fi-br-path-skip="${pi}" ${p.skipPath ? 'checked' : ''}> 此軌道無須額外步驟(直接略過接下一步／完成)
                  </label>
                  <label class="v4-br-end-chk">
                    <input type="checkbox" data-fi-br-path-end="${pi}" ${p.endsFlow ? 'checked' : ''}> 此軌道走完即結束流程(不匯回主線)
                  </label>
                </div>`;
            }).join('')}
          </div>
          ${paths.length < maxPaths ? `<button type="button" class="btn btn-secondary btn-sm" style="margin-top:8px" data-fi-br-add-path="1">＋ 新增支線軌道(${paths.length}/${maxPaths})</button>` : ''}`;
          return isParallel && !anyTrackLbl
            ? `<details class="v5-opt-fold" style="margin-bottom:10px"><summary>進階：調整各軌選項或軌道標籤(共 ${paths.length} 條) <span class="opt-tag">選填</span></summary><div style="margin-top:8px">${trackRowsHtml}</div></details>`
            : `<div class="field"><label class="lbl">各支線軌道設定(共 ${paths.length} 條) <span class="opt-tag">選填・可留空</span></label>${trackRowsHtml}</div>`;
        })()}
        <div class="v4-insp-footer">
          <button type="button" class="btn btn-primary btn-sm" data-act="open-flow-inspector" data-fi-type="summary">✓ 完成並關閉</button>
          <button type="button" class="btn btn-ghost btn-sm danger" data-fi-br-del="1">移除整個分支</button>
        </div>
      </div>
    `;
  }

  function renderFlowWhoInspectorHtml() {
    return `
      <div class="v4-insp-head is-editing">
        <div class="v4-insp-head-top">
          <button type="button" class="v4-back-summary-btn" data-act="open-flow-inspector" data-fi-type="summary">← 返回流程摘要</button>
        </div>
        <div class="v4-insp-title-row">
          <strong>1. 誰做這件事(執行角色與人數)</strong>
          <small>填寫實際執行此作業的同仁角色(非受影響對象)，建立後可在步驟中快速勾選</small>
        </div>
      </div>
      <div class="v4-insp-scroll v4-insp-embedded">
        <div class="v5-subsec-head">
          <span class="v5-subsec-title">${S.form?.allBankStaff ? '執行角色清單（全行人員）' : `執行角色清單 (共 ${(S.users || []).length} 種)`}<span class="req">*</span></span>
          ${S.form?.allBankStaff ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
        </div>
        ${usersHtml({ hideHeader: true })}
        <div class="v4-insp-footer">
          <button type="button" class="btn btn-primary btn-sm" data-act="open-flow-inspector" data-fi-type="summary">✓ 完成並返回摘要</button>
        </div>
      </div>
    `;
  }

  function renderFlowToBeInspectorHtml() {
    return `
      <div class="v4-insp-head is-editing">
        <div class="v4-insp-head-top">
          <button type="button" class="v4-back-summary-btn" data-act="open-flow-inspector" data-fi-type="summary">← 返回流程摘要</button>
        </div>
        <div class="v4-insp-title-row">
          <strong>③ AI 產出與使用方式</strong>
          <small>填寫預期成果、資料來源與參考附件</small>
        </div>
      </div>
      <div class="v4-insp-scroll v4-insp-embedded">
        ${workflowToBeHtml()}
        <div class="v4-insp-sub-divider"></div>
        ${dataSourcesHtml()}
        ${attachmentsHtml()}
        <div class="v4-insp-footer">
          <button type="button" class="btn btn-primary btn-sm" data-act="open-flow-inspector" data-fi-type="summary">✓ 完成並返回摘要</button>
        </div>
      </div>
    `;
  }

  function renderFlowEditModalInnerHtml() {
    const sel = S._flowInspector || null;
    if (!sel) return '';
    if (sel.type === 'step') return renderFlowStepInspectorHtml(sel);
    if (sel.type === 'branch') return renderFlowBranchInspectorHtml(sel);
    if (sel.type === 'who') return renderFlowWhoInspectorHtml();
    if (sel.type === 'tobe') return renderFlowToBeInspectorHtml();
    return '';
  }

  function renderFlowRoleSummaryPanelHtml() {
    const isAllBank = Boolean(S.form?.allBankStaff);
    if (isAllBank) {
      return `
        <div class="v4-insp-head">
          <div>
            <strong>使用角色與人數摘要</strong>
            <small>與左側「1. 誰做這件事」即時同步</small>
          </div>
        </div>
        <div class="v4-insp-scroll">
          <div class="v5-flow-stat-inline">
            <span>適用範圍 <strong>全行人員</strong></span>
            <span class="v5-stat-sep">｜</span>
            <span class="v5-role-ok-txt">✓ 已填妥</span>
          </div>
          <div class="lp-section">
            <div class="v5-allbank-banner">全行人員（免逐一列舉角色）</div>
          </div>
        </div>
      `;
    }
    const users = Array.isArray(S.users) ? S.users : [];
    const filledUsers = users.filter(u => (u.role || '').trim() || (u.unit || '').trim() || String(u.count || '').trim() || (u.task || '').trim());
    const validRoleCount = users.filter(u => (u.role || '').trim()).length;
    const totalPeople = users.reduce((sum, u) => sum + (Number(u.count) || 0), 0);
    const missingCount = users.filter(u => !(u.unit || '').trim() || !(u.role || '').trim() || !String(u.count || '').trim()).length;

    const listHtml = filledUsers.length
      ? filledUsers.map((u) => {
          const origIdx = users.indexOf(u);
          const roleName = (u.role || '').trim() || `角色 1.${origIdx + 1}(待填名稱)`;
          const unitStr = (u.unit || '').trim();
          const cntVal = Number(u.count);
          const cntText = (String(u.count || '').trim() && Number.isFinite(cntVal) && cntVal > 0)
            ? `${fmtN(cntVal, 0)} 人`
            : '待補人數';
          const isMiss = !unitStr || !(u.role || '').trim() || !String(u.count || '').trim();
          return `
            <div class="v5-role-sum-item ${isMiss ? 'is-incomplete' : ''}">
              <div class="v5-role-sum-top">
                <span class="v4-sum-code">1.${origIdx + 1}</span>
                <span class="v5-role-sum-name">${esc(roleName)}</span>
                <span class="v5-role-sum-cnt ${cntText === '待補人數' ? 'is-warn' : ''}">${esc(cntText)}</span>
              </div>
              ${unitStr || (u.task || '').trim() ? `<div class="v5-role-sum-sub">${esc([unitStr, (u.task || '').trim()].filter(Boolean).join('・'))}</div>` : ''}
            </div>`;
        }).join('')
      : '<div class="lp-empty-note">請在左側填寫實際執行此作業的角色與人數。</div>';

    return `
      <div class="v4-insp-head">
        <div>
          <strong>使用角色與人數摘要</strong>
          <small>與左側「1. 誰做這件事」即時同步</small>
        </div>
      </div>
      <div class="v4-insp-scroll">
        <div class="v5-flow-stat-inline">
          <span>角色 <strong>${validRoleCount}</strong> 類</span>
          <span class="v5-stat-sep">｜</span>
          <span>合計 <strong>${fmtN(totalPeople, 0)}</strong> 人</span>
          ${missingCount === 0 && validRoleCount > 0 ? '<span class="v5-stat-sep">｜</span><span class="v5-role-ok-txt">✓ 已填妥</span>' : ''}
        </div>
        <div class="lp-section">
          <div class="lp-section-title">
            <span>執行角色清單</span>
            <span class="v4-sec-hint">${missingCount > 0 ? `尚有 ${missingCount} 筆待補` : '完整'}</span>
          </div>
          <div class="v5-role-sum-list">${listHtml}</div>
        </div>
      </div>
    `;
  }

  function renderFlowRightPanelHtml() {
    // 選項 A：右欄永遠 100% 顯示「流程即時摘要看板」，不被編輯器覆蓋
    return renderFlowSummaryPanelHtml();
  }

  function updateFlowRightPanel() {
    const roleWrap = $('#flowRoleSummaryWrap');
    if (roleWrap) roleWrap.innerHTML = renderFlowRoleSummaryPanelHtml();
    if (isMentorExclFn(S)) return;
    const wrap = $('#flowRightInspectorWrap');
    if (!wrap) return;
    wrap.innerHTML = renderFlowRightPanelHtml();
    updateFlowQuickSetupBar();
  }

  function updateFlowEditModal() {
    const modal = $('#v5FlowEditModal');
    const dialog = $('#v5FlowEditModalDialog');
    if (!modal || !dialog) return;
    const html = renderFlowEditModalInnerHtml();
    if (html) {
      dialog.innerHTML = html;
      modal.hidden = false;
      requestAnimationFrame(() => {
        $$('textarea', dialog).forEach(ta => {
          const minH = ta.classList.contains('auto-grow-ta') ? 34 : 56;
          ta.style.height = 'auto';
          ta.style.height = Math.max(minH, Math.min(ta.scrollHeight + 2, 420)) + 'px';
        });
      });
    } else {
      dialog.innerHTML = '';
      modal.hidden = true;
    }
  }

  function renderMentorStageOverviewHtml() {
    const m = S.mentor || {};
    const stages = [
      { key: 'stage1Goal', num: '①', title: '訓練目的', ph: '例：讓新進理專或客服同仁於正式上線前完成高頻客訴與商品話術演練' },
      { key: 'stage2Materials', num: '②', title: '教育訓練課程素材與準備', ph: '例：彙整標準話術手冊、過往優良對話逐字稿與評分指標供 AI 建立情境' },
      { key: 'stage3Training', num: '③', title: 'AI 學員對話訓練', ph: '例：AI 扮演不同客戶類型與學員進行多輪語音／文字模擬對練並即時回饋' },
      { key: 'stage4Review', num: '④', title: '訓練結果檢視與追蹤', ph: '例：自動產出學員評分報告、弱項分析與主管追蹤儀表板' }
    ];
    return `<div id="mentorStageOverview" class="mentor-stage-list">
      ${stages.map(st => {
        const val = m[st.key] || '';
        const ok = String(val).trim().length >= 2;
        return `<div class="mentor-stage-item ${ok ? 'is-done' : ''}">
          <div class="mentor-stage-head">
            <span class="mentor-stage-title"><span class="mentor-stage-num">${st.num}</span>${esc(st.title)}<span class="req">*</span></span>
            <span class="u-hint-tag ${ok ? 'is-ok' : ''}">${ok ? '✓ 已填寫' : '至少 2 字'}</span>
          </div>
          <textarea class="auto-grow-ta" rows="2" data-mentor-field="${st.key}" placeholder="${esc(st.ph)}" aria-label="${esc(st.title)}">${esc(val)}</textarea>
        </div>`;
      }).join('')}
    </div>`;
  }

  function renderMentorCourseSectionHtml() {
    const m = S.mentor || {};
    const mats = Array.isArray(m.materialTypes) ? m.materialTypes : [];
    return `<div id="mentorCourseSection" class="mentor-course-card">
      <div class="mentor-course-head">
        <strong>期望上線課程資料</strong>
        <span class="u-hint-tag ${mentorEvalFn(S).courseOk ? 'is-ok' : ''}">${mentorEvalFn(S).courseOk ? '✓ 已填妥' : '必填項目'}</span>
      </div>
      <div class="u-grid-2">
        <div class="field" style="margin-bottom:8px">
          <label class="lbl">課程主題<span class="req">*</span></label>
          <input type="text" data-mentor-field="courseTopic" value="${esc(m.courseTopic || '')}" placeholder="例：新進理專基金銷售話術演練">
        </div>
        <div class="field" style="margin-bottom:8px">
          <label class="lbl">預計建課堂數(堂)<span class="req">*</span></label>
          <input type="number" min="1" max="1000" step="1" data-mentor-field="courseCount" value="${esc(m.courseCount ?? '')}" placeholder="例：8">
        </div>
      </div>
      <div class="field" style="margin-bottom:0">
        <label class="lbl">現有教材形式(可複選)<span class="req">*</span></label>
        <div class="mentor-mat-grid">
          ${MENTOR_MAT_OPTS.map(opt => {
            const checked = mats.includes(opt);
            return `<label class="mentor-mat-chip ${checked ? 'is-checked' : ''}">
              <input type="checkbox" data-mentor-mat="${esc(opt)}" ${checked ? 'checked' : ''}>
              <span>${esc(opt)}</span>
            </label>`;
          }).join('')}
        </div>
        <div class="field" id="mentorMaterialOtherWrap" ${mats.includes('其他') ? '' : 'hidden'} style="margin-top:8px;margin-bottom:0">
          <label class="lbl">其他教材形式說明<span class="req">*</span></label>
          <input type="text" data-mentor-field="materialOther" value="${esc(m.materialOther || '')}" placeholder="例：線上題庫、PDF 產品說明書">
        </div>
      </div>
    </div>`;
  }

  function renderMentorStudentCalcHtml() {
    const stBen = mentorStudentBenFn(S);
    const fteBase = F?.meta?.fteBase || 1612.8;
    if (stBen.isValid) {
      return `<span>✓ 學員訓練提升：年約 <b>${fmtN(stBen.yearlyHours, 1)} 小時</b>（<b>${fmtN(stBen.fte, 2)} FTE</b>，公式：A×B×C×D÷60÷${fteBase}）</span>`;
    }
    if (stBen.isPartial) {
      return `<span style="color:#b45309">⚠ 請完整填寫 (A)(B)(C)(D) 四項正數以試算學員訓練 FTE</span>`;
    }
    return `<span>填寫 (A)(B)(C)(D) 四項參數後自動換算學員訓練提升 FTE</span>`;
  }

  function renderMentorCombinedTotalHtml() {
    const tot = totalUserFte();
    const stBen = mentorStudentBenFn(S);
    const instFte = tot.validRows ? tot.totalFte : 0;
    const stuFte = stBen.isValid ? stBen.fte : 0;
    return `<span>雙面向效益合計：面向一（講師節省）<b>${fmtN(instFte, 2)} FTE</b> ＋ 面向二（學員提升）<b>${fmtN(stuFte, 2)} FTE</b></span><strong>合計 ${fmtN(instFte + stuFte, 2)} FTE</strong>`;
  }

  function renderMentorStudentBenefitCardHtml() {
    const m = S.mentor || {};
    return `<div id="mentorStudentBenefitCard" class="mentor-aspect-card">
      <div class="mentor-aspect-head">
        <span class="mentor-aspect-title">面向二：預期 AI 協助學員提升訓練時數</span>
        <span class="badge-opt">選填，與面向一擇一或並填</span>
      </div>
      <div class="mentor-benefit-grid-4">
        <div class="u-field">
          <label class="u-field-lbl">(A) 舉辦教育訓練頻率(次/年)<span class="req">*</span></label>
          <input type="number" min="1" max="10000" step="1" data-mentor-benefit="trainFreqYearly" value="${esc(m.trainFreqYearly ?? '')}" placeholder="例：4">
        </div>
        <div class="u-field">
          <label class="u-field-lbl">(B) 預估每週期訓練人數(人)<span class="req">*</span></label>
          <input type="number" min="1" max="100000" step="1" data-mentor-benefit="trainPeoplePerPeriod" value="${esc(m.trainPeoplePerPeriod ?? '')}" placeholder="例：50">
        </div>
        <div class="u-field">
          <label class="u-field-lbl">(C) 預估每人每期訓練次數(次)<span class="req">*</span></label>
          <input type="number" min="1" max="10000" step="1" data-mentor-benefit="trainTimesPerPerson" value="${esc(m.trainTimesPerPerson ?? '')}" placeholder="例：3">
        </div>
        <div class="u-field">
          <label class="u-field-lbl">(D) 平均課程時長(分鐘)<span class="req">*</span></label>
          <input type="number" min="0.1" max="1440" step="any" data-mentor-benefit="trainAvgMinutes" value="${esc(m.trainAvgMinutes ?? '')}" placeholder="例：30">
        </div>
      </div>
      <div class="mentor-calc-bar" id="mentorStudentCalcBar">${renderMentorStudentCalcHtml()}</div>
      <div class="mentor-combined-bar" id="mentorCombinedTotalBar">${renderMentorCombinedTotalHtml()}</div>
    </div>`;
  }

  function viewW(node) {
    S._wCollapsed = S._wCollapsed || {};
    if (!S._wLayoutMode) S._wLayoutMode = 'flow';
    const isFlowFirst = S._wLayoutMode === 'flow';
    const isAllBank = Boolean(S.form?.allBankStaff);
    const mentorHas = Boolean(hasMentorFn(S));
    const mentorOnly = Boolean(isMentorExclFn(S));
    const mEval = mentorHas ? mentorEvalFn(S) : null;
    const stBen = mentorHas ? mentorStudentBenFn(S) : null;

    const validUsers = (S.users || []).filter(u => (u.role || '').trim());
    const totalPeople = validUsers.reduce((sum, u) => sum + (Number(u.count) || 0), 0);
    const validSteps = (S.workflowSteps || []).filter(s => (s.name || '').trim());
    const flatAll = flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch);
    const tot = totalUserFte();

    const s1Ok = isAllBank || (validUsers.length > 0 && validUsers.every(u => u.unit && u.role && u.count));
    const stepsOk = validSteps.length > 0 && validSteps.every(s => s.stage === 'tobe_only'
      ? Boolean((s.name || '').trim())
      : Boolean((s.name || '').trim() && (s.stage === 'asis_only' || !s.isAiAssisted || (s.aiHelp || '').trim())));
    const s2Ok = mentorOnly
      ? Boolean(mEval?.isComplete)
      : (mentorHas ? (stepsOk && Boolean(mEval?.courseOk)) : stepsOk);
    const s3Ok = mentorHas
      ? (!stBen.isPartial && (tot.validRows > 0 || stBen.isValid || (S.form.benefit || '').trim().length >= 10))
      : (tot.validRows > 0 || (S.form.benefit || '').trim().length >= 10);
    const s4Ok = Boolean(S.form.hasSys && S.form.hasPII);
    // 剛進入 P3-R1 時：4 個大區塊預設全部收合(右側摘要同步收合)
    if (ctx.getWEntering()) {
      S._wCollapsed[1] = true;
      S._wCollapsed[2] = true;
      S._wCollapsed[3] = true;
      S._wCollapsed[4] = true;
    }

    const aiPartBannerHtml = (S.form.aiPart || '').trim()
      ? `<div class="unsure-context-banner" style="margin-bottom:14px">
          <div class="unsure-context-head">
            <span>參考：您先前在「輔助判斷」填寫的工作內容</span>
            ${(!mentorOnly && !(S.workflowSteps?.[0]?.action || '').trim()) ? `<button type="button" class="btn-link" data-act="apply-aipart-step1">帶入步驟 1</button>` : ''}
          </div>
          <div class="unsure-context-text">${esc(S.form.aiPart.trim())}</div>
        </div>`
      : '';
    S._flowViewMode = 'both';
    const stepSummaryText = formatWorkflowSummaryText(S.workflowSteps || []) || '尚未填寫';
    const curStepCount = (S.workflowSteps || []).length;

    const stageHeader = (stageNum, title, desc, isOk, summaryText) => {
      const collapsed = !!S._wCollapsed[stageNum];
      return `
        <div class="workflow-stage-header ${isOk && collapsed ? 'is-ok-collapsed' : ''}">
          <div class="workflow-stage-header-left">
            <div class="stage-num-badge ${isOk ? 'is-ok' : ''}">${isOk ? '✓' : stageNum}</div>
            <div class="workflow-stage-header-text">
              <h3 class="v5-step-title">${title}</h3>
              ${desc ? `<p>${desc}</p>` : ''}
            </div>
          </div>
          <div class="workflow-stage-header-actions">
            ${isOk ? '<span class="v5-stage-ok-txt">✓ 已填妥</span>' : ''}
            <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-w-stage" data-stage-num="${stageNum}">
              ${collapsed ? '展開' : '收合'}
            </button>
          </div>
        </div>
        <div class="workflow-stage-summary ${isOk ? 'is-ok' : ''}">
          <span>${esc(summaryText)}</span>
        </div>
      `;
    };

    const statusStrip = `
      <div class="w-status-strip">
        <div class="w-status-pill"><span class="w-status-tag">1. 誰做這件事</span><span class="lamp" id="lamp-who"></span></div>
        <div class="w-status-pill"><span class="w-status-tag">${mentorOnly ? '2. AI Mentor 4 階段與課程資料' : '2. 現在怎麼做與 AI 改善'}</span><span class="lamp" id="lamp-what"></span></div>
        <div class="w-status-pill"><span class="w-status-tag">3. 預期效益</span><span class="lamp" id="lamp-benefit"></span></div>
        <div class="w-status-pill"><span class="w-status-tag">4. 系統、機敏資料與預算</span><span class="lamp" id="lamp-meta"></span></div>
      </div>
    `;

    const modeSwitchBar = mentorOnly ? '' : `
      <div class="v4-mode-bar" role="region" aria-label="填寫模式切換">
        <div class="v5-seg-group" role="tablist" aria-label="填寫模式">
          <button type="button" role="tab" aria-selected="${isFlowFirst ? 'true' : 'false'}" class="v5-seg-opt ${isFlowFirst ? 'is-active' : ''}" data-act="set-w-layout-mode" data-w-mode="flow">
            <span>流程圖模式</span>
          </button>
          <button type="button" role="tab" aria-selected="${!isFlowFirst ? 'true' : 'false'}" class="v5-seg-opt ${!isFlowFirst ? 'is-active' : ''}" data-act="set-w-layout-mode" data-w-mode="form">
            <span>表單模式</span>
          </button>
        </div>
        <div class="v4-mode-bar-right">
          <div class="v4-ppt-quick-actions">
            <button type="button" class="btn btn-secondary btn-sm v5-topbar-tool-btn v4-ppt-quick-btn" data-act="pptx-preview-draft" title="立刻依目前填寫內容產出一份 PPT 草稿">📄 下載預覽 PPT</button>
            <button type="button" class="btn btn-secondary btn-sm v5-topbar-tool-btn v4-ppt-quick-btn" data-act="pptx-blank-template" title="下載空白 PPT 提案範本">📋 空白範本</button>
          </div>
        </div>
      </div>
    `;

    const sec1Summary = isAllBank
      ? '全行人員（全行各單位同仁皆適用，免逐一填寫角色明細）'
      : `已建立 ${validUsers.length} 個角色(共 ${totalPeople} 人)：${validUsers.map(u => u.role).join('、') || '尚未填寫'}`;

    const mentorSummary = `課程主題：${(S.mentor?.courseTopic || '').trim() || '尚未填寫'} ｜ 4 階段與課程資料${mEval?.isComplete ? '已填妥' : '填寫中'}`;

    const upperStudioHtml = mentorOnly ? `
      <div class="v3-flow-studio is-flow-first v5-role-studio-row">
        <div class="v3-flow-studio-left is-flow-canvas-col">
          <section id="v3-sec-1" class="workflow-stage-card v5-flow-who-card ${S._wCollapsed[1] ? 'is-collapsed' : ''}" data-workflow-stage="1">
            ${stageHeader(1, '誰做這件事', '填寫實際執行此作業的角色與人數(或勾選全行人員)', s1Ok, sec1Summary)}
            <div class="workflow-stage-body">
              <div class="v5-tier-l2">
                <div class="v5-subsec-head">
                  <span class="v5-subsec-title">${isAllBank ? '使用角色與人數（全行人員）' : `使用角色與人數 (共 ${(S.users || []).length} 種)`}<span class="req">*</span></span>
                  ${isAllBank ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
                </div>
                <div class="v5-tier-l3">
                  ${usersHtml({ hideHeader: true })}
                </div>
              </div>
            </div>
          </section>
        </div>
        <aside class="v3-flow-studio-right is-flow-inspector-col">
          <div class="v4-inspector-card v5-role-summary-card ${S._wCollapsed[1] ? 'is-panel-collapsed' : ''}" id="flowRoleSummaryWrap" aria-live="polite">
            ${renderFlowRoleSummaryPanelHtml()}
          </div>
        </aside>
      </div>

      <div class="v3-flow-studio is-flow-first">
        <div class="v3-flow-studio-left is-flow-canvas-col">
          <section id="v3-sec-2" class="workflow-stage-card ${S._wCollapsed[2] ? 'is-collapsed' : ''}" data-workflow-stage="2">
            ${stageHeader(2, 'AI Mentor 專屬 4 階段架構與課程資料', '依序填寫 4 階段訓練規劃與期望上線課程資料', s2Ok, mentorSummary)}
            <div class="workflow-stage-body">
              <div class="v5-tier-l2">
                ${renderMentorStageOverviewHtml()}
                ${renderMentorCourseSectionHtml()}
              </div>
            </div>
          </section>
        </div>
        <aside class="v3-flow-studio-right is-flow-inspector-col">
          <div class="live-panel-card v3-sticky-preview ${S._wCollapsed[2] ? 'is-panel-collapsed' : ''}" id="mentorLivePanel" aria-live="polite"></div>
        </aside>
      </div>
    ` : (isFlowFirst ? `
      <!-- 第 1 區雙欄：左「1. 誰做這件事」與右「使用角色與人數摘要」頂部 100% 水平對齊 -->
      <div class="v3-flow-studio is-flow-first v5-role-studio-row">
        <div class="v3-flow-studio-left is-flow-canvas-col">
          <section id="v3-sec-1" class="workflow-stage-card v5-flow-who-card ${S._wCollapsed[1] ? 'is-collapsed' : ''}" data-workflow-stage="1">
            ${stageHeader(1, '誰做這件事', '填寫實際執行此作業的角色與人數(非受影響對象)', s1Ok, sec1Summary)}
            <div class="workflow-stage-body">
              <div class="v5-tier-l2">
                <div class="v5-subsec-head">
                  <span class="v5-subsec-title">${isAllBank ? '使用角色與人數（全行人員）' : `使用角色與人數 (共 ${(S.users || []).length} 種)`}<span class="req">*</span></span>
                  ${isAllBank ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
                </div>
                <div class="v5-tier-l3">
                  ${usersHtml({ hideHeader: true })}
                </div>
              </div>
            </div>
          </section>
        </div>
        <aside class="v3-flow-studio-right is-flow-inspector-col">
          <div class="v4-inspector-card v5-role-summary-card ${S._wCollapsed[1] ? 'is-panel-collapsed' : ''}" id="flowRoleSummaryWrap" aria-live="polite">
            ${renderFlowRoleSummaryPanelHtml()}
          </div>
        </aside>
      </div>

      <!-- 第 2 區雙欄：左「2. 流程圖編輯畫布」與右「流程即時摘要(含步驟與痛點一覽)」頂部 100% 水平對齊 -->
      <div class="v3-flow-studio is-flow-first">
        <div class="v3-flow-studio-left is-flow-canvas-col">
          <div class="workflow-diagram-preview-card v4-flow-canvas-card ${S._wCollapsed[2] ? 'is-collapsed' : ''}" id="flowDiagramPreviewWrap" data-workflow-stage="2">
            <div class="workflow-diagram-header v4-canvas-header-slim" id="v3-sec-2">
              <div class="workflow-diagram-title v5-canvas-title-with-badge">
                <span class="stage-num-badge ${s2Ok ? 'is-ok' : ''}">${s2Ok ? '✓' : '2'}</span>
                <div class="v5-canvas-title-text">
                  <h3 class="v5-step-title">現在怎麼做與 AI 改善</h3>
                  <span class="diagram-sub">點卡片開啟編輯・點 ＋ 加步驟或分支</span>
                </div>
              </div>
              <div class="v4-canvas-toolbar">
                ${s2Ok ? '<span class="v5-stage-ok-txt">✓ 已填妥</span>' : ''}
                <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-w-stage" data-stage-num="2">
                  ${S._wCollapsed[2] ? '展開' : '收合'}
                </button>
              </div>
            </div>
            <div class="v5-canvas-collapsed-summary ${s2Ok ? 'is-ok' : ''}">
              已建立 ${validSteps.length} 個主線步驟：${esc(stepSummaryText)}
            </div>
            <div class="v4-canvas-toolbar-tools v5-canvas-subtools" ${S._wCollapsed[2] ? 'hidden' : ''} style="display:${S._wCollapsed[2] ? 'none' : 'flex'};align-items:center;gap:8px;flex-wrap:wrap;margin:2px 0 10px">
              <div class="v4-step-count-mini" title="快速設定主線步驟數">
                <span>步驟</span>
                ${[1, 2, 3, 4, 5].map(n => `<button type="button" class="v4-step-num-pill ${curStepCount === n ? 'is-active' : ''}" data-act="set-step-count" data-count="${n}">${n}</button>`).join('')}
              </div>
              <div class="flow-mode-switch flow-density-switch" role="group" aria-label="流程卡片顯示密度">
                <button type="button" class="flow-mode-btn ${(S._flowDensity || 'full') !== 'bird' ? 'is-active' : ''}" data-flow-density="full" title="顯示角色、系統、痛點與覆核細節">完整</button>
                <button type="button" class="flow-mode-btn ${S._flowDensity === 'bird' ? 'is-active' : ''}" data-flow-density="bird" title="僅顯示步驟編號、名稱與 AI 標籤，一眼看清長流程全貌">鳥瞰</button>
              </div>
              <button type="button" class="btn btn-secondary btn-sm flow-fs-open-btn" data-act="open-flow-fullscreen" title="以 100% 原始大字全螢幕檢視完整痛點與覆核細節">預覽完整流程圖</button>
            </div>
            <div id="wFlowScenarioStrip" class="live-scenario-strip" hidden></div>
            ${renderWorkflowDiagramPreview({ detail: false })}
          </div>
          ${(() => {
            const inlineHtml = renderFlowEditModalInnerHtml();
            return `<div id="v5FlowEditModal" class="v5-flow-inline-editor" role="region" aria-label="編輯流程項目" ${(inlineHtml && !S._wCollapsed[2]) ? '' : 'hidden'}>
              <div class="v5-flow-inline-dialog" id="v5FlowEditModalDialog">${inlineHtml}</div>
            </div>`;
          })()}
        </div>
        <aside class="v3-flow-studio-right is-flow-inspector-col">
          <div class="v4-inspector-card v3-sticky-preview ${S._wCollapsed[2] ? 'is-panel-collapsed' : ''}" id="flowRightInspectorWrap" aria-live="polite">
            ${renderFlowRightPanelHtml()}
          </div>
        </aside>
      </div>
    ` : `
      <div class="v3-flow-studio">
        <div class="v3-flow-studio-left">
        <!-- 第 1 段：誰做這件事 -->
        <section id="v3-sec-1" class="workflow-stage-card ${S._wCollapsed[1] ? 'is-collapsed' : ''}" data-workflow-stage="1">
          ${stageHeader(1, '誰做這件事', '填寫實際執行此作業的角色與人數(非受影響對象)', s1Ok, sec1Summary)}
          <div class="workflow-stage-body">
            <div class="v5-tier-l2">
              <div class="v5-subsec-head">
                <span class="v5-subsec-title">${isAllBank ? '使用角色與人數（全行人員）' : `使用角色與人數 (共 ${(S.users || []).length} 種)`}<span class="req">*</span></span>
                ${isAllBank ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
              </div>
              <div class="v5-tier-l3">
                ${usersHtml({ hideHeader: true })}
              </div>
            </div>
          </div>
        </section>

        <!-- 第 2 段：現在怎麼做 -->
        <section id="v3-sec-2" class="workflow-stage-card ${S._wCollapsed[2] ? 'is-collapsed' : ''}" data-workflow-stage="2">
          ${stageHeader(2, '現在怎麼做與 AI 改善', '', s2Ok, `已建立 ${validSteps.length} 個主線步驟：${stepSummaryText}`)}
          <div class="workflow-stage-body">
            <div class="v5-tier-l2">
              ${workflowStepsHtml()}
            </div>
          </div>
        </section>
        </div>
        <aside class="v3-flow-studio-right">
          <div class="workflow-diagram-preview-card v3-sticky-preview ${(S._wCollapsed[1] && S._wCollapsed[2]) ? 'is-panel-collapsed' : ''}" id="flowDiagramPreviewWrap">
            <div class="workflow-diagram-header">
              <div class="workflow-diagram-title">
                <strong>即時流程圖預覽</strong>
                <span class="diagram-sub">點卡片編輯・點 ＋ 加步驟或分支</span>
              </div>
              <div class="v4-canvas-toolbar">
                <button type="button" class="btn btn-secondary btn-sm flow-fs-open-btn" data-act="open-flow-fullscreen" title="以 100% 原始大字全螢幕檢視完整痛點與覆核細節">預覽完整流程圖</button>
              </div>
            </div>
            <div id="wFlowScenarioStrip" class="live-scenario-strip" hidden></div>
            ${renderWorkflowDiagramPreview({ detail: false })}
          </div>
        </aside>
      </div>
    `);

    const mentorMultiCourseHtml = (mentorHas && !mentorOnly) ? `
      <div class="v3-flow-studio is-flow-first" style="margin-top:0">
        <div class="v3-flow-studio-left">
          <section class="form-section-card" style="margin-top:0">
            <div class="v5-subsec-head" style="margin-top:0">
              <span class="v5-subsec-title">04 對練機器人（AI Mentor）補充課程資料</span>
            </div>
            ${renderMentorCourseSectionHtml()}
          </section>
        </div>
        <aside class="v3-flow-studio-right" aria-hidden="true"></aside>
      </div>` : '';

    const benSummaryTxt = mentorHas
      ? `面向一：${tot.validRows ? `${fmtN(tot.totalFte, 2)} FTE` : '未估算'} ｜ 面向二：${stBen.isValid ? `${fmtN(stBen.fte, 2)} FTE` : '未估算'}`
      : (tot.validRows ? `預估年度效益：${fmtN(tot.totalFte, 2)} FTE(每月 ${fmtN(tot.totalMonthly)} 小時)` : ((S.form.benefit || '').trim() ? '已填寫質化效益說明' : '尚未填寫效益'));

    return head(node) + aiPartBannerHtml + statusStrip + modeSwitchBar + `
      <div class="workflow-container">
        ${upperStudioHtml}
        ${mentorMultiCourseHtml}

        <!-- 第 3 區獨立雙欄：左「3. 預期效益」⇄ 右「即時效益結算看板」 -->
        <div class="v3-flow-studio is-flow-first v3-benefit-studio">
          <div class="v3-flow-studio-left">
            <section id="v3-sec-4" class="workflow-stage-card ${S._wCollapsed[3] ? 'is-collapsed' : ''}" data-workflow-stage="3">
              ${stageHeader(3, '預期效益', '', s3Ok, benSummaryTxt)}
              <div class="workflow-stage-body">
                <div class="v5-tier-l2">
                  <div class="v5-subsec-head">
                    <span class="v5-subsec-title">${mentorHas ? '面向一：預期節省講師人力（教材準備與授課時數）' : '量化與質化效益'}<span class="req">*</span></span>
                    <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">
                      ${mentorOnly ? '' : `<button type="button" class="btn btn-secondary btn-sm v5-accent-outline-btn" data-act="import-workflow-benefits">
                        一鍵由改善步驟帶入
                      </button>`}
                      <button type="button" class="btn btn-secondary btn-sm" data-act="addbenefit">＋ 新增工作項目</button>
                    </div>
                  </div>
                  <div class="v5-tier-l3">
                    <div class="help" style="margin:0 0 8px">同批人參與多步驟時請分開估耗時</div>
                    ${benefitHtml(true, { hideHeader: true })}
                    ${mentorHas ? renderMentorStudentBenefitCardHtml() : ''}
                  </div>
                </div>
              </div>
            </section>
          </div>
          <aside class="v3-flow-studio-right">
            <div class="live-panel-card v3-sticky-preview ${S._wCollapsed[3] ? 'is-panel-collapsed' : ''}" id="wLiveBenefitPanel" aria-live="polite"></div>
          </aside>
        </div>

        <!-- 第 4 區獨立雙欄：左「4. 系統、機敏資料、操作介面與預算檢核」⇄ 右「系統與資源檢核看板」 -->
        <div class="v3-flow-studio is-flow-first v3-meta-studio">
          <div class="v3-flow-studio-left">
            <section id="v3-sec-5" class="workflow-stage-card ${S._wCollapsed[4] ? 'is-collapsed' : ''}" data-workflow-stage="4">
              ${stageHeader(4, '系統、機敏資料與預算', '', s4Ok, `系統：${S.form.hasSys || '未選'} ｜ 機敏資料：${S.form.hasPII || '未選'} ｜ 預算：${S.form.hasBudget || '未選'}`)}
              <div class="workflow-stage-body">
                <div class="v5-tier-l2">
                  ${metaInfoInnerHtml()}
                </div>
              </div>
            </section>
          </div>
          <aside class="v3-flow-studio-right">
            <div class="live-panel-card v3-sticky-preview ${S._wCollapsed[4] ? 'is-panel-collapsed' : ''}" id="wLiveMetaPanel" aria-live="polite"></div>
          </aside>
        </div>

      </div>
    ` + navBar(node.nextLabel || '下一步 →', { missingGate: true });
  }

  function updateW() {
    const e = wEval();
    e.secs.forEach(s => {
      const el = $('#lamp-' + s.key);
      if (el) { el.className = 'lamp ' + s.status; el.textContent = lampText[s.status]; }
    });
    const benLamp = $('#lamp-benefit');
    if (benLamp) {
      const totB = totalUserFte();
      const mentorHas = Boolean(hasMentorFn(S));
      const stBen = mentorHas ? mentorStudentBenFn(S) : null;
      const benOk = mentorHas
        ? (!stBen.isPartial && (totB.validRows > 0 || stBen.isValid || (S.form.benefit || '').trim().length >= 10))
        : (totB.validRows > 0 || (S.form.benefit || '').trim().length >= 10);
      benLamp.className = 'lamp ' + (benOk ? 'ok' : 'none');
      benLamp.textContent = benOk ? lampText.ok : lampText.none;
    }
    const stuBar = $('#mentorStudentCalcBar');
    if (stuBar) stuBar.innerHTML = renderMentorStudentCalcHtml();
    const combBar = $('#mentorCombinedTotalBar');
    if (combBar) combBar.innerHTML = renderMentorCombinedTotalHtml();
    const metaLamp = $('#lamp-meta');
    if (metaLamp) {
      const metaOk = Boolean(S.form.hasSys && S.form.hasPII);
      metaLamp.className = 'lamp ' + (metaOk ? 'ok' : 'none');
      metaLamp.textContent = metaOk ? lampText.ok : lampText.none;
    }
    const gate = $('#wGate');
    if (gate && !gate.hidden) {
      if (e.complete) {
        gate.hidden = true;
        gate.innerHTML = '';
      } else {
        const wasOpen = gate.querySelector('details')?.open ?? true;
        const missingCount = e.secs.filter(sec => sec.status !== 'ok')
          .reduce((count, sec) => count + sec.missing.length, 0);
        const missingList = e.secs.filter(sec => sec.status !== 'ok')
          .flatMap(sec => (sec.missing || []).map(m => `<li><a href="#" class="gate-missing-link" data-scroll-sec="${sec.key}">${esc(m)}</a></li>`)).join('');
        gate.innerHTML = `<details class="notice warn nav-gate-details" ${wasOpen ? 'open' : ''}><summary class="nav-gate-summary">⚠ 尚有 ${missingCount} 個項目未填寫完整(點擊項目快速跳轉)</summary><ul class="nav-gate-list">${missingList}</ul></details>`;
      }
    }
    if (isMentorExclFn(S)) {
      const roleWrap = $('#flowRoleSummaryWrap');
      if (roleWrap) roleWrap.innerHTML = renderFlowRoleSummaryPanelHtml();
    } else if ((S._wLayoutMode || 'flow') === 'flow') {
      updateFlowRightPanel();
    }
  }

    return {
      viewKmBenefit, availableRolePillsHtml, updateWorkflowDiagramPreview, openFlowStepEditor, setUserCountSafe, setStepCountSafe, importWorkflowToBenefits, doImportWorkflowToBenefits, viewW, updateW,
      collectFlatEditableSteps, updateFlowRightPanel, updateFlowEditModal, updateFlowQuickSetupBar
    };
  };
})(window);
