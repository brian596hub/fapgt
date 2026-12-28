/* ==========================================================================
   FAPGT — 首頁、分流、KM2.0 評估、基本資料與共用效益卡片畫面模組
   免建置純靜態，支援 file:// 直接開啟
   ========================================================================== */
(function (global) {
  'use strict';
  global.FAPGT_MODS = global.FAPGT_MODS || {};
  global.FAPGT_MODS.createViewForms = function (ctx) {
    const {
      F, N, $, $$, esc, fmtN, openDetailsSet, current, go, back,
      head, pendingTag, navBar, trail, fmtTime, toast,
      benefitPeriods, overallPeriods, MAX_FTE_UNIT_COST, isFinitePositive,
      benefitCalc, totalUserFte, totalExternalSystemCost, monthlyCasesState, totalMonthlyCases,
      fteStatusInfo, renderOcrApiCostBoxHtml
    } = ctx;
    const isSysNeeded = ctx.isSysNeededValue || (v => {
      const s = String(v || '').trim();
      return s === '需要（新建或串接系統）' || s === '架設或串接現有系統' || s === '是' || s === '有' || (s.includes('串接') && !s.includes('不'));
    });
    const isSysNone = ctx.isSysNoneValue || (v => {
      const s = String(v || '').trim();
      return s === '不需要' || s === '無' || s === '否' || s === '不需串接系統（獨立使用）';
    });
    const isPiiYes = ctx.isPiiYesValue || (v => {
      const s = String(v || '').trim();
      return s === '有機敏資料(含個資)' || s === '有個資' || s === '是' || s === '有' || s.startsWith('有，');
    });
    const isPiiNo = ctx.isPiiNoValue || (v => {
      const s = String(v || '').trim();
      return s === '無機敏資料(含個資)' || s === '無個資' || s === '否' || s === '無' || s.startsWith('無，');
    });
    const S = new Proxy({}, {
      get: (_, p) => ctx.getState()[p],
      set: (_, p, v) => { ctx.getState()[p] = v; return true; },
      has: (_, p) => p in ctx.getState(),
      ownKeys: () => Reflect.ownKeys(ctx.getState()),
      getOwnPropertyDescriptor: (_, p) => Reflect.getOwnPropertyDescriptor(ctx.getState(), p)
    });
  /* ---------- 首頁 ---------- */
  function viewIntro() {
    const has = S.history.length > 0;
    const pName = (S.form.projectName || '').trim();
    const curStepNode = current() ? N[current()] : null;
    const stepTitle = curStepNode ? (curStepNode.title || '填寫階段') : '初始階段';
    const shortStep = stepTitle.length > 18 ? stepTitle.slice(0, 18) + '…' : stepTitle;
    const savedTime = fmtTime(S.updatedAt);
    const resumeMeta = savedTime ? `自動暫存 ${savedTime}` : '';
    return `<div class="hero v5-hero">
      <h1>評估這項工作是否適合 AI 協助</h1>
      <p class="v5-hero-sub">回答幾個簡單問題，系統自動幫您判斷方向、試算效益，並產出可簽核的提案簡報。</p>
      <div class="intro-actions v5-intro-actions">
        ${has
          ? `<button class="btn btn-primary btn-lg v5-resume-btn" data-act="resume" type="button" title="${esc(pName ? `${pName}｜${stepTitle}` : stepTitle)}">
               <span class="v5-resume-btn-main">繼續上次進度 →</span>
               ${resumeMeta ? `<span class="v5-resume-btn-sub">${esc(resumeMeta)}</span>` : ''}
             </button>
             <button class="btn btn-secondary" data-act="new-proposal" type="button" title="保留原本草稿於草稿匣，直接開一份全新提案">＋ 開始新提案</button>`
          : `<button class="btn btn-primary btn-lg" data-act="begin" type="button">開始評估 →</button>`}
      </div>
      <div class="v5-intro-flow" aria-label="網站使用五步驟">
        ${(F.stages || []).map((st, idx) => `${idx > 0 ? '<span class="v5-flow-arrow" aria-hidden="true">→</span>' : ''}<div class="v5-flow-pill"><span class="v5-flow-num">${idx + 1}</span><span>${esc(st)}</span></div>`).join('')}
      </div>
      <div id="v5ShowcaseEntryWrap" class="v5-showcase-entry-wrap"></div>
    </div>`;
  }


  /* ---------- 知識檢索需求評估（單頁漸進式展開整合版） ---------- */
  function viewKmEval(node) {
    const userScope = S.choices.kmUserScope; // 'all' or 'dept'
    const docType = S.choices.kmDocType;     // 'faq_excel' or 'docs_multi'
    const platform = S.choices.kmPlatform;   // 'fubon_teams', 'km_platform', 'dept_teams', 'core_sys', 'other'
    const platformOther = S.form.kmPlatformOther || '';

    let pathCrumb = [];
    let recTitle = '請依序點選左側選項';
    let recDesc = '完成 3 題後將自動顯示推薦方案。';
    let targetAction = '';
    let btnText = '下一步 →';
    let canProceed = false;
    let drawioAlertHtml = '';

    if (userScope) {
      const scopeLabel = userScope === 'all' ? '全行使用' : '特定同仁';
      pathCrumb.push(scopeLabel);

      if (docType) {
        const docLabel = docType === 'faq_excel'
          ? '僅 FAQ 且格式為 Excel'
          : (docType === 'docs_with_web' ? '含文件與其他網站查詢' : '包含規章、手冊、FAQ 等多樣文件');
        pathCrumb.push(docLabel);
        const hasExternalWeb = docType === 'docs_with_web';
        const webAlertHtml = hasExternalWeb
          ? `<div class="km-decision-alert warn" style="margin-top:8px">⚠ <b>含其他網站來源提醒</b>：本案需另外查詢外部／其他網站(如理財學院)，後續需由智金處評估網頁擷取或串接可行性；下一頁【資料來源】請選擇「外部網站」並填寫網址。</div>`
          : '';

        if (platform) {
          let platformLabel = '';
          if (platform === 'fubon_teams') platformLabel = '富幫手 (TEAMS)';
          else if (platform === 'km_platform') platformLabel = 'KM 知識檢索平台(搜索與生成摘要)';
          else if (platform === 'dept_teams') platformLabel = 'TEAMS';
          else if (platform === 'core_sys') platformLabel = '原行內系統 (如業管系統)';
          else if (platform === 'other') {
            const customName = platformOther.trim();
            platformLabel = customName ? `其他(${customName})` : '其他(待填寫介面名稱)';
          }
          pathCrumb.push(platformLabel);

          if (userScope === 'all' && docType === 'faq_excel' && platform === 'fubon_teams') {
            recTitle = '推薦轉介：資訊總部 IT(公開 FAQ 富幫手)';
            recDesc = '資料為全行公開的標準化問答集，無須向智金處提案，請直接轉介「資訊總部 IT」申請上架富幫手。';
            drawioAlertHtml = `<div class="km-decision-alert info">
              <div style="font-weight:700;margin-bottom:4px">轉介結果：請洽「資訊總部 IT」</div>
              <div>1. 整理預計提供的標準化 FAQ 問答清冊(Excel)<br>2. 逕洽資訊總部 IT 確認富幫手申請、建置及驗測方式</div>
            </div>`;
            targetAction = 'go_out_faq';
            btnText = '下一步 →';
            canProceed = true;
          } else if (userScope === 'all' && (docType === 'docs_multi' || docType === 'docs_with_web') && platform === 'fubon_teams') {
            recTitle = '推薦方案：KM2.0 需求評估表';
            recDesc = hasExternalWeb
              ? '因除行內文件外還需查詢其他網站，需由智金處評估 KM2.0 檢索與網頁擷取方式後再介接富幫手。後續需填：文件清單(含網站網址)、使用角色與效益。'
              : '因包含長篇規章或手冊，需掛載進 KM2.0 檢索模型後再介接富幫手。後續需填：文件清單、使用角色與效益；產出：KM2.0 需求評估表(仍須送智金處評估)。';
            drawioAlertHtml = webAlertHtml;
            targetAction = 'go_km_benefit';
            btnText = '下一步 →';
            canProceed = true;
          } else if (userScope === 'all' && platform === 'km_platform') {
            recTitle = '推薦方案：KM2.0 需求評估表';
            recDesc = '全行於 KM 知識檢索平台使用。後續需填：文件清單、使用角色與效益；產出：KM2.0 需求評估表(仍須送智金處評估)。';
            drawioAlertHtml = webAlertHtml;
            targetAction = 'go_km_benefit';
            btnText = '下一步 →';
            canProceed = true;
          } else if (userScope === 'dept' && platform === 'km_platform') {
            recTitle = '推薦方案：KM2.0 需求評估表(特定同仁專用)';
            recDesc = '於 KM 知識檢索平台設定專用權限。後續需填：文件清單(含文件管理者、誰可以看到與更新頻率)、使用角色與效益；產出：KM2.0 需求評估表(須送智金處評估)。';
            drawioAlertHtml = `<div class="km-decision-alert info"><b>送案受理提醒</b>：本案為特定同仁專用，送件後將由智能金融處確認由對應科別評估受理。</div>` + webAlertHtml;
            targetAction = 'go_km_benefit';
            btnText = '下一步 →';
            canProceed = true;
          } else if (userScope === 'dept' && platform === 'dept_teams') {
            recTitle = '推薦方案：KM2.0 需求評估表(專用 TEAMS)';
            recDesc = '掛載於處部專屬 TEAMS 頻道，需進行通道介接與權限控管。後續需填：文件清單、使用角色與效益；產出：KM2.0 需求評估表(須送智金處評估)。';
            drawioAlertHtml = `<div class="km-decision-alert warn">⚠ <b>權限與系統串接提醒</b>：後續需另行提報權限設計與系統串接。</div>` + webAlertHtml;
            targetAction = 'go_km_benefit';
            btnText = '下一步 →';
            canProceed = true;
          } else if (userScope === 'dept' && platform === 'core_sys') {
            recTitle = '推薦方案：KM2.0 需求評估表(嵌入行內系統)';
            recDesc = '嵌入既有核心作業系統並透過 API 串接。後續需填：文件清單、使用角色與效益；產出：KM2.0 需求評估表(須送智金處評估)。';
            drawioAlertHtml = `<div class="km-decision-alert warn">⚠ <b>權限與系統串接提醒</b>：後續需另行提報權限設計與系統串接。</div>` + webAlertHtml;
            targetAction = 'go_km_benefit';
            btnText = '下一步 →';
            canProceed = true;
          } else if (platform === 'other') {
            const customName = platformOther.trim();
            recTitle = '推薦方案：KM2.0 需求評估表(自訂入口)';
            recDesc = `預計介接自訂入口${customName ? `「${customName}」` : ''}。後續需填：文件清單、使用角色與效益；產出：KM2.0 需求評估表(須送智金處評估)。`;
            drawioAlertHtml = `<div class="km-decision-alert warn">⚠ <b>權限與系統串接提醒</b>：後續需另行提報權限設計與系統串接。</div>` + webAlertHtml;
            targetAction = 'go_km_benefit';
            btnText = '下一步 →';
            canProceed = Boolean(customName);
          }
        }
      }
    }

    const crumbHtml = pathCrumb.length
      ? pathCrumb.map(c => `<span class="km-decision-crumb">${esc(c)}</span>`).join(' <span class="km-decision-arrow">➔</span> ')
      : '<span class="km-decision-crumb">尚未選擇</span>';

    return head(node) + `
      <div class="km-eval-container v3-km-studio">
        <div class="v3-km-left">
        <!-- 第 1 步：誰會用這個工具？ -->
        <section class="km-eval-card ${userScope ? 'is-active' : ''}" id="kmCard1">
          <div class="km-eval-head">
            <span class="km-eval-step-badge">1</span>
            <div>
              <h3 class="km-eval-title">誰會用這個工具？<span class="req">*</span></h3>
            </div>
          </div>
          <div class="km-eval-grid">
            <button type="button" class="km-eval-btn ${userScope === 'all' ? 'is-selected' : ''}" data-km-step="1" data-val="all">
              <div class="km-eval-btn-head">${userScope === 'all' ? '<span>✓</span>' : ''}<span>全行使用</span></div>
              <div class="km-eval-btn-desc">全行同仁皆可使用此工具(各份文件的可閱對象將於下一步文件清單確認)</div>
            </button>
            <button type="button" class="km-eval-btn ${userScope === 'dept' ? 'is-selected' : ''}" data-km-step="1" data-val="dept">
              <div class="km-eval-btn-head">${userScope === 'dept' ? '<span>✓</span>' : ''}<span>特定同仁</span></div>
              <div class="km-eval-btn-desc">僅限特定處部或授權角色使用此工具(不開放其他單位進入)</div>
            </button>
          </div>
        </section>

        <!-- 第 2 步：要查詢什麼資料？ -->
        <section class="km-eval-card ${docType ? 'is-active' : ''}" id="kmCard2" ${userScope ? '' : 'hidden'}>
          <div class="km-eval-head">
            <span class="km-eval-step-badge">2</span>
            <div>
              <h3 class="km-eval-title">要查詢什麼資料？<span class="req">*</span></h3>
            </div>
          </div>
          <div class="km-eval-grid">
            <button type="button" class="km-eval-btn ${docType === 'faq_excel' ? 'is-selected' : ''}" data-km-step="2" data-val="faq_excel">
              <div class="km-eval-btn-head">${docType === 'faq_excel' ? '<span>✓</span>' : ''}<span>僅 FAQ 且格式為 Excel</span></div>
              <div class="km-eval-btn-desc">已整理好的「問題／標準答案」Excel 表</div>
            </button>
            <button type="button" class="km-eval-btn ${docType === 'docs_multi' ? 'is-selected' : ''}" data-km-step="2" data-val="docs_multi">
              <div class="km-eval-btn-head">${docType === 'docs_multi' ? '<span>✓</span>' : ''}<span>包含規章、手冊、FAQ 等多樣文件</span></div>
              <div class="km-eval-btn-desc">Word／PDF 規章、作業手冊、商品文件、FAQ 等</div>
            </button>
            <button type="button" class="km-eval-btn ${docType === 'docs_with_web' ? 'is-selected' : ''}" data-km-step="2" data-val="docs_with_web">
              <div class="km-eval-btn-head">${docType === 'docs_with_web' ? '<span>✓</span>' : ''}<span>僅查外部／特定網站，或文件搭配網站查詢</span></div>
              <div class="km-eval-btn-desc">純外部／行內網站，或除行內文件外另需查詢特定網站(如理財學院)</div>
            </button>
          </div>
        </section>

        <!-- 第 3 步：從哪裡查詢？ -->
        <section class="km-eval-card ${platform ? 'is-active' : ''}" id="kmCard3" ${docType ? '' : 'hidden'}>
          <div class="km-eval-head">
            <span class="km-eval-step-badge">3</span>
            <div>
              <h3 class="km-eval-title">預計從哪裡查詢？<span class="req">*</span></h3>
            </div>
          </div>
          <div class="km-eval-grid">
            ${userScope === 'all' ? `
              <button type="button" class="km-eval-btn ${platform === 'fubon_teams' ? 'is-selected' : ''}" data-km-step="3" data-val="fubon_teams">
                <div class="km-eval-btn-head">${platform === 'fubon_teams' ? '<span>✓</span>' : ''}<span>富幫手 (TEAMS)</span></div>
                <div class="km-eval-btn-desc">行內現成 Teams 對話機器人</div>
              </button>
              <button type="button" class="km-eval-btn ${platform === 'km_platform' ? 'is-selected' : ''}" data-km-step="3" data-val="km_platform">
                <div class="km-eval-btn-head">${platform === 'km_platform' ? '<span>✓</span>' : ''}<span>KM 知識檢索平台</span></div>
                <div class="km-eval-btn-desc">行內知識檢索網頁(支援摘要)</div>
              </button>
              <button type="button" class="km-eval-btn ${platform === 'other' ? 'is-selected' : ''}" data-km-step="3" data-val="other">
                <div class="km-eval-btn-head">${platform === 'other' ? '<span>✓</span>' : ''}<span>其他(自行輸入)</span></div>
                <div class="km-eval-btn-desc">其他客製或專屬系統入口(另需串接)</div>
              </button>
            ` : `
              <button type="button" class="km-eval-btn ${platform === 'km_platform' ? 'is-selected' : ''}" data-km-step="3" data-val="km_platform">
                <div class="km-eval-btn-head">${platform === 'km_platform' ? '<span>✓</span>' : ''}<span>KM 知識檢索平台</span></div>
                <div class="km-eval-btn-desc">行內知識檢索網頁(可設專用權限)</div>
              </button>
              <button type="button" class="km-eval-btn ${platform === 'dept_teams' ? 'is-selected' : ''}" data-km-step="3" data-val="dept_teams">
                <div class="km-eval-btn-head">${platform === 'dept_teams' ? '<span>✓</span>' : ''}<span>處部專用 TEAMS</span></div>
                <div class="km-eval-btn-desc">專屬 Teams 頻道或機器人(另需串接)</div>
              </button>
              <button type="button" class="km-eval-btn ${platform === 'core_sys' ? 'is-selected' : ''}" data-km-step="3" data-val="core_sys">
                <div class="km-eval-btn-head">${platform === 'core_sys' ? '<span>✓</span>' : ''}<span>原行內系統 (如業管系統)</span></div>
                <div class="km-eval-btn-desc">嵌入既有業務系統(另需 API 串接)</div>
              </button>
              <button type="button" class="km-eval-btn ${platform === 'other' ? 'is-selected' : ''}" data-km-step="3" data-val="other">
                <div class="km-eval-btn-head">${platform === 'other' ? '<span>✓</span>' : ''}<span>其他(自行輸入)</span></div>
                <div class="km-eval-btn-desc">其他客製系統入口(另需串接)</div>
              </button>
            `}
          </div>

          <div class="field km-platform-other" id="kmPlatformOtherField" ${platform === 'other' ? '' : 'hidden'} style="margin-top:14px;background:#f7f6f3;padding:14px 16px;border-radius:8px;border:1px solid #e5e3df">
            <label class="lbl" for="kmPlatformOtherInput" style="font-weight:600;color:#1e293b">其他使用入口介面名稱<span class="req">*</span></label>
            <input id="kmPlatformOtherInput" type="text" value="${esc(platformOther)}" placeholder="例：客訴管理專用系統">
            <div class="field-example">範例：客訴管理專用系統、理賠自動化工作站、行動業務平板 App</div>
          </div>
        </section>
        </div>

        <aside class="v3-km-right">
        <!-- 即時分流診斷與決策卡片 -->
        <div class="km-eval-decision-card" id="kmDecisionCard">
          <div class="km-decision-head">
            <span class="km-decision-title">需求分流即時分析</span>
          </div>
          <div class="km-decision-path">
            <span>當前判斷路徑：</span>${crumbHtml}
          </div>
          <div class="km-decision-target">
            <h4>${esc(recTitle)}</h4>
            <p>${esc(recDesc)}</p>
            ${drawioAlertHtml}
          </div>
        </div>
        </aside>
      </div>
    ` + navBar(null, {
      right: `<button type="button" class="btn btn-primary" data-act="km-submit" data-target="${targetAction}" ${canProceed ? '' : 'disabled'}>${esc(btnText)}</button>`
    });
  }

  /* ---------- v3.2：專案名稱重複／相似檢查 ---------- */
  function normalizeProjName(str) {
    return String(str || '').replace(/[\s\-_—–・·（）()【】\[\]、，,。:：/／]+/g, '').toLowerCase();
  }

  function projectNameSimilarity(a, b) {
    if (!a || !b) return 0;
    if (a === b) return 1;
    if (a.length >= 4 && (b.includes(a) || a.includes(b))) {
      return Math.min(a.length, b.length) / Math.max(a.length, b.length) + 0.35;
    }
    const bigrams = (s) => {
      const set = new Set();
      for (let i = 0; i < s.length - 1; i++) set.add(s.slice(i, i + 2));
      return set;
    };
    const sa = bigrams(a), sb = bigrams(b);
    if (!sa.size || !sb.size) return 0;
    let inter = 0;
    sa.forEach(g => { if (sb.has(g)) inter++; });
    return (2 * inter) / (sa.size + sb.size);
  }

  function checkProjectNameDuplicate(rawName) {
    const q = normalizeProjName(rawName);
    const list = Array.isArray(window.EXISTING_PROJECTS) ? window.EXISTING_PROJECTS : [];
    if (q.length < 3 || !list.length) return { status: 'idle', exact: [], similar: [] };
    const exact = [];
    const similar = [];
    list.forEach(item => {
      const n = normalizeProjName(item.name);
      if (!n) return;
      if (n === q) {
        exact.push(item);
      } else {
        const sim = projectNameSimilarity(q, n);
        if (sim >= 0.45) similar.push({ ...item, sim });
      }
    });
    similar.sort((a, b) => b.sim - a.sim);
    if (exact.length) return { status: 'exact', exact, similar: similar.slice(0, 3) };
    if (similar.length) return { status: 'similar', exact: [], similar: similar.slice(0, 3) };
    return { status: 'ok', exact: [], similar: [] };
  }

  function renderProjectNameDupHtml(rawName) {
    const res = checkProjectNameDuplicate(rawName);
    if (res.status === 'idle') return '';
    const fmtItem = (it) => {
      const meta = [it.dept, it.year].filter(Boolean).join('／');
      return `<strong>${esc(it.name)}</strong>${meta ? ` <span class="pname-dup-meta">(${esc(meta)})</span>` : ''}`;
    };
    if (res.status === 'exact') {
      return `<div class="pname-dup-alert is-exact">
        <div><strong>⚠ 此專案名稱與既有案件重複：</strong>${res.exact.map(fmtItem).join('、')}</div>
        <div class="pname-dup-hint">請調整名稱以利區隔，或確認本案是否屬於既有案件擴充。</div>
      </div>`;
    }
    if (res.status === 'similar') {
      return `<div class="pname-dup-alert is-similar">
        <div><strong>提醒：發現名稱相近的既有案件</strong></div>
        <ul>${res.similar.map(it => `<li>${fmtItem(it)}</li>`).join('')}</ul>
        <div class="pname-dup-hint">若屬不同業務場景可繼續使用；若為同案延伸建議改走既有案件擴充或與窗口確認。</div>
      </div>`;
    }
    return `<div class="pname-dup-alert is-ok">✓ 尚未發現重複或相近的既有專案名稱</div>`;
  }

  /* ---------- [P4-1] 專案命名與單位視圖 ---------- */
  function viewStart(node) {
    const pName = S.form.projectName || '';
    const charLen = pName.length;
    let counterCls = '';
    if (charLen > 15) counterCls = 'over';
    else if (charLen >= 12) counterCls = 'warn';

    const chips = [
      '放款經辦 智能合約審核',
      '客服 智能知識檢索',
      '風控人員 異常交易偵測',
      '理財經辦 理財報告生成',
      '法遵人員 法規異動檢核'
    ];

    const useUnitsHtml = (S.form.useUnits || []).map((u, i) => `
      <div class="use-unit-item-card" data-use-unit-index="${i}">
        <div class="use-unit-item-header">
          <div style="display:flex;align-items:center;gap:8px"><span class="ocr-gs-num">${i + 1}</span><strong>使用單位</strong></div>
          ${(S.form.useUnits || []).length > 1 ? `<button type="button" class="btn-icon" data-act="del-use-unit" data-use-unit-index="${i}" aria-label="刪除第 ${i + 1} 個使用單位">✕</button>` : ''}
        </div>
        <div class="grid-3">
          <div class="field" data-field="useDivision_${i}" style="margin-bottom:0">
            <label class="lbl">使用所屬總處<span class="req">*</span></label>
            <input type="text" data-use-unit="${i}" data-uuk="division" value="${esc(u.division || '')}" placeholder="例：個人金融總處">
          </div>
          <div class="field" data-field="useDept_${i}" style="margin-bottom:0">
            <label class="lbl">使用處部<span class="req">*</span></label>
            <input type="text" data-use-unit="${i}" data-uuk="dept" value="${esc(u.dept || '')}" placeholder="例：授信管理處">
          </div>
          <div class="field" data-field="useTesterName_${i}" style="margin-bottom:0">
            <label class="lbl">預計驗測人員類別<span class="req">*</span></label>
            <input type="text" data-use-unit="${i}" data-uuk="testerName" value="${esc(u.testerName || '')}" placeholder="例：RM、ARM、放款經辦">
          </div>
        </div>
      </div>
    `).join('');

    return head(node) + `
      <div class="v3-split-2col v3-stack">
      <div class="v3-split-left">
      <div class="form-section-card primary-card" id="v5-start-name">
        <div class="form-section-header">
          <h3 class="v5-step-title"><span class="num-badge">1</span>提案名稱與目標</h3>
        </div>
        <div class="field" data-field="projectName">
          <div class="pname-input-head">
            <label class="lbl" style="margin:0">專案名稱（2～15 字）<span class="req">*</span></label>
            <span class="char-counter ${charLen === 1 ? 'over' : counterCls}" id="pNameCounter">${charLen} / 15 字${charLen > 15 ? '(超過 15 字將無法繼續)' : (charLen === 1 ? '(至少需 2 個字)' : '')}</span>
          </div>
          <div class="pname-input-row">
            <input type="text" data-k="projectName" value="${esc(pName)}" placeholder="例：放款經辦文件審查">
          </div>
          <div id="pNameDupCheck" class="pname-dup-check">${renderProjectNameDupHtml(pName)}</div>
          <div class="field-example"><strong>格式：</strong>誰使用＋希望改善什麼(例如：放款經辦文件審查、客服知識查詢)</div>

          <details class="naming-examples-dropdown" style="margin-top:8px;border:none;background:transparent;padding:2px 0">
            <summary style="font-size:12.5px;color:#686660;font-weight:500">? 查看命名範例與 4 項自我檢核原則</summary>
            <div style="padding:10px 14px 12px;margin-top:6px;background:#faf9f6;border:1px solid #ebe8e1;border-radius:8px">
              <div style="font-size:12.5px;color:var(--muted);margin-bottom:6px">命名範例參考 (請依實際業務自行填寫)：</div>
              <div class="naming-chips" style="margin-bottom:12px">
                ${chips.map(c => `<span class="naming-chip is-ref" style="cursor:default">${esc(c)}</span>`).join('')}
              </div>
              <div style="font-size:12.5px;color:#334155">
                <strong>4 項自我檢核原則：</strong>① 明確對象 (含角色或部門)｜② 具體場景 (如 OCR、知識檢索)｜③ 2～15 個字｜④ 避免空泛 (如只寫「AI 專案」)
              </div>
            </div>
          </details>
        </div>
        <details class="v5-opt-fold" ${(S.form.projectGoal || '').trim() ? 'open' : ''}>
          <summary>＋ 補充一句話專案目標 <span class="badge-opt">選填</span></summary>
          <div class="field" style="margin:8px 0 0">
            <textarea class="auto-grow-ta" rows="1" data-k="projectGoal" placeholder="例：降低人工登打耗時與錯誤率、提升前線查詢回覆效率(有填會自動帶入簡報主頁)">${esc(S.form.projectGoal || '')}</textarea>
          </div>
        </details>
      </div>

      <div class="form-section-card" id="v5-start-contact">
        <div class="form-section-header v5-contact-header">
          <h3 class="v5-step-title"><span class="num-badge">2</span>提案單位與聯絡資訊</h3>
          ${(() => {
            if (document.body.classList.contains('is-demo-readonly')) return '';
            const last = typeof ctx.loadLastContact === 'function' ? ctx.loadLastContact() : null;
            if (!last) return '';
            const isSame = ['division', 'dept', 'section', 'name', 'ext'].every(k => String(S.form[k] || '').trim() === String(last[k] || '').trim());
            if (isSame) return '';
            const preview = [last.dept || last.division, last.name].filter(Boolean).join('・');
            return `<button type="button" class="btn btn-secondary btn-sm v5-reuse-contact-btn" data-act="apply-last-contact" title="一鍵填入上次聯絡資訊：${esc(preview)}">↺ 沿用上次聯絡人${preview ? `(${esc(preview.slice(0, 14))})` : ''}</button>`;
          })()}
        </div>
        <div class="v3-grid-3" style="margin-bottom:10px">
          <div class="field" data-field="division" style="margin-bottom:0"><label class="lbl">提案總處／總部<span class="req">*</span></label><input type="text" data-k="division" value="${esc(S.form.division || '')}" placeholder="例：作業服務總部"></div>
          <div class="field" data-field="dept" style="margin-bottom:0"><label class="lbl">處部<span class="req">*</span></label><input type="text" data-k="dept" value="${esc(S.form.dept || '')}" placeholder="例：信託業務處"></div>
          <div class="field" data-field="section" style="margin-bottom:0"><label class="lbl">科別<span class="req">*</span></label><input type="text" data-k="section" value="${esc(S.form.section || '')}" placeholder="例：信託作業科"></div>
        </div>
        <div class="v3-grid-2 v3-contact-grid">
          <div class="field" data-field="name" style="margin-bottom:0"><label class="lbl">聯絡人(提案窗口姓名)<span class="req">*</span></label><input type="text" data-k="name" value="${esc(S.form.name || '')}" placeholder="例：王小明"></div>
          <div class="field" data-field="ext" style="margin-bottom:0"><label class="lbl">電話(外線／分機)<span class="req">*</span></label><input type="text" data-k="ext" value="${esc(S.form.ext || '')}" placeholder="例：02-2755-1399 #1234 或分機 12345"></div>
        </div>
      </div>

      </div>
      <div class="v3-split-right">
      <!-- 使用單位設定 -->
      <div class="form-section-card" id="v5-start-unit" data-field="useSameUnit">
        <div class="form-section-header">
          <h3 class="v5-step-title"><span class="num-badge">3</span>這個 AI 工具會給誰使用？<span class="req">*</span></h3>
        </div>
        <div class="use-unit-card" style="border:none;padding:0;background:none;box-shadow:none;margin-top:0">
          ${(() => {
            const isKmDeptOnly = S.choices.kmUserScope === 'dept' || S._pendingOutcome === 'out_km_interview';
            if (isKmDeptOnly && S.form.useSameUnit === 'all') S.form.useSameUnit = '';
            return `<div class="v5-seg-group" role="radiogroup" aria-label="這個 AI 工具會給誰使用" style="margin-bottom:6px">
              <label class="v5-seg-opt ${S.form.useSameUnit === 'yes' ? 'is-active' : ''}"><input type="radio" name="useSameUnit" value="yes" ${S.form.useSameUnit === 'yes' ? 'checked' : ''}><span>提案單位自己使用</span></label>
              ${isKmDeptOnly ? '' : `<label class="v5-seg-opt ${S.form.useSameUnit === 'all' ? 'is-active' : ''}"><input type="radio" name="useSameUnit" value="all" ${S.form.useSameUnit === 'all' ? 'checked' : ''}><span>全行使用</span></label>`}
              <label class="v5-seg-opt ${S.form.useSameUnit === 'no' ? 'is-active' : ''}"><input type="radio" name="useSameUnit" value="no" ${S.form.useSameUnit === 'no' ? 'checked' : ''}><span>其他特定單位也會使用</span></label>
            </div>${isKmDeptOnly ? '<div class="hint" style="margin-bottom:8px">※ 前一步已選擇「限特定處部／特定同仁」專用型，故不提供「全行使用」選項。</div>' : ''}`;
          })()}

          <div id="diffUnitBox" class="diff-unit-box" ${S.form.useSameUnit === 'no' ? '' : 'hidden'}>
            <div class="notice info" style="margin-top:6px">
              請填寫實際使用單位及預計參與驗測的人員類別(例如 RM、ARM、放款經辦等)；可新增多個使用單位。
            </div>
            <div class="use-units-list">
              ${useUnitsHtml}
            </div>
            <button type="button" class="btn btn-secondary btn-sm" data-act="add-use-unit" style="margin-top:6px">＋ 新增使用單位</button>
          </div>
        </div>
      </div>
      </div>
      </div>
    ` + navBar(node.nextLabel || '完成並產生結果建議 →');
  }

  /* ---------- 一般表單 ---------- */
  function fieldHtml(f) {
    const v = S.form[f.key] || '';
    const reqTag = f.required ? '<span class="req">*</span>' : '<span class="badge-opt">選填</span>';
    const minLenHint = f.minLen ? `<div class="field-example">請簡述具體內容(至少 ${Number(f.minLen)} 個字)</div>` : '';
    let input;
    if (f.type === 'textarea') input = `<textarea data-k="${f.key}" placeholder="${esc(f.placeholder || '')}">${esc(v)}</textarea>`;
    else if (f.type === 'radio') input = `<div class="v5-seg-group" role="radiogroup" aria-label="${esc(f.label)}">${f.options.map(o => {
      const isChecked = f.key === 'hasSys'
        ? (v === o || (isSysNeeded(v) && isSysNeeded(o)) || (isSysNone(v) && isSysNone(o)))
        : (f.key === 'hasPII'
            ? (v === o || (isPiiYes(v) && isPiiYes(o)) || (isPiiNo(v) && isPiiNo(o)))
            : (v === o));
      return `<label class="v5-seg-opt ${isChecked ? 'is-active' : ''}"><input type="radio" name="${f.key}" data-k="${f.key}" value="${esc(o)}" ${isChecked ? 'checked' : ''}><span>${esc(o)}</span></label>`;
    }).join('')}</div>`;
    else input = `<input type="text" data-k="${f.key}" value="${esc(v)}" placeholder="${esc(f.placeholder || '')}">`;
    return `<div class="field" data-field="${f.key}">
      <label class="lbl">${esc(f.label)}${reqTag}</label>${input}
      ${f.help ? `<div class="field-example">${esc(f.help)}</div>` : minLenHint}
    </div>`;
  }
  function viewForm(node) {
    if (node === N.meta_info) return viewMetaInfo(node);
    const fs = node.fields || [];
    const short = fs.filter(f => !f.type && !f.minLen && !f.placeholder?.includes('\n'));
    const rest = fs.filter(f => !short.includes(f));
    return head(node) +
      (short.length > 2 ? `<div class="grid-2">${short.map(fieldHtml).join('')}</div>` : short.map(fieldHtml).join('')) +
      rest.map(fieldHtml).join('') +
      navBar(node.nextLabel || '下一步 →');
  }

  function userInterfaceFoldHtml() {
    return `<details class="v5-opt-fold" ${(S.form.channel || '').trim() ? 'open' : ''} style="margin-top:12px">
        <summary>＋ 使用者操作介面 <span class="badge-opt">選填</span></summary>
        <div class="field" data-field="channel" style="margin:8px 0 0">
          <textarea class="auto-grow-ta" rows="2" data-k="channel" data-w="1" placeholder="例：Teams 對話視窗輸入文字、系統介面內部鑲嵌頁面、跳出視窗…">${esc(S.form.channel || '')}</textarea>
        </div>
      </details>`;
  }

  function metaInfoInnerHtml() {
    const fields = N.meta_info.fields;
    const extTotal = totalExternalSystemCost();
    const systemRows = S.systems.map((row, i) => {
      const isExt = row.devType === '外部廠商開發';
      const isPendingDev = row.devType === '尚待確認';
      return `<div class="sys-item-card" data-sys-row="${i}">
        <div class="sys-item-grid">
          <div class="benefit-field">
            <label>系統名稱<span class="req">*</span></label>
            <input type="text" data-resource="system" data-index="${i}" data-key="name" aria-label="第 ${i + 1} 筆系統名稱" value="${esc(row.name)}" placeholder="例：個金徵審系統">
          </div>
          <div class="benefit-field">
            <label>廠商名稱或 IT 窗口<span data-sys-vendor-req="${i}">${isPendingDev ? '<span class="badge-opt">選填</span>' : '<span class="req">*</span>'}</span></label>
            <input type="text" data-resource="system" data-index="${i}" data-key="vendor" aria-label="第 ${i + 1} 筆廠商名稱或 IT 窗口" value="${esc(row.vendor)}" placeholder="例：企金系統科或廠商名稱">
          </div>
          <div class="benefit-field">
            <label>既有／新建<span class="req">*</span></label>
            <div class="v5-seg-group" role="radiogroup" aria-label="第 ${i + 1} 筆系統狀態">
              <label class="v5-seg-opt ${(row.status === '既有' || row.status === '既有系統') ? 'is-active' : ''}">
                <input type="radio" name="sysStatus_${i}" data-resource="system" data-index="${i}" data-key="status" value="既有" ${(row.status === '既有' || row.status === '既有系統') ? 'checked' : ''}>
                <span>既有系統</span>
              </label>
              <label class="v5-seg-opt ${(row.status === '新建' || row.status === '新建系統') ? 'is-active' : ''}">
                <input type="radio" name="sysStatus_${i}" data-resource="system" data-index="${i}" data-key="status" value="新建" ${(row.status === '新建' || row.status === '新建系統') ? 'checked' : ''}>
                <span>新建系統</span>
              </label>
            </div>
          </div>
          <div class="benefit-field">
            <label>開發方式<span class="req">*</span></label>
            <div class="v5-seg-group v5-seg-cols-3" role="radiogroup" aria-label="第 ${i + 1} 筆開發方式">
              <label class="v5-seg-opt ${row.devType === '行內 IT 開發' ? 'is-active' : ''}">
                <input type="radio" name="sysDevType_${i}" data-resource="system" data-index="${i}" data-key="devType" value="行內 IT 開發" ${row.devType === '行內 IT 開發' ? 'checked' : ''}>
                <span>行內 IT 開發</span>
              </label>
              <label class="v5-seg-opt ${row.devType === '外部廠商開發' ? 'is-active' : ''}">
                <input type="radio" name="sysDevType_${i}" data-resource="system" data-index="${i}" data-key="devType" value="外部廠商開發" ${row.devType === '外部廠商開發' ? 'checked' : ''}>
                <span>外部廠商開發</span>
              </label>
              <label class="v5-seg-opt ${isPendingDev ? 'is-active' : ''}">
                <input type="radio" name="sysDevType_${i}" data-resource="system" data-index="${i}" data-key="devType" value="尚待確認" ${isPendingDev ? 'checked' : ''}>
                <span>尚待確認</span>
              </label>
            </div>
          </div>
          <div class="benefit-field" data-sys-cost-wrap="${i}" ${isExt ? '' : 'hidden'}>
            <label>外部廠商開發費用(元)<span class="req">*</span></label>
            <input type="number" min="0" step="any" data-resource="system" data-index="${i}" data-key="devCost" aria-label="第 ${i + 1} 筆外部廠商開發費用" value="${esc(row.devCost ?? '')}" placeholder="例：500000">
          </div>
        </div>
        ${S.systems.length > 1 ? `<button type="button" class="btn-icon sys-item-del" data-act="del-resource" data-resource="system" data-index="${i}" aria-label="移除第 ${i + 1} 筆系統" title="移除系統">✕</button>` : ''}
      </div>`;
    }).join('');

    const piiRows = S.piiItems.map((row, i) => `<tr>
      <td data-label="資料類型"><textarea class="auto-grow-ta" rows="1" data-resource="pii" data-index="${i}" data-key="type" aria-label="第 ${i + 1} 筆機敏資料類型" placeholder="例：客戶姓名、身分證字號、財務／信用資料、未公開內部機密文件">${esc(row.type)}</textarea></td>
      <td class="resource-remove"><button type="button" class="btn-icon" data-act="del-resource" data-resource="pii" data-index="${i}" aria-label="移除第 ${i + 1} 筆機敏資料類型" ${S.piiItems.length === 1 ? 'disabled' : ''}>✕</button></td>
    </tr>`).join('');

    return fieldHtml(fields[0]) + `
      <section class="resource-detail" data-resource-section="system" ${isSysNeeded(S.form.hasSys) ? '' : 'hidden'}>
        <div class="resource-detail-head">
          <h3>系統串接明細<span class="req">*</span></h3>
          <button type="button" class="btn btn-secondary btn-sm" data-act="add-resource" data-resource="system">＋ 新增系統</button>
        </div>
        <div class="sys-items-list">${systemRows}</div>
        <div class="sys-ext-cost-summary" id="sysExtCostSummary" ${extTotal > 0 ? '' : 'hidden'}>
          外部廠商開發費用合計：<strong>$${fmtN(Math.round(extTotal), 0)} 元</strong> (將自動計入效益說明與簡報)
        </div>
      </section>` + fieldHtml(fields[1]) + `
      <section class="resource-detail" data-resource-section="pii" ${isPiiYes(S.form.hasPII) ? '' : 'hidden'}>
        <div class="resource-detail-head"><h3>機敏資料(含個資)明細<span class="req">*</span></h3><button type="button" class="btn btn-secondary btn-sm" data-act="add-resource" data-resource="pii">＋ 新增資料類型</button></div>
        <div class="table-wrap"><table class="resource-table pii-table"><thead><tr><th>資料類型<span class="req">*</span></th><th><span class="sr-only">移除</span></th></tr></thead><tbody>${piiRows}</tbody></table></div>
      </section>
      <div class="v5-meta-opt-group" style="margin-top:16px;padding-top:14px;border-top:1px dashed #e5e3df">
        <div style="font-size:12.5px;font-weight:700;color:#686660;margin-bottom:10px">選填補充項目</div>` + (fields[2] ? fieldHtml(fields[2]) : '') + `
      <section class="resource-detail" data-resource-section="budget" ${S.form.hasBudget === '有預算' ? '' : 'hidden'}>
        <div class="field" data-field="budgetInfo" style="margin-bottom:0">
          <label class="lbl">預算金額或預算編號 <span class="badge-opt">選填</span></label>
          <input type="text" data-k="budgetInfo" value="${esc(S.form.budgetInfo || '')}" placeholder="例：預算 150 萬元 或 預算編號 2026-AI-001 (擇一填寫即可)">
        </div>
      </section>
      ${userInterfaceFoldHtml()}
      </div>`;
  }

  function viewMetaInfo(node) {
    return head(node) + `
      <div class="form-section-card">
        ${metaInfoInnerHtml()}
      </div>` + navBar(node.nextLabel || '下一步 →');
  }

  function systemSummaryText() {
    if (!isSysNeeded(S.form.hasSys)) return '';
    return S.systems.map(row => [
      row.name,
      row.status,
      row.devType,
      row.vendor ? `窗口/廠商：${row.vendor}` : '',
      row.devType === '外部廠商開發' && Number(row.devCost) > 0 ? `開發費：$${fmtN(Math.round(Number(row.devCost)), 0)}` : ''
    ].filter(Boolean).join('／')).filter(Boolean).join('；');
  }
  function piiSummaryText() {
    if (!isPiiYes(S.form.hasPII)) return '';
    return S.piiItems.map(row => String(row.type || '').trim()).filter(Boolean).join('；');
  }

  function validateResourceRows() {
    if (isSysNeeded(S.form.hasSys)) {
      const section = $('[data-resource-section="system"]');
      $$('[data-resource][data-key]', section).forEach(el => el.classList.remove('invalid'));
      let first = null;
      S.systems.forEach((row, i) => {
        const reqKeys = row.devType === '尚待確認' ? ['name', 'status', 'devType'] : ['name', 'status', 'devType', 'vendor'];
        reqKeys.forEach(key => {
          if (String(row[key] || '').trim()) return;
          const input = $(`[data-resource="system"][data-index="${i}"][data-key="${key}"]`, section);
          input?.classList.add('invalid');
          first ||= input;
        });
        if (row.devType === '外部廠商開發') {
          const c = Number(row.devCost);
          if (row.devCost === '' || row.devCost == null || !Number.isFinite(c) || c < 0) {
            const input = $(`[data-resource="system"][data-index="${i}"][data-key="devCost"]`, section);
            input?.classList.add('invalid');
            first ||= input;
          }
        }
      });
      if (first) {
        first.scrollIntoView({ behavior: 'smooth', block: 'center' });
        first.focus();
        toast('請完整填寫系統串接明細(外部廠商開發須填寫預估開發費用)');
        return false;
      }
    }
    if (isPiiYes(S.form.hasPII)) {
      const section = $('[data-resource-section="pii"]');
      $$('[data-resource][data-key]', section).forEach(el => el.classList.remove('invalid'));
      let first = null;
      S.piiItems.forEach((row, i) => {
        if (String(row.type || '').trim()) return;
        const input = $(`[data-resource="pii"][data-index="${i}"][data-key="type"]`, section);
        input?.classList.add('invalid');
        first ||= input;
      });
      if (first) {
        first.scrollIntoView({ behavior: 'smooth', block: 'center' });
        first.focus();
        toast('請完整填寫機敏資料(含個資)資料類型');
        return false;
      }
    }
    return true;
  }

  function validateFields(fields) {
    let ok = true, first = null;
    fields.forEach(f => {
      const el = $(`[data-field="${f.key}"]`);
      if (!el) return;
      $('.err', el) && $('.err', el).remove();
      el.classList.remove('invalid');
      const v = (S.form[f.key] || '').trim();
      let msg = '';
      if (f.required && !v) msg = '此欄位為必填';
      else if (f.minLen && v.length < f.minLen) msg = `請再具體一些(至少 ${f.minLen} 個字)`;
      if (msg) {
        ok = false; first = first || el;
        el.classList.add('invalid');
        el.insertAdjacentHTML('beforeend', `<div class="err">${msg}</div>`);
        const inp = $('input, textarea, select', el);
        if (inp) {
          inp.classList.remove('highlight-pulse');
          void inp.offsetWidth;
          inp.classList.add('highlight-pulse');
        }
      }
    });
    if (first) {
      first.scrollIntoView({ behavior: 'smooth', block: 'center' });
      const firstInput = $('input, textarea, select', first);
      if (firstInput) {
        try { firstInput.focus({ preventScroll: true }); } catch (_) { firstInput.focus(); }
      }
    }
    return ok;
  }

  /* ---------- 單選題 ---------- */
  function viewScenarioChoice(id, node) {
    const selected = Array.isArray(S.choices.scenario)
      ? S.choices.scenario
      : (S.choices.scenario ? [S.choices.scenario] : []);

    const mainOpts = node.options.filter(o => o.id !== 'unknown');
    const unknownOpt = node.options.find(o => o.id === 'unknown');
    const optCards = mainOpts.map(o => {
      const isSel = selected.includes(o.id);
      return `
        <div class="opt scenario-opt-card ${isSel ? 'selected' : ''}" data-scenario-opt="${esc(o.id)}" role="checkbox" tabindex="0" aria-checked="${isSel}">
          <div class="scenario-card-header">
            <span class="opt-label">${esc(o.label)}</span>
            <span class="scenario-check-badge">${isSel ? '✓ 已勾選' : '＋ 勾選'}</span>
          </div>
          <div class="scenario-card-body">
            ${o.sublabel ? `<div class="scenario-sublabel">${esc(o.sublabel)}</div>` : ''}
            ${o.example ? `<div class="opt-ex">例：${esc(o.example)}</div>` : (o.desc ? `<div class="opt-desc">${esc(o.desc)}</div>` : '')}
            ${(o.desc && o.example) || o.moreExample ? `<details class="scenario-more-details" data-keep-open="scenario-more-${esc(o.id)}" ${openDetailsSet.has('scenario-more-' + o.id) ? 'open' : ''}><summary>說明與範例</summary><p>${o.desc ? esc(o.desc) : ''}${o.moreExample ? `<br>更多：${esc(o.moreExample)}` : ''}</p></details>` : ''}
          </div>
        </div>
      `;
    }).join('');
    const unknownBar = unknownOpt ? (() => {
      const isSel = selected.includes('unknown');
      return `<div class="opt scenario-unknown-bar ${isSel ? 'selected' : ''}" data-scenario-opt="unknown" role="checkbox" tabindex="0" aria-checked="${isSel}">
                <strong class="opt-label" style="margin:0;font-size:13.5px">${esc(unknownOpt.label)}</strong>
        <span class="scenario-unknown-desc">(若以上皆不符合，點選此項進入其他評估管道)</span>
        <span class="scenario-check-badge" style="margin-left:auto">${isSel ? '✓ 已勾選' : '＋ 勾選'}</span>
      </div>`;
    })() : '';

    let guideHtml = '';
    const nextBtnLabel = '下一步 →';
    let disableNext = false;

    if (selected.length === 0) {
      guideHtml = '<div class="notice info" id="scenarioNotice">請至少勾選 1 項場景，再點選「下一步」。</div>';
      disableNext = true;
    } else if (selected.length === 1) {
      const opt = node.options.find(o => o.id === selected[0]) || {};
      if (opt.id === 'km') {
        guideHtml = `<div class="notice tip" id="scenarioNotice"><b>✓ ${esc(opt.label)}</b>：下一步回答 3 題，判斷知識庫方案。</div>`;
      } else if (opt.id === 'ocr') {
        guideHtml = `<div class="notice tip" id="scenarioNotice"><b>✓ ${esc(opt.label)}</b>：下一步填寫文件規格與辨識文件輸入輸出。</div>`;
      } else if (opt.id === 'call') {
        guideHtml = `<div class="notice tip" id="scenarioNotice"><b>✓ 專責窗口：</b>請洽「作服總部 作業智能規劃科」辦理，免填本系統提案表。</div>`;
      } else if (opt.id === 'unknown') {
        guideHtml = `<div class="notice tip" id="scenarioNotice">將引導聯繫窗口協助評估，或改填一般需求申請表。</div>`;
      } else {
        guideHtml = `<div class="notice tip" id="scenarioNotice"><b>✓ ${esc(opt.label)}</b>：下一步填寫作業流程與效益。</div>`;
      }
    } else {
      const selectedOpts = node.options.filter(o => selected.includes(o.id));
      const labels = selectedOpts.map(o => o.label).join(' ＋ ');
      const lostFast = selectedOpts.filter(o => ['km', 'ocr', 'call'].includes(o.id)).map(o => o.label);
      guideHtml = `
        <div class="notice warn" id="scenarioNotice">
          <b>複選 ${selected.length} 項，將改走「一般需求申請表」</b>(${esc(labels)})
          ${lostFast.length ? `<br>提醒：「${esc(lostFast.join('、'))}」需單選才能走快速通道。` : ''}
        </div>
      `;
    }

    return head(node) +
      `<div class="options grid scenario-grid v3-scenario-4x2">${optCards}</div>` +
      unknownBar +
      (guideHtml ? `<div class="v3-scenario-guide" style="margin-top:12px">${guideHtml}</div>` : '') +
      navBar(nextBtnLabel, { disabled: disableNext });
  }

  /* ---------- v3.2：Outlook 草稿、文字下載、複製、未來 Webhook 接口與問題回報 ---------- */
  function openMailtoDraft({ to = '', subject = '', body = '' }) {
    const MAX_BODY = 1750;
    let safeBody = String(body || '');
    if (safeBody.length > MAX_BODY) {
      safeBody = safeBody.slice(0, MAX_BODY) + '\n\n(內容較長已截斷，完整內容請改用「複製信件內容」或「下載摘要」貼上)';
    }
    const mailto = `mailto:${encodeURIComponent(to || '')}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(safeBody)}`;
    const a = document.createElement('a');
    a.href = mailto;
    document.body.appendChild(a);
    a.click();
    a.remove();
    toast(to ? '已開啟 Outlook 草稿，請確認內容後寄出' : '已開啟 Outlook 草稿(收件人請手動填入窗口信箱)');
  }

  function downloadTextFile(filename, content) {
    const blob = new Blob(['\uFEFF' + String(content || '')], { type: 'text/plain;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
    toast(`已下載 ${filename}`);
  }

  function copyTextToClipboard(text, successMsg = '已複製內容到剪貼簿') {
    const str = String(text || '');
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(str).then(() => toast(successMsg)).catch(() => {
        fallbackCopyText(str, successMsg);
      });
    } else {
      fallbackCopyText(str, successMsg);
    }
  }

  function fallbackCopyText(str, successMsg) {
    const ta = document.createElement('textarea');
    ta.value = str;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); toast(successMsg); }
    catch { toast('複製失敗，請手動選取複製'); }
    ta.remove();
  }

  function postIntegrationWebhook(url, payload) {
    if (window.FAPGT_INTEGRATIONS?.postWebhook) {
      return window.FAPGT_INTEGRATIONS.postWebhook(url, payload, F.meta?.version || '');
    }
    return Promise.resolve(false);
  }

  function referralContactKey(routeId) {
    const map = {
      pred: 'predModel',
      rule_sys: 'itRpa',
      copilot: 'copilotOwner',
      out_it_rpa: 'itRpa',
      out_ds_bi: 'dsBi',
      out_contact: 'copilotOwner'
    };
    return map[routeId] || 'aiIntake';
  }

  function buildNonAiReferralText(routeObj, formData) {
    const lines = [
      '【非 AI 需求轉介／諮詢摘要】',
      `需求分類：${routeObj.label || ''}`,
      `建議洽詢單位：${routeObj.owner || ''}`,
      `填表時間：${new Date().toLocaleString('zh-TW')}`,
      '----------------------------------------',
      `提案單位：${formData.unit || '(未填寫)'}`,
      `聯絡人與分機：${formData.contact || '(未填寫)'}`,
      `需求名稱：${formData.title || '(未填寫)'}`,
      `需求說明與判斷邏輯：\n${formData.desc || '(未填寫)'}`,
      '----------------------------------------',
      '※ 此摘要由「AI專案提案導引」系統自動產生。'
    ];
    return lines.join('\n');
  }

  function buildOutcomeReferralText(id, node, d) {
    const lines = [
      `【${node.title || '需求轉介通知'}】`,
      `建議辦理方式：${d.route || ''}`,
      `建議受理單位：${node.unit || node.owner || ''}`,
      `填表時間：${new Date().toLocaleString('zh-TW')}`,
      '----------------------------------------'
    ];
    if (S.form.aiPart) {
      lines.push(`希望改善的工作內容：\n${S.form.aiPart}`);
      lines.push('----------------------------------------');
    }
    const tr = trail();
    if (tr.length) {
      lines.push('系統輔助判斷紀錄：');
      tr.forEach((t, i) => lines.push(`${i + 1}. ${t.q} → ${t.a}`));
      lines.push('----------------------------------------');
    }
    lines.push('※ 此摘要由「AI專案提案導引」系統自動產生，請協助後續評估與聯繫。');
    return lines.join('\n');
  }

  function openFeedbackModal() {
    const modal = $('#feedbackModal');
    const body = $('#feedbackModalBody');
    if (!modal || !body) return;
    const curId = ctx.getIntroMode() ? 'intro' : (current() || 'triage');
    const curCode = ctx.getIntroMode() ? 'HOME' : (F.nodes?.[curId]?.pageId || curId);
    const curTitle = ctx.getIntroMode() ? '首頁' : (F.nodes?.[curId]?.title || curId);
    const pathTrail = (S.history || []).map(nid => F.nodes?.[nid]?.pageId || nid).join(' → ') || curCode;

    body.innerHTML = `
      <div class="feedback-context-box">
        <div><strong>目前所在頁面：</strong><span class="feedback-code-pill">${esc(curCode)}</span> ${esc(curTitle)}</div>
        <div class="feedback-path-line"><strong>走過的路徑：</strong>${esc(pathTrail)}</div>
      </div>
      <div class="field" style="margin-top:12px">
        <label class="lbl">您遇到哪種情況？(可複選)</label>
        <div class="feedback-reasons">
          ${[
            '名詞或說明看不懂',
            '不確定該選哪一個選項',
            '找不到符合我業務情境的選項',
            '欄位太多或不知道怎麼填寫',
            '畫面顯示或按鈕操作異常'
          ].map((r, i) => `<label class="feedback-reason-chip"><input type="checkbox" name="fbReason" value="${esc(r)}"> <span>${esc(r)}</span></label>`).join('')}
        </div>
      </div>
      <div class="field">
        <label class="lbl" for="fbDetail">具體卡住的地方或建議 <span class="badge-opt">選填</span></label>
        <textarea id="fbDetail" rows="3" placeholder="例：效益試算不確定工時怎麼估、或不知道該找哪個單位..."></textarea>
      </div>
      <div class="field">
        <label class="lbl" for="fbContact">您的單位／姓名／分機 <span class="badge-opt">選填</span></label>
        <input id="fbContact" type="text" value="${esc([S.form.dept, S.form.name, S.form.ext].filter(Boolean).join(' '))}" placeholder="例：個金徵審處 王小明 #12345">
      </div>
      <div class="modal-actions" style="margin-top:14px">
        <button class="btn btn-secondary" id="btnFbCopy" type="button">複製回報內容</button>
        <div style="display:flex;gap:8px;flex-wrap:wrap">
          <button class="btn btn-ghost" data-feedback-close type="button">取消</button>
          <button class="btn btn-primary" id="btnFbMailto" type="button">開啟 Outlook 回報</button>
        </div>
      </div>
    `;

    const buildFbPayload = () => {
      const reasons = Array.from(body.querySelectorAll('input[name="fbReason"]:checked')).map(el => el.value);
      const detail = (body.querySelector('#fbDetail')?.value || '').trim();
      const contact = (body.querySelector('#fbContact')?.value || '').trim();
      const text = [
        '【AI專案提案導引 — 使用問題／卡關回報】',
        `網站版本：${F.meta?.version || ''}`,
        `所在頁面：${curCode}(${curTitle})`,
        `走過路徑：${pathTrail}`,
        `回報時間：${new Date().toLocaleString('zh-TW')}`,
        `回報人：${contact || '(未填寫)'}`,
        `卡關原因：${reasons.length ? reasons.join('、') : '(未勾選)'}`,
        `具體說明：\n${detail || '(未填寫)'}`
      ].join('\n');
      return { curCode, curTitle, pathTrail, reasons, detail, contact, text };
    };

    body.querySelector('#btnFbCopy')?.addEventListener('click', () => {
      const p = buildFbPayload();
      copyTextToClipboard(p.text, '已複製問題回報內容');
    });
    body.querySelector('#btnFbMailto')?.addEventListener('click', () => {
      const p = buildFbPayload();
      if (F.integrations?.feedbackWebhookUrl) {
        postIntegrationWebhook(F.integrations.feedbackWebhookUrl, p);
      }
      openMailtoDraft({
        to: F.contacts?.feedbackOwner || '',
        subject: `[AI專案提案導引回報] ${p.curCode} 卡關／問題回報`,
        body: p.text
      });
      modal.hidden = true;
    });
    modal.hidden = false;
  }

  function viewChoice(id, node) {
    if (id === 'scenario') return viewScenarioChoice(id, node);
    const sel = S.choices[id];
    const optHtml = (o) => {
      const content = `
        ${o.icon ? `<span class="opt-icon">${o.icon}</span>` : ''}
        <span><span class="opt-label">${esc(o.label)}</span>${pendingTag(o.pending)}
        ${o.desc ? `<div class="opt-desc">${esc(o.desc)}</div>` : ''}
        ${o.example ? `<div class="opt-ex">例：${esc(o.example)}</div>` : ''}
        ${o.owner ? `<div class="opt-owner">${esc(o.owner)}</div>` : ''}</span>`;
      return o.disabled
        ? `<div class="opt opt-static" role="note">${content}</div>`
        : `<button type="button" class="opt opt-go ${sel === o.id ? 'selected' : ''}" data-opt="${o.id}">${content}<span class="opt-chevron" aria-hidden="true">›</span></button>`;
    };

    if (id === 'triage') {
      const actionable = node.options.filter(o => !o.disabled);
      const directRoutes = node.options.filter(o => o.disabled);
      S._referralOpen = S._referralOpen || {};
      S._referralForms = S._referralForms || {};
      const toolItemsHtml = Array.isArray(node.existingTool?.items) && node.existingTool.items.length
        ? `<ul class="triage-tool-list">${node.existingTool.items.map(it => `<li>${esc(it)}</li>`).join('')}</ul>`
        : '';
      return head(node) + `
        <section class="triage-actions" aria-label="本系統可協助的需求">
          <div class="options">${actionable.map(optHtml).join('')}</div>
        </section>
        <details class="triage-other-details" ${Object.values(S._referralOpen).some(Boolean) ? 'open' : ''} aria-label="其他需求的直接洽詢方式">
          <summary>屬於非 AI 需求(RPA、報表、Copilot)或會議逐字稿？查看直接洽詢窗口</summary>
          <div class="triage-other-body">
            <div class="triage-sub-label" style="font-size:12px;font-weight:700;color:#686660;margin:0 0 6px">直接轉介窗口</div>
            <p class="triage-other-note">以下類型無需走本系統提案，可直接洽詢對應單位；如需留存或通知窗口，可點右側「填寫轉介通知」產生草稿：</p>
            <div class="direct-routes">${directRoutes.map(o => {
              const isOpen = !!S._referralOpen[o.id];
              const rf = S._referralForms[o.id] || {};
              return `
              <article class="direct-route-wrap ${isOpen ? 'is-open' : ''}">
                <div class="direct-route">
                  ${o.icon ? `<span class="direct-route-icon" aria-hidden="true">${o.icon}</span>` : ''}
                  <div class="direct-route-main">
                    <b>${esc(o.label)}</b>
                    <span>${esc(o.directHint || o.desc || '')}</span>
                  </div>
                  <div class="direct-route-right">
                    <strong>${esc(o.owner || '')}</strong>
                    <button type="button" class="btn btn-secondary btn-sm" data-act="toggle-referral-form" data-route-id="${esc(o.id)}">${isOpen ? '收合表單 ▴' : '填寫轉介通知 ▾'}</button>
                  </div>
                </div>
                ${isOpen ? `
                  <div class="referral-inline-form" data-referral-form="${esc(o.id)}">
                    <div class="referral-form-grid">
                      <div class="field" style="margin-bottom:0">
                        <label class="lbl">提案單位 <span class="badge-opt">選填</span></label>
                        <input type="text" data-ref-id="${esc(o.id)}" data-ref-k="unit" value="${esc(rf.unit || S.form.dept || '')}" placeholder="例：個金徵審處">
                      </div>
                      <div class="field" style="margin-bottom:0">
                        <label class="lbl">聯絡人與分機 <span class="badge-opt">選填</span></label>
                        <input type="text" data-ref-id="${esc(o.id)}" data-ref-k="contact" value="${esc(rf.contact || [S.form.name, S.form.ext].filter(Boolean).join(' ') || '')}" placeholder="例：王小明 #12345">
                      </div>
                      <div class="field" style="margin-bottom:0;grid-column:1 / -1">
                        <label class="lbl">需求名稱 <span class="badge-opt">選填</span></label>
                        <input type="text" data-ref-id="${esc(o.id)}" data-ref-k="title" value="${esc(rf.title || '')}" placeholder="例：每日公文自動分派 RPA">
                      </div>
                      <div class="field" style="margin-bottom:0;grid-column:1 / -1">
                        <label class="lbl">需求說明與判斷邏輯 <span class="badge-opt">選填</span></label>
                        <textarea rows="3" data-ref-id="${esc(o.id)}" data-ref-k="desc" placeholder="簡述作業內容、規則或想解決的問題，方便對應單位快速了解">${esc(rf.desc || '')}</textarea>
                      </div>
                    </div>
                    <div class="referral-form-actions">
                      <button type="button" class="btn btn-primary btn-sm" data-act="referral-mailto" data-route-id="${esc(o.id)}">開啟 Outlook 寄給窗口</button>
                      <button type="button" class="btn btn-secondary btn-sm" data-act="referral-download" data-route-id="${esc(o.id)}">下載轉介摘要 (.txt)</button>
                      <button type="button" class="btn btn-ghost btn-sm" data-act="referral-copy" data-route-id="${esc(o.id)}">複製信件內容</button>
                    </div>
                  </div>
                ` : ''}
              </article>`;
            }).join('')}</div>
            <div class="triage-sub-label" style="font-size:12px;font-weight:700;color:#686660;margin:14px 0 8px;padding-top:12px;border-top:1px dashed #e5e3df">行內現成工具 (免提案)</div>
            <div class="triage-tool" aria-label="已有現成工具可直接使用">
              <div class="triage-tool-copy">
                <strong style="display:block;font-size:14px;margin-bottom:4px">${esc(node.existingTool.title)}</strong>
                <p>${esc(node.existingTool.desc)}</p>
                ${toolItemsHtml}
              </div>
            </div>
          </div>
        </details>${navBar(null, {
          right: sel && actionable.some(o => o.id === sel)
            ? `<button type="button" class="btn btn-primary" data-opt="${esc(sel)}">下一步 →</button>`
            : ''
        })}`;
    }

    const unsureContextHtml = (['unsure2', 'unsure3', 'unsure4'].includes(id) && (S.form.aiPart || '').trim())
      ? `<div class="unsure-context-banner">
          <div class="unsure-context-head">
            <span>您剛才描述的工作內容(請針對這段工作回答以下問題)</span>
            <button type="button" class="btn-link" data-act="v3-jump-edit" data-target="unsure1">修改</button>
          </div>
          <div class="unsure-context-text">${esc(S.form.aiPart.trim())}</div>
        </div>`
      : '';

    let body;
    if (node.layout === 'grid') {
      body = `<div class="options grid">${node.options.map(optHtml).join('')}</div>`;
    } else if (node.options.some(o => o.group)) {
      const groups = [];
      node.options.forEach(o => {
        let g = groups.find(x => x.name === o.group);
        if (!g) groups.push(g = { name: o.group, items: [] });
        g.items.push(o);
      });
      body = groups.map(g => `<div class="opt-group-title">${esc(g.name)}</div>
        <div class="options">${g.items.map(optHtml).join('')}</div>`).join('');
    } else {
      body = `<div class="options">${node.options.map(optHtml).join('')}</div>`;
    }
    const selOpt = sel ? (node.options || []).find(o => o.id === sel && !o.disabled) : null;
    return head(node) + unsureContextHtml + body + navBar(null, {
      right: selOpt ? `<button type="button" class="btn btn-primary" data-opt="${esc(selOpt.id)}">下一步 →</button>` : ''
    });
  }

  /* ---------- 複選題（沿用原有選項卡片視覺） ---------- */
  function viewMultiChoice(id, node) {
    const selected = Array.isArray(S.choices[id]) ? S.choices[id] : [];
    const cards = node.options.map(o => `
      <label class="multi-opt ${selected.includes(o.id) ? 'selected' : ''}">
        <input type="checkbox" data-multi-opt="${o.id}" ${selected.includes(o.id) ? 'checked' : ''}>
        ${o.icon ? `<span class="opt-icon">${o.icon}</span>` : ''}
        <span>
          <span class="opt-label">${esc(o.label)}</span>
          ${o.desc ? `<span class="opt-desc">${esc(o.desc)}</span>` : ''}
        </span>
      </label>`).join('');
    return head(node) +
      `<div class="multi-hint">可複選，請完整勾選本案會使用的所有資料來源。</div>
       <div class="multi-options">${cards}</div>
       ${id === 'km_sources' ? `<div class="field km-other-source" id="kmOtherSourceField" ${selected.includes('other') ? '' : 'hidden'}>
         <label class="lbl" for="kmOtherSource">其他資料來源名稱<span class="req">*</span></label>
         <input id="kmOtherSource" type="text" value="${esc(S.form.kmOtherSource)}" placeholder="例：部門共用資料夾" autocomplete="off">
       </div>` : ''}` +
      navBar(node.nextLabel || '完成判斷 →');
  }

  /* ---------- 使用者與效益評估分開填寫 ---------- */
  function usersHtml(opts = {}) {
    const isAllBank = Boolean(S.form.allBankStaff);
    const cards = S.users.map((u, i) => {
      const isDone = Boolean(String(u.unit || '').trim() && String(u.role || '').trim() && Number(u.count) > 0);
      return `
      <div class="u-role-card v5-role-compact-card ${isDone ? 'is-done' : ''}" data-role-card="${i}">
        <div class="v5-role-row-grid ${S.users.length > 1 ? 'has-del' : ''}">
          <div class="v5-role-badge-col">
            <span class="ocr-gs-num${isDone ? ' is-done' : ''}">${isDone ? '✓' : (i + 1)}</span>
          </div>
          <div class="u-field v5-role-f-unit">
            <label class="u-field-lbl">所屬總處部<span class="req">*</span></label>
            <input type="text" data-u="${i}" data-uk="unit" value="${esc(u.unit)}" placeholder="例：財會總部" aria-label="第 ${i + 1} 位使用者所屬總處部">
          </div>
          <div class="u-field v5-role-f-role">
            <label class="u-field-lbl">角色名稱<span class="req">*</span></label>
            <input type="text" data-u="${i}" data-uk="role" value="${esc(u.role)}" placeholder="例：會計人員" aria-label="第 ${i + 1} 位使用者角色名稱">
          </div>
          <div class="u-field v5-role-f-cnt">
            <label class="u-field-lbl">人數<span class="req">*</span></label>
            <input type="number" min="1" step="1" data-u="${i}" data-uk="count" value="${esc(u.count)}" placeholder="人" aria-label="第 ${i + 1} 位使用者人數">
          </div>
          <div class="u-field v5-role-f-task">
            <label class="u-field-lbl">負責工作職掌說明 <span class="badge-opt">選填</span></label>
            <textarea class="auto-grow-ta v5-role-task-ta" rows="1" data-u="${i}" data-uk="task" placeholder="簡述日常業務與負責作業內容" aria-label="第 ${i + 1} 位使用者負責工作職掌">${esc(u.task)}</textarea>
          </div>
          ${S.users.length > 1 ? `<div class="v5-role-del-col"><button type="button" class="btn-icon" data-deluser="${i}" title="刪除此角色" aria-label="刪除此角色">✕</button></div>` : ''}
        </div>
      </div>`;
    }).join('');

    const uCount = S.users.length;
    const hideHeader = Boolean(opts && opts.hideHeader);
    return `<div class="users-block v5-users-compact">
      ${hideHeader ? '' : `<div class="v5-users-bar">
        <label class="lbl" style="font-weight:700;margin:0">${isAllBank ? '使用角色與人數（全行人員）' : `使用角色與人數 (共 ${uCount} 種)`}<span class="req">*</span></label>
        ${isAllBank ? '' : '<button type="button" class="btn btn-secondary btn-sm" data-act="adduser">＋ 新增角色</button>'}
      </div>`}
      <label class="v5-allbank-chk ${isAllBank ? 'is-checked' : ''}">
        <input type="checkbox" data-act="toggle-all-bank-staff" ${isAllBank ? 'checked' : ''}>
        <span>全行人員（全行各單位同仁皆適用，免逐一填寫角色明細）</span>
      </label>
      ${isAllBank
        ? '<div class="v5-allbank-banner" role="status">✓ 已設定為「全行人員」，無須填寫個別角色明細卡片</div>'
        : `<div class="u-roles-list">${cards}</div>
      <div class="help" style="margin-top:5px">委外或不確定人頭數時，可填約略人數或填 1 代表作業團隊。</div>`}
    </div>`;
  }

  function dataSourcesHtml() {
    const rows = S.dataSources.map((row, i) => {
      const canClear = S.dataSources.length > 1 || Object.values(row).some(v => String(v || '').trim());
      return `<tr>
      <td data-label="資料源名稱"><input type="text" data-source-row="${i}" data-source-key="name" value="${esc(row.name)}" placeholder="例：土地謄本" aria-label="第 ${i + 1} 筆資料源名稱"></td>
      <td data-label="檔案格式"><input type="text" data-source-row="${i}" data-source-key="format" value="${esc(row.format)}" placeholder="例：PDF、Excel" aria-label="第 ${i + 1} 筆檔案格式"></td>
      <td data-label="存放位置"><input type="text" data-source-row="${i}" data-source-key="location" value="${esc(row.location)}" placeholder="例：部門共用資料夾" aria-label="第 ${i + 1} 筆存放位置"></td>
      <td data-label="數量"><input type="text" data-source-row="${i}" data-source-key="quantity" value="${esc(row.quantity)}" placeholder="例：約 500 份／月" aria-label="第 ${i + 1} 筆資料數量"></td>
      <td class="resource-remove"><button type="button" class="btn-icon" data-act="del-data-source" data-source-index="${i}" aria-label="移除第 ${i + 1} 筆資料源" ${canClear ? '' : 'disabled'}>✕</button></td>
    </tr>`;
    }).join('');
    const hasAnySource = S.dataSources.some(row => Object.values(row).some(v => String(v || '').trim()));
    return `<details class="optional-details-box" data-field="dataSources" ${hasAnySource ? 'open' : ''}>
      <summary><span>資料源清單 <span class="badge-opt">選填</span></span><span style="font-size:12.5px;font-weight:500;color:var(--muted)">有相關資料再補充</span></summary>
      <div class="data-source-block" style="margin-top:0;border:none;padding:0;background:none">
        <div class="data-source-head"><span class="help" style="margin:0">若涉及特定檔案訓練、模型微調或專屬資料串接，可在此補充資料源。</span><button type="button" class="btn btn-secondary btn-sm" data-act="add-data-source">＋ 新增資料源</button></div>
        <div class="table-wrap" style="margin-top:8px"><table class="resource-table data-source-table"><thead><tr><th>資料源名稱</th><th>檔案格式</th><th>存放位置</th><th>數量</th><th><span class="sr-only">移除</span></th></tr></thead><tbody>${rows}</tbody></table></div>
      </div>
    </details>`;
  }

  function dataSourcesStatus() {
    const rows = S.dataSources.filter(row => Object.values(row).some(value => String(value || '').trim()));
    if (!rows.length) return 'none';
    return rows.every(row => ['name', 'format', 'location', 'quantity'].every(key => String(row[key] || '').trim())) ? 'ok' : 'part';
  }

  function dataSourcesSummaryText() {
    return S.dataSources.filter(row => Object.values(row).some(value => String(value || '').trim()))
      .map(row => `${row.name || '未填名稱'}(${row.format || '格式未填'}；${row.location || '位置未填'}；${row.quantity || '數量未填'})`).join('；');
  }

  function benefitHtml(withNarrative = false, opts = {}) {
    const tot = totalUserFte();
    const MODE_OPTIONS = [
      { key: 'per_person', label: '人數與頻率', sub: '人數×次數×分鐘' },
      { key: 'total', label: '單位總件數', sub: '總件數×分鐘' },
      { key: 'overall', label: '前後總工時', sub: '現行h→未來h' },
      { key: 'overall_pct', label: '可省幾 %', sub: '現行h×節省%' }
    ];

    const cards = S.benefits.map((b, i) => {
      const mode = b.calcMode || 'per_person';
      const r = benefitCalc(b);
      const isDone = Boolean(r && r.savedMonthly > 0);
      let sentenceHtml = '';

      if (mode === 'overall') {
        sentenceHtml = `
          <div class="u-grid-3">
            <div class="u-field">
              <label class="u-field-lbl">計算週期<span class="req">*</span></label>
              <select data-b="${i}" data-bk="overallPeriod" aria-label="第 ${i + 1} 項計算週期">
                ${Object.entries(overallPeriods).map(([k, p]) => `<option value="${k}"${(b.overallPeriod || 'month') === k ? ' selected' : ''}>${p.label}</option>`).join('')}
              </select>
            </div>
            <div class="u-field">
              <label class="u-field-lbl">現行整體耗時(小時)<span class="req">*</span></label>
              <input type="number" min="0" step="any" data-b="${i}" data-bk="currentHours" value="${esc(b.currentHours ?? '')}" placeholder="例：120" aria-label="第 ${i + 1} 項現行整體耗時(小時)">
            </div>
            <div class="u-field">
              <label class="u-field-lbl">導入 AI 後預計(小時)<span class="req">*</span></label>
              <input type="number" min="0" step="any" data-b="${i}" data-bk="futureHours" value="${esc(b.futureHours ?? '')}" placeholder="例：40" aria-label="第 ${i + 1} 項未來預計耗時(小時)">
            </div>
          </div>`;
      } else if (mode === 'overall_pct') {
        sentenceHtml = `
          <div class="u-grid-3">
            <div class="u-field">
              <label class="u-field-lbl">計算週期<span class="req">*</span></label>
              <select data-b="${i}" data-bk="overallPeriod" aria-label="第 ${i + 1} 項計算週期">
                ${Object.entries(overallPeriods).map(([k, p]) => `<option value="${k}"${(b.overallPeriod || 'month') === k ? ' selected' : ''}>${p.label}</option>`).join('')}
              </select>
            </div>
            <div class="u-field">
              <label class="u-field-lbl">現行整體耗時(小時)<span class="req">*</span></label>
              <input type="number" min="0" step="any" data-b="${i}" data-bk="currentHours" value="${esc(b.currentHours ?? '')}" placeholder="例：100" aria-label="第 ${i + 1} 項現行整體耗時(小時)">
            </div>
            <div class="u-field">
              <label class="u-field-lbl">預估 AI 節省比例(%)<span class="req">*</span></label>
              <input type="number" min="0" max="100" step="any" data-b="${i}" data-bk="savingPct" value="${esc(b.savingPct ?? '')}" placeholder="例：30" aria-label="第 ${i + 1} 項預估節省比例">
            </div>
          </div>`;
      } else if (mode === 'total') {
        sentenceHtml = `
          <div class="v5-benefit-grid-4">
            <div class="u-field">
              <label class="u-field-lbl">總量週期<span class="req">*</span></label>
              <select data-b="${i}" data-bk="totalPeriod" aria-label="第 ${i + 1} 項總量週期">
                ${Object.entries(benefitPeriods).map(([k, p]) => `<option value="${k}"${(b.totalPeriod || 'month') === k ? ' selected' : ''}>每${p.label}總計</option>`).join('')}
              </select>
            </div>
            <div class="u-field">
              <label class="u-field-lbl">全單位總件數<span class="req">*</span></label>
              <input type="number" min="0.01" step="any" data-b="${i}" data-bk="totalVolume" value="${esc(b.totalVolume ?? '')}" placeholder="例：600" aria-label="第 ${i + 1} 項全單位總件數">
            </div>
            <div class="u-field">
              <label class="u-field-lbl">現行每件(分)<span class="req">*</span></label>
              <input type="number" min="0" step="any" data-b="${i}" data-bk="currentMinutes" value="${esc(b.currentMinutes ?? '')}" placeholder="例：15" aria-label="第 ${i + 1} 項現行每次耗時">
            </div>
            <div class="u-field">
              <label class="u-field-lbl">AI 後每件(分)<span class="req">*</span></label>
              <input type="number" min="0" step="any" data-b="${i}" data-bk="futureMinutes" value="${esc(b.futureMinutes ?? '')}" placeholder="例：3" aria-label="第 ${i + 1} 項未來每次耗時">
            </div>
          </div>`;
      } else {
        sentenceHtml = `
          <div class="v5-benefit-grid-5">
            <div class="u-field">
              <label class="u-field-lbl">參與人數<span class="req">*</span></label>
              <input type="number" min="0.1" step="any" data-b="${i}" data-bk="peopleCount" value="${esc(b.peopleCount ?? '')}" placeholder="例：10" aria-label="第 ${i + 1} 項參與人數">
            </div>
            <div class="u-field">
              <label class="u-field-lbl">頻率週期<span class="req">*</span></label>
              <select data-b="${i}" data-bk="frequencyUnit" aria-label="第 ${i + 1} 項處理頻率">
                <option value="">請選擇</option>${Object.entries(benefitPeriods).map(([key, period]) => `<option value="${key}"${b.frequencyUnit === key ? ' selected' : ''}>每${period.label}</option>`).join('')}
              </select>
            </div>
            <div class="u-field">
              <label class="u-field-lbl">每人次數<span class="req">*</span></label>
              <input type="number" min="0.01" step="any" data-b="${i}" data-bk="frequencyCount" value="${esc(b.frequencyCount ?? '')}" placeholder="例：8" aria-label="第 ${i + 1} 項每人處理次數"${b.frequencyCount && (Number(b.frequencyCount) <= 0) ? ' aria-invalid="true"' : ''}>
            </div>
            <div class="u-field">
              <label class="u-field-lbl">現行每次(分)<span class="req">*</span></label>
              <input type="number" min="0" step="any" data-b="${i}" data-bk="currentMinutes" value="${esc(b.currentMinutes ?? '')}" placeholder="例：20" aria-label="第 ${i + 1} 項現行每次人工耗時">
            </div>
            <div class="u-field">
              <label class="u-field-lbl">AI 後每次(分)<span class="req">*</span></label>
              <input type="number" min="0" step="any" data-b="${i}" data-bk="futureMinutes" value="${esc(b.futureMinutes ?? '')}" placeholder="例：5" aria-label="第 ${i + 1} 項未來每次人工耗時">
            </div>
          </div>
          <small class="benefit-frequency-error"${b.frequencyCount && (Number(b.frequencyCount) <= 0) ? '' : ' hidden'}>請填大於 0 的次數</small>`;
      }

      const rowFte = r ? (r.savedMonthly * 12) / F.meta.fteBase : 0;
      return `<div class="benefit-card pro-benefit-card ${isDone ? 'is-done' : ''}" data-benefit-card="${i}">
        <div class="pro-benefit-head">
          <div class="pro-benefit-title-row" style="flex:1">
            <span class="ocr-gs-num${isDone ? ' is-done' : ''}">${isDone ? '✓' : `${i + 1}`}</span>
            <span class="req" title="必填工作項目名稱" style="flex:0 0 auto">*</span>
            <textarea class="auto-grow-ta pro-benefit-task-input" rows="1" data-b="${i}" data-bk="task" placeholder="工作項目 ${i + 1} (例：文件登打與覆核、早報資料彙整)" aria-label="第 ${i + 1} 項工作內容">${esc(b.task || '')}</textarea>
          </div>
          <div class="pro-benefit-head-right">
            <span class="benefit-row-saving u-hint-tag ${r ? 'is-ok' : ''}">${r ? `✓ 月省 ${fmtN(r.savedMonthly)}h(約 ${fmtN(rowFte, 2)} FTE)` : '填完自動試算'}</span>
            ${S.benefits.length > 1 ? `<button type="button" class="btn-icon benefit-del-btn" data-delbenefit="${i}" aria-label="刪除第 ${i + 1} 項工作" title="刪除此項目">✕</button>` : ''}
          </div>
        </div>
        ${b.legacyMonthlyVolume && (!b.peopleCount || !b.frequencyCount || !b.frequencyUnit) ? `<small class="benefit-legacy-note">舊版填寫：每月總量 ${esc(b.legacyMonthlyVolume)} 次</small>` : ''}
        <div class="pro-benefit-modes" role="group" aria-label="第 ${i + 1} 項估算方式">
          <span class="pro-benefit-mode-hint">手邊有哪些數字？</span>
          ${MODE_OPTIONS.map(m => `<button type="button" class="pro-mode-pill ${mode === m.key ? 'is-active' : ''}" data-act="set-benefit-mode" data-b="${i}" data-mode="${m.key}" title="${m.sub}">${m.label}</button>`).join('')}
        </div>
        <div style="margin-top:8px">
          ${sentenceHtml}
        </div>
      </div>`;
    }).join('');

    const isOcrBenefit = Boolean(opts && opts.isOcr);
    const isKmBenefit = Boolean(opts && opts.isKm);
    const hideHeader = Boolean(opts && opts.hideHeader);
    const status = tot.validRows ? fteStatusInfo(tot.totalFte) : null;
    const showTime = true;
    const showQuality = isOcrBenefit || withNarrative;
    const unitCostVal = isOcrBenefit ? (S.ocr.ocrAnnualFteCost ?? '1000000') : (S.form.annualFteCost ?? '');
    const benefitHeadingText = '量化效益估算';

    return `<section class="benefit-section" aria-label="效益評估" data-ocr-benefit="${isOcrBenefit ? '1' : '0'}">
      ${hideHeader ? '' : `<div class="benefit-heading">
        <div>
          <h3>${benefitHeadingText}${isOcrBenefit ? '<span class="req">*</span><span class="v3-dual-sub"> (量化必填)</span>' : '<span class="v3-dual-sub"> (量化與質化擇一或並填)</span>'}</h3>
        </div>
        <button type="button" class="btn btn-secondary btn-sm" data-act="addbenefit">＋ 新增工作項目</button>
      </div>`}
      ${showTime ? `
      <div class="benefit-cards-list">${cards}</div>
      <div class="${(isOcrBenefit && !opts?.hideApiCost) ? 'fte-cost-duo-grid' : 'fte-cost-single-wrap'}">
      ${(() => {
        const mcInfoTop = monthlyCasesState ? monthlyCasesState() : { cases: totalMonthlyCases(), needsActualConfirm: false };
        const hasUnitCost = isFinitePositive(unitCostVal, MAX_FTE_UNIT_COST);
        const unitCostNum = hasUnitCost ? Number(unitCostVal) : 0;
        const costLabel = hasUnitCost ? `$${fmtN(Math.round(unitCostNum), 0)} 元/年` : '未設定';
        const actualCasesStr = String(S.form.actualMonthlyCases ?? '').trim();
        const casesLabel = actualCasesStr
          ? `${fmtN(Number(actualCasesStr), 0)} 件/月`
          : (mcInfoTop?.needsActualConfirm ? '⚠ 多步驟建議確認' : '自動加總');
        const shouldOpen = Boolean(
          mcInfoTop?.needsActualConfirm ||
          actualCasesStr !== '' ||
          (String(unitCostVal ?? '').trim() !== '' && Number(unitCostVal) !== 1000000)
        );
        return `
      <details class="v5-opt-fold v5-fte-adv-fold" ${shouldOpen ? 'open' : ''}>
        <summary>進階試算參數 <span class="badge-opt">選填</span>｜單一人力成本：${esc(costLabel)}｜實際件數：${esc(casesLabel)}</summary>
        <div class="fte-unit-cost-bar">
          <div class="fte-unit-cost-input-wrap field">
            <label class="lbl" style="margin:0 0 4px">單一人力成本(1 FTE 元／年)<span class="badge-opt">選填</span></label>
            <input type="number" min="0" step="any" class="compact-num-input" ${isOcrBenefit ? 'data-ocr-field="ocrAnnualFteCost"' : 'data-k="annualFteCost"'} value="${esc(unitCostVal)}" placeholder="例：1000000">
          </div>
          <div class="fte-unit-cost-input-wrap field">
            <label class="lbl" style="margin:0 0 4px">全案每月實際件數(件／月)<span class="badge-opt">選填</span></label>
            <input type="number" min="1" step="1" class="compact-num-input" data-k="actualMonthlyCases" value="${esc(S.form.actualMonthlyCases ?? '')}" placeholder="同批多步驟填實際件數">
          </div>
          <div class="fte-unit-cost-result" id="fteUnitCostResult">
            ${(() => {
              if (!isFinitePositive(unitCostVal, MAX_FTE_UNIT_COST) || !tot.validRows) return '<span>填寫量化時間後自動換算年度金額</span>';
              const c = Number(unitCostVal);
              const yrAmt = tot.totalFte * c;
              const mcInfo = mcInfoTop;
              const perCase = mcInfo.cases > 0 ? (tot.currentMonthly * (c / F.meta.fteBase)) / mcInfo.cases : null;
              if (!Number.isFinite(yrAmt)) return '<span>數值超出換算範圍，請檢查欄位輸入</span>';
              const perCaseHtml = mcInfo.needsActualConfirm
                ? ' ｜ <span style="color:#b45309">多步驟請先填「全案每月實際件數」再換算每案成本</span>'
                : (perCase != null && Number.isFinite(perCase) ? ` ｜ 每案約 <b>$${fmtN(Math.round(perCase), 0)}</b>` : '');
              return `<span>換算年效益：<b>$${fmtN(Math.round(yrAmt), 0)} 元/年</b>${perCaseHtml}</span>`;
            })()}
          </div>
        </div>
      </details>`;
      })()}
      ${(isOcrBenefit && !opts?.hideApiCost) ? renderOcrApiCostBoxHtml() : ''}
      </div>
      ${!isOcrBenefit ? (() => {
        const oCost = Number(S.form.outsourceUnitCost) || 0;
        const oCases = Number(S.form.outsourceMonthlyCases) || 0;
        const oMonthly = oCost > 0 && oCases > 0 ? oCost * oCases : 0;
        const oYearly = oMonthly * 12;
        const oOpen = Boolean(S.form.outsourceLabel || S.form.outsourceUnitCost || S.form.outsourceMonthlyCases);
        return `
          <details class="v5-opt-fold outsource-cost-details" ${oOpen ? 'open' : ''}>
            <summary>＋ 委外／按件計酬費用節省 <span class="badge-opt">選填</span></summary>
            <div class="outsource-cost-body">
              <div class="u-grid-outsource">
                <div class="u-field">
                  <label class="u-field-lbl">委外項目說明 <span class="badge-opt">選填</span></label>
                  <input type="text" data-k="outsourceLabel" value="${esc(S.form.outsourceLabel || '')}" placeholder="例：房貸／信貸外網查詢委外">
                </div>
                <div class="u-field">
                  <label class="u-field-lbl">每件委外單價(元) <span class="badge-opt">選填</span></label>
                  <input type="number" min="0" step="any" data-k="outsourceUnitCost" value="${esc(S.form.outsourceUnitCost || '')}" placeholder="例：12.4">
                </div>
                <div class="u-field">
                  <label class="u-field-lbl">每月預計替代(件) <span class="badge-opt">選填</span></label>
                  <input type="number" min="0" step="1" data-k="outsourceMonthlyCases" value="${esc(S.form.outsourceMonthlyCases || '')}" placeholder="例：3200">
                </div>
              </div>
              ${oMonthly > 0 ? `<div class="outsource-cost-res">✓ 預估每月節省委外費 <b>$${fmtN(Math.round(oMonthly), 0)} 元</b>(每年約 <b>$${fmtN(Math.round(oYearly), 0)} 元</b>，約 ${fmtN(oYearly / 10000, 1)} 萬元／年)— 將自動帶入簡報主頁</div>` : ''}
            </div>
          </details>`;
      })() : ''}
      <div class="fte-summary-card v5-mobile-only-kpi" hidden>
        <div class="fte-sum-item"><span>現行平均每月工時</span><b>${tot.validRows ? fmtN(tot.currentMonthly) + ' 小時' : '尚未估算'}</b></div>
        <div class="fte-sum-item"><span>預計平均每月工時</span><b>${tot.validRows ? fmtN(tot.futureMonthly) + ' 小時' : '尚未估算'}</b></div>
        <div class="fte-sum-item"><span>預估每月／每年節省</span><b>${tot.validRows ? fmtN(tot.totalMonthly) + 'h／月(年約 ' + fmtN(tot.totalYearly, 0) + 'h)' : '尚未估算'}</b></div>
        <div class="fte-sum-item highlight">
          <span>依本行基準換算(年度 FTE)</span>
          <b>${tot.validRows ? fmtN(tot.totalFte, 2) + ' FTE' : '尚未估算'}</b>
          <span class="fte-badge ${status ? status.cls : ''}"${status ? '' : ' hidden'}>${status ? status.tip : ''}</span>
        </div>
      </div>
      <div class="fte-alert-box"${status && status.alert ? '' : ' hidden'}>${status ? status.alert : ''}</div>
      <details class="fte-formula-collapsible">
        <summary>? 量化效益與 FTE 算式說明 (基準 1612.8h/年)</summary>
        <div class="fte-formula-body">
          <div class="fte-formula-equations">
            <div class="eq-item"><span class="eq-tag">整體總工時</span><code class="eq-code">(現行工時 － 預計工時) × 週期年換算 (日×252／週×52／月×12／季×4／年×1)</code></div>
            <div class="eq-item"><span class="eq-tag">整體×節省%</span><code class="eq-code">現行工時 × 預估節省比例(%) × 週期年換算 (日×252／週×52／月×12／季×4／年×1)</code></div>
            <div class="eq-item"><span class="eq-tag">全單位總量</span><code class="eq-code">總件數 × 週期年換算 (日×252／週×52／月×12／季×4／年×1) × (現行－預計) 耗時(分) ÷ 60</code></div>
            <div class="eq-item"><span class="eq-tag">每人平均</span><code class="eq-code">人數 × 每人次數 × 週期年換算 (日252／週52／月12／季4／年1) × 耗時差(分) ÷ 60</code></div>
            <div class="eq-item"><span class="eq-tag">年度 FTE</span><code class="eq-code">所有項目年度工時差額總和 ÷ ${F.meta.fteBase} (小時/年)</code></div>
          </div>
        </div>
      </details>
      ` : ''}
    </section>${showQuality ? `<div class="field benefit-narrative v5-qual-benefit-box"><div class="benefit-narrative-head"><label class="lbl">質化效益 <span class="badge-opt">選填</span></label>${showTime ? '<button type="button" class="step-mini-link" data-act="ftefill-users">把上方試算結果帶入</button>' : ''}</div><textarea class="auto-grow-ta" rows="2" data-k="benefit" placeholder="例：降低人工登打錯誤率、縮短客戶等待時間、強化合規異常預警">${esc(S.form.benefit || '')}</textarea></div>` : ''}`;
  }

    return {
      viewIntro, viewKmEval, checkProjectNameDuplicate, renderProjectNameDupHtml, viewStart, viewForm, userInterfaceFoldHtml, metaInfoInnerHtml, viewMetaInfo, systemSummaryText, piiSummaryText, validateResourceRows, validateFields, openMailtoDraft, downloadTextFile, copyTextToClipboard, postIntegrationWebhook, referralContactKey, buildNonAiReferralText, buildOutcomeReferralText, openFeedbackModal, viewChoice, viewScenarioChoice, viewMultiChoice, usersHtml, dataSourcesHtml, dataSourcesStatus, dataSourcesSummaryText, benefitHtml
    };
  };
})(window);
