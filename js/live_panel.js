/* ==========================================================================
   FAPGT — 全站右側黏底即時看板模組（免建置純靜態，支援 file:// 直接開啟）
   涵蓋頁面：
     1. P3-OCR (ocr / ocr_verify)：快篩文件清單（可點擊跳轉）＋效益 FTE＋成本對照＋驗測欄位
     2. P3-KM2 (km_benefit)      ：承接 KM1 規格＋檢索文件總計＋即時效益 FTE
     3. P3-R1  (wwwww)           ：第 3 區即時效益結算＋第 4 區系統與資源檢核
     4. P3-R2  (meta_info)       ：系統數／外包費／個資／預算即時統計＋效益 FTE
     5. P4-1   (start)           ：正式提案簡報封面即時預覽＋全案核心數據總整理
   ========================================================================== */
(function () {
  'use strict';

  const C = window.FAPGT_CORE;
  if (!C) return;

  const { esc, fmtN } = C;
  const SIDE_PANEL_IDS = new Set(['meta_info', 'start']);

  function isSysNeeded(v) {
    if (typeof C.isSysNeededValue === 'function') return C.isSysNeededValue(v);
    const s = String(v || '').trim();
    return s === '需要（新建或串接系統）' || s === '架設或串接現有系統' || s === '是' || s === '有' || (s.includes('串接') && !s.includes('不'));
  }

  function isPiiYes(v) {
    if (typeof C.isPiiYesValue === 'function') return C.isPiiYesValue(v);
    const s = String(v || '').trim();
    return s === '有機敏資料(含個資)' || s === '有個資' || s === '是' || s === '有' || s.startsWith('有，');
  }

  function hasMentor(st) {
    if (typeof C.hasMentorScenario === 'function') return C.hasMentorScenario(st);
    const sc = st?.choices?.scenario;
    return Array.isArray(sc) ? sc.includes('roleplay') : sc === 'roleplay';
  }

  function isMentorExcl(st) {
    if (typeof C.isMentorExclusive === 'function') return C.isMentorExclusive(st);
    const sc = st?.choices?.scenario;
    return Array.isArray(sc) && sc.length === 1 && sc[0] === 'roleplay';
  }

  function getMentorStudentBenefit(st) {
    if (typeof C.mentorStudentBenefit === 'function') return C.mentorStudentBenefit(st);
    const m = st?.mentor || {};
    const fields = [m.trainFreqYearly, m.trainPeoplePerPeriod, m.trainTimesPerPerson, m.trainAvgMinutes];
    const hasAnyInput = fields.some(v => String(v ?? '').trim() !== '');
    if (!hasAnyInput) return { hasAnyInput: false, isValid: false, isPartial: false, yearlyHours: 0, monthlyHours: 0, fte: 0 };
    const A = Number(m.trainFreqYearly);
    const B = Number(m.trainPeoplePerPeriod);
    const Cnt = Number(m.trainTimesPerPerson);
    const D = Number(m.trainAvgMinutes);
    const ok = Number.isFinite(A) && A >= 1 && A <= 10000
      && Number.isFinite(B) && B >= 1 && B <= 100000
      && Number.isFinite(Cnt) && Cnt >= 1 && Cnt <= 10000
      && Number.isFinite(D) && D >= 0.1 && D <= 1440;
    if (!ok) return { hasAnyInput: true, isValid: false, isPartial: true, yearlyHours: 0, monthlyHours: 0, fte: 0 };
    const base = Number(C.FLOW?.meta?.fteBase) || 1612.8;
    const yearlyHours = (A * B * Cnt * D) / 60;
    return { hasAnyInput: true, isValid: true, isPartial: false, yearlyHours, monthlyHours: yearlyHours / 12, fte: yearlyHours / base };
  }

  function formatMentorMaterials(m) {
    const types = Array.isArray(m?.materialTypes) ? m.materialTypes.filter(Boolean) : [];
    const other = String(m?.materialOther || '').trim();
    return types.map(t => (t === '其他' && other ? `其他(${other})` : t)).join('、');
  }

  function isValidNonNegApiCost(raw) {
    const s = String(raw ?? '').trim();
    if (s === '') return false;
    const n = Number(s);
    const maxVal = Number.isFinite(C.MAX_API_COST) ? C.MAX_API_COST : 1e9;
    return Number.isFinite(n) && n >= 0 && n <= maxVal;
  }

  let refreshTimer = null;

  function renderMissingListHtml(items) {
    return `<ul class="lp-missing-list">${items.map(it => {
      const obj = typeof it === 'string' ? { label: it, selector: '' } : it;
      const selAttr = obj.selector ? ` data-selector="${esc(obj.selector)}"` : '';
      const flowAttr = obj.flowSec ? ` data-flow-sec="${esc(obj.flowSec)}"` : '';
      return `<li><button type="button" class="lp-missing-jump-btn" data-act="v5-jump-missing"${selAttr}${flowAttr} title="點擊展開並定位到此待補項目"><span>${esc(obj.label)}</span><span class="lp-missing-arrow" aria-hidden="true">→</span></button></li>`;
    }).join('')}</ul>`;
  }

  function calcAnnualSaving(isOcr) {
    const S = C.getState();
    const tot = C.totalUserFte();
    const stu = !isOcr && hasMentor(S) ? getMentorStudentBenefit(S) : null;
    const effectiveFte = (tot.validRows ? tot.totalFte : 0) + (stu?.isValid ? stu.fte : 0);
    const rawCost = isOcr ? (S.ocr?.ocrAnnualFteCost ?? S.form?.annualFteCost) : S.form?.annualFteCost;
    const validCost = C.isFinitePositive(rawCost, C.MAX_FTE_UNIT_COST);
    const unitCost = validCost ? Number(rawCost) : 0;
    const yrAmt = (effectiveFte > 0 && unitCost > 0) ? Math.round(effectiveFte * unitCost) : 0;
    return { tot, stu, effectiveFte, unitCost, yrAmt };
  }

  function renderBenefitKpiBlock(isOcr, opts = {}) {
    const S = C.getState();
    const { tot, stu, effectiveFte, yrAmt } = calcAnnualSaving(isOcr);
    const noNewFte = isOcr && S.ocr?.isExpansion === '是' && S.ocr?.hasNewFte === '否';
    const isMentorDual = !isOcr && opts.showMentor && hasMentor(S);
    const hasAnyQuant = tot.validRows > 0 || (isMentorDual && stu?.isValid);
    const st = hasAnyQuant ? C.fteStatusInfo(isMentorDual ? effectiveFte : tot.totalFte) : null;

    if (noNewFte) {
      return `
        <div class="lp-section">
          <div class="lp-section-title">量化效益試算</div>
          <div class="lp-empty-note">本次擴充未新增 FTE，將沿用前案效益。</div>
        </div>`;
    }

    const benText = (S.form?.benefit || '').trim();
    if (isMentorDual) {
      const instFte = tot.validRows ? tot.totalFte : 0;
      const stuFte = stu?.isValid ? stu.fte : 0;
      return `
        <div class="lp-section">
          <div class="lp-section-title">
            <span>雙面向即時效益結算</span>
            ${st ? `<span class="lp-badge ${st.cls}">${esc(st.tip)}</span>` : '<span class="lp-badge is-muted">尚未估算</span>'}
          </div>
          <div class="lp-kpi-grid">
            <div class="lp-kpi-item">
              <span class="lp-kpi-lbl">面向一・講師節省</span>
              <strong class="lp-kpi-val">${tot.validRows ? `${fmtN(instFte, 2)} FTE` : '—'}</strong>
              ${tot.validRows ? `<small>月省 ${fmtN(tot.totalMonthly)}h／年 ${fmtN(tot.totalYearly, 0)}h</small>` : '<small>教材準備與授課</small>'}
            </div>
            <div class="lp-kpi-item">
              <span class="lp-kpi-lbl">面向二・學員訓練提升</span>
              <strong class="lp-kpi-val">${stu?.isValid ? `${fmtN(stuFte, 2)} FTE` : (stu?.isPartial ? '待補齊' : '—')}</strong>
              ${stu?.isValid ? `<small>年增 ${fmtN(stu.yearlyHours, 0)}h／月 ${fmtN(stu.monthlyHours, 1)}h</small>` : '<small>A×B×C×D÷60÷1612.8</small>'}
            </div>
            <div class="lp-kpi-item is-highlight" style="grid-column:span 2">
              <span class="lp-kpi-lbl">雙面向合計總效益</span>
              <strong class="lp-kpi-val">${hasAnyQuant ? `${fmtN(effectiveFte, 2)} FTE` : '—'}</strong>
              ${yrAmt > 0 ? `<small>約 $${fmtN(yrAmt, 0)}/年</small>` : ''}
            </div>
          </div>
          ${opts.showQuality && benText ? `<div class="lp-kv-line" style="margin-top:8px"><span>質化說明</span><b>已填(${benText.length} 字)</b></div>` : ''}
        </div>`;
    }

    return `
      <div class="lp-section">
        <div class="lp-section-title">
          <span>即時效益結算</span>
          ${st ? `<span class="lp-badge ${st.cls}">${esc(st.tip)}</span>` : '<span class="lp-badge is-muted">尚未估算</span>'}
        </div>
        <div class="lp-kpi-grid">
          <div class="lp-kpi-item">
            <span class="lp-kpi-lbl">現行月工時</span>
            <strong class="lp-kpi-val">${tot.validRows ? `${fmtN(tot.currentMonthly)}h` : '—'}</strong>
          </div>
          <div class="lp-kpi-item">
            <span class="lp-kpi-lbl">AI 後月工時</span>
            <strong class="lp-kpi-val">${tot.validRows ? `${fmtN(tot.futureMonthly)}h` : '—'}</strong>
          </div>
          <div class="lp-kpi-item">
            <span class="lp-kpi-lbl">每月／年省</span>
            <strong class="lp-kpi-val">${tot.validRows ? `${fmtN(tot.totalMonthly)}h` : '—'}</strong>
            ${tot.validRows ? `<small>年省 ${fmtN(tot.totalYearly, 0)}h</small>` : ''}
          </div>
          <div class="lp-kpi-item is-highlight">
            <span class="lp-kpi-lbl">約當 FTE</span>
            <strong class="lp-kpi-val">${tot.validRows ? `${fmtN(tot.totalFte, 2)} FTE` : '—'}</strong>
            ${yrAmt > 0 ? `<small>約 $${fmtN(yrAmt, 0)}/年</small>` : ''}
          </div>
        </div>
        ${opts.showQuality && benText ? `<div class="lp-kv-line" style="margin-top:8px"><span>質化說明</span><b>已填(${benText.length} 字)</b></div>` : ''}
      </div>`;
  }

  function renderPriorContextChips() {
    const d = C.derived();
    const S = C.getState();
    const chips = [];
    if (d.scenario) chips.push({ k: 'AI 場景', v: d.scenario });
    else if (Array.isArray(S.choices?.scenario) && S.choices.scenario.length) {
      const opts = C.NODES.scenario?.options || [];
      const labels = S.choices.scenario.map(id => opts.find(o => o.id === id)?.label || id);
      chips.push({ k: 'AI 場景', v: labels.join('＋') });
    }
    if (d.kmType) chips.push({ k: '知識檢索類型', v: d.kmType });
    if (S.history.includes('ocr')) {
      chips.push({ k: '案件類型', v: S.ocr?.isExpansion === '是' ? '既有 OCR 擴充' : 'OCR 新案啟動' });
    }
    if (!chips.length) return '';
    return `
      <div class="lp-prior-bar">
        ${chips.map(c => `<span class="lp-prior-chip"><em>${esc(c.k)}</em>${esc(c.v)}</span>`).join('')}
      </div>`;
  }

  /* ---------- 1A. P3-OCR 上半（❷ 快篩、❸ 3類總結、❹ 流程分組） ---------- */
  function buildOcrDocsPanel() {
    const S = C.getState();
    const o = S.ocr || {};
    const e = C.ocrEval();
    const docs = o.docs || [];
    const sameAll = o.sameFlowForAll !== false;
    const flowCount = sameAll ? (e.qualifiedCount > 0 ? 1 : 0) : (o.flowGroups || []).length;

    const docListHtml = docs.length ? docs.map((d, i) => {
      const info = C.ocrDocCompletionInfo(d);
      const name = (d.name || '').trim() || `第 ${i + 1} 項文件(未命名)`;
      const vol = d.volume ? `${fmtN(Number(d.volume), 0)} 件/月` : '未填件數';
      const dotCls = info.isComplete ? 'is-ok' : (info.state === 'non_ocr' || info.state === 'unqualified' ? 'is-muted' : 'is-warn');
      const shortTag = info.state === 'ready' ? '✓ 符合'
        : (info.state === 'tech_pass_pending' ? '待補串接'
        : (info.state === 'improve_quality' ? '改善品質'
        : (info.state === 'non_ocr' || info.state === 'unqualified' ? '另案評估' : '待勾選')));
      return `
        <button type="button" class="lp-doc-item" data-lp-jump-doc="${i}" data-lp-doc-kind="doc" title="點擊展開並定位到此文件">
          <span class="lp-dot ${dotCls}"></span>
          <span class="lp-doc-main">
            <strong>${esc(name)}</strong>
            <small>${esc(vol)}</small>
          </span>
          <span class="lp-doc-tag">${shortTag}</span>
        </button>`;
    }).join('') : '<div class="lp-empty-note">尚未新增待辨識文件</div>';

    const docMissing = [];
    if (e.incompleteCount > 0) docMissing.push({ label: `尚有 ${e.incompleteCount} 種文件未完成快篩勾選`, selector: '#v3-ocr-docs' });
    if (e.techPassPendingCount > 0) docMissing.push({ label: `尚有 ${e.techPassPendingCount} 種技術符合文件待補輸入輸出或必填明細`, selector: '#v3-ocr-flows' });

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(第 2～4 區)</div>
          <h3 class="lp-title">快篩總結與文件輸入輸出</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      ${renderPriorContextChips()}
      <div class="lp-section">
        <div class="lp-section-title">
          <span>快篩分類(共 ${docs.length} 種)</span>
          <span class="lp-badge ${e.qualifiedCount > 0 && e.incompleteCount === 0 ? 'is-ok' : 'is-warn'}">符合 ${e.qualifiedCount}</span>
        </div>
        <div class="lp-kv-line"><span>技術符合</span><b>${e.qualifiedCount} 種</b></div>
        <div class="lp-kv-line"><span>另案評估</span><b>${e.otherEvalCount || 0} 種</b></div>
        <div class="lp-kv-line"><span>建議改善文件品質</span><b>${e.improveQualityCount || 0} 種</b></div>
      </div>
      <div class="lp-section">
        <div class="lp-section-title">
          <span>文件清單</span>
          <span class="lp-badge ${flowCount > 0 ? 'is-ok' : 'is-warn'}">${sameAll ? '單一流程' : `${flowCount} 套流程`}</span>
        </div>
        <div class="lp-doc-list">${docListHtml}</div>
      </div>
      <div class="lp-section lp-status-foot">
        ${docMissing.length
          ? `<div class="lp-missing-title">快篩與串接待補</div>${renderMissingListHtml(docMissing)}`
          : '<div class="lp-all-ok">✓ 快篩與文件輸入輸出皆已填妥，可往下填成本與效益</div>'}
      </div>`;
  }

  /* ---------- 1B. P3-OCR 下半（❺ 各文件 OCR 成本、使用者、量化效益與 API 費） ---------- */
  function buildOcrBenefitPanel() {
    const S = C.getState();
    const o = S.ocr || {};
    const cost = C.totalOcrCost();
    const apiTxt = C.ocrApiCostSummaryText();
    const isAllBank = Boolean(S.form?.allBankStaff);
    const users = (S.users || []).filter(u => (u.role || '').trim());
    const totalPeople = users.reduce((sum, u) => sum + (Number(u.count) || 0), 0);
    const tot = C.totalUserFte();
    const chTxt = String(S.form?.channel || '').trim();
    const benMissing = [];
    if (!tot.validRows) benMissing.push({ label: '尚未完成量化效益試算(必填)', selector: '#v3-ocr-benefit .benefit-section' });
    if (o.apiCostStatus === 'amount' && !isValidNonNegApiCost(o.apiCostAmount)) benMissing.push({ label: '已選預估 API 費用，請填寫正確的非負金額', selector: '[data-ocr-field="apiCostAmount"]' });

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(第 5 區・成本與效益)</div>
          <h3 class="lp-title">OCR 成本與全案效益結算</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      <div class="lp-section">
        <div class="lp-section-title">OCR 辨識參考費用</div>
        <div class="lp-kv-line"><span>預估年費用</span><b>${cost.yearly > 0 ? `$${fmtN(Math.round(cost.yearly), 0)} 元/年` : '<button type="button" class="lp-missing-jump-btn" style="width:auto;padding:2px 6px;display:inline-flex" data-act="v5-jump-missing" data-selector=".v5-ocr-cost-fold" title="點擊展開 5-3 OCR 辨識參考成本區">選填・未估算(點此展開)</button>'}</b></div>
        ${cost.monthly > 0 ? `<div class="lp-kv-sub">(約 $${fmtN(Math.round(cost.monthly), 0)} 元/月，僅供參考)</div>` : ''}
      </div>
      <div class="lp-section">
        <div class="lp-section-title">參與對象</div>
        <div class="lp-kv-line"><span>使用角色</span><b>${isAllBank ? '全行人員' : (users.length ? `${users.length} 類(共 ${totalPeople} 人)` : '尚未填寫')}</b></div>
        ${chTxt ? `<div class="lp-kv-line"><span>使用者操作介面</span><b>${esc(chTxt.length > 26 ? chTxt.slice(0, 26) + '…' : chTxt)}</b></div>` : ''}
      </div>
      ${renderBenefitKpiBlock(true, { showQuality: true })}
      <div class="lp-section">
        <div class="lp-section-title">系統串接成本</div>
        <div class="lp-kv-line"><span>系統 API 串接費</span><b>${esc(apiTxt)}</b></div>
      </div>
      ${(() => {
        const ocrHints = [];
        if (!isAllBank && totalPeople > 0 && tot.totalMonthly > totalPeople * 168) {
          ocrHints.push(`預估每月省時(${fmtN(tot.totalMonthly)} 小時)已超過 ${totalPeople} 人全月工時上限(${totalPeople * 168} 小時)，建議再確認單位。`);
        }
        const highSecDocs = (o.docs || []).filter(d => Number(d.expectedSeconds) > 300);
        if (highSecDocs.length) {
          ocrHints.push(`部分文件「預計辨識秒數」超過 300 秒／份，建議確認單位是否為秒。`);
        }
        return ocrHints.length
          ? `<div class="lp-section"><div class="v5-logic-hints" role="note" aria-label="填寫溫和提醒">${ocrHints.map(h => `<div class="v5-logic-hint-item"><span aria-hidden="true">💡</span><span>${esc(h)}</span></div>`).join('')}</div></div>`
          : '';
      })()}
      <div class="lp-section lp-status-foot">
        ${benMissing.length
          ? `<div class="lp-missing-title">效益區待補</div>${renderMissingListHtml(benMissing)}`
          : '<div class="lp-all-ok">✓ 效益與費用皆已填妥，可點「下一步」填寫驗測欄位</div>'}
      </div>`;
  }

  /* ---------- 1E. P3-OCR-2（❻ OCR 驗測所需欄位與示意圖） ---------- */
  function buildOcrVerifyPanel() {
    const S = C.getState();
    const o = S.ocr || {};
    const verifyCheck = C.getOcrVerifyIssues();
    const items = verifyCheck.items.map(it => ({ d: it.doc, idx: it.idx, kind: it.kind, name: it.name }));
    const totalFields = items.reduce((sum, it) => sum + (it.d.targetFields || []).filter(f => String(f.name || '').trim()).length, 0);
    const totalImgs = items.reduce((sum, it) => sum + (it.d.layoutImages || []).length, 0);
    const missingRequiredDocs = verifyCheck.missingRequiredDocs;
    const listHtml = items.length ? items.map(it => {
      const fCnt = (it.d.targetFields || []).filter(f => String(f.name || '').trim()).length;
      const iCnt = (it.d.layoutImages || []).length;
      const isPrevExempt = it.kind === 'expPrev';
      const dotCls = fCnt > 0 ? 'is-ok' : (isPrevExempt ? 'is-ok' : 'is-warn');
      const tagText = fCnt > 0 ? '✓' : (isPrevExempt ? '免重填' : '必填');
      return `
        <button type="button" class="lp-doc-item" data-lp-jump-verify="${it.kind}:${it.idx}" title="點擊展開並定位到此文件驗測表">
          <span class="lp-dot ${dotCls}"></span>
          <span class="lp-doc-main">
            <strong>${esc(it.name)}</strong>
            <small>${isPrevExempt && fCnt === 0 ? '沿用既有欄位(免重填)' : `${fCnt} 個欄位`}${iCnt ? ` ｜ ${iCnt} 張示意圖` : ''}</small>
          </span>
          <span class="lp-doc-tag">${tagText}</span>
        </button>`;
    }).join('') : '<div class="lp-empty-note">目前無須填寫驗測表之文件</div>';

    const footMissing = [];
    missingRequiredDocs.forEach(it => footMissing.push({ label: `「${it.name}」至少填寫 1 個欲辨識欄位`, selector: `#ocr-verify-card-${it.kind}-${it.idx}` }));
    if (!o.sampleAck) footMissing.push({ label: '勾選下方「5 份／30 份代表性樣本規範」確認框', selector: '#ocrSampleAckWrap' });

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(驗測欄位)</div>
          <h3 class="lp-title">驗測欄位與樣本確認</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      <div class="lp-section">
        <div class="lp-section-title">
          <span>待驗測文件(${items.length} 種)</span>
          <span class="lp-badge ${missingRequiredDocs.length === 0 ? 'is-ok' : 'is-warn'}">${totalFields} 欄位</span>
        </div>
        <div class="lp-doc-list">${listHtml}</div>
        ${totalImgs > 0 ? `<div class="lp-kv-sub" style="margin-top:6px">已上傳 ${totalImgs} 張擷取欄位位置示意圖</div>` : ''}
      </div>
      <div class="lp-section lp-status-foot">
        ${footMissing.length === 0
          ? '<div class="lp-all-ok">✓ 辨識欄位與樣本規範皆已確認，可點「下一步」</div>'
          : `<div class="lp-missing-title">尚待完成(${footMissing.length} 項)</div>${renderMissingListHtml(footMissing)}`}
      </div>`;
  }

  /* ---------- 1C. P3-OCR 既有案件擴充：上半（原案與文件異動對照） ---------- */
  function buildOcrExpDocsPanel() {
    const S = C.getState();
    const o = S.ocr || {};
    const isCross = o.expansionMode === 'cross_unit';
    const prevDocs = o.previousDocuments || [];
    const newDocs = o.newDocuments || [];
    const cost = C.totalOcrCost();

    const changeCounts = { 保留: 0, 新增: 0, 修改: 0, 刪除: 0 };
    prevDocs.forEach(d => (d.fieldItems || []).forEach(f => {
      if ((f.name || '').trim() && changeCounts[f.change] !== undefined) changeCounts[f.change]++;
    }));
    const changeSummary = Object.entries(changeCounts).filter(([, c]) => c > 0).map(([k, c]) => `${k} ${c}`).join('｜') || '尚未填欄位異動';

    const newDocHtml = newDocs.length ? newDocs.map((d, i) => {
      const info = C.ocrDocCompletionInfo(d);
      const uc = C.ocrDocUnitCost(d);
      const name = (d.name || '').trim() || `新增文件 #${i + 1}(未命名)`;
      const vol = d.volume ? `${fmtN(Number(d.volume), 0)} 件/月` : '未填件數';
      return `
        <button type="button" class="lp-doc-item" data-lp-jump-doc="${i}" data-lp-doc-kind="expNew" title="點擊展開並定位到此新增文件">
          <span class="lp-dot ${info.isComplete ? 'is-ok' : 'is-warn'}"></span>
          <span class="lp-doc-main">
            <strong>${esc(name)}</strong>
            <small>${esc(vol)}${uc > 0 ? ` ｜ $${fmtN(uc, 0)}/份` : ''}</small>
          </span>
          <span class="lp-doc-tag">${info.isComplete ? '✓' : '待補'}</span>
        </button>`;
    }).join('') : '<div class="lp-empty-note">本次未新增全新文件(僅異動既有／共用文件)</div>';

    const missing = [];
    if (isCross && !(o.sourceOwnerUnit || '').trim()) missing.push({ label: '請填寫原上線單位名稱', selector: '[data-ocr-field="sourceOwnerUnit"]' });
    if (!(o.previousCaseNo || '').trim()) missing.push({ label: isCross ? '請填寫原上線案件編號或名稱' : '請填寫前次案件編號或名稱', selector: '[data-ocr-field="previousCaseNo"]' });
    const prevAllOk = prevDocs.length > 0 && prevDocs.every(d => {
      const hasName = Boolean(String(d.name || '').trim());
      const fieldsOk = Array.isArray(d.fieldItems) && d.fieldItems.length > 0 &&
        d.fieldItems.every(f => String(f.name || '').trim() && (f.change !== '修改' || String(f.newName || '').trim()));
      return hasName && fieldsOk;
    });
    if (!prevAllOk) missing.push({ label: isCross ? '請補齊欲共用文件名稱與欄位設定' : '請補齊前次文件名稱與欄位異動明細', selector: '#ocrExpansionFields' });
    const incompleteNewCount = newDocs.filter(d => !C.ocrDocCompletionInfo(d).isComplete).length;
    if (incompleteNewCount > 0) missing.push({ label: `尚有 ${incompleteNewCount} 種本次新增文件未填妥規格或串接`, selector: '.ocr-doc-card[data-doc-list="expNew"]' });

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(擴充案・文件與異動)</div>
          <h3 class="lp-title">${isCross ? '跨單位共用與新增文件' : '既有擴充文件總覽'}</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      ${renderPriorContextChips()}
      <div class="lp-section">
        <div class="lp-section-title">原案基本資訊</div>
        ${isCross ? `<div class="lp-kv-line"><span>原上線單位</span><b>${esc(o.sourceOwnerUnit || '待填')}</b></div>` : ''}
        <div class="lp-kv-line"><span>原案編號／名稱</span><b>${esc(o.previousCaseNo || '待填')}</b></div>
        <div class="lp-kv-line"><span>${isCross ? '欲共用文件' : '前次文件'}</span><b>${prevDocs.filter(d => (d.name || '').trim()).length} 種</b></div>
        <div class="lp-kv-line"><span>欄位異動統計</span><b>${esc(changeSummary)}</b></div>
      </div>
      <div class="lp-section">
        <div class="lp-section-title">本次新增文件(${newDocs.length} 種)</div>
        <div class="lp-doc-list">${newDocHtml}</div>
        ${cost.yearly > 0 ? `<div class="lp-kv-line" style="margin-top:6px"><span>新增文件辨識費</span><b>$${fmtN(Math.round(cost.yearly), 0)} 元/年</b></div>` : ''}
      </div>
      <div class="lp-section lp-status-foot">
        ${missing.length
          ? `<div class="lp-missing-title">文件區待補</div>${renderMissingListHtml(missing)}`
          : '<div class="lp-all-ok">✓ 擴充文件資訊已齊備，可往下填效益與 API 費</div>'}
      </div>`;
  }

  /* ---------- 1D. P3-OCR 既有案件擴充：下半（API 費與全案 FTE 結算） ---------- */
  function buildOcrExpBenefitPanel() {
    const S = C.getState();
    const o = S.ocr || {};
    const apiTxt = C.ocrApiCostSummaryText();
    const prevFteNum = Number(o.previousFte);
    const hasPrevFte = String(o.previousFte ?? '').trim() !== '' && Number.isFinite(prevFteNum) && prevFteNum >= 0;
    const tot = C.totalUserFte();
    const addFte = (o.hasNewFte === '是' && tot.validRows) ? tot.totalFte : 0;
    const totalAllFte = hasPrevFte ? (prevFteNum + addFte) : null;
    const chTxt = String(S.form?.channel || '').trim();

    const missing = [];
    if (!o.hasNewFte) missing.push({ label: '請選擇「本次較前案是否新增 FTE」', selector: '#ocrExpansionFteSection' });
    if (o.hasNewFte === '是' && !tot.validRows) missing.push({ label: '請完成本次新增量化效益試算', selector: '#ocrExpansionFteSection .benefit-section' });
    if (o.apiCostStatus === 'amount' && !isValidNonNegApiCost(o.apiCostAmount)) missing.push({ label: '已選預估 API 費用，請填寫正確的非負金額', selector: '[data-ocr-field="apiCostAmount"]' });
    const crossNoNewDocs = o.expansionMode === 'cross_unit' && !(o.newDocuments || []).some(d => C.docPass(d));
    if (crossNoNewDocs && !o.sampleAck) missing.push({ label: '請勾選下方「送件前必勾確認」', selector: '#ocrSampleAckWrap' });

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(擴充案・效益與費用)</div>
          <h3 class="lp-title">全案 FTE 與 API 費結算</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      <div class="lp-section">
        <div class="lp-section-title">前案 vs. 本次 FTE 合計</div>
        <div class="lp-kv-line"><span>前案效益 FTE</span><b>${hasPrevFte ? `${fmtN(prevFteNum, 2)} FTE` : '未提供(選填)'}</b></div>
        <div class="lp-kv-line"><span>本次新增 FTE</span><b>${o.hasNewFte === '否' ? '沿用前案(0 新增)' : (o.hasNewFte === '是' ? (tot.validRows ? `+${fmtN(addFte, 2)} FTE` : '待試算') : '尚未選擇')}</b></div>
        ${totalAllFte !== null ? `<div class="lp-kv-line"><span>全案合計 FTE</span><b style="color:#005bab">${fmtN(totalAllFte, 2)} FTE</b></div>` : ''}
        ${chTxt ? `<div class="lp-kv-line"><span>使用者操作介面</span><b>${esc(chTxt.length > 26 ? chTxt.slice(0, 26) + '…' : chTxt)}</b></div>` : ''}
      </div>
      ${o.hasNewFte === '是' ? renderBenefitKpiBlock(true, { showQuality: true }) : ''}
      <div class="lp-section">
        <div class="lp-section-title">系統串接成本</div>
        <div class="lp-kv-line"><span>系統 API 串接費</span><b>${esc(apiTxt)}</b></div>
      </div>
      <div class="lp-section lp-status-foot">
        ${missing.length
          ? `<div class="lp-missing-title">效益區待補</div>${renderMissingListHtml(missing)}`
          : '<div class="lp-all-ok">✓ 擴充效益與費用皆已填妥，可點「下一步」</div>'}
      </div>`;
  }

  /* ---------- 2A. P3-KM2 上半（檢索文件與規格） ---------- */
  function buildKm2DocsPanel() {
    const S = C.getState();
    const docs = (S.kmDocuments || []).filter(r => (r.name || '').trim() || r.count || (r.location || '').trim());
    const usedSourceLabels = [...new Set((S.kmDocuments || []).map(r => C.kmSourceLabel(r.source)).filter(Boolean))];
    const sources = usedSourceLabels.length ? usedSourceLabels : C.selectedKmSourceLabels();
    const totalFiles = docs.reduce((acc, r) => acc + (Number(r.count) || 0), 0);
    const hasWeb = (S.kmDocuments || []).some(r => r.source === 'external_web');
    const validDocs = C.kmDocumentsValid();

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(文件清單)</div>
          <h3 class="lp-title">KM2.0 檢索文件彙整</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      ${renderPriorContextChips()}
      <div class="lp-section">
        <div class="lp-section-title">承接前頁規格</div>
        <div class="lp-kv-line"><span>資料來源</span><b>${sources.length ? esc(sources.join('、')) : '尚未勾選'}</b></div>
      </div>
      <div class="lp-section">
        <div class="lp-section-title">
          <span>文件清單統計</span>
          <span class="lp-badge ${validDocs ? 'is-ok' : 'is-warn'}">${validDocs ? '✓ 已填妥' : '待補'}</span>
        </div>
        <div class="lp-kv-line"><span>文件／網站類別數</span><b>${docs.length} 類</b></div>
        <div class="lp-kv-line"><span>估計總份數</span><b>${totalFiles > 0 ? `${fmtN(totalFiles, 0)} 份` : (hasWeb ? '外部網站(選填)' : '尚未填寫')}</b></div>
      </div>
      <div class="lp-section lp-status-foot">
        ${validDocs
          ? '<div class="lp-all-ok">✓ 檢索文件清單已填妥，可往下填角色與效益</div>'
          : `<div class="lp-missing-title">文件區待補</div>${renderMissingListHtml([{ label: '請至少完整填寫 1 類檢索文件資訊', selector: '#v3-km-docs' }])}`}
      </div>`;
  }

  /* ---------- 3B. P3-KM2 下半（使用角色與效益結算） ---------- */
  function buildKm2BenefitPanel() {
    const S = C.getState();
    const isAllBank = Boolean(S.form?.allBankStaff);
    const users = (S.users || []).filter(u => (u.role || '').trim());
    const totalPeople = users.reduce((acc, u) => acc + (Number(u.count) || 0), 0);
    const tot = C.totalUserFte();
    const chTxt = String(S.form?.kmInterface || S.form?.channel || '').trim();
    const benMissing = [];
    const usersComplete = isAllBank || (typeof C.userRowsMissing === 'function'
      ? ((S.users || []).length > 0 && C.userRowsMissing().length === 0)
      : ((S.users || []).length > 0 && (S.users || []).every(u =>
        String(u.unit || '').trim() && String(u.role || '').trim() && Number(u.count) > 0
      )));
    if (!usersComplete) benMissing.push({ label: '請完整填寫使用角色與人數', selector: '#v3-km-benefit' });
    const hasQual = (S.form?.benefit || '').trim().length >= 10;
    if (!(tot.validRows > 0 || hasQual)) benMissing.push({ label: '請填寫預期效益(量化試算或質化說明至少 10 字)', selector: '#v3-km-benefit .benefit-section' });

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(使用角色與效益)</div>
          <h3 class="lp-title">KM2.0 效益結算</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      <div class="lp-section">
        <div class="lp-section-title">使用對象</div>
        <div class="lp-kv-line"><span>使用角色</span><b>${isAllBank ? '全行人員' : (users.length ? `${users.length} 類(共 ${totalPeople} 人)` : '尚未填寫')}</b></div>
        ${chTxt ? `<div class="lp-kv-line"><span>使用者操作介面</span><b>${esc(chTxt.length > 26 ? chTxt.slice(0, 26) + '…' : chTxt)}</b></div>` : ''}
      </div>
      ${renderBenefitKpiBlock(false, { showQuality: true })}
      <div class="lp-section lp-status-foot">
        ${benMissing.length
          ? `<div class="lp-missing-title">效益區待補</div>${renderMissingListHtml(benMissing)}`
          : '<div class="lp-all-ok">✓ 角色與效益皆已填妥</div>'}
      </div>`;
  }

  /* ---------- 4. P3-R1 下半（步驟 4～5）右側效益與資源看板 ---------- */
  /* ---------- 4. AI Mentor 專屬 4 階段與課程即時看板 ---------- */
  function buildMentorLivePanel() {
    const S = C.getState();
    const m = S.mentor || {};
    const stages = [
      { key: 'stage1Goal', label: '① 訓練目的', val: String(m.stage1Goal || '').trim() },
      { key: 'stage2Materials', label: '② 課程素材準備', val: String(m.stage2Materials || '').trim() },
      { key: 'stage3Training', label: '③ AI 學員對話訓練', val: String(m.stage3Training || '').trim() },
      { key: 'stage4Review', label: '④ 訓練結果檢視與追蹤', val: String(m.stage4Review || '').trim() }
    ];
    const doneStages = stages.filter(st => st.val.length >= 2).length;
    const topic = String(m.courseTopic || '').trim();
    const cntStr = String(m.courseCount ?? '').trim();
    const cntNum = Number(cntStr);
    const cntOk = /^[1-9]\d*$/.test(cntStr) && Number.isSafeInteger(cntNum) && cntNum >= 1 && cntNum <= 1000;
    const mats = Array.isArray(m.materialTypes) ? m.materialTypes.filter(Boolean) : [];
    const otherOk = !mats.includes('其他') || Boolean(String(m.materialOther || '').trim());
    const matsStr = formatMentorMaterials(m);

    const missing = [];
    stages.forEach(st => {
      if (st.val.length < 2) missing.push({ label: `填寫${st.label}（至少 2 字）`, selector: `[data-mentor-field="${st.key}"]` });
    });
    if (topic.length < 2) missing.push({ label: '填寫課程主題（至少 2 字）', selector: '[data-mentor-field="courseTopic"]' });
    if (!cntOk) missing.push({ label: '填寫預計建課堂數（1～1000 整數）', selector: '[data-mentor-field="courseCount"]' });
    if (!mats.length) missing.push({ label: '勾選至少 1 項現有教材形式', selector: '#mentorCourseSection' });
    else if (!otherOk) missing.push({ label: '填寫現有教材「其他」說明', selector: '[data-mentor-field="materialOther"]' });

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(第 2 區・AI Mentor 專屬)</div>
          <h3 class="lp-title">4 階段架構與課程資料</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>
      ${renderPriorContextChips()}
      <div class="lp-section">
        <div class="lp-section-title">
          <span>4 階段設計進度</span>
          <span class="lp-badge ${doneStages === 4 ? 'is-ok' : 'is-warn'}">${doneStages}/4 階段</span>
        </div>
        ${stages.map(st => `
          <div class="lp-kv-line">
            <span>${esc(st.label)}</span>
            <b style="color:${st.val.length >= 2 ? '#0f766e' : '#b45309'}">${st.val.length >= 2 ? `✓ ${esc(st.val.length > 14 ? st.val.slice(0, 14) + '…' : st.val)}` : '待填寫'}</b>
          </div>
        `).join('')}
      </div>
      <div class="lp-section">
        <div class="lp-section-title">期望上線課程資料</div>
        <div class="lp-kv-line"><span>課程主題</span><b>${topic ? esc(topic.length > 22 ? topic.slice(0, 22) + '…' : topic) : '待填'}</b></div>
        <div class="lp-kv-line"><span>預計建課堂數</span><b>${cntOk ? `${cntNum} 堂` : '待填'}</b></div>
        <div class="lp-kv-line"><span>現有教材形式</span><b>${matsStr ? esc(matsStr.length > 24 ? matsStr.slice(0, 24) + '…' : matsStr) : '尚未勾選'}</b></div>
      </div>
      <div class="lp-section lp-status-foot">
        ${missing.length
          ? `<div class="lp-missing-title">第 2 區尚待補齊(${missing.length} 項)</div>${renderMissingListHtml(missing)}`
          : '<div class="lp-all-ok">✓ AI Mentor 4 階段與課程資料皆已填妥</div>'}
      </div>`;
  }

  /* ---------- 4A. P3-R1 第 3 區專屬：即時效益結算看板 ---------- */
  function buildWorkflowBenefitPanel() {
    const S = C.getState();
    const fm = S.form || {};
    const isAllBank = Boolean(fm.allBankStaff);
    const isMentor = hasMentor(S);
    const isExclMentor = isMentorExcl(S);
    const m = S.mentor || {};
    const users = (S.users || []).filter(u => (u.role || '').trim());
    const flat = C.flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch);
    const aiCount = flat.filter(x => (x.step.isAiAssisted || x.step.stage === 'asis_only') && (x.step.name || '').trim()).length;

    const missing = [];
    const tot = C.totalUserFte();
    const stu = isMentor ? getMentorStudentBenefit(S) : null;
    const oCost = Number(fm.outsourceUnitCost) || 0;
    const oCases = Number(fm.outsourceMonthlyCases) || 0;
    const oYearly = (oCost > 0 && oCases > 0) ? (oCost * oCases * 12) : 0;
    if (isMentor && stu?.isPartial) {
      missing.push({ label: '學員訓練時數 (A)(B)(C)(D) 須填寫完整有效正數', selector: '#mentorStudentBenefitCard' });
    } else if (!tot.validRows && !(isMentor && stu?.isValid) && !oYearly && (fm.benefit || '').trim().length < 10) {
      missing.push({ label: isMentor ? '請填寫講師節省、學員訓練時數或質化效益說明' : '請填寫量化時間試算、委外省費或質化效益說明', selector: '#v3-sec-4' });
    }

    const rolesPreview = isAllBank
      ? '全行人員'
      : (users.length ? users.map(u => `${u.role}${u.count ? ` ${u.count}人` : ''}`).join('、') : '尚未填寫角色');

    const wHints = [];
    const totalPeople = users.reduce((sum, u) => sum + (Number(u.count) || 0), 0);
    if (!isAllBank && totalPeople > 0 && tot.totalMonthly > totalPeople * 168) {
      wHints.push(`預估每月省時(${fmtN(tot.totalMonthly)} 小時)已超過 ${totalPeople} 人全月工時上限(${totalPeople * 168} 小時)，建議再確認數字單位。`);
    }

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(第 3 區・預期效益)</div>
          <h3 class="lp-title">${isMentor ? '雙面向即時效益結算' : '即時效益結算'}</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>

      <div class="lp-section">
        <div class="lp-section-title">承接第 1～2 區範圍</div>
        <div class="lp-kv-line"><span>使用角色</span><b>${isAllBank ? '全行人員' : (users.length ? `${users.length} 類(${esc(rolesPreview)})` : '未填')}</b></div>
        ${isExclMentor
          ? `<div class="lp-kv-line"><span>AI Mentor 課程</span><b>${esc(String(m.courseTopic || '').trim() || '未填')}${m.courseCount ? `（${esc(String(m.courseCount))} 堂）` : ''}</b></div>`
          : `<div class="lp-kv-line"><span>AI 改善步驟</span><b>${aiCount} 個步驟</b></div>`}
      </div>

      ${renderBenefitKpiBlock(false, { showQuality: true, showMentor: isMentor })}
      ${oYearly > 0 ? `<div class="lp-section"><div class="lp-section-title">委外按件計酬省費</div><div class="lp-kv-line"><span>${esc(fm.outsourceLabel || '委外費用節省')}</span><b>約 $${fmtN(Math.round(oYearly), 0)} 元／年</b></div></div>` : ''}

      ${wHints.length
        ? `<div class="lp-section"><div class="v5-logic-hints" role="note" aria-label="填寫溫和提醒">${wHints.map(h => `<div class="v5-logic-hint-item"><span aria-hidden="true">💡</span><span>${esc(h)}</span></div>`).join('')}</div></div>`
        : ''}

      <div class="lp-section lp-status-foot">
        ${missing.length
          ? `<div class="lp-missing-title">第 3 區尚待補齊</div>${renderMissingListHtml(missing)}`
          : '<div class="lp-all-ok">✓ 第 3 區預期效益已填妥</div>'}
      </div>`;
  }

  /* ---------- 4B. P3-R1 第 4 區專屬：系統與資源檢核看板 ---------- */
  function buildWorkflowMetaPanel(keepSlide2Open = false) {
    const S = C.getState();
    const fm = S.form || {};
    const isAllBank = Boolean(fm.allBankStaff);
    const extCost = C.totalExternalSystemCost();
    const sysList = (S.systems || []).filter(x => (x.name || '').trim());
    const hasPendingSysDev = isSysNeeded(fm.hasSys) && (S.systems || []).some(x => x?.devType === '尚待確認');
    const piiList = (S.piiItems || []).filter(x => (x.type || '').trim());
    const users = (S.users || []).filter(u => (u.role || '').trim());
    const flat = C.flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch);
    const tot = C.totalUserFte();
    const chTxt = String(fm.channel || '').trim();

    const missing = [];
    if (!fm.hasSys) missing.push({ label: '尚未選擇是否需要新建或串接系統', selector: '[data-field="hasSys"]' });
    if (!fm.hasPII) missing.push({ label: '尚未選擇是否涉及機敏資料(含個資)', selector: '[data-field="hasPII"]' });

    const s2 = typeof C.buildSlide2LeftSummary === 'function' ? C.buildSlide2LeftSummary(1) : null;
    const unitPreview = (s2?.unitFull) || '(下一步填寫提案單位)';
    const goalPreview = s2?.projectGoal || '';
    const dutyPreview = isAllBank
      ? '全行人員（免逐一填寫角色明細）'
      : (s2
          ? (s2.isSplitRoles ? s2.summaryRoles : s2.usersDesc)
          : (users.length ? users.map(u => `${u.role}${String(u.task || '').trim() ? `(${u.task.trim()})` : ''}`).join('；') : '尚未填寫'));
    const flowPreview = s2?.flowDesc || '尚未填寫';
    const painPreview = s2?.displayPain || '尚未填寫';
    const userImpactPreview = isAllBank
      ? '全行人員'
      : (s2
          ? `${s2.userVal}${s2.userBreakdown ? `(${s2.userBreakdown})` : ''}`
          : (tot.totalCount ? `共 ${tot.totalCount} 人` : '待填人數'));
    const timeImpactPreview = s2
      ? `${s2.timeVal}${s2.timeSub ? `｜${s2.timeSub}` : ''}`
      : '待評估';
    const benImpactParts = s2
      ? [s2.benefitVal, s2.benefitSub, s2.benefitQual].filter(Boolean)
      : [];

    const mHints = [];
    if (isPiiYes(fm.hasPII) && !isMentorExcl(S)) {
      const hasReview = flat.some(x => {
        const r1 = String(x.step.asIsReview || '').trim();
        const r2 = String(x.step.manualWork || '').trim();
        return Boolean(r1 || (r2 && r2 !== '無須人工'));
      });
      if (!hasReview) {
        mHints.push('已勾選涉及機敏資料(含個資)，建議於關鍵步驟補充「人員覆核／把關」說明，送審更順利。');
      }
    }

    return `
      <div class="lp-head">
        <div>
          <div class="lp-eyebrow">即時對照(第 4 區・系統與機敏資料)</div>
          <h3 class="lp-title">系統與資源檢核</h3>
        </div>
        <span class="lp-live-dot">即時同步</span>
      </div>

      <div class="lp-section">
        <div class="lp-section-title">系統、機敏資料與預算</div>
        <div class="lp-kv-line"><span>系統串接</span><b>${esc(fm.hasSys || '尚未選擇')}${isSysNeeded(fm.hasSys) ? `(${sysList.length} 套${hasPendingSysDev ? '・含尚待確認' : ''})` : ''}</b></div>
        ${extCost > 0 ? `<div class="lp-kv-line"><span>外廠開發費</span><b>$${fmtN(Math.round(extCost), 0)} 元</b></div>` : (hasPendingSysDev ? '<div class="lp-kv-line"><span>外廠開發費</span><b>尚待確認</b></div>' : '')}
        <div class="lp-kv-line"><span>機敏資料(含個資)</span><b>${esc(fm.hasPII || '尚未選擇')}${isPiiYes(fm.hasPII) ? `(${piiList.length} 項)` : ''}</b></div>
        <div class="lp-kv-line"><span>預算規劃</span><b>${esc(fm.hasBudget || '尚未選擇')}${fm.hasBudget === '有預算' && fm.budgetInfo ? `｜${esc(fm.budgetInfo)}` : ''}</b></div>
        ${chTxt ? `<div class="lp-kv-line"><span>使用者操作介面</span><b>${esc(chTxt.length > 26 ? chTxt.slice(0, 26) + '…' : chTxt)}</b></div>` : ''}
      </div>

      <details class="lp-slide2-preview"${keepSlide2Open ? ' open' : ''}>
        <summary>📄 預覽簡報第 2 頁左表摘要(與下載簡報同步)</summary>
        <div class="lp-slide2-body">
          <div><strong>單位：</strong>${esc(unitPreview)}</div>
          ${goalPreview ? `<div><strong>目標：</strong>${esc(goalPreview)}</div>` : ''}
          <div><strong>工作職掌：</strong>${esc(dutyPreview).replace(/\n/g, '<br>')}</div>
          <div><strong>現行流程：</strong>${esc(flowPreview)}</div>
          <div><strong>現行痛點：</strong>${esc(painPreview).replace(/\n/g, '<br>')}</div>
          <div><strong>影響人員：</strong>${esc(userImpactPreview)}</div>
          <div><strong>作業時間：</strong>${esc(timeImpactPreview)}</div>
          <div><strong>預期效益：</strong>${benImpactParts.length ? esc(benImpactParts.join(' ｜ ')) : '待評估'}</div>
        </div>
      </details>

      ${mHints.length
        ? `<div class="lp-section"><div class="v5-logic-hints" role="note" aria-label="填寫溫和提醒">${mHints.map(h => `<div class="v5-logic-hint-item"><span aria-hidden="true">💡</span><span>${esc(h)}</span></div>`).join('')}</div></div>`
        : ''}

      <div class="lp-section lp-status-foot">
        ${missing.length
          ? `<div class="lp-missing-title">第 4 區尚待補齊</div>${renderMissingListHtml(missing)}`
          : '<div class="lp-all-ok">✓ 第 4 區系統與機敏資料已填妥</div>'}
      </div>`;
  }

  /* ---------- 5. P3-R2 獨立系統與機敏資料檢核頁即時看板 ---------- */
  function buildMetaInfoPanel() {
    const S = C.getState();
    const fm = S.form || {};
    const extCost = C.totalExternalSystemCost();
    const sysList = (S.systems || []).filter(x => (x.name || '').trim());
    const hasPendingSysDev = isSysNeeded(fm.hasSys) && (S.systems || []).some(x => x?.devType === '尚待確認');
    const piiList = (S.piiItems || []).filter(x => (x.type || '').trim());
    const chTxt = String(fm.channel || '').trim();
    const missing = [];
    if (!fm.hasSys) missing.push({ label: '尚未選擇是否需要新建或串接系統', selector: '[data-field="hasSys"]' });
    if (!fm.hasPII) missing.push({ label: '尚未選擇是否涉及機敏資料(含個資)', selector: '[data-field="hasPII"]' });

    return `
      <div class="live-panel-card">
        <div class="lp-head">
          <div>
            <div class="lp-eyebrow">即時對照(系統與機敏資料)</div>
            <h3 class="lp-title">系統與資源總覽</h3>
          </div>
          <span class="lp-live-dot">即時同步</span>
        </div>
        ${renderPriorContextChips()}
        <div class="lp-section">
          <div class="lp-section-title">本頁檢核狀態</div>
          <div class="lp-kv-line"><span>系統串接</span><b>${esc(fm.hasSys || '尚未選擇')}${isSysNeeded(fm.hasSys) ? `(${sysList.length} 套${hasPendingSysDev ? '・含尚待確認' : ''})` : ''}</b></div>
          <div class="lp-kv-line"><span>外部廠商開發費</span><b>${extCost > 0 ? `$${fmtN(Math.round(extCost), 0)} 元` : (hasPendingSysDev ? '尚待確認' : '無／未填')}</b></div>
          <div class="lp-kv-line"><span>機敏資料(含個資)</span><b>${esc(fm.hasPII || '尚未選擇')}${isPiiYes(fm.hasPII) ? `(${piiList.length} 項)` : ''}</b></div>
          <div class="lp-kv-line"><span>專案預算</span><b>${esc(fm.hasBudget || '尚未選擇')}</b></div>
          ${chTxt ? `<div class="lp-kv-line"><span>使用者操作介面</span><b>${esc(chTxt.length > 26 ? chTxt.slice(0, 26) + '…' : chTxt)}</b></div>` : ''}
        </div>
        ${renderBenefitKpiBlock(false, { showQuality: false })}
        <div class="lp-section lp-status-foot">
          ${missing.length
            ? `<div class="lp-missing-title">尚待補齊</div>${renderMissingListHtml(missing)}`
            : '<div class="lp-all-ok">✓ 系統與機敏資料檢核已填妥，可點「下一步」</div>'}
        </div>
      </div>`;
  }

  /* ---------- 6. P4-1 專案名稱與基本資料（簡報封面即時預覽） ---------- */
  function buildStartCoverPanel() {
    const S = C.getState();
    const fm = S.form || {};
    const d = C.derived();
    const isOcr = S.history.includes('ocr');
    const isMentor = !isOcr && hasMentor(S);
    const pName = (fm.projectName || '').trim();
    const nameLen = pName.length;
    const dup = pName ? C.checkProjectNameDuplicate(pName) : null;
    const unitStr = [fm.division, fm.dept, fm.section].filter(Boolean).join(' ／ ') || '(待填提案單位)';
    const contactStr = [fm.name, fm.ext].filter(Boolean).join(' ｜ ') || '(待填聯絡窗口)';
    const useUnits = fm.allBankStaff
      ? '全行人員'
      : (fm.useSameUnit === 'yes'
        ? '同提案單位'
        : (fm.useSameUnit === 'all'
          ? '全行使用'
          : ((fm.useUnits || []).map(u => [u.division, u.dept].filter(Boolean).join(' ')).filter(Boolean).join('、') || '(待填使用單位)')));

    const { tot, stu, effectiveFte, yrAmt } = calcAnnualSaving(isOcr);
    const hasQuant = tot.validRows > 0 || (isMentor && stu?.isValid);
    const ocrCost = isOcr ? C.totalOcrCost() : null;
    const flat = C.flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch);
    const aiSteps = flat.filter(x => (x.step.isAiAssisted || x.step.stage === 'asis_only') && (x.step.name || '').trim()).length;

    const coverMissing = [];
    if (!pName) coverMissing.push({ label: '專案名稱', selector: '[data-k="projectName"]' });
    else if (nameLen > 15) coverMissing.push({ label: '專案名稱超過 15 字上限', selector: '[data-k="projectName"]' });
    if (!fm.division || !fm.dept || !fm.section) coverMissing.push({ label: '提案總處／處部／科別', selector: !fm.division ? '[data-k="division"]' : (!fm.dept ? '[data-k="dept"]' : '[data-k="section"]') });
    if (!fm.name || !fm.ext) coverMissing.push({ label: '聯絡人與分機', selector: !fm.name ? '[data-k="name"]' : '[data-k="ext"]' });
    if (!fm.useSameUnit) coverMissing.push({ label: '使用單位設定', selector: '#v5-start-unit' });

    return `
      <div class="live-panel-card lp-cover-preview">
        <div class="lp-head">
          <div>
            <div class="lp-eyebrow">即時對照(簡報封面預覽)</div>
            <h3 class="lp-title">送案前最後核對</h3>
          </div>
          <span class="lp-live-dot">即時同步</span>
        </div>

        <div class="lp-slide-mock">
          <div class="lp-slide-tag">${esc(d.scenario || (isOcr ? 'OCR 文件辨識' : 'AI 需求提案'))}</div>
          <div class="lp-slide-title ${pName ? '' : 'is-placeholder'}">${esc(pName || '(請於左側輸入專案名稱)')}</div>
          <div class="lp-slide-meta">
            <div><span>提案單位</span><b>${esc(unitStr)}</b></div>
            <div><span>聯絡窗口</span><b>${esc(contactStr)}</b></div>
            <div><span>使用對象</span><b>${esc(useUnits)}</b></div>
          </div>
          ${pName ? `<div class="lp-slide-check ${nameLen <= 15 && !dup?.exact ? 'is-ok' : 'is-warn'}">${nameLen <= 15 ? `✓ 字數合規(${nameLen}/15 字)` : `⚠ 超過 15 字(${nameLen}/15 字)`}${dup?.exact ? ' ｜ ⚠ 與既有案名重複' : ''}</div>` : ''}
        </div>

        <div class="lp-section">
          <div class="lp-section-title">承接全案核心數據</div>
          ${isOcr ? `<div class="lp-kv-line"><span>OCR 合格文件</span><b>${ocrCost ? `${ocrCost.qualifiedCount} 種` : '0 種'}</b></div>` : ''}
          ${!isOcr && !isMentorExcl(S) && aiSteps > 0 ? `<div class="lp-kv-line"><span>AI 協助步驟</span><b>${aiSteps} 個步驟</b></div>` : ''}
          ${isMentor && (S.mentor?.courseTopic || '').trim() ? `<div class="lp-kv-line"><span>課程主題</span><b>${esc(S.mentor.courseTopic.trim())}</b></div>` : ''}
          <div class="lp-kv-line"><span>年度預估效益</span><b>${hasQuant ? `${fmtN(isMentor ? effectiveFte : tot.totalFte, 2)} FTE${yrAmt > 0 ? `($${fmtN(yrAmt, 0)}/年)` : ''}` : '質化說明／未量化'}</b></div>
        </div>

        <div class="lp-section lp-status-foot">
          ${coverMissing.length
            ? `<div class="lp-missing-title">封面待補欄位</div>${renderMissingListHtml(coverMissing)}`
            : '<div class="lp-all-ok">✓ 封面資料完整，可直接查看結果並下載簡報</div>'}
        </div>
      </div>`;
  }

  function updatePanels() {
    const layout = document.querySelector('main.layout');
    const side = document.getElementById('side');
    if (!layout || !side) return;

    const intro = C.getIntroMode();
    const id = intro ? null : C.current();

    // 1. P3-R1 (wwwww)：頁內雙層工作室（步驟 1～3 流程圖/AI Mentor ＋ 步驟 4～5 效益與資源）
    if (id === 'wwwww') {
      layout.classList.remove('has-live-panel');
      side.innerHTML = '';
      const S = C.getState();
      const strip = document.getElementById('wFlowScenarioStrip');
      if (strip) {
        const html = renderPriorContextChips();
        strip.innerHTML = html;
        strip.hidden = !html;
      }
      const mentorPanel = document.getElementById('mentorLivePanel');
      if (mentorPanel) {
        mentorPanel.innerHTML = isMentorExcl(S) ? buildMentorLivePanel() : '';
      }
      const wPanel = document.getElementById('wLiveBenefitPanel');
      if (wPanel) {
        wPanel.innerHTML = buildWorkflowBenefitPanel();
      }
      const mPanel = document.getElementById('wLiveMetaPanel');
      if (mPanel) {
        const prevOpen = Boolean(mPanel.querySelector('.lp-slide2-preview')?.open);
        mPanel.innerHTML = buildWorkflowMetaPanel(prevOpen);
      }
      return;
    }

    // 2. P3-OCR (ocr) 與 P3-OCR-2 (ocr_verify)
    if (id === 'ocr') {
      layout.classList.remove('has-live-panel');
      side.innerHTML = '';
      const S = C.getState();
      if (S.ocr?.isExpansion === '是') {
        const expDocs = document.getElementById('ocrExpDocsPanel');
        if (expDocs) expDocs.innerHTML = buildOcrExpDocsPanel();
        const expBen = document.getElementById('ocrExpBenefitPanel');
        if (expBen) expBen.innerHTML = buildOcrExpBenefitPanel();
      } else {
        const dPanel = document.getElementById('ocrLiveDocsPanel');
        if (dPanel) dPanel.innerHTML = buildOcrDocsPanel();
        const bPanel = document.getElementById('ocrLiveBenefitPanel');
        if (bPanel) bPanel.innerHTML = buildOcrBenefitPanel();
      }
      return;
    }
    if (id === 'ocr_verify') {
      layout.classList.remove('has-live-panel');
      side.innerHTML = '';
      const vPanel = document.getElementById('ocrLiveVerifyPanel');
      if (vPanel) vPanel.innerHTML = buildOcrVerifyPanel();
      return;
    }

    // 3. P3-KM2 (km_benefit)：頁內雙層工作室（文件清單配文件彙整、效益配 FTE 結算）
    if (id === 'km_benefit') {
      layout.classList.remove('has-live-panel');
      side.innerHTML = '';
      const dPanel = document.getElementById('kmLiveDocsPanel');
      if (dPanel) dPanel.innerHTML = buildKm2DocsPanel();
      const bPanel = document.getElementById('kmLiveBenefitPanel');
      if (bPanel) bPanel.innerHTML = buildKm2BenefitPanel();
      return;
    }

    if (!id || !SIDE_PANEL_IDS.has(id)) {
      layout.classList.remove('has-live-panel');
      side.innerHTML = '';
      return;
    }

    layout.classList.add('has-live-panel');
    if (id === 'meta_info') side.innerHTML = buildMetaInfoPanel();
    else if (id === 'start') side.innerHTML = buildStartCoverPanel();
  }

  function scheduleRefresh() {
    clearTimeout(refreshTimer);
    refreshTimer = setTimeout(updatePanels, 55);
  }

  // 1. 畫面每次重繪立即同步，並支援手動刷新事件
  document.addEventListener('fapgt:render', updatePanels);
  document.addEventListener('fapgt:refresh-panels', updatePanels);

  // 2. 使用者在 #view 內打字、切換選單或點擊按鈕時即時刷新右側看板
  document.addEventListener('input', (e) => {
    if (e.target && e.target.closest('#view')) scheduleRefresh();
  });
  document.addEventListener('change', (e) => {
    if (e.target && e.target.closest('#view')) scheduleRefresh();
  });
  document.addEventListener('click', (e) => {
    // 點擊 OCR 右側看板的文件項目 ➔ 展開並捲動到該文件卡片
    const jumpVerify = e.target.closest('[data-lp-jump-verify]');
    if (jumpVerify) {
      const [kind, idx] = String(jumpVerify.dataset.lpJumpVerify || '').split(':');
      const card = document.getElementById(`ocr-verify-card-${kind}-${idx}`);
      if (card) {
        if (card.classList.contains('is-collapsed')) {
          const toggle = card.querySelector('[data-act="toggle-ocr-verify-card"]');
          if (toggle) toggle.click();
          else card.classList.remove('is-collapsed');
        }
        card.scrollIntoView({ behavior: 'smooth', block: 'center' });
        card.classList.add('lp-flash');
        setTimeout(() => card.classList.remove('lp-flash'), 1100);
      }
      return;
    }
    const jumpBtn = e.target.closest('[data-lp-jump-doc]');
    if (jumpBtn) {
      const idx = jumpBtn.dataset.lpJumpDoc;
      const kind = jumpBtn.dataset.lpDocKind;
      const card = document.querySelector(`.ocr-doc-card[data-doc-index="${idx}"][data-doc-list="${kind}"]`)
        || document.querySelectorAll('.ocr-doc-card')[Number(idx)];
      if (card) {
        if (card.classList.contains('is-collapsed')) {
          const toggle = card.querySelector('[data-act="toggle-ocr-card"], [data-act="toggle-doc-card"], .ocr-doc-toggle');
          if (toggle) toggle.click();
          else card.classList.remove('is-collapsed');
        }
        card.scrollIntoView({ behavior: 'smooth', block: 'center' });
        card.classList.add('lp-flash');
        setTimeout(() => card.classList.remove('lp-flash'), 1100);
      }
      return;
    }
    if (e.target && e.target.closest('#view')) scheduleRefresh();
  });

  window.FAPGT_LIVE_PANEL = { updatePanels, scheduleRefresh };

  // 初始載入若已渲染完成則立即補繪一次
  if (document.readyState !== 'loading') updatePanels();
})();
