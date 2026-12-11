/* ==========================================================================
   FAPGT — 效益試算與核心檢核引擎模組（免建置純靜態，支援 file:// 直接開啟）
   涵蓋：FTE 與工時節省公式、OCR 適用規格與完整性檢核、KM2.0 與人事時地物檢核、表單填寫進度輔助
   ========================================================================== */
(function (global) {
  'use strict';
  global.FAPGT_MODS = global.FAPGT_MODS || {};
  global.FAPGT_MODS.createCalcValidation = function (ctx) {
    const {
      F, N, $, $$, fmtN, flattenWorkflowSteps, current, dataSourcesStatus, toast
    } = ctx;
    const S = new Proxy({}, {
      get: (_, p) => ctx.getState()[p],
      set: (_, p, v) => { ctx.getState()[p] = v; return true; },
      has: (_, p) => p in ctx.getState(),
      ownKeys: () => Reflect.ownKeys(ctx.getState()),
      getOwnPropertyDescriptor: (_, p) => Reflect.getOwnPropertyDescriptor(ctx.getState(), p)
    });
  /* ================= 效益評估與 FTE 計算 ================= */
  const benefitPeriods = {
    day: { label: '日', yearly: 252 },
    month: { label: '月', yearly: 12 },
    quarter: { label: '季', yearly: 4 },
    year: { label: '年', yearly: 1 }
  };
  function benefitFrequencyText(b) {
    const period = benefitPeriods[b.frequencyUnit];
    return period ? `每人每${period.label} ${b.frequencyCount} 次` : '';
  }
  const overallPeriods = {
    week: { label: '每週', monthlyFactor: 52 / 12 },
    month: { label: '每月', monthlyFactor: 1 },
    quarter: { label: '每季', monthlyFactor: 1 / 3 },
    year: { label: '每年', monthlyFactor: 1 / 12 }
  };

  const MAX_BENEFIT_HOURS = 10000000;   // 單項工時上限 1,000 萬小時
  const MAX_BENEFIT_VOL = 100000000;    // 單項件數／次數上限 1 億件
  const MAX_BENEFIT_PEOPLE = 1000000;   // 參與人數上限 100 萬人
  const MAX_BENEFIT_MINUTES = 100000;   // 單次分鐘上限 10 萬分鐘
  const MAX_OCR_DOC_VOL = 100000000;    // 每月件數上限 1 億件
  const MAX_OCR_PAGES = 50000;          // 單份頁數上限 5 萬頁
  const MAX_FTE_UNIT_COST = 1000000000; // 1 FTE 年成本上限 10 億元
  const MAX_API_COST = 10000000000;     // API 串接預估上限 100 億元
  const MAX_PRIOR_FTE = 100000;         // 前案 FTE 上限 10 萬 FTE

  function isStrictPositiveIntStr(val, max = MAX_OCR_DOC_VOL) {
    const s = String(val ?? '').trim();
    if (!/^[1-9]\d*$/.test(s)) return false;
    const n = Number(s);
    return Number.isSafeInteger(n) && n > 0 && n <= max;
  }

  function isFiniteNonNeg(val, max = MAX_API_COST) {
    const s = String(val ?? '').trim();
    if (!s) return false;
    const n = Number(s);
    return Number.isFinite(n) && n >= 0 && n <= max;
  }

  function isFinitePositive(val, max = MAX_BENEFIT_VOL) {
    const s = String(val ?? '').trim();
    if (!s) return false;
    const n = Number(s);
    return Number.isFinite(n) && n > 0 && n <= max;
  }

  function benefitCalc(b) {
    const mode = b.calcMode || 'per_person';
    if (!String(b.task || '').trim()) return null;

    if (mode === 'overall' || mode === 'overall_pct') {
      const pKey = b.overallPeriod || 'month';
      const pInfo = overallPeriods[pKey] || overallPeriods.month;
      if (!isFinitePositive(b.currentHours, MAX_BENEFIT_HOURS)) return null;
      const curH = Number(b.currentHours);

      let futH = 0;
      if (mode === 'overall') {
        if (!isFiniteNonNeg(b.futureHours, MAX_BENEFIT_HOURS)) return null;
        futH = Number(b.futureHours);
      } else {
        if (!isFiniteNonNeg(b.savingPct, 100)) return null;
        const pct = Number(b.savingPct);
        futH = curH * (1 - pct / 100);
      }

      const currentMonthly = curH * pInfo.monthlyFactor;
      const futureMonthly = futH * pInfo.monthlyFactor;
      const savedMonthly = currentMonthly - futureMonthly;
      const savedYearly = savedMonthly * 12;
      const fte = savedYearly / F.meta.fteBase;
      if (![currentMonthly, futureMonthly, savedMonthly, savedYearly, fte].every(Number.isFinite)) return null;
      return {
        calcMode: mode,
        overallPeriod: pKey,
        currentHours: curH,
        futureHours: futH,
        savingPct: mode === 'overall_pct' ? Number(b.savingPct) : null,
        currentMonthly, futureMonthly, savedMonthly, savedYearly,
        fte
      };
    }

    const isTotalMode = mode === 'total';
    if (!isFinitePositive(b.currentMinutes, MAX_BENEFIT_MINUTES)) return null;
    if (!isFiniteNonNeg(b.futureMinutes, MAX_BENEFIT_MINUTES)) return null;
    const current = Number(b.currentMinutes);
    const future = Number(b.futureMinutes);

    let yearlyVolume = 0;
    let peopleCount = 1;
    let frequencyCount = 1;

    if (isTotalMode) {
      if (!b.totalPeriod) b.totalPeriod = 'month';
      if (!isFinitePositive(b.totalVolume, MAX_BENEFIT_VOL)) return null;
      const vol = Number(b.totalVolume);
      yearlyVolume = b.totalPeriod === 'year' ? vol : vol * 12;
      peopleCount = isFinitePositive(b.peopleCount, MAX_BENEFIT_PEOPLE) ? Number(b.peopleCount) : 1;
      frequencyCount = vol;
    } else {
      const period = benefitPeriods[b.frequencyUnit];
      if (!isFinitePositive(b.peopleCount, MAX_BENEFIT_PEOPLE) || !isFinitePositive(b.frequencyCount, MAX_BENEFIT_VOL) || !period) return null;
      peopleCount = Number(b.peopleCount);
      frequencyCount = Number(b.frequencyCount);
      yearlyVolume = peopleCount * frequencyCount * period.yearly;
    }

    if (!Number.isFinite(yearlyVolume) || yearlyVolume <= 0) return null;
    const currentMonthly = yearlyVolume * current / 60 / 12;
    const futureMonthly = yearlyVolume * future / 60 / 12;
    const savedMonthly = currentMonthly - futureMonthly;
    const savedYearly = savedMonthly * 12;
    const fte = savedYearly / F.meta.fteBase;
    if (![currentMonthly, futureMonthly, savedMonthly, savedYearly, fte].every(Number.isFinite)) return null;
    return {
      peopleCount, frequencyCount, frequencyUnit: b.frequencyUnit,
      calcMode: mode,
      totalVolume: b.totalVolume, totalPeriod: b.totalPeriod,
      yearlyVolume, currentMonthly, futureMonthly, savedMonthly, savedYearly,
      fte
    };
  }

  function benefitPptRowTexts(b, r) {
    const mode = b.calcMode || 'per_person';
    if (mode === 'overall') {
      const pLabel = (overallPeriods[b.overallPeriod || 'month'] || overallPeriods.month).label;
      return {
        people: '整體專案',
        freq: `${pLabel}整體工時`,
        current: `${fmtN(b.currentHours)} 小時`,
        future: `${fmtN(b.futureHours)} 小時`,
        line: `• ${b.task}（整體專案耗時）：${pLabel}現行約 ${fmtN(b.currentHours)} 小時，預計導入後約 ${fmtN(b.futureHours)} 小時；每月平均工時差額 ${fmtN(r.savedMonthly)} 小時。`
      };
    }
    if (mode === 'overall_pct') {
      const pLabel = (overallPeriods[b.overallPeriod || 'month'] || overallPeriods.month).label;
      return {
        people: '整體專案',
        freq: `${pLabel}（省 ${fmtN(b.savingPct)}%）`,
        current: `${fmtN(b.currentHours)} 小時`,
        future: `${fmtN(r.futureHours)} 小時`,
        line: `• ${b.task}（整體工時×節省比例）：${pLabel}現行約 ${fmtN(b.currentHours)} 小時，預估可節省 ${fmtN(b.savingPct)}%（未來約 ${fmtN(r.futureHours)} 小時）；每月平均工時差額 ${fmtN(r.savedMonthly)} 小時。`
      };
    }
    if (mode === 'total') {
      const pLabel = b.totalPeriod === 'year' ? '每年' : '每月';
      return {
        people: b.peopleCount ? `${b.peopleCount} 人` : '全單位',
        freq: `${pLabel}總計 ${fmtN(b.totalVolume)} 件`,
        current: `${b.currentMinutes} 分鐘/件`,
        future: `${b.futureMinutes} 分鐘/件`,
        line: `• ${b.task}（全單位總量）：${pLabel}共 ${fmtN(b.totalVolume)} 件；現行每次 ${b.currentMinutes} 分鐘，預計每次 ${b.futureMinutes} 分鐘；每月平均工時差額 ${fmtN(r.savedMonthly)} 小時。`
      };
    }
    const pLabel = benefitPeriods[b.frequencyUnit]?.label || '月';
    return {
      people: `${b.peopleCount} 人`,
      freq: `每人每${pLabel}${b.frequencyCount}次`,
      current: `${b.currentMinutes} 分鐘`,
      future: `${b.futureMinutes} 分鐘`,
      line: `• ${b.task}：${b.peopleCount} 人，${benefitFrequencyText(b)}；現行每次 ${b.currentMinutes} 分鐘，預計每次仍需 ${b.futureMinutes} 分鐘；每月平均工時差額 ${fmtN(r.savedMonthly)} 小時。`
    };
  }

  function totalUserFte() {
    const totalCount = (S.users || []).reduce((sum, u) => sum + (isStrictPositiveIntStr(u.count, MAX_BENEFIT_PEOPLE) ? Number(u.count) : 0), 0);
    let currentMonthly = 0;
    let futureMonthly = 0;
    let validRows = 0;
    let invalidNumericRows = 0;
    (S.benefits || []).forEach(b => {
      const hasAnyNum = [b.peopleCount, b.frequencyCount, b.totalVolume, b.currentMinutes, b.futureMinutes, b.currentHours, b.futureHours, b.savingPct]
        .some(v => String(v ?? '').trim() !== '');
      const r = benefitCalc(b);
      if (r) {
        currentMonthly += r.currentMonthly;
        futureMonthly += r.futureMonthly;
        validRows++;
      } else if (hasAnyNum || String(b.task || '').trim()) {
        invalidNumericRows++;
      }
    });
    const totalMonthly = currentMonthly - futureMonthly;
    const totalYearly = totalMonthly * 12;
    const totalFte = totalYearly / F.meta.fteBase;
    if (![currentMonthly, futureMonthly, totalMonthly, totalYearly, totalFte].every(Number.isFinite)) {
      return { totalCount, currentMonthly: 0, futureMonthly: 0, totalMonthly: 0, savedMonthly: 0, totalYearly: 0, totalFte: 0, validRows: 0, hasOverflow: true, invalidNumericRows: invalidNumericRows + 1 };
    }
    return { totalCount, currentMonthly, futureMonthly, totalMonthly, savedMonthly: totalMonthly, totalYearly, totalFte, validRows, hasOverflow: false, invalidNumericRows };
  }

  function ocrDocUnitCost(doc) {
    if (!doc) return 0;
    if (!isStrictPositiveIntStr(doc.avgPages, MAX_OCR_PAGES)) return 0;
    const pages = Number(doc.avgPages);
    const rate = Number(doc.unitCostPerPage);
    return (Number.isFinite(pages) && pages > 0 && Number.isFinite(rate) && rate > 0) ? pages * rate : 0;
  }

  function totalOcrCost() {
    const rawDocs = S.ocr?.isExpansion === '是'
      ? (S.ocr.newDocuments || [])
      : (S.ocr?.docs || []);
    const startedDocs = rawDocs.filter(d => String(d.name || '').trim() || d.isOcr || d.volume);
    const qualifiedDocs = rawDocs.filter(docPass);
    const excludedCount = startedDocs.filter(d => !docPass(d)).length;
    let monthly = 0;
    let pricedCount = 0;
    let unpricedCount = 0;
    qualifiedDocs.forEach(d => {
      const unitCost = ocrDocUnitCost(d);
      if (isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL) && unitCost > 0) {
        monthly += Number(d.volume) * unitCost;
        pricedCount++;
      } else {
        unpricedCount++;
      }
    });
    return {
      monthly,
      yearly: monthly * 12,
      hasData: pricedCount > 0,
      qualifiedCount: qualifiedDocs.length,
      pricedCount,
      unpricedCount,
      excludedCount,
      isPartial: pricedCount > 0 && unpricedCount > 0
    };
  }

  function ocrCostCoverageText(ocrCostInput) {
    const c = ocrCostInput || totalOcrCost();
    const exclNote = c.excludedCount > 0 ? `；另有 ${c.excludedCount} 種不適用／非 OCR 文件未計入送案成本` : '';
    if (c.hasData) {
      if (c.isPartial) {
        return `已知部分月估參考 $${fmtN(Math.round(c.monthly), 0)} 元（年估約 $${fmtN(Math.round(c.yearly), 0)} 元；僅涵蓋已填頁數與單價之 ${c.pricedCount}／${c.qualifiedCount} 種合格送案文件，另有 ${c.unpricedCount} 種合格文件待驗測評估${exclNote}）`;
      }
      return `月估參考 $${fmtN(Math.round(c.monthly), 0)} 元（年估約 $${fmtN(Math.round(c.yearly), 0)} 元；涵蓋本次送案全部 ${c.qualifiedCount} 種合格文件，實際成本待驗測確認${exclNote}）`;
    }
    if (c.qualifiedCount > 0) {
      return `待驗測後評估（本次送案共 ${c.qualifiedCount} 種合格文件尚未填寫參考頁數與單價${exclNote}）`;
    }
    return S.ocr?.isExpansion === '是'
      ? `無新增文件辨識單價試算（沿用既有／共用文件${exclNote}）`
      : `待驗測後評估${exclNote ? `（${exclNote.slice(1)}）` : ''}`;
  }

  function totalExternalSystemCost() {
    if (S.form.hasSys !== '架設或串接現有系統') return 0;
    return (S.systems || []).reduce((sum, row) => {
      if (row && row.devType === '外部廠商開發') {
        const c = Number(row.devCost);
        if (Number.isFinite(c) && c > 0) return sum + c;
      }
      return sum;
    }, 0);
  }

  function monthlyCasesState() {
    const actualRaw = String(S.form?.actualMonthlyCases ?? '').trim();
    const volRowsCount = (S.benefits || []).filter(b => {
      const r = benefitCalc(b);
      return r && r.yearlyVolume > 0;
    }).length;
    if (actualRaw !== '' && isFinitePositive(actualRaw, MAX_OCR_DOC_VOL * 10)) {
      return { cases: Number(actualRaw), needsActualConfirm: false, volRowsCount };
    }
    if (volRowsCount >= 2) {
      // 多步驟同批案件未確認全案實際件數前，暫停加總以避免重複計數低估每案成本
      return { cases: 0, needsActualConfirm: true, volRowsCount };
    }
    let cases = 0;
    (S.benefits || []).forEach(b => {
      const r = benefitCalc(b);
      if (r && r.yearlyVolume > 0) cases += r.yearlyVolume / 12;
    });
    if (cases > 0) return { cases, needsActualConfirm: false, volRowsCount };
    if (S.ocr && S.ocr.isExpansion !== '是') {
      const ocrVol = (S.ocr.docs || []).filter(docPass).reduce((sum, d) => sum + (isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL) ? Number(d.volume) : 0), 0);
      if (ocrVol > 0) return { cases: ocrVol, needsActualConfirm: false, volRowsCount };
    }
    return { cases: 0, needsActualConfirm: false, volRowsCount };
  }

  function totalMonthlyCases() {
    return monthlyCasesState().cases;
  }

  function ocrApiCostSummaryText() {
    const periodMap = {
      once: '一次性建置費',
      monthly: '每月',
      yearly: '每年',
      pending: '計價週期待確認'
    };
    const pLabel = periodMap[S.ocr?.apiCostPeriod || 'once'] || '計價週期待確認';
    if (S.ocr && S.ocr.apiCostStatus === 'amount' && isFiniteNonNeg(S.ocr.apiCostAmount, MAX_API_COST)) {
      return `預估 $${fmtN(Math.round(Number(S.ocr.apiCostAmount)), 0)} 元（${pLabel}；由需求單位負擔，實際費用待確認）`;
    }
    return '待評估（系統串接相關費用由需求單位負擔）';
  }

  function ocrDocSystemSummary(doc) {
    if (!doc) return '未填';
    const a = String(doc.sourceA || doc.inputSystem || '').trim();
    const ab2 = String(doc.transferAB2 || '').trim();
    const b2 = String(doc.storageB2 || '').trim();
    const b1Part = doc.noBranchB1 || (doc.transferAB1 === '無' && doc.storageB1 === '無')
      ? 'B1分流:無'
      : ([doc.transferAB1, doc.storageB1].some(v => String(v || '').trim())
          ? `A→B1:${doc.transferAB1 || '未填'}／B1:${doc.storageB1 || '未填'}`
          : '');
    const b2c = String(doc.transferB2C || '').trim();
    const cd = String(doc.transferCD || '').trim();
    const d = String(doc.storageD || doc.outputSystem || '').trim();
    if (!a && !b2 && !d) return '未填';
    return [
      `來源(A):${a || '未填'}`,
      (ab2 || b2) ? `A→B2:${ab2 || '未填'}／儲存(B2):${b2 || '未填'}` : '',
      b1Part,
      b2c ? `B2→C:${b2c}` : '',
      cd ? `C→D:${cd}` : '',
      `接收(D):${d || '未填'}`
    ].filter(Boolean).join(' ｜ ');
  }

  function buildStructuredBenefitText() {
    const tot = totalUserFte();
    const isOcrCase = S.history.includes('ocr') || (Array.isArray(S.choices.scenario) && S.choices.scenario.length === 1 && S.choices.scenario[0] === 'ocr');
    const annualFteCost = Number(isOcrCase ? (S.ocr?.ocrAnnualFteCost ?? S.form.annualFteCost) : S.form.annualFteCost);
    const hasUnitCost = Number.isFinite(annualFteCost) && annualFteCost > 0;
    const annualDollarSaving = hasUnitCost && tot.validRows ? tot.totalFte * annualFteCost : null;
    const monthlyCases = totalMonthlyCases();
    const perCaseCost = (hasUnitCost && tot.validRows && monthlyCases > 0)
      ? (tot.currentMonthly * (annualFteCost / F.meta.fteBase)) / monthlyCases
      : null;

    const ocrCost = totalOcrCost();
    const extSysCost = totalExternalSystemCost();

    const lines = [];
    const annualBenefitPart = tot.validRows
      ? `節省約 ${fmtN(tot.totalYearly, 1)} 小時（${fteImpactText(tot.totalFte)}${annualDollarSaving != null ? `，約 $${fmtN(Math.round(annualDollarSaving), 0)} 元/年` : ''}）`
      : '待補充時間估算';
    lines.push(`• 預估全年效益：${annualBenefitPart}`);
    lines.push(`• 月案件量：${monthlyCases > 0 ? `約 ${fmtN(Math.round(monthlyCases), 0)} 件／月` : '未填寫（整體工時模式）'}`);

    if (tot.validRows) {
      lines.push(`• 案件處理時間：現行 ${fmtN(tot.currentMonthly)} 小時/月 > 預計 ${fmtN(tot.futureMonthly)} 小時/月（每月差額 ${fmtN(tot.totalMonthly)} 小時）`);
    } else {
      lines.push(`• 案件處理時間：現行 — > 預計 —`);
    }

    const fteCostNote = hasUnitCost
      ? `（換算年效益約 $${fmtN(Math.round(annualDollarSaving || 0), 0)} 元${perCaseCost != null ? `；現行每案處理成本約 $${fmtN(Math.round(perCaseCost), 0)}` : ''}）`
      : '';
    lines.push(`• FTE：${tot.validRows ? `${fmtN(tot.totalFte, 2)} FTE` : '—'}${fteCostNote}`);

    if (isOcrCase) {
      if (ocrCost.hasData) {
        lines.push(`• OCR 辨識參考成本：約 $${fmtN(Math.round(ocrCost.yearly), 0)} 元／年（每月約 $${fmtN(Math.round(ocrCost.monthly), 0)} 元，僅供參考；以單面頁數計價，實際每頁辨識成本需驗測後確認）`);
      } else {
        lines.push(`• OCR 辨識參考成本：待填寫每份平均單面頁數與參考單價（一般印刷體 1 元/單面頁、少量手寫/複雜表格 3 元/單面頁，僅供參考，實際每頁辨識成本需驗測後確認）`);
      }
      lines.push(`• 系統 API 串接費用：${ocrApiCostSummaryText()}`);
    }

    if (!isOcrCase && extSysCost > 0) {
      lines.push(`• 系統串接費用：外部廠商開發費用約 $${fmtN(Math.round(extSysCost), 0)} 元`);
    }

    return lines.join('\n');
  }

  function fteImpactText(fte) {
    if (fte > 0) return `節省 ${fmtN(fte, 2)} FTE`;
    if (fte < 0) return `增加 ${fmtN(Math.abs(fte), 2)} FTE`;
    return '工時無增減（0 FTE）';
  }

  function fteStatusInfo(fte) {
    if (fte > 0) {
      return {
        cls: 'pos',
        tip: '節省人力工時',
        alert: ''
      };
    }
    if (fte < 0) {
      return {
        cls: 'neg',
        tip: '工時增加（負值）',
        alert: '<div class="notice warn" style="margin:8px 0;font-size:13px">⚠ <b>提醒</b>：目前計算之年度 FTE 差額為負值（預計耗時多於現行），代表導入後人工工時不減反增。若此專案是為了新增人工覆核或風控防線，請於下方「質化效益」欄位中強調風險防範或品質提升等效益。</div>'
      };
    }
    return {
      cls: 'zero',
      tip: '工時持平（0 FTE）',
      alert: '<div class="notice info" style="margin:8px 0;font-size:13px"><b>提醒</b>：目前計算之年度 FTE 為 0（現行與預計工時相同）。若主要成效為提升正確率、流程加速或降低作業風險，請於下方「質化效益」欄位進一步說明質化價值。</div>'
    };
  }

  function benefitEval() {
    const started = (S.benefits || []).filter(b =>
      Object.values(b).some(value => String(value == null ? '' : value).trim()));
    const incomplete = started.filter(b => !benefitCalc(b)).length;
    const hasNarrative = String(S.form.benefit || '').trim().length >= 6;
    return { incomplete, ready: incomplete === 0 && (started.length > 0 || hasNarrative) };
  }

  function userRowsMissing() {
    const missing = [];
    S.users.forEach((u, i) => {
      if (!String(u.unit || '').trim()) missing.push({ index: i, key: 'unit', label: '所屬總處部' });
      if (!String(u.role || '').trim()) missing.push({ index: i, key: 'role', label: '角色名稱' });
      if (!isStrictPositiveIntStr(u.count, MAX_BENEFIT_PEOPLE)) missing.push({ index: i, key: 'count', label: '正確人數（正整數）' });
      if (!String(u.task || '').trim()) missing.push({ index: i, key: 'task', label: '負責工作職掌' });
    });
    return missing;
  }
  function validateUserRows() {
    const missing = userRowsMissing();
    if (S.users.length && !missing.length) return true;
    $$('[data-u][data-uk]').forEach(el => { el.classList.remove('invalid'); el.removeAttribute('aria-invalid'); });
    missing.forEach(({ index, key }) => {
      const el = $(`[data-u="${index}"][data-uk="${key}"]`);
      if (el) { el.classList.add('invalid'); el.setAttribute('aria-invalid', 'true'); }
    });
    const first = missing[0];
    const input = first && $(`[data-u="${first.index}"][data-uk="${first.key}"]`);
    input?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    input?.focus();
    toast(first ? `請完整填寫第 ${first.index + 1} 筆使用者的${first.label}（已紅框標記）` : '請新增使用者角色與工作職掌');
    return false;
  }

  function validateBenefitRows(root, opts = {}) {
    const scope = root || document;
    const requireQuant = Boolean(opts && opts.requireQuantitative);
    $$('[data-b][data-bk], [data-ocr-field="apiCostAmount"], [data-ocr-field="ocrAnnualFteCost"], [data-k="annualFteCost"]', scope).forEach(el => {
      el.classList.remove('invalid');
      el.removeAttribute('aria-invalid');
    });

    const hasQualitativeBenefit = Boolean(String(S.form.benefit || '').trim().length >= 10);
    const hasAnyQuantitativeData = S.benefits.some(b =>
      String(b.task || '').trim() ||
      b.peopleCount ||
      b.frequencyCount ||
      b.frequencyUnit ||
      b.totalVolume ||
      b.currentMinutes ||
      b.futureMinutes ||
      b.currentHours ||
      b.futureHours ||
      b.savingPct
    );

    let first = null;
    let overflowOrRangeErr = false;

    const unitCostIn = $('[data-ocr-field="ocrAnnualFteCost"], [data-k="annualFteCost"]', scope);
    if (unitCostIn) {
      const rawUnitCost = String(unitCostIn.dataset.ocrField ? (S.ocr.ocrAnnualFteCost ?? '') : (S.form.annualFteCost ?? '')).trim();
      if (rawUnitCost !== '' && !isFinitePositive(rawUnitCost, MAX_FTE_UNIT_COST)) {
        unitCostIn.classList.add('invalid');
        unitCostIn.setAttribute('aria-invalid', 'true');
        first = first || unitCostIn;
        overflowOrRangeErr = true;
      }
    }

    const totValidNow = totalUserFte();
    if (!requireQuant && (hasQualitativeBenefit || totValidNow.validRows > 0) && !first) {
      if (hasQualitativeBenefit && !hasAnyQuantitativeData) return true;
      if (hasQualitativeBenefit && totValidNow.validRows === 0) return true;
    }

    S.benefits.forEach((b, i) => {
      const isRowEmpty = !String(b.task || '').trim() && !b.peopleCount && !b.frequencyCount && !b.frequencyUnit && !b.totalVolume && !b.currentMinutes && !b.futureMinutes && !b.currentHours && !b.futureHours && !b.savingPct;
      if (isRowEmpty && ((!requireQuant && hasQualitativeBenefit) || (S.benefits.length > 1 && hasAnyQuantitativeData))) return;

      const mode = b.calcMode || 'per_person';
      const taskIn = $(`[data-b="${i}"][data-bk="task"]`, scope);
      if (!String(b.task || '').trim()) { taskIn?.classList.add('invalid'); first = first || taskIn; }

      if (mode === 'overall' || mode === 'overall_pct') {
        const curHIn = $(`[data-b="${i}"][data-bk="currentHours"]`, scope);
        if (!isFinitePositive(b.currentHours, MAX_BENEFIT_HOURS)) {
          curHIn?.classList.add('invalid'); first = first || curHIn;
          if (String(b.currentHours ?? '').trim() !== '') overflowOrRangeErr = true;
        }
        if (mode === 'overall') {
          const futHIn = $(`[data-b="${i}"][data-bk="futureHours"]`, scope);
          if (!isFiniteNonNeg(b.futureHours, MAX_BENEFIT_HOURS)) {
            futHIn?.classList.add('invalid'); first = first || futHIn;
            if (String(b.futureHours ?? '').trim() !== '') overflowOrRangeErr = true;
          }
        } else {
          const pctIn = $(`[data-b="${i}"][data-bk="savingPct"]`, scope);
          if (!isFiniteNonNeg(b.savingPct, 100)) {
            pctIn?.classList.add('invalid'); first = first || pctIn;
            if (String(b.savingPct ?? '').trim() !== '') overflowOrRangeErr = true;
          }
        }
        if (String(b.task || '').trim() && !benefitCalc(b)) {
          curHIn?.classList.add('invalid'); first = first || curHIn;
          overflowOrRangeErr = true;
        }
        return;
      }

      const peopleIn = $(`[data-b="${i}"][data-bk="peopleCount"]`, scope);
      const freqCountIn = $(`[data-b="${i}"][data-bk="frequencyCount"]`, scope);
      const freqUnitIn = $(`[data-b="${i}"][data-bk="frequencyUnit"]`, scope);
      const curIn = $(`[data-b="${i}"][data-bk="currentMinutes"]`, scope);
      const futIn = $(`[data-b="${i}"][data-bk="futureMinutes"]`, scope);

      if (mode === 'total') {
        if (!b.totalPeriod) b.totalPeriod = 'month';
        const totVolIn = $(`[data-b="${i}"][data-bk="totalVolume"]`, scope);
        const totPerIn = $(`[data-b="${i}"][data-bk="totalPeriod"]`, scope);
        if (!isFinitePositive(b.totalVolume, MAX_BENEFIT_VOL)) {
          totVolIn?.classList.add('invalid'); first = first || totVolIn;
          if (String(b.totalVolume ?? '').trim() !== '') overflowOrRangeErr = true;
        }
        if (!b.totalPeriod) { totPerIn?.classList.add('invalid'); first = first || totPerIn; }
      } else {
        if (!isFinitePositive(b.peopleCount, MAX_BENEFIT_PEOPLE)) {
          peopleIn?.classList.add('invalid'); first = first || peopleIn;
          if (String(b.peopleCount ?? '').trim() !== '') overflowOrRangeErr = true;
        }
        if (!isFinitePositive(b.frequencyCount, MAX_BENEFIT_VOL)) {
          freqCountIn?.classList.add('invalid'); first = first || freqCountIn;
          if (String(b.frequencyCount ?? '').trim() !== '') overflowOrRangeErr = true;
        }
        if (!b.frequencyUnit) { freqUnitIn?.classList.add('invalid'); first = first || freqUnitIn; }
      }
      if (!isFinitePositive(b.currentMinutes, MAX_BENEFIT_MINUTES)) {
        curIn?.classList.add('invalid'); first = first || curIn;
        if (String(b.currentMinutes ?? '').trim() !== '') overflowOrRangeErr = true;
      }
      if (!isFiniteNonNeg(b.futureMinutes, MAX_BENEFIT_MINUTES)) {
        futIn?.classList.add('invalid'); first = first || futIn;
        if (String(b.futureMinutes ?? '').trim() !== '') overflowOrRangeErr = true;
      }
      if (String(b.task || '').trim() && !benefitCalc(b)) {
        const fallbackIn = mode === 'total' ? $(`[data-b="${i}"][data-bk="totalVolume"]`, scope) : peopleIn;
        fallbackIn?.classList.add('invalid');
        first = first || fallbackIn || curIn;
        overflowOrRangeErr = true;
      }
    });

    if (requireQuant && S.ocr?.apiCostStatus === 'amount') {
      const apiAmtIn = $('[data-ocr-field="apiCostAmount"]');
      if (!isFiniteNonNeg(S.ocr.apiCostAmount, MAX_API_COST)) {
        apiAmtIn?.classList.add('invalid');
        first = first || apiAmtIn;
        if (String(S.ocr.apiCostAmount ?? '').trim() !== '') overflowOrRangeErr = true;
      }
    }

    const totCheck = totalUserFte();
    if (!first && totCheck.hasOverflow) {
      const anyBenefitIn = $('[data-b][data-bk]', scope);
      anyBenefitIn?.classList.add('invalid');
      first = anyBenefitIn;
      overflowOrRangeErr = true;
    }

    if (first) {
      first.scrollIntoView({ behavior: 'smooth', block: 'center' });
      first.focus();
      toast(overflowOrRangeErr
        ? '效益或成本欄位數值不合法：人數／件數／現行耗時須大於 0，AI 後耗時與 API 費用可填 0 但不得為負數，請修正紅框項目'
        : (requireQuant
            ? 'OCR 案件之量化效益（省下的時間）與已選預估金額為必填欄位，請補齊紅框標記項目'
            : '紅框標記之效益評估欄位尚未填妥，請補齊資料（若為純質化效益，請於下方「質化效益」欄位詳細填寫）'));
      return false;
    }
    return true;
  }

  /* ================= OCR 檢核 ================= */
  function docPass(doc) { return Boolean(doc && doc.isOcr === '是' && (doc.printed === '是' || doc.printed === '少量手寫') && doc.clear === '是'); }

  function ocrDocCategory(doc) {
    if (!doc || !doc.isOcr) return 'incomplete';
    if (doc.isOcr === '否') return 'other_eval';
    if (!doc.printed || !doc.clear) return 'incomplete';
    if (docPass(doc)) return 'qualified';
    if (doc.clear === '否') return 'improve_quality';
    return 'other_eval';
  }

  function ocrDocCompletionInfo(doc) {
    if (!doc) return { state: 'empty', cls: 'st', text: '待填妥規格', isComplete: false };
    const hasName = Boolean(String(doc.name || '').trim());
    const avgPagesStr = String(doc.avgPages ?? '').trim();
    const avgPagesValid = avgPagesStr === '' || isStrictPositiveIntStr(avgPagesStr, MAX_OCR_PAGES);
    const volStr = String(doc.volume ?? '').trim();
    const volOptionalValid = volStr === '' || isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL);
    const targetFieldsValid = (doc.targetFields || []).every(tf => {
      const hasOther = Boolean(String(tf.hasPii || '').trim() || String(tf.maskedContent || '').trim() || String(tf.exampleAnswer || '').trim() || String(tf.notes || '').trim());
      return !hasOther || Boolean(String(tf.name || '').trim());
    });

    if (doc.isOcr === '否') {
      const okNonOcr = hasName && avgPagesValid && volOptionalValid && targetFieldsValid;
      return {
        state: 'non_ocr',
        cls: okNonOcr ? 'st bad' : 'st warn',
        text: okNonOcr ? '↗ 另案評估（非文件辨識）' : '↗ 另案評估（待補名稱／修正數值）',
        isComplete: okNonOcr
      };
    }
    if (!doc.isOcr || !doc.printed || !doc.clear) {
      return { state: 'incomplete_spec', cls: 'st', text: '待填妥快篩規格', isComplete: false };
    }
    if (doc.clear === '否') {
      return {
        state: 'improve_quality',
        cls: 'st warn',
        text: '⚠ 建議改善文件品質後再提案',
        isComplete: hasName && isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL) && ['低', '中', '高'].includes(doc.complexity) && avgPagesValid && targetFieldsValid
      };
    }
    if (!docPass(doc)) {
      return {
        state: 'unqualified',
        cls: 'st bad',
        text: '↗ 另案評估（大量手寫）',
        isComplete: hasName && isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL) && ['低', '中', '高'].includes(doc.complexity) && avgPagesValid && targetFieldsValid
      };
    }
    const reqSysKeys = ['sourceA', 'transferAB2', 'storageB2'];
    const hasPartialB1 = !doc.noBranchB1 && (Boolean(String(doc.transferAB1 || '').trim()) || Boolean(String(doc.storageB1 || '').trim()));
    if (hasPartialB1) reqSysKeys.push('transferAB1', 'storageB1');
    reqSysKeys.push('transferB2C', 'transferCD', 'storageD');
    const sysValid = reqSysKeys.every(k => Boolean(String(doc[k] || '').trim()));
    const allValid = hasName && isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL) && ['低', '中', '高'].includes(doc.complexity) && sysValid && avgPagesValid && targetFieldsValid;
    if (allValid) {
      return { state: 'ready', cls: 'st ok', text: '✓ 技術符合・已填妥', isComplete: true };
    }
    return { state: 'tech_pass_pending', cls: 'st ok', text: '✓ 技術符合（待補串接／明細）', isComplete: false };
  }

  function expandOcrCardForValidation(i, listKind = 'doc') {
    const cardId = listKind === 'expNew' ? `#ocr-expnew-card-${i}` : `#ocr-doc-card-${i}`;
    const card = $(cardId);
    const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
    if (card && card.classList.contains('is-collapsed')) {
      card.classList.remove('is-collapsed');
      const body = $('.ocr-doc-card-body', card);
      if (body) body.hidden = false;
      $$(`[data-act="toggle-ocr-card"][data-doc-list="${listKind}"][data-card-idx="${i}"]`, card).forEach(btn => {
        if (btn.tagName === 'BUTTON') btn.textContent = '收合';
      });
      if (list && list[i]) list[i]._collapsed = false;
    }
  }

  function validateFullOcrDocList(docs, listKind = 'doc') {
    let first = null;
    let firstDocIdx = -1;
    let hasNumericErr = false;
    const fieldKind = listKind === 'expNew' ? 'expNew' : 'doc';
    const markDocInvalid = (docIdx, el, isNumErr = false) => {
      if (!el) return;
      el.classList.add('invalid');
      el.setAttribute('aria-invalid', 'true');
      expandOcrCardForValidation(docIdx, listKind);
      if (isNumErr) hasNumericErr = true;
      if (!first) { first = el; firstDocIdx = docIdx; }
    };
    const qDoc = (i, dk) => $(`[data-doc-list="${listKind}"][data-doc="${i}"][data-dk="${dk}"]`) || (listKind === 'doc' ? $(`[data-doc="${i}"][data-dk="${dk}"]`) : null);

    (docs || []).forEach((doc, i) => {
      const isOcrValid = ['是', '否'].includes(doc.isOcr);
      const isNameValid = Boolean(String(doc.name || '').trim());

      if (!isNameValid) markDocInvalid(i, qDoc(i, 'name'));
      if (!isOcrValid) markDocInvalid(i, qDoc(i, 'isOcr'));

      const volStr = String(doc.volume ?? '').trim();
      if (doc.isOcr === '是') {
        if (!isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL)) {
          markDocInvalid(i, qDoc(i, 'volume'), volStr !== '');
        }
        if (!['低', '中', '高'].includes(doc.complexity)) {
          markDocInvalid(i, qDoc(i, 'complexity'));
        }
        if (!['是', '少量手寫', '否'].includes(doc.printed)) {
          markDocInvalid(i, qDoc(i, 'printed'));
        }
        if (!['是', '否'].includes(doc.clear)) {
          markDocInvalid(i, qDoc(i, 'clear'));
        }

        const reqSysKeys = ['sourceA', 'transferAB2', 'storageB2'];
        const hasPartialB1 = !doc.noBranchB1 && (Boolean(String(doc.transferAB1 || '').trim()) || Boolean(String(doc.storageB1 || '').trim()));
        if (hasPartialB1) reqSysKeys.push('transferAB1', 'storageB1');
        reqSysKeys.push('transferB2C', 'transferCD', 'storageD');
        reqSysKeys.forEach(sysKey => {
          if (!String(doc[sysKey] || '').trim()) {
            markDocInvalid(i, qDoc(i, sysKey));
          }
        });
      } else if (volStr !== '' && !isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL)) {
        markDocInvalid(i, qDoc(i, 'volume'), true);
      }

      const pagesStr = String(doc.avgPages ?? '').trim();
      if (pagesStr !== '' && !isStrictPositiveIntStr(pagesStr, MAX_OCR_PAGES)) {
        markDocInvalid(i, qDoc(i, 'avgPages'), true);
      }

      (doc.targetFields || []).forEach((tf, fIdx) => {
        const hasOther = Boolean(
          String(tf.hasPii || '').trim() ||
          String(tf.maskedContent || '').trim() ||
          String(tf.exampleAnswer || '').trim() ||
          String(tf.notes || '').trim()
        );
        if (hasOther && !String(tf.name || '').trim()) {
          markDocInvalid(i, $(`[data-field-kind="${fieldKind}"][data-doc-idx="${i}"][data-fidx="${fIdx}"][data-fkey="name"]`));
        }
      });
    });

    return { ok: !first, first, firstDocIdx, hasNumericErr };
  }

  function validateOcrDocs() {
    $$('#ocrNewCaseContent .invalid').forEach(el => { el.classList.remove('invalid'); el.removeAttribute('aria-invalid'); });
    let first = null;
    let firstDocIdx = -1;
    let hasNumericErr = false;
    let customErr = '';
    const markInvalid = (el, docIdx = -1, isNum = false) => {
      if (!el) return;
      el.classList.add('invalid');
      el.setAttribute('aria-invalid', 'true');
      if (docIdx >= 0) expandOcrCardForValidation(docIdx, 'doc');
      if (isNum) hasNumericErr = true;
      if (!first) { first = el; firstDocIdx = docIdx; }
    };
    const qDoc = (i, dk) => $(`[data-doc-list="doc"][data-doc="${i}"][data-dk="${dk}"]`) || $(`[data-doc="${i}"][data-dk="${dk}"]`);

    // 1. 檢核 ❷ 每份文件基本快篩欄位
    (S.ocr.docs || []).forEach((doc, i) => {
      const isNameValid = Boolean(String(doc.name || '').trim());
      const isOcrValid = ['是', '否'].includes(doc.isOcr);
      if (!isNameValid) markInvalid(qDoc(i, 'name'), i);
      if (!isOcrValid) markInvalid(qDoc(i, 'isOcr'), i);

      const volStr = String(doc.volume ?? '').trim();
      if (doc.isOcr === '是') {
        if (!isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL)) markInvalid(qDoc(i, 'volume'), i, volStr !== '');
        if (!['低', '中', '高'].includes(doc.complexity)) markInvalid(qDoc(i, 'complexity'), i);
        if (!['是', '少量手寫', '否'].includes(doc.printed)) markInvalid(qDoc(i, 'printed'), i);
        if (!['是', '否'].includes(doc.clear)) markInvalid(qDoc(i, 'clear'), i);
      } else if (volStr !== '' && !isStrictPositiveIntStr(volStr, MAX_OCR_DOC_VOL)) {
        markInvalid(qDoc(i, 'volume'), i, true);
      }

      const pagesStr = String(doc.avgPages ?? '').trim();
      if (pagesStr !== '' && !isStrictPositiveIntStr(pagesStr, MAX_OCR_PAGES)) {
        markInvalid(qDoc(i, 'avgPages'), -1, true);
      }
    });

    // 2. 檢核 ❹ 文件傳遞路徑與系統串接（針對技術符合之文件）
    const qualifiedIndices = [];
    (S.ocr.docs || []).forEach((d, idx) => { if (docPass(d)) qualifiedIndices.push(idx); });
    if (qualifiedIndices.length > 0) {
      const groups = Array.isArray(S.ocr.flowGroups) && S.ocr.flowGroups.length ? S.ocr.flowGroups : [];
      const sameAll = S.ocr.sameFlowForAll !== false;
      if (!sameAll) {
        const covered = new Set();
        groups.forEach(g => (g.docIndices || []).forEach(di => { if (qualifiedIndices.includes(di)) covered.add(di); }));
        const uncovered = qualifiedIndices.filter(di => !covered.has(di));
        if (uncovered.length > 0) {
          const flowSec = $('#v3-ocr-flows');
          if (flowSec) {
            flowSec.classList.add('invalid');
            if (!first) first = flowSec;
          }
          customErr = customErr || `尚有 ${uncovered.length} 種技術符合文件尚未勾選歸屬的輸入與輸出流程，請為每份文件指定流程`;
        }
      }
      const activeGroups = sameAll ? (groups.length ? [groups[0]] : []) : groups.filter(g => (g.docIndices || []).some(di => qualifiedIndices.includes(di)));
      activeGroups.forEach((g, gi) => {
        const gIdx = groups.indexOf(g);
        const reqSysKeys = ['sourceA', 'transferAB2', 'storageB2'];
        const hasPartialB1 = !g.noBranchB1 && (Boolean(String(g.transferAB1 || '').trim()) || Boolean(String(g.storageB1 || '').trim()));
        if (hasPartialB1) reqSysKeys.push('transferAB1', 'storageB1');
        reqSysKeys.push('transferB2C', 'transferCD', 'storageD');
        reqSysKeys.forEach(sysKey => {
          if (!String(g[sysKey] || '').trim()) {
            const el = $(`[data-flow-group="${gIdx}"][data-fg-key="${sysKey}"]`) || $(`[data-flow-group="${gIdx}"][data-fg-custom="${sysKey}"]`);
            markInvalid(el, -1);
          }
        });
      });
    }

    if (first) {
      if (firstDocIdx >= 0) expandOcrCardForValidation(firstDocIdx, 'doc');
      first.scrollIntoView({ behavior: 'smooth', block: 'center' });
      first.focus?.();
      toast(customErr || (hasNumericErr
        ? '紅框標記之每月件數或平均頁數須為大於 0 的正整數（不可填小數、0 或負數），請修正後再繼續'
        : '紅框標記之辨識文件快篩或輸入與輸出必填欄位尚未填妥，請補齊資料'));
      return false;
    }
    return true;
  }

  /* ================= 單一來源共用驗證（供大綱／頁尾／看板／下一步共用） ================= */
  function validateProjectNameValue(raw) {
    const pName = String(raw || '').trim();
    if (!pName) return { ok: false, code: 'empty', message: '專案名稱（2～15 字）', len: 0 };
    if (pName.length < 2) return { ok: false, code: 'too_short', message: '專案名稱至少需 2 個字', len: pName.length };
    if (pName.length > 15) return { ok: false, code: 'too_long', message: '專案名稱超過 15 字', len: pName.length };
    return { ok: true, code: 'ok', message: '', len: pName.length };
  }

  function getResourceMissingItems() {
    const items = [];
    if (!S.form.hasSys) {
      items.push({ label: '系統串接評估', selector: '#v3-sec-5' });
    } else if (S.form.hasSys === '架設或串接現有系統') {
      const sysFieldLabels = { name: '系統名稱', status: '既有／新建', devType: '開發方式', vendor: '廠商或 IT 窗口' };
      (S.systems || []).forEach((row, i) => {
        ['name', 'status', 'devType', 'vendor'].forEach(key => {
          if (!String(row?.[key] || '').trim()) {
            items.push({ label: `系統明細 #${i + 1} 之「${sysFieldLabels[key]}」`, selector: `[data-resource="system"][data-index="${i}"][data-key="${key}"]` });
          }
        });
        if (row?.devType === '外部廠商開發') {
          const c = Number(row.devCost);
          if (row.devCost === '' || row.devCost == null || !Number.isFinite(c) || c < 0) {
            items.push({ label: `系統明細 #${i + 1} 之「預估開發費用」`, selector: `[data-resource="system"][data-index="${i}"][data-key="devCost"]` });
          }
        }
      });
    }
    if (!S.form.hasPII) {
      items.push({ label: '個資評估', selector: '#v3-sec-5' });
    } else if (S.form.hasPII === '有個資') {
      const piiFieldLabels = { type: '個資類型', detail: '個資欄位說明' };
      (S.piiItems || []).forEach((row, i) => {
        ['type', 'detail'].forEach(key => {
          if (!String(row?.[key] || '').trim()) {
            items.push({ label: `個資明細 #${i + 1} 之「${piiFieldLabels[key]}」`, selector: `[data-resource="pii"][data-index="${i}"][data-key="${key}"]` });
          }
        });
      });
    }
    return items;
  }

  function getOcrVerifyIssues() {
    const o = S.ocr || {};
    const items = o.isExpansion === '是'
      ? [
          ...(o.expansionMode === 'cross_unit' ? [] : (o.previousDocuments || []).map((doc, idx) => ({
            doc, idx, kind: 'expPrev', requireAtLeastOne: false,
            name: (doc.name || '').trim() || `前次文件 ${idx + 1}`
          }))),
          ...(o.newDocuments || []).map((doc, idx) => ({
            doc, idx, kind: 'expNew', requireAtLeastOne: true,
            name: (doc.name || '').trim() || `新增文件 ${idx + 1}`
          })).filter(it => docPass(it.doc))
        ]
      : (o.docs || []).map((doc, idx) => ({
          doc, idx, kind: 'doc', requireAtLeastOne: true,
          name: (doc.name || '').trim() || `第 ${idx + 1} 項文件`
        })).filter(it => docPass(it.doc));

    const missingRequiredDocs = [];
    const unnamedFields = [];
    items.forEach(it => {
      const fields = it.doc.targetFields || [];
      const namedCount = fields.filter(tf => String(tf.name || '').trim()).length;
      if (it.requireAtLeastOne && namedCount === 0) {
        missingRequiredDocs.push(it);
      }
      fields.forEach((tf, fIdx) => {
        const hasOther = Boolean(
          String(tf.hasPii || '').trim() ||
          String(tf.maskedContent || '').trim() ||
          String(tf.exampleAnswer || '').trim() ||
          String(tf.notes || '').trim()
        );
        if (hasOther && !String(tf.name || '').trim()) {
          unnamedFields.push({ ...it, fIdx });
        }
      });
    });
    return { items, missingRequiredDocs, unnamedFields };
  }

  function validateOcrVerify() {
    $$('#view .invalid').forEach(el => { el.classList.remove('invalid'); el.removeAttribute('aria-invalid'); });
    let first = null;
    let firstReason = '';
    const expandCardOf = (el) => {
      const card = el?.closest?.('.ocr-doc-card');
      if (card && card.classList.contains('is-collapsed')) {
        card.classList.remove('is-collapsed');
        const body = $('.ocr-doc-card-body', card);
        if (body) body.hidden = false;
      }
    };
    const { missingRequiredDocs, unnamedFields } = getOcrVerifyIssues();
    missingRequiredDocs.forEach(it => {
      const firstNameInput = $(`[data-field-kind="${it.kind}"][data-doc-idx="${it.idx}"][data-fidx="0"][data-fkey="name"]`)
        || $(`#ocr-verify-card-${it.kind}-${it.idx}`);
      if (firstNameInput) {
        firstNameInput.classList.add('invalid');
        firstNameInput.setAttribute('aria-invalid', 'true');
        expandCardOf(firstNameInput);
        if (!first) {
          first = firstNameInput;
          firstReason = `「${it.name}」請至少填寫 1 個欲辨識欄位名稱（例如：日期、金額、統編）`;
        }
      }
    });
    unnamedFields.forEach(u => {
      const tfInput = $(`[data-field-kind="${u.kind}"][data-doc-idx="${u.idx}"][data-fidx="${u.fIdx}"][data-fkey="name"]`);
      if (tfInput) {
        tfInput.classList.add('invalid');
        tfInput.setAttribute('aria-invalid', 'true');
        expandCardOf(tfInput);
        if (!first) {
          first = tfInput;
          firstReason = '紅框標記之驗測欄位名稱尚未填寫，請補齊或刪除空白列';
        }
      }
    });
    if (first) {
      first.scrollIntoView({ behavior: 'smooth', block: 'center' });
      first.focus?.();
      toast(firstReason || '紅框標記之驗測欄位名稱尚未填寫，請補齊或刪除空白列');
      return false;
    }
    return true;
  }

  function validateOcrExpansionFields() {
    $$('#ocrExpansionFields .invalid').forEach(el => { el.classList.remove('invalid'); el.removeAttribute('aria-invalid'); });
    let first = null;
    let customErrMsg = '';
    if (S.ocr.expansionMode === 'cross_unit') {
      const ownerIn = $('[data-ocr-field="sourceOwnerUnit"]');
      if (!String(S.ocr.sourceOwnerUnit || '').trim()) {
        ownerIn?.classList.add('invalid');
        first = first || ownerIn;
      }
    }
    const caseIn = $('[data-ocr-field="previousCaseNo"]');
    if (!String(S.ocr.previousCaseNo || '').trim()) {
      caseIn?.classList.add('invalid');
      first = first || caseIn;
    }
    const prevFteStr = String(S.ocr.previousFte ?? '').trim();
    if (prevFteStr !== '' && !isFiniteNonNeg(prevFteStr, MAX_PRIOR_FTE)) {
      const prevFteIn = $('[data-ocr-field="previousFte"]');
      prevFteIn?.classList.add('invalid');
      first = first || prevFteIn;
      customErrMsg = customErrMsg || '前案效益 FTE 必須為 0 以上的合理數字（不可填負數或極端數值），或留白不填';
    }
    if (S.ocr.apiCostStatus === 'amount' && !isFiniteNonNeg(S.ocr.apiCostAmount, MAX_API_COST)) {
      const apiAmtIn = $('#ocrExpansionFields [data-ocr-field="apiCostAmount"]');
      apiAmtIn?.classList.add('invalid');
      first = first || apiAmtIn;
      customErrMsg = customErrMsg || '請填寫正確的系統 API 串接預估金額（0 以上的合理數值），或改選「待評估」';
    }
    S.ocr.previousDocuments.forEach((doc, i) => {
      const nameIn = $(`#ocr-previous-doc-${i}`);
      if (!String(doc.name || '').trim()) { nameIn?.classList.add('invalid'); first = first || nameIn; }
      (doc.fieldItems || []).forEach((field, fIdx) => {
        const fieldNameIn = $(`[data-exp-doc="previous"][data-exp-index="${i}"][data-exp-field="${fIdx}"][data-exp-key="name"]`);
        if (!String(field.name || '').trim()) { fieldNameIn?.classList.add('invalid'); first = first || fieldNameIn; }
        if (field.change === '修改') {
          const newNameIn = $(`[data-exp-doc="previous"][data-exp-index="${i}"][data-exp-field="${fIdx}"][data-exp-key="newName"]`);
          if (!String(field.newName || '').trim()) { newNameIn?.classList.add('invalid'); first = first || newNameIn; }
        }
      });
      (doc.targetFields || []).forEach((tf, fIdx) => {
        const hasOther = Boolean(
          String(tf.hasPii || '').trim() ||
          String(tf.maskedContent || '').trim() ||
          String(tf.exampleAnswer || '').trim() ||
          String(tf.notes || '').trim()
        );
        if (hasOther && !String(tf.name || '').trim()) {
          const tfInput = $(`[data-field-kind="expPrev"][data-doc-idx="${i}"][data-fidx="${fIdx}"][data-fkey="name"]`);
          tfInput?.classList.add('invalid');
          first = first || tfInput;
        }
      });
    });

    if ((S.ocr.newDocuments || []).length > 0) {
      const newDocRes = validateFullOcrDocList(S.ocr.newDocuments, 'expNew');
      if (!newDocRes.ok) {
        first = first || newDocRes.first;
        if (newDocRes.hasNumericErr && !customErrMsg) {
          customErrMsg = '「本次新增文件」之每月件數與平均頁數須為大於 0 的正整數，請修正紅框欄位';
        } else if (!customErrMsg) {
          customErrMsg = '「本次新增文件」需完整填寫 OCR 適用規格與串接儲存位置，請補齊紅框欄位';
        }
      }
    }

    const radioRow = $('input[name="hasNewFte"]')?.closest('.v5-seg-group, .radio-row');
    if (!S.ocr.hasNewFte) {
      radioRow?.classList.add('invalid');
      first = first || radioRow;
    }
    if (first) {
      first.scrollIntoView({ behavior: 'smooth', block: 'center' });
      first.focus?.();
      toast(customErrMsg || '紅框標記之舊案／跨單位共用擴充必填欄位尚未填妥，請補齊資料');
      return false;
    }
    return true;
  }
  function ocrEval() {
    const allDocs = S.ocr.docs || [];
    let qualifiedCount = 0;
    let techPassPendingCount = 0;
    let otherEvalCount = 0;
    let improveQualityCount = 0;
    let incompleteCount = 0;
    const qualifiedIndices = [];
    const qualifiedDocs = [];
    const otherEvalDocs = [];
    const improveQualityDocs = [];

    allDocs.forEach((d, idx) => {
      const cat = ocrDocCategory(d);
      const info = ocrDocCompletionInfo(d);
      if (cat === 'incomplete') {
        incompleteCount++;
      } else if (cat === 'qualified') {
        qualifiedCount++;
        qualifiedIndices.push(idx);
        qualifiedDocs.push(d);
        if (!info.isComplete) techPassPendingCount++;
      } else if (cat === 'improve_quality') {
        improveQualityCount++;
        improveQualityDocs.push(d);
      } else {
        otherEvalCount++;
        otherEvalDocs.push(d);
      }
    });
    const otherCount = otherEvalCount + improveQualityCount;
    const docs = allDocs.filter(d => (d.name || '').trim() || d.isOcr || d.volume || d.printed || d.clear || d.complexity);
    const ocrDocs = docs.filter(d => d.isOcr === '是');
    const excludedDocs = docs.filter(d => d.isOcr === '否');
    const pass = ocrDocs.filter(docPass);
    let scope = 'none';
    if (ocrDocs.length && pass.length === ocrDocs.length && incompleteCount === 0) scope = 'all';
    else if (pass.length > 0) scope = 'part';
    return {
      docs, ocrDocs, excludedDocs, pass, scope,
      totalCount: allDocs.length,
      qualifiedCount, qualifiedIndices, qualifiedDocs,
      techPassPendingCount,
      otherEvalCount, otherEvalDocs,
      improveQualityCount, improveQualityDocs,
      otherCount, incompleteCount
    };
  }

  /* ================= KM2.0 專用型資料明細 ================= */
  function selectedKmSources() {
    const node = N.km_sources;
    const allOpts = node?.options || [];
    const selected = Array.isArray(S.choices.km_sources) ? S.choices.km_sources : [];
    let ids;
    if (S.history.includes('km3') && S.choices.km3 === 'restricted') {
      ids = new Set(['dept_private', 'external_web']);
    } else if (S.choices.kmUserScope === 'dept') {
      ids = new Set(['dept_private', 'bank_docs', 'eip_docs', 'external_web', ...selected]);
    } else if (S.choices.kmUserScope === 'all') {
      // 支援全行工具內含混合權限（部分處部內部限閱資料），由文件清單確認可閱對象
      ids = new Set(['bank_docs', 'eip_docs', 'dept_private', 'external_web', ...selected]);
    } else {
      ids = new Set([...selected, 'external_web']);
    }
    return allOpts.filter(o => ids.has(o.id));
  }
  function selectedKmSourceLabels() {
    return selectedKmSources().map(o => o.id === 'other'
      ? `其他：${String(S.form.kmOtherSource || '').trim()}` : o.label);
  }
  function kmSourceLabel(id) {
    const allOpts = N.km_sources?.options || [];
    const source = allOpts.find(o => o.id === id);
    return source ? (id === 'other' ? `其他：${String(S.form.kmOtherSource || '').trim()}` : source.label) : '';
  }
  function kmDocumentsText() {
    return S.kmDocuments.map((row, i) => {
      const isWeb = row.source === 'external_web';
      const locLbl = isWeb ? '網站網址' : '存放位置';
      const cntTxt = String(row.count ?? '').trim() ? `${row.count}` : (isWeb ? '選填未估' : '未填');
      const authTxt = isWeb && String(row.authNote || '').trim() ? `；登入／授權限制：${String(row.authNote).trim()}` : '';
      return `${i + 1}. ${row.name}；資料來源：${kmSourceLabel(row.source) || '未填'}；${locLbl}：${row.location || '未填'}；份數：${cntTxt}${authTxt}${row.source === 'dept_private' ? `；文件管理者：${row.owner || '未填'}；誰可以看到這份資料：${row.audience || '未填'}；更新頻率：${row.frequency || '未填'}` : ''}`;
    }).join('\n');
  }
  function isValidExternalUrl(raw) {
    const s = String(raw || '').trim();
    if (!/^https?:\/\/\S+$/i.test(s)) return false;
    try {
      const u = new URL(s);
      if (u.protocol !== 'http:' && u.protocol !== 'https:') return false;
      const host = u.hostname || '';
      return host === 'localhost' || (host.includes('.') && !/^\.|\.$|\.\./.test(host) && !/[^\x20-\x7E]/.test(host));
    } catch {
      return false;
    }
  }
  function kmDocumentsValid() {
    const allowed = new Set(selectedKmSources().map(source => source.id));
    return S.kmDocuments.length > 0 && S.kmDocuments.every(row => {
      const isWeb = row.source === 'external_web';
      const rawCnt = String(row.count ?? '').trim();
      const countOk = isWeb
        ? (!rawCnt || (Number.isInteger(Number(rawCnt)) && Number(rawCnt) > 0))
        : (Number.isInteger(Number(rawCnt)) && Number(rawCnt) > 0);
      const locOk = isWeb ? isValidExternalUrl(row.location) : Boolean(String(row.location || '').trim());
      return String(row.name || '').trim() && allowed.has(row.source) && locOk &&
        countOk &&
        (row.source !== 'dept_private' || ['owner', 'audience', 'frequency'].every(key => String(row[key] || '').trim()));
    });
  }
  /* ================= 人事時地物檢核 ================= */
  function fieldStatus(f) {
    const v = (S.form[f.key] || '').trim();
    if (!v) return 'none';
    if (v.length < (f.minLen || 1)) return 'part';
    return 'ok';
  }
  function situationsSummaryText() {
    return S.situations.map((row, i) => `${i + 1}. ${row.situation}；${row.frequency}`).join('\n');
  }
  function situationsEval() {
    const checks = S.situations.map(row => ({
      situation: String(row.situation || '').trim().length >= 10,
      frequency: String(row.frequency || '').trim().length >= 4
    }));
    const allEmpty = S.situations.every(row => !String(row.situation || '').trim() && !String(row.frequency || '').trim());
    const missing = checks.flatMap((row, i) => [
      ...(!row.situation ? [`第 ${i + 1} 筆發生情境`] : []),
      ...(!row.frequency ? [`第 ${i + 1} 筆發生頻率`] : [])
    ]);
    return { status: missing.length ? (allEmpty ? 'none' : 'part') : 'ok', missing };
  }
  function workflowStepsEval() {
    const steps = S.workflowSteps || [];
    const entryBr = S.workflowEntryBranch;
    const entryAllEnded = Boolean(
      entryBr && Array.isArray(entryBr.paths) && entryBr.paths.length &&
      entryBr.paths.every(p => p.endsFlow && Array.isArray(p.steps) && p.steps.some(bs => (bs.name || '').trim()))
    );
    const activeMainSteps = entryAllEnded
      ? steps.filter(s => [s.name, s.action, s.pain, s.aiHelp].some(v => String(v || '').trim()))
      : steps;

    if (!activeMainSteps.length && !entryAllEnded) {
      return {
        whatStatus: 'none', whatMissing: ['請新增至少一個流程步驟'],
        whenStatus: 'ok', whenMissing: [],
        tobeStatus: 'none', tobeMissing: ['請至少為一個步驟選擇「要，請 AI 協助」或「AI 後省略」']
      };
    }
    const whatMissing = [];
    const whenMissing = [];
    let hasAnyWhat = entryAllEnded;
    const hasEntryBr = Boolean(entryBr && Array.isArray(entryBr.paths) && entryBr.paths.length);
    const mainOffset = hasEntryBr ? 2 : 1;

    activeMainSteps.forEach((s) => {
      const idx = steps.indexOf(s);
      const code = `2.${(idx >= 0 ? idx : 0) + mainOffset}`;
      const sName = (s.name || '').trim();
      const sAiHelp = (s.aiHelp || '').trim();
      if (sName || (s.action || '').trim() || (s.pain || '').trim() || sAiHelp) hasAnyWhat = true;
      if (s.stage === 'tobe_only') {
        if (!sName && !sAiHelp) whatMissing.push(`步驟 ${code}（AI 後新增）之「新增作業內容」`);
      } else if (!sName) {
        whatMissing.push(`步驟 ${code} 之「步驟名稱」`);
      }
    });

    const flatSteps = flattenWorkflowSteps(steps, S.workflowEntryBranch);
    const aiAssistedFlat = flatSteps.filter(x => x.step.isAiAssisted && x.step.stage !== 'asis_only');
    const omittedFlat = flatSteps.filter(x => x.step.stage === 'asis_only');
    const tobeOnlyFlat = flatSteps.filter(x => x.step.stage === 'tobe_only');
    const tobeMissing = [];
    let hasAnyTobe = omittedFlat.length > 0;
    if (!aiAssistedFlat.length && !omittedFlat.length && !tobeOnlyFlat.length) {
      tobeMissing.push('請於流程圖至少一個步驟選擇「要，請 AI 協助」、「AI 後省略」或「AI 後新增」');
    } else {
      aiAssistedFlat.forEach(({ step: s, code }) => {
        const aiHelp = (s.aiHelp || '').trim();
        const manual = (s.manualWork || '').trim();
        if (aiHelp || manual) hasAnyTobe = true;
        const displayCode = String(code || '').startsWith('2.') ? code : `2.${code}`;
        if (!aiHelp || aiHelp.length < 2) {
          tobeMissing.push(`步驟 ${displayCode}（${s.name || '未命名'}）之「希望 AI 如何協助」`);
        }
      });
    }

    const whatStatus = whatMissing.length === 0 ? 'ok' : hasAnyWhat ? 'part' : 'none';
    const whenStatus = 'ok';
    const tobeStatus = tobeMissing.length === 0 ? 'ok' : hasAnyTobe ? 'part' : 'none';

    return { whatStatus, whatMissing, whenStatus, whenMissing, tobeStatus, tobeMissing };
  }

  function wEval() {
    const wfEval = workflowStepsEval();
    const secs = N.wwwww.sections.map(sec => {
      let st;
      let missing = [];
      if (sec.key === 'who') {
        const hasUsers = S.users.length && !userRowsMissing().length;
        const someUsers = S.users.some(u => ['unit', 'role', 'count', 'task'].some(key => String(u[key] || '').trim()));
        st = [hasUsers ? 'ok' : someUsers ? 'part' : 'none'];
        if (!hasUsers) missing = userRowsMissing().map(item => `第 ${item.index + 1} 筆${item.label}`);
      } else if (sec.key === 'what') {
        st = [wfEval.whatStatus];
        missing = wfEval.whatMissing;
      } else if (sec.key === 'when') {
        st = [wfEval.whenStatus];
        missing = wfEval.whenMissing;
      } else if (sec.key === 'where') {
        // v5.0.12：一般需求頁已於 v5.0.9 移除資料源清單，維持自動通過避免舊草稿遭隱藏欄位卡關
        st = ['ok'];
      } else if (sec.key === 'thing') {
        st = [wfEval.tobeStatus];
        missing.push(...wfEval.tobeMissing);
      } else {
        st = sec.fields ? sec.fields.map(fieldStatus) : ['ok'];
        missing = sec.fields ? sec.fields.filter((f, i) => st[i] !== 'ok').map(f => f.label) : [];
      }
      let status = 'part';
      if (st.every(x => x === 'ok')) status = 'ok';
      else if (st.every(x => x === 'none')) status = 'none';
      return { key: sec.key, label: sec.label, title: sec.title, status, missing };
    });
    const ok = secs.filter(s => s.status === 'ok').length;
    const some = secs.filter(s => s.status !== 'none').length;
    let level = { cls: 'none', text: '模糊需求', desc: '對象、流程、頻率、系統或產出多數未說明' };
    if (ok === secs.length) level = { cls: 'ok', text: '必填已完成', desc: '核心必填項目皆已填寫，可前往下一步；頻率或系統等細節可依需求補充' };
    else if (some >= 3) level = { cls: 'part', text: '已有初步釐清需求', desc: '已有方向，但仍有部分細節未具體描述' };
    return { secs, ok, level, complete: ok === secs.length };
  }
  const lampText = { ok: '✓ 完整', part: '△ 待補強', none: '× 未填' };

  /* ================= 填寫指引與待填計數輔助 (Form Guidance) ================= */
  function updateStepFormGuidance() {
    const view = $('#view');
    if (!view) return;
    const id = ctx.getIntroMode() ? null : current();
    const node = id ? N[id] : null;
    if (!node || node.type === 'outcome') {
      const oldBar = $('.step-guide-bar', view);
      if (oldBar) oldBar.remove();
      return;
    }

    // 收集當前頁面所有可見的必填控制項 / 項目
    const reqItems = [];

    // 1. 標準 .field 包含 .req (或 label 包含 .req)
    const fields = $$('.field', view).filter(el => {
      if (el.closest('[hidden]')) return false;
      return !!el.querySelector('.lbl .req, label .req, .req');
    });

    fields.forEach(f => {
      const radios = $$('input[type="radio"]', f);
      if (radios.length > 0) {
        const checked = radios.some(r => r.checked);
        reqItems.push({
          isFilled: checked,
          elements: radios
        });
      } else {
        const inputs = $$('input:not([type="hidden"]), textarea, select', f);
        inputs.forEach(inp => {
          const filled = !!(inp.value && inp.value.trim().length > 0);
          inp.classList.toggle('is-filled', filled);
          reqItems.push({
            isFilled: filled,
            elements: [inp]
          });
        });
      }
    });

    // 2. 特殊動態表格或區塊（若可見）
    // 使用者表格
    const userInputs = $$('.users-table input[data-u][data-uk]', view).filter(inp => !inp.closest('[hidden]'));
    userInputs.forEach(inp => {
      const filled = !!(inp.value && inp.value.trim().length > 0);
      inp.classList.toggle('is-filled', filled);
      reqItems.push({
        isFilled: filled,
        elements: [inp]
      });
    });

    // 跨單位使用單位設定
    const diffUnitBox = $('#diffUnitBox', view);
    if (diffUnitBox && !diffUnitBox.hidden) {
      const uInputs = $$('input[data-use-unit]', diffUnitBox).filter(inp => !inp.closest('[hidden]'));
      uInputs.forEach(inp => {
        const filled = !!(inp.value && inp.value.trim().length > 0);
        inp.classList.toggle('is-filled', filled);
        reqItems.push({
          isFilled: filled,
          elements: [inp]
        });
      });
    }

    // 系統與個資資源表格（若可見）
    const sysSection = $('[data-resource-section="system"]', view);
    if (sysSection && !sysSection.hidden) {
      const sysInputs = $$('input[data-resource="system"], select[data-resource="system"]', sysSection);
      sysInputs.forEach(inp => {
        const filled = !!(inp.value && inp.value.trim().length > 0);
        inp.classList.toggle('is-filled', filled);
        reqItems.push({
          isFilled: filled,
          elements: [inp]
        });
      });
    }
    const piiSection = $('[data-resource-section="pii"]', view);
    if (piiSection && !piiSection.hidden) {
      const piiInputs = $$('input[data-resource="pii"]', piiSection);
      piiInputs.forEach(inp => {
        const filled = !!(inp.value && inp.value.trim().length > 0);
        inp.classList.toggle('is-filled', filled);
        reqItems.push({
          isFilled: filled,
          elements: [inp]
        });
      });
    }

    // 檢查非必填欄位的 is-filled 狀態（也為選填欄位加上淡綠色填妥狀態）
    const optInputs = $$('.field:not(:has(.req)) input:not([type="hidden"]), .field:not(:has(.req)) textarea, .field:not(:has(.req)) select', view);
    optInputs.forEach(inp => {
      inp.classList.toggle('is-filled', !!(inp.value && inp.value.trim().length > 0));
    });

    const oldBar = $('.step-guide-bar', view);
    if (oldBar) oldBar.remove();
  }

  function initStepFormGuidance() {
    updateStepFormGuidance();
    const view = $('#view');
    if (!view) return;
    
    if (!view._hasGuidanceListener) {
      view._hasGuidanceListener = true;
      view.addEventListener('input', () => {
        updateStepFormGuidance();
      });
      view.addEventListener('change', () => {
        updateStepFormGuidance();
      });
    }
  }

    return {
      benefitPeriods, overallPeriods, MAX_OCR_DOC_VOL, MAX_OCR_PAGES, MAX_FTE_UNIT_COST, MAX_API_COST, MAX_PRIOR_FTE, isStrictPositiveIntStr, isFiniteNonNeg, isFinitePositive, benefitCalc, benefitPptRowTexts, totalUserFte, ocrDocUnitCost, totalOcrCost, ocrCostCoverageText, totalExternalSystemCost, monthlyCasesState, totalMonthlyCases, ocrApiCostSummaryText, ocrDocSystemSummary, buildStructuredBenefitText, fteImpactText, fteStatusInfo, userRowsMissing, validateUserRows, validateBenefitRows, docPass, ocrDocCategory, ocrDocCompletionInfo, validateOcrDocs, validateProjectNameValue, getResourceMissingItems, getOcrVerifyIssues, validateOcrVerify, validateOcrExpansionFields, ocrEval, selectedKmSources, selectedKmSourceLabels, kmSourceLabel, kmDocumentsText, isValidExternalUrl, kmDocumentsValid, situationsSummaryText, workflowStepsEval, wEval, lampText, initStepFormGuidance
    };
  };
})(window);
