/*
 * 送案前提案品質健檢 ＋ 一頁式主管摘要(列印 / 存 PDF)
 */
(function () {
  const CORE = window.FAPGT_CORE;
  if (!CORE) return;

  const NO_PPT_OUTCOMES = new Set([
    'out_call', 'out_faq', 'out_it_rpa', 'out_ds_bi',
    'out_contact', 'out_contact_ai',
    'out_not_ocr', 'out_ocr_improve', 'out_unclear'
  ]);

  function isSysNeeded(v) {
    if (typeof CORE.isSysNeededValue === 'function') return CORE.isSysNeededValue(v);
    const s = String(v || '').trim();
    return s === '需要（新建或串接系統）' || s === '架設或串接現有系統' || s === '是' || s === '有' || (s.includes('串接') && !s.includes('不'));
  }

  function isPiiYes(v) {
    if (typeof CORE.isPiiYesValue === 'function') return CORE.isPiiYesValue(v);
    const s = String(v || '').trim();
    return s === '有機敏資料(含個資)' || s === '有個資' || s === '是' || s === '有' || s.startsWith('有，');
  }

  function hasMentor(st) {
    if (typeof CORE.hasMentorScenario === 'function') return CORE.hasMentorScenario(st);
    const sc = st?.choices?.scenario;
    return Array.isArray(sc) ? sc.includes('roleplay') : sc === 'roleplay';
  }

  function isMentorExcl(st) {
    if (typeof CORE.isMentorExclusive === 'function') return CORE.isMentorExclusive(st);
    const sc = st?.choices?.scenario;
    return Array.isArray(sc) && sc.length === 1 && sc[0] === 'roleplay';
  }

  function getMentorStudentBenefit(st) {
    if (typeof CORE.mentorStudentBenefit === 'function') return CORE.mentorStudentBenefit(st);
    const m = st?.mentor || {};
    const fields = [m.trainFreqYearly, m.trainPeoplePerPeriod, m.trainTimesPerPerson, m.trainAvgMinutes];
    const hasAnyInput = fields.some(v => String(v ?? '').trim() !== '');
    if (!hasAnyInput) return { hasAnyInput: false, isValid: false, isPartial: false, yearlyHours: 0, monthlyHours: 0, fte: 0 };
    const A = Number(m.trainFreqYearly);
    const B = Number(m.trainPeoplePerPeriod);
    const C = Number(m.trainTimesPerPerson);
    const D = Number(m.trainAvgMinutes);
    const ok = Number.isFinite(A) && A >= 1 && A <= 10000
      && Number.isFinite(B) && B >= 1 && B <= 100000
      && Number.isFinite(C) && C >= 1 && C <= 10000
      && Number.isFinite(D) && D >= 0.1 && D <= 1440;
    if (!ok) return { hasAnyInput: true, isValid: false, isPartial: true, yearlyHours: 0, monthlyHours: 0, fte: 0 };
    const base = Number(CORE.FLOW?.meta?.fteBase) || 1612.8;
    const yearlyHours = (A * B * C * D) / 60;
    return { hasAnyInput: true, isValid: true, isPartial: false, yearlyHours, monthlyHours: yearlyHours / 12, fte: yearlyHours / base };
  }

  function formatMentorMaterials(m) {
    const types = Array.isArray(m?.materialTypes) ? m.materialTypes.filter(Boolean) : [];
    const other = String(m?.materialOther || '').trim();
    return types.map(t => (t === '其他' && other ? `其他(${other})` : t)).join('、');
  }

  function getMentorCourseMissing(st) {
    const m = st?.mentor || {};
    const miss = [];
    if (String(m.courseTopic || '').trim().length < 2) miss.push('課程主題(至少 2 字)');
    const cntStr = String(m.courseCount ?? '').trim();
    const cntNum = Number(cntStr);
    if (!/^[1-9]\d*$/.test(cntStr) || !Number.isSafeInteger(cntNum) || cntNum < 1 || cntNum > 1000) {
      miss.push('預計建課堂數(1～1000 整數)');
    }
    const mats = Array.isArray(m.materialTypes) ? m.materialTypes.filter(Boolean) : [];
    if (!mats.length) miss.push('現有教材形式');
    else if (mats.includes('其他') && !String(m.materialOther || '').trim()) miss.push('現有教材「其他」說明');
    return miss;
  }

  function evaluateQuality(id, node) {
    const S = CORE.getState();
    const fm = S.form || {};
    const items = [];
    const isOcr = node.kind === 'FAST_OCR';
    const isKm = node.kind === 'KM_EVALUATION' || id === 'out_km2g' || id === 'out_km_interview';
    const workTarget = isOcr ? 'ocr' : (isKm ? 'km_benefit' : 'wwwww');

    // 1. 專案命名規範
    const pName = (fm.projectName || '').trim();
    const badWords = ['小幫手', '幫手', '助手'].filter(w => pName.includes(w));
    const dup = CORE.checkProjectNameDuplicate(pName);
    if (!pName) {
      items.push({ status: 'bad', title: '專案名稱尚未填寫', detail: '請補充清楚的專案名稱，格式為「使用對象＋應用場景」。', target: 'start', selector: '[data-k="projectName"]' });
    } else if (dup.status === 'exact') {
      items.push({ status: 'bad', title: '專案名稱與既有案件重複', detail: `「${pName}」與現有案件名稱相同，建議調整區隔或確認是否為舊案擴充。`, target: 'start', selector: '[data-k="projectName"]' });
    } else if (pName.length > 10 || badWords.length) {
      const reasons = [];
      if (pName.length > 10) reasons.push(`目前 ${pName.length} 字(建議 10 字內)`);
      if (badWords.length) reasons.push(`包含模糊詞「${badWords.join('、')}」`);
      items.push({ status: 'warn', title: '專案命名可再精簡', detail: `${reasons.join('；')}，精準命名有助主管與智金處快速辨識。`, target: 'start', selector: '[data-k="projectName"]' });
    } else {
      items.push({ status: 'ok', title: '專案命名符合規範', detail: `「${pName}」(${pName.length} 字，無重複衝突)` });
    }

    // 2. 提案單位與聯絡窗口
    const missingContact = [];
    if (!fm.division) missingContact.push('總處');
    if (!fm.dept) missingContact.push('處部');
    if (!fm.name) missingContact.push('窗口姓名');
    if (!fm.ext) missingContact.push('聯絡電話／分機');
    if (missingContact.length) {
      const contactSel = !fm.division ? '[data-k="division"]' : (!fm.dept ? '[data-k="dept"]' : (!fm.name ? '[data-k="name"]' : '[data-k="ext"]'));
      items.push({ status: 'bad', title: '提案單位或窗口資料未齊', detail: `尚缺：${missingContact.join('、')}。`, target: 'start', selector: contactSel });
    } else {
      items.push({ status: 'ok', title: '提案單位與聯絡窗口完整', detail: `${[fm.division, fm.dept, fm.section].filter(Boolean).join(' ')}｜${fm.name}(${fm.ext})` });
    }

    // 3. 效益評估完整度
    const ben = CORE.getNormalizedBenefitSummary(isOcr);
    const isMentor = !isOcr && !isKm && hasMentor(S);
    const stuBen = isMentor ? getMentorStudentBenefit(S) : null;
    const instTot = isMentor ? CORE.totalUserFte() : null;
    const combinedMentorFte = isMentor ? ((instTot.validRows ? instTot.totalFte : 0) + (stuBen.isValid ? stuBen.fte : 0)) : 0;
    const benefitSel = isOcr ? '#v3-ocr-benefit, #ocrExpansionFteSection, .benefit-section' : (isKm ? '#v3-km-benefit .benefit-section, .benefit-section' : '#v3-sec-4, .benefit-section');
    if (ben.noNewFte) {
      items.push({ status: 'ok', title: '效益評估已確認(沿用前案)', detail: `本次為擴充案且無新增 FTE(${ben.benefitSub})。` });
    } else if (isMentor && stuBen.isPartial) {
      items.push({ status: 'bad', title: '學員訓練時數尚未填齊', detail: '面向二 (A)(B)(C)(D) 有部分欄位已填寫但尚未齊全或數值無效，請補齊後再送案。', target: workTarget, selector: '#mentorStudentBenefitCard' });
    } else if (isMentor && (instTot.validRows > 0 || stuBen.isValid) && combinedMentorFte > 0) {
      items.push({
        status: 'ok',
        title: '雙面向效益已試算',
        detail: `面向一講師節省 ${CORE.fmtN(instTot.validRows ? instTot.totalFte : 0, 2)} FTE ＋ 面向二學員訓練提升 ${CORE.fmtN(stuBen.isValid ? stuBen.fte : 0, 2)} FTE ＝ 總計 ${CORE.fmtN(combinedMentorFte, 2)} FTE`
      });
    } else if (ben.effectiveValidRows > 0 && ben.effectiveFte > 0) {
      items.push({ status: 'ok', title: '量化節省效益已試算', detail: ben.webSummaryText || `約 ${CORE.fmtN(ben.effectiveFte, 2)} FTE` });
    } else if ((fm.benefit || '').trim()) {
      items.push({ status: isOcr ? 'warn' : 'ok', title: isOcr ? '建議補充量化節省工時' : '已填寫質化效益說明', detail: isOcr ? 'OCR 案件建議填寫預估節省時數，方便評估投入與辨識成本效益比。' : '已有質化說明；若能加上預估節省時數更具說服力。', target: workTarget, selector: benefitSel });
    } else {
      items.push({ status: 'warn', title: '尚未估算節省工時或效益', detail: '建議補充預估節省工時或質化價值，有助加速核准。', target: workTarget, selector: benefitSel });
    }

    // 4. 場景專屬檢核
    if (isOcr) {
      const isExp = S.ocr?.isExpansion === '是';
      const costInfo = CORE.totalOcrCost();
      if (!isExp) {
        const docs = (S.ocr?.docs || []).filter(CORE.docPass);
        if (!docs.length) {
          items.push({ status: 'bad', title: '尚無符合 OCR 規格之文件', detail: '請返回確認文件規格是否符合 OCR 快速驗測標準。', target: 'ocr', selector: '#v3-ocr-docs' });
        } else {
          const incomplete = docs.filter(d => !CORE.ocrDocCompletionInfo(d).complete);
          if (incomplete.length) {
            items.push({ status: 'bad', title: `有 ${incomplete.length} 種文件欄位未填完`, detail: `待補：${incomplete.map(d => d.name || '未命名').join('、')}。`, target: 'ocr', selector: '#v3-ocr-flows, #v3-ocr-docs' });
          } else {
            items.push({ status: 'ok', title: `OCR 規格與串接位置完整(${docs.length} 種文件)`, detail: `${CORE.ocrCostCoverageText(costInfo)}；送件前請先備妥每種文件至少 5 份代表性樣本(派案後寄給負責窗口)。` });
          }
        }
      } else {
        const hasPrev = (S.ocr?.previousDocuments || []).some(d => (d.name || '').trim());
        const hasNew = (S.ocr?.newDocuments || []).some(CORE.docPass);
        items.push({
          status: (hasPrev || hasNew) ? 'ok' : 'warn',
          title: 'OCR 擴充範圍已標註',
          detail: `前案編號：${S.ocr?.previousCaseNo || '未填'}；${CORE.ocrCostCoverageText(costInfo)}`,
          target: (hasPrev || hasNew) ? null : 'ocr',
          selector: '#ocrExpansionFields'
        });
      }
    } else if (isKm) {
      const kmCount = (S.kmDocuments || []).filter(d => (d.name || '').trim()).length;
      items.push({
        status: kmCount > 0 ? 'ok' : 'bad',
        title: kmCount > 0 ? `已列出 ${kmCount} 項知識檢索文件` : '尚未填寫知識檢索文件清單',
        detail: kmCount > 0 ? `使用者操作介面：${fm.kmInterface || '未指定'}` : '請返回補齊要納入檢索的文件名稱與來源。',
        target: kmCount > 0 ? null : 'km_benefit',
        selector: '#v3-km-docs'
      });
    } else {
      if (isMentorExcl(S)) {
        const m = S.mentor || {};
        const stageMissing = [];
        if (String(m.stage1Goal || '').trim().length < 2) stageMissing.push('① 訓練目的');
        if (String(m.stage2Materials || '').trim().length < 2) stageMissing.push('② 課程素材準備');
        if (String(m.stage3Training || '').trim().length < 2) stageMissing.push('③ AI 學員對話訓練');
        if (String(m.stage4Review || '').trim().length < 2) stageMissing.push('④ 訓練結果檢視與追蹤');
        const courseMissing = getMentorCourseMissing(S);
        const mentorAllMissing = [...stageMissing, ...courseMissing];
        if (mentorAllMissing.length) {
          items.push({
            status: 'bad',
            title: 'AI Mentor 4 階段與課程資料未完整',
            detail: `尚待補齊：${mentorAllMissing.join('、')}。`,
            target: 'wwwww',
            selector: stageMissing.length ? '#mentorStageOverview' : '#mentorCourseSection'
          });
        } else {
          items.push({
            status: 'ok',
            title: 'AI Mentor 4 階段與課程資料完整',
            detail: `課程主題：${m.courseTopic}（預計 ${m.courseCount} 堂｜教材：${formatMentorMaterials(m)}）`
          });
        }
      } else {
        const flatSteps = CORE.flattenWorkflowSteps
          ? CORE.flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch)
          : (S.workflowSteps || []).map(step => ({ step }));
        const asIsSteps = flatSteps.filter(({ step }) => step && step.stage !== 'tobe_only');
        const aiSteps = flatSteps.filter(({ step }) => step && step.isAiAssisted && step.stage !== 'asis_only');
        const hasPain = asIsSteps.some(({ step }) => String(step.pain || '').trim()) || Boolean(String(fm.pain || '').trim());
        const hasManualReview = aiSteps.length === 0 || aiSteps.some(({ step }) => String(step.manualWork || '').trim());
        const hasDeliverable = Boolean(String(fm.output || '').trim()) || aiSteps.some(({ step }) => String(step.aiHelp || '').trim().length >= 10);
        const evalMissing = [];
        if (!hasPain) evalMissing.push('現況痛點');
        if (!hasDeliverable) evalMissing.push('預期交付物／具體 AI 處理說明');
        if (!hasManualReview) evalMissing.push('人工覆核方式');
        if (evalMissing.length) {
          items.push({
            status: 'warn',
            title: '評估資訊建議補強',
            detail: `流程尚未填寫：${evalMissing.join('、')}(建議補齊以利智金處評估)。`,
            target: 'wwwww',
            selector: '#v3-sec-2'
          });
        }
        if (isMentor) {
          const courseMissing = getMentorCourseMissing(S);
          const m = S.mentor || {};
          if (courseMissing.length) {
            items.push({
              status: 'bad',
              title: '期望上線課程資料尚未填齊',
              detail: `尚待補齊：${courseMissing.join('、')}。`,
              target: 'wwwww',
              selector: '#mentorCourseSection'
            });
          } else {
            items.push({
              status: 'ok',
              title: '期望上線課程資料完整',
              detail: `課程主題：${m.courseTopic}（預計 ${m.courseCount} 堂｜教材：${formatMentorMaterials(m)}）`
            });
          }
        }
      }

      const pending = [];
      if (!fm.hasSys || fm.hasSys.includes('不確定')) pending.push('系統串接');
      if (!fm.hasPII || fm.hasPII.includes('不確定')) pending.push('機敏資料(含個資)');
      if (fm.hasBudget && fm.hasBudget.includes('不確定')) pending.push('專案預算');
      const hasSysPendingDev = isSysNeeded(fm.hasSys) && (S.systems || []).some(r => r?.devType === '尚待確認');
      if (pending.length) {
        items.push({ status: 'warn', title: '部分資源條件待後續確認', detail: `待與窗口確認：${pending.join('、')}(仍可先下載申請表提案)。`, target: 'wwwww', selector: '#v3-sec-5' });
      } else {
        items.push({ status: 'ok', title: '系統、機敏資料與預算條件皆已明確', detail: `系統：${fm.hasSys}${hasSysPendingDev ? '（含尚待確認）' : ''}｜機敏資料(含個資)：${fm.hasPII}${fm.hasBudget ? `｜預算：${fm.hasBudget}` : ''}` });
      }
    }

    // 5. PPTX 產出前最終數值檢查
    const preErr = CORE.validateStateBeforePptxExport(node);
    if (preErr) {
      items.push({ status: 'bad', title: '簡報匯出前數值檢核未通過', detail: preErr, target: workTarget, selector: benefitSel });
    } else {
      items.push({ status: 'ok', title: '簡報與送案包可立即產出', detail: '所有數值格式與必填條件皆通過最終檢查。' });
    }

    const okCount = items.filter(i => i.status === 'ok').length;
    const badCount = items.filter(i => i.status === 'bad').length;
    const warnCount = items.filter(i => i.status === 'warn').length;
    const overall = badCount > 0 ? 'bad' : (warnCount > 0 ? 'warn' : 'ok');
    const badgeText = badCount > 0
      ? `尚有 ${badCount} 項需修正`
      : (warnCount > 0 ? `可送案(${okCount}/${items.length} 項已就緒，${warnCount} 項建議補強)` : `全部 ${items.length}/${items.length} 項已就緒`);

    return { items, okCount, warnCount, badCount, overall, badgeText };
  }

  function buildSummaryInnerHtml() {
    const id = CORE.current();
    const node = id ? CORE.NODES[id] : null;
    if (!node) return '';
    const S = CORE.getState();
    const d = CORE.derived();
    const sum = CORE.computeExportSummary();
    const q = evaluateQuality(id, node);
    const today = new Date().toLocaleDateString('zh-TW');
    const isOcr = node.kind === 'FAST_OCR';
    const isKm = node.kind === 'KM_EVALUATION' || id === 'out_km2g' || id === 'out_km_interview';
    const isMentor = !isOcr && !isKm && hasMentor(S);
    const fm = S.form || {};

    let detailSection = '';
    if (isOcr) {
      const docs = S.ocr?.isExpansion === '是'
        ? (S.ocr.newDocuments || []).filter(CORE.docPass)
        : (S.ocr?.docs || []).filter(CORE.docPass);
      detailSection = `
        <div class="exec-sheet-section">
          <h2>OCR 辨識文件與參考成本摘要</h2>
          <p style="margin:0 0 6px">辨識成本：${CORE.esc(CORE.ocrCostCoverageText())}｜API 串接費用：${CORE.esc(CORE.ocrApiCostSummaryText())}</p>
          ${docs.length ? `<table class="exec-sheet-table">
            <thead><tr><th>#</th><th>文件名稱</th><th>每月件數</th><th>字體／清晰度</th><th>難度</th><th>頁數</th></tr></thead>
            <tbody>${docs.map((doc, i) => `<tr><td>${i + 1}</td><td>${CORE.esc(doc.name)}</td><td>${CORE.esc(doc.volume)}</td><td>${CORE.esc(doc.printed)}／${CORE.esc(doc.clear)}</td><td>${CORE.esc(doc.complexity)}</td><td>${CORE.esc(doc.avgPages || '待估')}</td></tr>`).join('')}</tbody>
          </table>` : '<p style="margin:0">(本案為既有案件欄位異動擴充，無新增全新文件)</p>'}
        </div>`;
    } else if (isKm) {
      const docs = (S.kmDocuments || []).filter(x => (x.name || '').trim());
      detailSection = `
        <div class="exec-sheet-section">
          <h2>知識檢索文件與使用者操作介面</h2>
          <p style="margin:0 0 6px">使用者操作介面：${CORE.esc(fm.kmInterface || '待確認')}</p>
          ${docs.length ? `<table class="exec-sheet-table">
            <thead><tr><th>#</th><th>文件名稱</th><th>存放位置</th><th>約略份數</th></tr></thead>
            <tbody>${docs.map((doc, i) => `<tr><td>${i + 1}</td><td>${CORE.esc(doc.name)}</td><td>${CORE.esc(doc.location || '—')}</td><td>${CORE.esc(doc.count || '—')}</td></tr>`).join('')}</tbody>
          </table>` : ''}
        </div>`;
    } else if (isMentorExcl(S)) {
      const m = S.mentor || {};
      const mats = formatMentorMaterials(m) || '未填';
      detailSection = `
        <div class="exec-sheet-section">
          <h2>AI Mentor 4 階段專屬架構與期望上線課程資料</h2>
          <p style="margin:0 0 6px"><b>課程主題：</b>${CORE.esc(m.courseTopic || '未填')}｜<b>預計建課堂數：</b>${CORE.esc(m.courseCount ? `${m.courseCount} 堂` : '未填')}｜<b>現有教材形式：</b>${CORE.esc(mats)}</p>
          <table class="exec-sheet-table">
            <thead><tr><th>階段</th><th>說明</th></tr></thead>
            <tbody>
              <tr><td>① 訓練目的</td><td>${CORE.esc(m.stage1Goal || '未填')}</td></tr>
              <tr><td>② 課程素材與準備</td><td>${CORE.esc(m.stage2Materials || '未填')}</td></tr>
              <tr><td>③ AI 學員對話訓練</td><td>${CORE.esc(m.stage3Training || '未填')}</td></tr>
              <tr><td>④ 訓練結果檢視與追蹤</td><td>${CORE.esc(m.stage4Review || '未填')}</td></tr>
            </tbody>
          </table>
        </div>`;
    } else if (Array.isArray(S.workflowSteps) && S.workflowSteps.some(s => (s.name || s.action || '').trim())) {
      const steps = S.workflowSteps.filter(s => (s.name || s.action || '').trim());
      const m = S.mentor || {};
      detailSection = `
        <div class="exec-sheet-section">
          <h2>現行作業流程與 AI 協助重點</h2>
          ${isMentor ? `<p style="margin:0 0 6px"><b>期望上線課程資料：</b>${CORE.esc(m.courseTopic || '未填')}（預計 ${CORE.esc(m.courseCount || '—')} 堂｜教材：${CORE.esc(formatMentorMaterials(m) || '未填')}）</p>` : ''}
          <table class="exec-sheet-table">
            <thead><tr><th>步驟</th><th>現行做法與痛點</th><th>AI 預計協助</th></tr></thead>
            <tbody>${steps.map((s, i) => `<tr><td>${i + 1}. ${CORE.esc(s.name || '未命名')}</td><td>${CORE.esc(s.action || '')}${s.pain ? `<br><b>痛點：</b>${CORE.esc(s.pain)}` : ''}</td><td>${CORE.esc(s.isAiAssisted ? (s.aiHelp || '由 AI 輔助') : '維持現況做法')}</td></tr>`).join('')}</tbody>
          </table>
        </div>`;
    }

    let benefitDisplay = sum.benefitText || '尚未估算';
    if (isMentor) {
      const stuBen = getMentorStudentBenefit(S);
      const instTot = CORE.totalUserFte();
      const instFte = instTot.validRows ? instTot.totalFte : 0;
      const stuFte = stuBen.isValid ? stuBen.fte : 0;
      if (instTot.validRows || stuBen.isValid) {
        benefitDisplay = `合計 ${CORE.fmtN(instFte + stuFte, 2)} FTE（面向一講師節省 ${CORE.fmtN(instFte, 2)} FTE ＋ 面向二學員訓練提升 ${CORE.fmtN(stuFte, 2)} FTE）`;
      }
    }

    return `
      <div class="exec-sheet-head">
        <div>
          <div style="font-size:11px;color:#555">${CORE.esc(CORE.FLOW.meta.org)}｜AI 提案一頁式主管摘要</div>
          <h1>${CORE.esc(sum.projectName || '未命名專案')}</h1>
        </div>
        <div class="exec-sheet-meta">產出日期：${CORE.esc(today)}<br>版本：${CORE.esc(CORE.FLOW.meta.version)}</div>
      </div>
      <div class="exec-sheet-grid">
        <div class="exec-sheet-kv"><b>提案單位與窗口</b>${CORE.esc(sum.unit || '未填')}｜${CORE.esc(sum.contact || '未填')}${fm.allBankStaff ? '<br>使用對象：全行人員' : ''}</div>
        <div class="exec-sheet-kv"><b>AI 場景與判斷結論</b>${CORE.esc(sum.scenario || '一般 AI 需求')}｜${CORE.esc(node.title || '')}</div>
        <div class="exec-sheet-kv"><b>建議辦理方式</b>${CORE.esc(d.route || '由智金處評估')}(受理：${CORE.esc(node.unit || '智能金融處')})</div>
        <div class="exec-sheet-kv"><b>預估量化／質化效益</b>${CORE.esc(benefitDisplay)}${sum.annualSavingAmt > 0 ? `(約省 $${CORE.fmtN(sum.annualSavingAmt, 0)} 元／年)` : ''}</div>
      </div>
      ${detailSection}
      <div class="exec-sheet-section">
        <h2>送案前品質健檢結果(${CORE.esc(q.badgeText)})</h2>
        <table class="exec-sheet-table">
          <thead><tr><th>狀態</th><th>檢核項目</th><th>說明</th></tr></thead>
          <tbody>${q.items.map(it => `<tr><td>${it.status === 'ok' ? '✓ 就緒' : (it.status === 'warn' ? '△ 建議補強' : '✕ 需修正')}</td><td>${CORE.esc(it.title)}</td><td>${CORE.esc(it.detail)}</td></tr>`).join('')}</tbody>
        </table>
      </div>
    `;
  }

  function buildStandaloneSummaryHtml() {
    const inner = buildSummaryInnerHtml();
    const title = CORE.getState().form?.projectName || 'AI提案一頁式主管摘要';
    return `<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="UTF-8"><title>${CORE.esc(title)} — 主管摘要</title><style>
      body{font-family:"Microsoft JhengHei","PingFang TC",sans-serif;color:#111;max-width:900px;margin:24px auto;padding:0 20px;font-size:13px;line-height:1.55}
      .exec-sheet-head{border-bottom:2px solid #1a1a1a;padding-bottom:10px;margin-bottom:14px;display:flex;justify-content:space-between;align-items:flex-end}
      .exec-sheet-head h1{margin:4px 0 0;font-size:20px}.exec-sheet-meta{font-size:12px;color:#555;text-align:right}
      .exec-sheet-grid{display:grid;grid-template-columns:repeat(2,1fr);gap:10px 16px;margin-bottom:14px}
      .exec-sheet-kv{border:1px solid #d4d4d4;border-radius:6px;padding:9px 12px}.exec-sheet-kv b{display:block;font-size:11.5px;color:#555;margin-bottom:3px}
      .exec-sheet-section{margin-top:16px}.exec-sheet-section h2{font-size:14.5px;margin:0 0 8px;padding-bottom:4px;border-bottom:1px solid #d4d4d4}
      .exec-sheet-table{width:100%;border-collapse:collapse;font-size:12.5px}.exec-sheet-table th,.exec-sheet-table td{border:1px solid #d4d4d4;padding:6px 8px;text-align:left;vertical-align:top}
      .exec-sheet-table th{background:#f3f2ef}
      @media print{body{margin:0;padding:0}}
    </style></head><body>${inner}</body></html>`;
  }

  function printExecutiveSummary() {
    const sheet = document.getElementById('execSummarySheet');
    if (!sheet) return;
    sheet.innerHTML = buildSummaryInnerHtml();
    document.body.classList.add('printing-exec-summary');
    const cleanup = () => {
      document.body.classList.remove('printing-exec-summary');
      window.removeEventListener('afterprint', cleanup);
    };
    window.addEventListener('afterprint', cleanup);
    setTimeout(() => {
      window.print();
      setTimeout(cleanup, 1200);
    }, 60);
  }

  function ensureProResultContainer(view) {
    let grid = view.querySelector('#proResultGrid');
    if (grid) return grid;
    const flow = view.querySelector('.result-flow');
    if (!flow) return null;
    grid = document.createElement('div');
    grid.id = 'proResultGrid';
    grid.className = 'pro-result-grid';
    const stepsCard = flow.querySelector('.result-steps-card');
    if (stepsCard) flow.insertBefore(grid, stepsCard);
    else flow.prepend(grid);
    return grid;
  }

  function renderQualityCard(id, node, view) {
    if (!node || node.type !== 'outcome' || NO_PPT_OUTCOMES.has(id)) return;
    if (view.querySelector('#qualityCheckCard')) return;
    const accordions = view.querySelector('#v5ResultAccordions');
    const host = accordions || ensureProResultContainer(view);
    if (!host) return;
    const q = evaluateQuality(id, node);

    const card = document.createElement('details');
    card.id = 'qualityCheckCard';
    card.className = 'result-record v5-quality-details';
    card.innerHTML = `
      <summary class="v5-quality-summary">
        <span class="v5-quality-summary-title">提案完整度檢核(點擊展開明細)</span>
        <span class="quality-score-pill is-${q.overall}">${CORE.esc(q.badgeText)}</span>
      </summary>
      <div class="result-record-body">
        <ul class="quality-list">
          ${q.items.map(it => `
            <li class="quality-item is-${it.status}">
              <div class="quality-item-main">
                <div class="quality-item-title">${it.status === 'ok' ? '✓' : (it.status === 'warn' ? '△' : '✕')} ${CORE.esc(it.title)}</div>
                <div class="quality-item-detail">${CORE.esc(it.detail)}</div>
              </div>
              ${it.target ? `<button type="button" class="btn-link" data-quality-jump="${CORE.esc(it.target)}" data-quality-sel="${CORE.esc(it.selector || '')}">去補充</button>` : ''}
            </li>
          `).join('')}
        </ul>
      </div>
    `;
    host.prepend(card);

    card.querySelectorAll('[data-quality-jump]').forEach(btn => {
      btn.addEventListener('click', () => {
        const t = btn.dataset.qualityJump;
        const sel = btn.dataset.qualitySel || '';
        if (t && CORE.NODES[t]) {
          if (typeof CORE.jumpToField === 'function') CORE.jumpToField(t, sel);
          else CORE.go(t);
        }
      });
    });
  }

  document.addEventListener('fapgt:render', e => {
    const { id, node, view } = e.detail || {};
    renderQualityCard(id, node, view);
  });

  window.FAPGT_QUALITY = {
    evaluate: evaluateQuality,
    printExecutiveSummary,
    buildStandaloneSummaryHtml,
    ensureProResultContainer
  };
})();
