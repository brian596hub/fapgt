/* ==========================================================================
   FAPGT — 結果頁與填寫紀錄摘要畫面模組（免建置純靜態，支援 file:// 直接開啟）
   ========================================================================== */
(function (global) {
  'use strict';
  global.FAPGT_MODS = global.FAPGT_MODS || {};
  global.FAPGT_MODS.createViewOutcome = function (ctx) {
    const {
      F, N, esc, nl2br, fmtN, formatWorkflowSummaryText, go, back, derived, visibleStep,
      head, pendingTag, systemSummaryText, piiSummaryText, dataSourcesSummaryText,
      totalUserFte, ocrDocUnitCost, totalOcrCost, ocrCostCoverageText,
      totalExternalSystemCost, ocrApiCostSummaryText, ocrDocSystemSummary,
      fteImpactText, docPass, ocrEval, selectedKmSourceLabels, kmDocumentsText,
      situationsSummaryText, wEval, expansionDocsText, ocrExpansionFteText,
      isSysNeededValue, isSysNoneValue, isPiiYesValue, isPiiNoValue,
      hasMentorScenario, isMentorExclusive, mentorStudentBenefit
    } = ctx;
    const S = new Proxy({}, {
      get: (_, p) => ctx.getState()[p],
      set: (_, p, v) => { ctx.getState()[p] = v; return true; },
      has: (_, p) => p in ctx.getState(),
      ownKeys: () => Reflect.ownKeys(ctx.getState()),
      getOwnPropertyDescriptor: (_, p) => Reflect.getOwnPropertyDescriptor(ctx.getState(), p)
    });

    const _isSysNeeded = (v) => {
      if (typeof isSysNeededValue === 'function') return isSysNeededValue(v);
      const s = String(v || '').trim();
      return s === '需要（新建或串接系統）' || s === '架設或串接現有系統' || s === '是' || s === '有' || (s.includes('串接') && !s.includes('不'));
    };
    const _isSysNone = (v) => {
      if (typeof isSysNoneValue === 'function') return isSysNoneValue(v);
      const s = String(v || '').trim();
      return s === '不需要' || s === '無' || s === '否' || s === '不需串接系統（獨立使用）';
    };
    const _isPiiYes = (v) => {
      if (typeof isPiiYesValue === 'function') return isPiiYesValue(v);
      const s = String(v || '').trim();
      return s === '有機敏資料(含個資)' || s === '有個資' || s === '是' || s === '有' || s.startsWith('有，');
    };
    const _isPiiNo = (v) => {
      if (typeof isPiiNoValue === 'function') return isPiiNoValue(v);
      const s = String(v || '').trim();
      return s === '無機敏資料(含個資)' || s === '無個資' || s === '否' || s === '無' || s.startsWith('無，');
    };
    const _hasMentor = (st = S) => {
      if (typeof hasMentorScenario === 'function') return hasMentorScenario(st);
      const sc = st?.choices?.scenario;
      return Array.isArray(sc) ? sc.includes('roleplay') : sc === 'roleplay';
    };
    const _isMentorExcl = (st = S) => {
      if (typeof isMentorExclusive === 'function') return isMentorExclusive(st);
      const sc = st?.choices?.scenario;
      return Array.isArray(sc) && sc.length === 1 && sc[0] === 'roleplay';
    };
    const _mentorStudentBen = (st = S) => {
      if (typeof mentorStudentBenefit === 'function') return mentorStudentBenefit(st);
      const m = st?.mentor || {};
      const fields = [m.trainFreqYearly, m.trainPeoplePerPeriod, m.trainTimesPerPerson, m.trainAvgMinutes];
      const hasAnyInput = fields.some(v => String(v ?? '').trim() !== '');
      if (!hasAnyInput) return { hasAnyInput: false, isValid: false, isPartial: false, yearlyHours: 0, monthlyHours: 0, fte: 0 };
      const A = Number(m.trainFreqYearly), B = Number(m.trainPeoplePerPeriod), C = Number(m.trainTimesPerPerson), D = Number(m.trainAvgMinutes);
      const ok = Number.isFinite(A) && A >= 1 && A <= 10000 && Number.isFinite(B) && B >= 1 && B <= 100000 && Number.isFinite(C) && C >= 1 && C <= 10000 && Number.isFinite(D) && D >= 0.1 && D <= 1440;
      if (!ok) return { hasAnyInput: true, isValid: false, isPartial: true, yearlyHours: 0, monthlyHours: 0, fte: 0 };
      const yearlyHours = (A * B * C * D) / 60;
      return { hasAnyInput: true, isValid: true, isPartial: false, yearlyHours, monthlyHours: yearlyHours / 12, fte: yearlyHours / (Number(F?.meta?.fteBase) || 1612.8) };
    };
    const _formatMentorMats = (m) => {
      const types = Array.isArray(m?.materialTypes) ? m.materialTypes.filter(Boolean) : [];
      const other = String(m?.materialOther || '').trim();
      return types.map(t => (t === '其他' && other ? `其他(${other})` : t)).join('、');
    };
  /* ---------- 結果頁 ---------- */
  function trail() {
    return [...new Set(S.history)].filter(id => N[id] && N[id].type !== 'outcome').map(id => {
      const n = N[id];
      let ans = '';
      if (n.type === 'choice') {
        if (id === 'scenario' && Array.isArray(S.choices[id])) {
          const opts = n.options.filter(x => S.choices[id].includes(x.id));
          ans = opts.map(x => x.label).join(' ＋ ') + (opts.length > 1 ? '(複合型需求)' : '');
        } else {
          const o = n.options.find(x => x.id === S.choices[id]);
          ans = o ? o.label : '';
        }
      }
      else if (n.type === 'multi_choice') {
        const selected = Array.isArray(S.choices[id]) ? S.choices[id] : [];
        ans = id === 'km_sources' ? selectedKmSourceLabels().join('、')
          : n.options.filter(x => selected.includes(x.id)).map(x => x.label).join('、');
      }
      else if (id === 'start') {
        const uStr = S.form.useSameUnit === 'no'
          ? ` (使用單位: ${[S.form.useDivision, S.form.useDept].filter(Boolean).join(' ') || (S.form.useUnits || []).map(u => [u.division, u.dept].filter(Boolean).join(' ')).filter(Boolean).join('、') || '未填'})`
          : (S.form.useSameUnit === 'all' ? ' (使用單位: 全行使用)' : '');
        ans = [S.form.division, S.form.dept, S.form.section].filter(Boolean).join(' / ') + '｜' + (S.form.projectName || '') + '｜' + (S.form.name || '') + uStr;
      }
      else if (id === 'meta_info') ans = `串接:${S.form.hasSys}${systemSummaryText() ? `(${systemSummaryText()})` : ''}｜機敏資料(含個資):${S.form.hasPII}${piiSummaryText() ? `(${piiSummaryText()})` : ''}`;
      else if (n.type === 'form') ans = n.fields.map(f => S.form[f.key]).filter(Boolean).join('；');
      else if (n.type === 'ocr') {
        const e = ocrEval();
        const isCross = S.ocr.expansionMode === 'cross_unit';
        const expTypeTxt = isCross ? `跨單位共用既有文件擴充(原上線單位：${S.ocr.sourceOwnerUnit || '未填'})` : '本單位既有案件擴充';
        const expansion = S.ocr.isExpansion === '是'
          ? `${expTypeTxt}；案件編號：${S.ocr.previousCaseNo || '未填'}；${isCross ? '共用已上線文件' : '前次辨識文件'}：${expansionDocsText(S.ocr.previousDocuments, 'previous') || '未填'}；本次新增文件：${expansionDocsText(S.ocr.newDocuments) || '無'}；${ocrExpansionFteText()}`
          : '非舊案擴充';
        ans = S.ocr.isExpansion === '是'
          ? expansion
          : `${expansion}\n${e.ocrDocs.length} 種文件辨識，${e.pass.length} 種符合${e.excludedDocs.length ? `；${e.excludedDocs.length} 種另案提案` : ''}`;
      }
      else if (n.type === 'wwwww') {
        const e = wEval();
        ans = `${e.level.text}(${e.ok}/5 面向完整)${_hasMentor(S) && (S.mentor?.courseTopic || '').trim() ? `｜課程：${S.mentor.courseTopic.trim()}` : ''}`;
      }
      else if (n.type === 'km_eval') {
        const parts = [];
        if (S.choices.kmUserScope) parts.push(S.choices.kmUserScope === 'all' ? '全行使用' : '特定同仁');
        if (S.choices.kmDocType) {
          const dtMap = {
            faq_excel: '僅 FAQ 且格式為 Excel',
            docs_multi: '包含規章、手冊、FAQ 等多樣文件',
            docs_with_web: '除上述文件外，需另外查詢其他網站'
          };
          parts.push(dtMap[S.choices.kmDocType] || '包含規章、手冊、FAQ 等多樣文件');
        }
        if (S.choices.kmPlatform) {
          const pMap = {
            fubon_teams: '富幫手 (TEAMS)',
            km_platform: 'KM 知識檢索平台',
            dept_teams: 'TEAMS',
            core_sys: '原行內系統 (如業管系統)',
            other: S.form.kmPlatformOther?.trim() ? `其他(${S.form.kmPlatformOther.trim()})` : '其他'
          };
          parts.push(pMap[S.choices.kmPlatform] || S.choices.kmPlatform);
        }
        ans = parts.join(' ➔ ');
      }
      else if (n.type === 'km_benefit') {
        const total = totalUserFte();
        ans = `使用者操作介面：${S.form.kmInterface || '未填'}\n檢索文件：\n${kmDocumentsText()}\n${S.form.allBankStaff ? '全行人員' : `${total.totalCount} 位使用者`}；預估${fteImpactText(total.totalFte)}`;
      }
      return { q: n.title, a: ans };
    });
  }

  function resultRows(d, node) {
    const tot = totalUserFte();
    const isOcrRes = node.kind === 'FAST_OCR';
    const isKmRes = node.kind === 'KM_EVALUATION' || S.history.includes('km_benefit');
    const isMentor = !isOcrRes && !isKmRes && _hasMentor(S);
    const stuBen = isMentor ? _mentorStudentBen(S) : null;
    const effUnitCost = Number(isOcrRes ? (S.ocr?.ocrAnnualFteCost ?? S.form.annualFteCost) : S.form.annualFteCost);
    const mentorMats = isMentor ? _formatMentorMats(S.mentor) : '';
    const instFte = tot.validRows ? tot.totalFte : 0;
    const stuFte = (isMentor && stuBen?.isValid) ? stuBen.fte : 0;
    const mentorBenefitSummary = isMentor && (tot.validRows || stuBen?.isValid)
      ? `合計 ${fmtN(instFte + stuFte, 2)} FTE（面向一講師節省 ${fmtN(instFte, 2)} FTE${tot.validRows ? `／年省 ${fmtN(tot.totalYearly, 1)} 小時` : ''}；面向二學員訓練提升 ${fmtN(stuFte, 2)} FTE${stuBen?.isValid ? `／年增 ${fmtN(stuBen.yearlyHours, 1)} 小時` : ''}）`
      : '';
    const rows = [
      ['專案名稱', S.form.projectName || '(未定)'],
      ['提案單位', [S.form.division, S.form.dept, S.form.section].filter(Boolean).join(' ')],
      ...(S.form.useSameUnit === 'no' ? [
        ['使用單位', (S.form.useUnits && S.form.useUnits.length > 1)
          ? S.form.useUnits.map((u, i) => `[單位${i + 1}] ${[u.division, u.dept, u.section].filter(Boolean).join(' ')}`).join('； ')
          : [S.form.useDivision, S.form.useDept, S.form.useSection].filter(Boolean).join(' ') || (S.form.useUnits?.[0] ? [S.form.useUnits[0].division, S.form.useUnits[0].dept, S.form.useUnits[0].section].filter(Boolean).join(' ') : '')
        ],
        ['預計驗測人員類別', (S.form.useUnits && S.form.useUnits.length > 1)
          ? S.form.useUnits.map((u, i) => `[單位${i + 1}] ${u.testerName || ''}`).filter(Boolean).join('； ')
          : S.form.useTesterName || (S.form.useUnits?.[0]?.testerName || '')
        ]
      ] : (S.form.useSameUnit === 'all' ? [
        ['使用單位', '全行使用'],
        ['驗測窗口', `${S.form.name} (${S.form.ext || '未填'})`]
      ] : [
        ['驗測窗口', `${S.form.name} (${S.form.ext || '未填'})`]
      ])),
      ['判斷結論', node.title],
      ['建議受理單位', node.unit],
      ['是否屬於 AI', d.isAI],
      ['AI 應用場景', d.scenario || d.aiType],
      ...(isKmRes && S.form.kmInterface
        ? [['使用者操作介面', S.form.kmInterface]]
        : ((S.form.channel || '').trim() ? [['使用者操作介面', S.form.channel.trim()]] : [])),
      ...(isMentor ? [
        ['期望上線課程主題', (S.mentor?.courseTopic || '').trim()],
        ['預計建課堂數', S.mentor?.courseCount ? `${S.mentor.courseCount} 堂` : ''],
        ['現有教材形式', mentorMats]
      ] : []),
      ['建議辦理方式', d.route || '依標準流程評估'],
      ['使用人員規模', isOcrRes && S.ocr.isExpansion === '是' && S.ocr.hasNewFte === '否'
        ? '本次無新增效益評估人員' : (S.form.allBankStaff ? '全行人員' : (tot.totalCount ? `${tot.totalCount} 人(${S.users.map(u => [u.unit, u.role].filter(Boolean).join('／')).filter(Boolean).join('、')})` : '未載明'))],
      ['預估人工工時效益', isOcrRes && S.ocr.isExpansion === '是' ? ocrExpansionFteText()
        : (mentorBenefitSummary || (tot.validRows ? `${fteImpactText(tot.totalFte)}(現行平均每月 ${fmtN(tot.currentMonthly)} 小時、預計平均每月 ${fmtN(tot.futureMonthly)} 小時；每年差額 ${fmtN(tot.totalYearly, 1)} 小時)` : '未載明'))],
      ['資料源清單', d.w ? dataSourcesSummaryText() : ''],
      ['系統串接', S.form.hasSys],
      ['系統資訊', systemSummaryText()],
      ...(isOcrRes ? [['系統 API 串接費用', ocrApiCostSummaryText()]] : []),
      ...(!isOcrRes && totalExternalSystemCost() > 0 ? [['外部廠商開發費用合計', `$${fmtN(Math.round(totalExternalSystemCost()), 0)} 元`]] : []),
      ['機敏資料(含個資)', S.form.hasPII],
      ['機敏資料明細', piiSummaryText()],
      ...(S.form.hasBudget ? [['預算編列', `${S.form.hasBudget}${S.form.hasBudget === '有預算' && S.form.budgetInfo ? `(${S.form.budgetInfo})` : ''}`]] : []),
      ...((effUnitCost > 0 && !(isOcrRes && S.ocr.isExpansion === '是' && S.ocr.hasNewFte === '否')) ? [['單一人力成本費用', `$${fmtN(Math.round(effUnitCost), 0)} 元／年`]] : [])
    ];
    return rows.filter(r => r[1]);
  }

  function faqSopHtml(sop) {
    if (!sop) return '';
    return `<section class="faq-sop" aria-label="富幫手 FAQ 申請 SOP">
      <div class="faq-sop-head">
        <div><span class="faq-sop-kicker">請直接依此辦理</span><h3>${esc(sop.title)}</h3></div>
        <p>${esc(sop.intro)}</p>
      </div>
      <div class="faq-sop-contact"><div><span>受理單位</span><b>${esc(sop.contact.unit)}</b></div><div><span>申請窗口</span><b>${esc(sop.contact.name)}</b><em>${esc(sop.contact.phone)}</em></div></div>
      <ol class="faq-sop-steps">${sop.steps.map((step, index) => `<li>
        <span class="faq-sop-num">${index + 1}</span>
        <div><b>${esc(step.title)}</b><small>${esc(step.desc)}</small></div>
      </li>`).join('')}</ol>
      <div class="faq-sop-notes">
        <div class="faq-sop-note standard"><b>上架標準</b><p>${esc(sop.standard)}</p></div>
        <div class="faq-sop-note retry"><b>驗測未通過</b><p>${esc(sop.retry)}</p></div>
      </div>
    </section>`;
  }

  function viewOutcome(id, node) {
    const d = derived();
    // 每個結果頁固定自己的辦理方式，不沿用先前路徑留下的 route（避免退回改走別條路時顯示舊值）
    const FIXED_ROUTE = {
      out_km2g: '下載 KM2.0 通用型需求評估表並向智金處提案',
      out_km_interview: '下載 KM2.0 專用型需求評估表並向智金處提案',
      out_faq: '請洽資訊總部 IT 詢問富幫手使用方式',
      out_call: '洽作服總部(快速進件)',
      out_contact_ai: '洽智金處窗口協助梳理需求',
      out_it_rpa: '轉介資訊總部評估 RPA 自動化',
      out_ds_bi: '轉介數據科學處評估 BI 報表',
      out_contact: '先由處部 AI 主責單位初步評估',
      out_not_ocr: '重新選場景或改填一般需求申請表',
      out_ocr_improve: '改善文件品質或改填一般需求申請表',
      out_unclear: '補齊需求說明後再提案'
    };
    if (FIXED_ROUTE[id]) d.route = FIXED_ROUTE[id];
    let extra = '';

    if (id === 'out_unclear' && d.w) {
      extra += `<h3 class="sec-title">尚待補強的項目</h3><ul class="steps-list">${d.w.secs.filter(s => s.status !== 'ok')
        .map(s => `<li><b>${esc(s.label)}(${esc(s.title)})</b>：${esc(s.missing.join('、'))}</li>`).join('')}</ul>
        <button class="btn btn-primary" data-act="back" type="button" style="margin-top:12px">← 回到人事時地物繼續補充</button>`;
    }

    // 洽窗口、非文件辨識：說明已在上方，只留兩個去向
    if (id === 'out_contact_ai' || id === 'out_not_ocr') extra += `<div class="result-alt-actions">
      <button class="btn btn-secondary" data-act="go-scenario" type="button">重新選擇 AI 場景 →</button>
      <button class="btn btn-primary" data-act="switch-standard" type="button">改填一般需求申請表 →</button>
    </div>`;

    if (id === 'out_ocr_improve') {
      extra += `<div class="notice warn" style="margin-top:16px">
        <h4 style="margin:0 0 6px 0;color:#991b1b">建議下一步：改善文件品質，或改填一般需求申請表</h4>
        <p style="margin:0 0 10px 0;font-size:13.5px;line-height:1.6">
          您可先改善文件格式、減少手寫並提升解析度至 300dpi 以上後再送測；若因業務特性無法立即改善，但仍需智金處評估客製方案，可直接<b>改填一般需求申請表</b>送審。
        </p>
        <button class="btn btn-primary" data-act="switch-standard" type="button">改填一般需求申請表 →</button>
      </div>`;
    }

    if (['out_it_rpa', 'out_ds_bi', 'out_contact'].includes(id)) {
      extra += `<div class="referral-outcome-box">
        <div class="referral-outcome-head">將本次判斷結果與需求描述寄給對應窗口</div>
        ${S.form.aiPart ? `<div class="referral-outcome-quote"><strong>已帶入您先前填寫的工作內容：</strong>${esc(S.form.aiPart)}</div>` : ''}
        <div class="referral-form-actions">
          <button class="btn btn-primary btn-sm" type="button" data-act="outcome-referral-mailto">開啟 Outlook 寄給窗口</button>
          <button class="btn btn-secondary btn-sm" type="button" data-act="outcome-referral-download">下載轉介摘要 (.txt)</button>
          <button class="btn btn-ghost btn-sm" type="button" data-act="outcome-referral-copy">複製信件內容</button>
        </div>
      </div>`;
    }


    const ocrDetailHtml = node.kind === 'FAST_OCR' && d.ocr ? (S.ocr.isExpansion === '是'
        ? `<h4 class="result-record-subtitle">舊案擴充資訊</h4>` + ocrExpansionSummaryHtml()
        : `<h4 class="result-record-subtitle">待驗測文件清單與規格</h4>` + ocrTableHtml(d.ocr)) : '';

    let flowDetails = '';
    if (node.kind === 'FULL_PROPOSAL') {
      flowDetails = `<details class="result-record"><summary>查看完整專案流程(約 4–6 週)</summary><div class="result-record-body"><div class="timeline">${F.proposalSteps.map((s, i) =>
        `<div class="tl ${s.side === '智金處' ? 'zj' : ''}"><span class="n">STEP ${i + 1}｜${esc(s.side)}</span><b>${esc(s.title)}</b><small>${esc(s.desc)}</small>${s.time ? `<span class="time">${esc(s.time)}</span>` : ''}</div>`).join('')}</div></div></details>`;
    }

    const faqSop = faqSopHtml(node.faqSop);
    const noPptOutcomes = new Set([
      'out_call', 'out_faq', 'out_it_rpa', 'out_ds_bi',
      'out_contact', 'out_contact_ai',
      'out_not_ocr', 'out_ocr_improve', 'out_unclear'
    ]);
    const isDirectReferral = noPptOutcomes.has(id);
    const downloadLabel = node.kind === 'FAST_OCR'
      ? (S.ocr.isExpansion === '是' ? '⬇ 下載 OCR 擴充申請表 (.pptx)' : '⬇ 下載 OCR 案件申請表 (.pptx)')
      : (id === 'out_km_interview' || id === 'out_km2g' || node.kind === 'KM_EVALUATION')
        ? '⬇ 下載 KM2.0 需求評估表 (.pptx)'
        : '⬇ 下載提案簡報 (.pptx)';
    const tr = trail();
    const rows = resultRows(d, node);
    // 轉介類結果頁不收基本資料，不顯示聯絡欄位與系統/個資判斷，避免出現「（未填）」
    const contacts = isDirectReferral ? [] : rows.filter(r => ['提案單位', '使用單位', '驗測窗口', '預計驗測人員類別'].includes(r[0]));
    // 與上方標題、確認列重複的項目不再列出
    const otherRows = isDirectReferral ? [] : rows.filter(r => !['專案名稱', '提案單位', '使用單位', '驗測窗口', '預計驗測人員類別', '建議受理單位', '建議辦理方式', '判斷結論', '預估人工工時效益'].includes(r[0]));
    // 提案型結果頁只在有額外資訊時顯示說明；下載與送件步驟已在「接下來怎麼做」
    const summaryText = isDirectReferral ? node.summary
      : node.kind === 'FAST_OCR' ? (S.ocr.isExpansion === '是' ? '' : node.summary)
      : S.history.includes('km_benefit') && S.form.kmInterface && S.form.kmInterface !== '行內知識檢索引擎'
        ? `使用者操作介面「${S.form.kmInterface}」已帶入 PPT；介面建置、串接及資料權限會在智金處評估時一併確認。`
        : '';

    // 轉介類結果頁仍保留「接下來怎麼做」卡片；out_ocr_improve 已整併於 Hero 單一引導，提案型結果頁已整併至兩步送案動線
    let stepsCardHtml = '';
    if (isDirectReferral && id !== 'out_ocr_improve' && Array.isArray(node.steps) && node.steps.length) {
      stepsCardHtml = `
        <section class="result-steps-card">
          <div class="result-steps-card-head">接下來怎麼做</div>
          <ol class="result-steps-compact result-steps-h">
            ${node.steps.map(s => `<li><div>${esc(s)}</div></li>`).join('')}
          </ol>
        </section>
      `;
    }

    let confirmRowsHtml = '';  // 下方 IIFE 填入，放進「您填寫的內容」收合區
    const ocrQuickNoteHtml = node.kind === 'FAST_OCR'
      ? `<div class="v5-result-ocr-note" style="font-size:12.5px;color:#686660;background:transparent;border:none;padding:4px 2px;margin-top:8px">
          <span>補充工具：如需線下彙整辨識欄位，可</span>
          <a class="btn-link" href="OCR自我檢核暨驗測表_空白.xlsx" download="OCR自我檢核暨驗測表_空白.xlsx">下載 Excel 檢核表範本</a>
        </div>`
      : '';

    const step2NextNote = node.kind === 'FAST_OCR'
      ? '完成單位簽核後寄交智金處，並備妥 5 份樣本(派案後寄給窗口)，核准後補齊 30 份。'
      : (id === 'out_km_interview' || id === 'out_km2g' || node.kind === 'KM_EVALUATION')
        ? '核對評估表並完成單位內部確認後，經處部 AI 主責單位提交智金處評估。'
        : '完成單位簽核(經辦 → 科主管 → 主責主管 → 單位主管)後，寄交智金處窗口評估(約 2–3 週)。';

    const twoStepActionBarHtml = isDirectReferral ? '' : `
      <section class="v5-result-action-bar" id="v5ResultActionBar" aria-label="兩步送案動線">
        <div class="v5-two-step-actions">
          <div class="v5-step-action-card">
            <div class="v5-step-action-head">
              <span class="v5-step-action-num">STEP 1</span>
              <span>下載提案檔</span>
            </div>
            <div class="v5-step-action-btns">
              <button class="btn btn-primary result-download" data-act="pptx" type="button" title="供主管審閱與會議報告使用">${downloadLabel}</button>
              <span id="v5ResultBundleSlot" class="v5-result-bundle-slot"></span>
            </div>
            <p class="v5-step-action-note">主管報告／簽核用 <code>.pptx</code>；正式送案或留存續編建議下載 <code>.zip</code> 完整包。${F.integrations?.proposalReportWebhookUrl ? '下載簡報時將同步留存提案摘要。' : ''}</p>
          </div>
          <div class="v5-step-action-card">
            <div class="v5-step-action-head">
              <span class="v5-step-action-num">STEP 2</span>
              <span>開啟 Outlook 寄送</span>
            </div>
            <div class="v5-step-action-btns">
              <button class="btn btn-secondary result-report-btn" data-act="proposal-report-mailto" type="button" title="帶入標準信件草稿，開啟後請手動夾帶 .zip 送案完整包">✉ 開啟 Outlook 寄送</button>
              <span id="v5ResultExtraToolsSlot" class="v5-result-extra-tools" style="align-items:center"></span>
            </div>
            <p class="v5-step-action-note">${esc(step2NextNote)}</p>
          </div>
        </div>
        ${ocrQuickNoteHtml}
      </section>
    `;

    return `<div class="result-page v5-result-page k-${node.kind}">
      <!-- 第 1 層｜結論 Hero -->
      <section class="v5-result-hero">
        <div class="v5-result-hero-head">
          <div class="eyebrow">STEP ${visibleStep(node)}｜結果建議</div>
          <h2 id="result-conclusion" class="result-conclusion">${esc(node.title)}${pendingTag(node.pending)}</h2>
        </div>

        ${(() => {
          const metaItems = [];
          if (isDirectReferral) {
            if (S.form.projectName) metaItems.push(`<div class="v5-result-meta-item"><span>專案名稱</span><b>${esc(S.form.projectName)}</b></div>`);
            if (d.route) metaItems.push(`<div class="v5-result-meta-item"><span>建議辦理方式</span><b>${esc(d.route)}</b></div>`);
          }
          if (node.unit && node.unit !== '—') metaItems.push(`<div class="v5-result-meta-item"><span>建議受理單位</span><b>${esc(node.unit)}</b></div>`);
          if (node.tools) metaItems.push(`<div class="v5-result-meta-item"><span>行內現成可用工具</span><b>${node.tools.map(esc).join('、')}</b></div>`);
          return metaItems.length ? `<div class="v5-result-meta-strip">${metaItems.join('')}</div>` : '';
        })()}

        ${summaryText ? `<div class="result-summary-box"><p style="margin:0">${esc(summaryText)}</p></div>` : ''}

        ${faqSop || extra ? `<div class="result-core-output">${faqSop}${extra}</div>` : ''}
      </section>

      ${(() => {
        if (isDirectReferral) return '';
        const totC = totalUserFte();
        const isOcrRes = node.kind === 'FAST_OCR';
        const isKmRes = id === 'out_km_interview' || id === 'out_km2g' || node.kind === 'KM_EVALUATION' || S.history.includes('km_benefit');
        const isMentorRes = !isOcrRes && !isKmRes && _hasMentor(S);
        const isExclMentorRes = !isOcrRes && !isKmRes && _isMentorExcl(S);
        const stuBenRes = isMentorRes ? _mentorStudentBen(S) : null;
        const workEditNode = isOcrRes ? 'ocr' : (S.history.includes('km_benefit') ? 'km_benefit' : 'wwwww');
        const pendingList = [];
        if (!S.form.name || !S.form.name.trim()) pendingList.push('提案窗口姓名');
        const hasCrossTester = Boolean((S.form.useTesterName || '').trim()) ||
          ((S.form.useUnits || []).length > 0 && (S.form.useUnits || []).every(u => Boolean((u.testerName || '').trim())));
        if (S.form.useSameUnit === 'no' && !hasCrossTester) pendingList.push('跨單位驗測窗口');
        if (workEditNode === 'wwwww') {
          if (!S.form.hasSys || S.form.hasSys.includes('不確定')) pendingList.push('系統串接');
          if (!S.form.hasPII || S.form.hasPII.includes('不確定')) pendingList.push('機敏資料(含個資)');
          if (S.form.hasBudget && S.form.hasBudget.includes('不確定')) pendingList.push('專案預算');
        }
        const workDesc = isOcrRes
          ? (S.ocr.isExpansion === '是'
              ? (S.ocr.expansionMode === 'cross_unit'
                  ? `OCR 跨單位共用擴充(原單位：${S.ocr.sourceOwnerUnit || '未填'}｜原案：${S.ocr.previousCaseNo || '未填'})`
                  : `OCR 舊案擴充(${S.ocr.previousCaseNo || '未填前案號'})`)
              : `辨識 ${(S.ocr.docs || []).filter(x => x.name).map(x => x.name).join('、') || '待補充文件'}`)
          : (S.history.includes('km_benefit')
            ? `知識檢索：${(S.kmDocuments || []).filter(x => x.name).map(x => x.name).join('、') || '待補充文件'}`
            : (isExclMentorRes
                ? `AI Mentor 對練課程：${(S.mentor?.courseTopic || '').trim() || '待補充課程主題'}${S.mentor?.courseCount ? `（${S.mentor.courseCount} 堂）` : ''}`
                : (formatWorkflowSummaryText(S.workflowSteps || [], S.workflowEntryBranch) || S.form.flow || '一般 AI 專案需求')));
        const oCost = Number(S.form.outsourceUnitCost) || 0;
        const oCases = Number(S.form.outsourceMonthlyCases) || 0;
        const oYearly = (oCost > 0 && oCases > 0) ? Math.round(oCost * oCases * 12) : 0;
        const effUnitCostRaw = isOcrRes ? (S.ocr?.ocrAnnualFteCost ?? S.form.annualFteCost) : S.form.annualFteCost;
        const effUnitCost = Number(effUnitCostRaw);
        const validUnitCost = Number.isFinite(effUnitCost) && effUnitCost > 0;
        const fmtWan = (amt) => {
          const n = Math.round(Number(amt) || 0);
          if (n >= 10000) {
            const wan = n / 10000;
            return `$${fmtN(wan, Math.abs(wan - Math.round(wan)) < 0.05 ? 0 : 1)} 萬元`;
          }
          return `$${n.toLocaleString('en-US')} 元`;
        };
        const benParts = [];
        if (isOcrRes && S.ocr.isExpansion === '是') {
          benParts.push(ocrExpansionFteText());
        } else if (isMentorRes && (totC.validRows || stuBenRes?.isValid)) {
          const instFte = totC.validRows ? totC.totalFte : 0;
          const stuFte = stuBenRes?.isValid ? stuBenRes.fte : 0;
          benParts.push(`合計 ${fmtN(instFte + stuFte, 2)} FTE（面向一講師節省 ${fmtN(instFte, 2)} FTE ＋ 面向二學員訓練提升 ${fmtN(stuFte, 2)} FTE）`);
          if (oYearly > 0) benParts.push(`委外年省約 $${oYearly.toLocaleString('en-US')} 元`);
        } else {
          if (totC.validRows) benParts.push(`每月省約 ${fmtN(totC.totalMonthly)} 小時(年約 ${fmtN(totC.totalYearly, 0)} 小時，約 ${fmtN(totC.totalFte, 2)} FTE)`);
          if (oYearly > 0) benParts.push(`委外年省約 $${oYearly.toLocaleString('en-US')} 元`);
          if (!benParts.length && S.form.benefit) benParts.push(`質化效益：${S.form.benefit.slice(0, 48)}${S.form.benefit.length > 48 ? '…' : ''}`);
        }
        const benSummary = benParts.length ? benParts.join('；') : '尚未估算時間數據';
        confirmRowsHtml = `<div class="v3-confirm-rows">
            <div class="v3-confirm-row">
              <span class="v3-confirm-k">專案名稱與窗口</span>
              <span class="v3-confirm-v">${esc(S.form.projectName || '未命名專案')}(${esc(S.form.name || '未填窗口')} ${esc(S.form.ext || '')})</span>
              <button type="button" class="btn-link" data-act="v3-jump-edit" data-target="start">修改</button>
            </div>
            <div class="v3-confirm-row">
              <span class="v3-confirm-k">想改善的工作</span>
              <span class="v3-confirm-v">${esc(workDesc)}</span>
              <button type="button" class="btn-link" data-act="v3-jump-edit" data-target="${workEditNode}">修改</button>
            </div>
            <div class="v3-confirm-row">
              <span class="v3-confirm-k">預估效益</span>
              <span class="v3-confirm-v">${esc(benSummary)}</span>
              <button type="button" class="btn-link" data-act="v3-jump-edit" data-target="${workEditNode}">修改</button>
            </div>
            ${pendingList.length ? `<div class="v3-confirm-row is-pending">
              <span class="v3-confirm-k">簡報將標示待確認</span>
              <span class="v3-confirm-v">${pendingList.map(x => `<span class="v3-pending-pill">${esc(x)}(待補)</span>`).join(' ')}</span>
              <button type="button" class="btn-link" data-act="v3-jump-edit" data-target="${pendingList.some(x => x.includes('窗口')) ? 'start' : workEditNode}">補充</button>
            </div>` : ''}
          </div>`;

        // 建議 5：原地升級 .v5-slide-preview-card 為「主管 3 秒摘要卡」（效益金額＋預估費用＋系統/機敏資料燈號）
        const unitLabel = [S.form.division, S.form.dept, S.form.section].filter(Boolean).join('／') || '未填提案單位';
        const targetUsersLabel = S.form.allBankStaff
          ? '全行人員'
          : (S.form.useSameUnit === 'all'
            ? '全行使用'
            : (S.form.useSameUnit === 'no'
              ? ((S.form.useUnits || []).map(u => [u.division, u.dept].filter(Boolean).join(' ')).filter(Boolean).join('、') || [S.form.useDivision, S.form.useDept].filter(Boolean).join(' ') || '跨單位使用')
              : '提案單位自用'));
        let scopePreviewHtml = '';
        if (isOcrRes) {
          if (S.ocr.isExpansion === '是') {
            scopePreviewHtml = `<div class="v5-sp-line"><strong>擴充類型：</strong>${esc(S.ocr.expansionMode === 'cross_unit' ? '跨單位共用擴充' : '既有案件擴充')}</div>
              <div class="v5-sp-line"><strong>前案編號：</strong>${esc(S.ocr.previousCaseNo || '待補')}</div>`;
          } else {
            const allNamedDocs = (S.ocr.docs || []).filter(x => (x.name || '').trim());
            const validDocs = allNamedDocs.filter(docPass);
            const excludedCount = allNamedDocs.length - validDocs.length;
            const topDocs = validDocs.slice(0, 4);
            scopePreviewHtml = topDocs.length
              ? `<ul class="v5-sp-list">${topDocs.map((doc, di) => `<li><span>${di + 1}. ${esc(doc.name)}</span>${doc.volume ? `<small>${esc(doc.volume)}件/月</small>` : ''}</li>`).join('')}${validDocs.length > 4 ? `<li class="v5-sp-more">…等共 ${validDocs.length} 種合格文件</li>` : ''}${excludedCount > 0 ? `<li class="v5-sp-more">(另有 ${excludedCount} 種未通過快篩，未列入送案)</li>` : ''}</ul>`
              : '<div class="v5-sp-empty">待補充合格辨識文件</div>';
          }
        } else if (S.history.includes('km_benefit')) {
          const validKm = (S.kmDocuments || []).filter(x => (x.name || '').trim());
          const topKm = validKm.slice(0, 4);
          scopePreviewHtml = topKm.length
            ? `<ul class="v5-sp-list">${topKm.map((doc, di) => `<li><span>${di + 1}. ${esc(doc.name)}</span>${doc.location ? `<small>${esc(doc.location)}</small>` : ''}</li>`).join('')}${validKm.length > 4 ? `<li class="v5-sp-more">…等共 ${validKm.length} 份檢索文件</li>` : ''}</ul>`
            : '<div class="v5-sp-empty">待補充檢索文件</div>';
        } else if (isExclMentorRes) {
          const m = S.mentor || {};
          const stageRows = [
            { num: '①', name: '訓練目的', val: (m.stage1Goal || '').trim() },
            { num: '②', name: '課程素材準備', val: (m.stage2Materials || '').trim() },
            { num: '③', name: 'AI 學員對話訓練', val: (m.stage3Training || '').trim() },
            { num: '④', name: '訓練結果檢視與追蹤', val: (m.stage4Review || '').trim() }
          ];
          const matsTxt = _formatMentorMats(m);
          scopePreviewHtml = `<ul class="v5-sp-list">${stageRows.map(sr => `<li><span>${sr.num} ${sr.name}</span><small>${esc(sr.val ? (sr.val.length > 14 ? sr.val.slice(0, 14) + '…' : sr.val) : '待填')}</small></li>`).join('')}</ul>`
            + `<div class="v5-sp-line" style="margin-top:4px"><strong>課程：</strong>${esc(m.courseTopic || '待填')}（${esc(m.courseCount || '—')} 堂${matsTxt ? `｜${esc(matsTxt)}` : ''}）</div>`;
        } else {
          const validSt = (S.workflowSteps || []).filter(s => (s.name || '').trim());
          const topSt = validSt.slice(0, 4);
          scopePreviewHtml = topSt.length
            ? `<ul class="v5-sp-list">${topSt.map((st, si) => {
                const tag = st.stage === 'asis_only' ? '<em class="is-omit">省略</em>' : (st.isAiAssisted ? '<em class="is-ai">AI 協助</em>' : '<em class="is-keep">現況</em>');
                return `<li><span>2.${si + 1} ${esc(st.name)}</span>${tag}</li>`;
              }).join('')}${validSt.length > 4 ? `<li class="v5-sp-more">…等共 ${validSt.length} 個主線步驟</li>` : ''}</ul>`
            : `<div class="v5-sp-empty">${esc(workDesc)}</div>`;
          if (isMentorRes && (S.mentor?.courseTopic || S.mentor?.courseCount)) {
            scopePreviewHtml += `<div class="v5-sp-line" style="margin-top:4px"><strong>對練課程：</strong>${esc(S.mentor?.courseTopic || '待填')}（${esc(S.mentor?.courseCount || '—')} 堂）</div>`;
          }
        }

        // 1. 預估年省效益（FTE ＋ 時數 ＋ 換算年省金額）
        let execBenVal = '質化改善';
        let execBenSub = (S.form.benefit || '').trim()
          ? `${S.form.benefit.trim().slice(0, 44)}${S.form.benefit.trim().length > 44 ? '…' : ''}`
          : '尚無量化時間數據';
        if (isOcrRes && S.ocr.isExpansion === '是') {
          if (S.ocr.hasNewFte === '否') {
            execBenVal = '沿用既有效益';
            execBenSub = ocrExpansionFteText();
          } else if (totC.validRows) {
            const yrAmt = (validUnitCost && totC.totalFte > 0) ? Math.round(totC.totalFte * effUnitCost) : 0;
            execBenVal = `${fmtN(totC.totalFte, 2)} FTE${yrAmt > 0 ? `｜年約 ${fmtWan(yrAmt)}` : ''}`;
            execBenSub = ocrExpansionFteText();
          } else {
            execBenVal = 'OCR 擴充效益';
            execBenSub = ocrExpansionFteText();
          }
        } else if (isMentorRes && (totC.validRows || stuBenRes?.isValid)) {
          const instFte = totC.validRows ? totC.totalFte : 0;
          const stuFte = stuBenRes?.isValid ? stuBenRes.fte : 0;
          const combinedFte = instFte + stuFte;
          const yrAmt = (validUnitCost && combinedFte > 0) ? Math.round(combinedFte * effUnitCost) : 0;
          const totalYrAmt = yrAmt + oYearly;
          execBenVal = `${fmtN(combinedFte, 2)} FTE${totalYrAmt > 0 ? `｜年約 ${fmtWan(totalYrAmt)}` : ''}`;
          const subBits = [`講師 ${fmtN(instFte, 2)} FTE ＋ 學員 ${fmtN(stuFte, 2)} FTE`];
          if (yrAmt > 0 && oYearly > 0) subBits.push(`人力 ${fmtWan(yrAmt)}＋委外 ${fmtWan(oYearly)}`);
          else if (oYearly > 0) subBits.push(`委外年省 ${fmtWan(oYearly)}`);
          execBenSub = subBits.join('；');
        } else if (totC.validRows) {
          const yrAmt = (validUnitCost && totC.totalFte > 0) ? Math.round(totC.totalFte * effUnitCost) : 0;
          const totalYrAmt = yrAmt + oYearly;
          execBenVal = `${fmtN(totC.totalFte, 2)} FTE${totalYrAmt > 0 ? `｜年約 ${fmtWan(totalYrAmt)}` : ''}`;
          const subBits = [`月省 ${fmtN(totC.totalMonthly)} 時(年約 ${fmtN(totC.totalYearly, 0)} 時)`];
          if (yrAmt > 0 && oYearly > 0) subBits.push(`人力 ${fmtWan(yrAmt)}＋委外 ${fmtWan(oYearly)}`);
          else if (oYearly > 0) subBits.push(`委外年省 ${fmtWan(oYearly)}`);
          execBenSub = subBits.join('；');
        } else if (oYearly > 0) {
          execBenVal = `年約 ${fmtWan(oYearly)}`;
          execBenSub = '預估委外費用年節省';
        }

        // 2. 預估費用／成本（OCR 辨識參考費／API 串接費／外廠預算）
        let execCostVal = '待評估';
        let execCostSub = '';
        if (isOcrRes) {
          const ocrCostInfo = totalOcrCost();
          const apiPeriodMap = { once: '一次性', monthly: '每月', yearly: '每年', pending: '週期待確認' };
          const hasApiAmt = S.ocr?.apiCostStatus === 'amount' && String(S.ocr?.apiCostAmount ?? '').trim() !== '' && Number.isFinite(Number(S.ocr.apiCostAmount)) && Number(S.ocr.apiCostAmount) >= 0;
          const apiShort = hasApiAmt
            ? `API 串接 ${fmtWan(Number(S.ocr.apiCostAmount))}(${apiPeriodMap[S.ocr.apiCostPeriod || 'once'] || '待確認'})`
            : 'API 串接費待評估';
          if (ocrCostInfo.hasData) {
            execCostVal = `辨識年約 ${fmtWan(ocrCostInfo.yearly)}`;
            execCostSub = `月估 $${fmtN(Math.round(ocrCostInfo.monthly), 0)} 元${ocrCostInfo.isPartial ? `(${ocrCostInfo.pricedCount}/${ocrCostInfo.qualifiedCount} 種)` : ''}｜${apiShort}`;
          } else if (hasApiAmt && Number(S.ocr.apiCostAmount) > 0) {
            execCostVal = `API ${fmtWan(Number(S.ocr.apiCostAmount))}`;
            execCostSub = `${S.ocr.isExpansion === '是' && ocrCostInfo.qualifiedCount === 0 ? '無新增文件辨識費' : '辨識費待驗測評估'}｜${apiPeriodMap[S.ocr.apiCostPeriod || 'once'] || '待確認'}`;
          } else {
            execCostVal = '待驗測評估';
            execCostSub = `${S.ocr.isExpansion === '是' && ocrCostInfo.qualifiedCount === 0 ? '沿用既有文件無新增辨識費' : '未填頁數／單價'}｜${apiShort}`;
          }
        } else {
          const extSysCost = totalExternalSystemCost();
          const hasPendingSysDev = _isSysNeeded(S.form.hasSys) && (S.systems || []).some(r => r?.devType === '尚待確認');
          const hasBudget = String(S.form.hasBudget || '').trim();
          const budgetInfo = String(S.form.budgetInfo || '').trim();
          if (extSysCost > 0) {
            execCostVal = `外廠 ${fmtWan(extSysCost)}`;
            execCostSub = hasBudget
              ? `預算：${hasBudget}${hasBudget === '有預算' && budgetInfo ? `(${budgetInfo.slice(0, 22)}${budgetInfo.length > 22 ? '…' : ''})` : ''}`
              : '外部廠商系統開發預估費用';
          } else if (hasBudget === '有預算') {
            execCostVal = '已編列預算';
            execCostSub = budgetInfo ? `${budgetInfo.slice(0, 38)}${budgetInfo.length > 38 ? '…' : ''}` : '詳見下方預算資訊';
          } else if (hasBudget === '無預算') {
            execCostVal = '無額外外廠預算';
            execCostSub = hasPendingSysDev ? '系統開發方式尚待確認（外廠費暫計 $0）' : '以行內資源／智金處評估為主';
          } else {
            execCostVal = hasPendingSysDev ? '尚待確認' : '待評估';
            execCostSub = isKmRes
              ? '視 KM2.0 介面建置與權限需求評估'
              : (hasPendingSysDev ? '系統開發方式尚待確認（外廠開發費暫計 $0）' : '未填外廠開發費或專案預算');
          }
        }

        // 3. 系統串接與機敏資料風險燈號
        const ocrQualifiedDocs = isOcrRes
          ? (S.ocr.isExpansion === '是'
            ? [...(S.ocr.newDocuments || []).filter(docPass), ...(S.ocr.previousDocuments || [])]
            : (S.ocr.docs || []).filter(docPass))
          : [];
        let sysLamp = { text: '系統串接：待確認', cls: '' };
        if (isOcrRes) {
          const hasOcrSys = ocrQualifiedDocs.some(doc =>
            String(doc.sourceA || doc.inputSystem || '').trim() ||
            String(doc.storageB2 || '').trim() ||
            String(doc.storageD || doc.outputSystem || '').trim()
          );
          sysLamp = hasOcrSys ? { text: '系統串接：有', cls: 'is-warn' } : { text: '系統串接：無／未填', cls: 'is-ok' };
        } else if (isKmRes) {
          const kmIf = String(S.form.kmInterface || '').trim();
          if (kmIf && kmIf !== '行內知識檢索引擎' && kmIf !== '尚未決定') sysLamp = { text: '系統串接：有', cls: 'is-warn' };
          else if (kmIf === '行內知識檢索引擎') sysLamp = { text: '系統串接：無', cls: 'is-ok' };
        } else {
          const hs = String(S.form.hasSys || '').trim();
          const hasPendingSysDev = _isSysNeeded(hs) && (S.systems || []).some(r => r?.devType === '尚待確認');
          if (_isSysNeeded(hs)) sysLamp = { text: hasPendingSysDev ? '系統串接：有(含尚待確認)' : '系統串接：有', cls: 'is-warn' };
          else if (_isSysNone(hs)) sysLamp = { text: '系統串接：無', cls: 'is-ok' };
        }

        let piiLamp = { text: '機敏資料(含個資)：待確認', cls: '' };
        if (isOcrRes) {
          let hasMaskPii = false;
          let hasUnmaskPii = false;
          let hasExplicitNo = false;
          let hasBlankPii = false;
          ocrQualifiedDocs.forEach(doc => {
            (doc.targetFields || []).forEach(f => {
              if (f.hasPii === '有') hasMaskPii = true;
              else if (f.hasPii === '有_不需遮蔽') hasUnmaskPii = true;
              else if (f.hasPii === '無') hasExplicitNo = true;
              else if (String(f.name || '').trim()) hasBlankPii = true;
            });
          });
          if (hasMaskPii) piiLamp = { text: '機敏資料(含個資)：有(需遮蔽)', cls: 'is-danger' };
          else if (hasUnmaskPii || _isPiiYes(S.form.hasPII)) piiLamp = { text: '機敏資料(含個資)：有', cls: 'is-warn' };
          else if (!hasBlankPii && (hasExplicitNo || _isPiiNo(S.form.hasPII))) piiLamp = { text: '機敏資料(含個資)：無', cls: 'is-ok' };
        } else if (isKmRes) {
          const hp = String(S.form.hasPII || '').trim();
          if (_isPiiYes(hp)) piiLamp = { text: '機敏資料(含個資)：有', cls: 'is-danger' };
          else if (_isPiiNo(hp)) piiLamp = { text: '機敏資料(含個資)：無', cls: 'is-ok' };
          else if (id === 'out_km_interview') piiLamp = { text: '機敏資料(含個資)：有(含內部資料)', cls: 'is-warn' };
          else if (id === 'out_km2g') piiLamp = { text: '機敏資料(含個資)：無', cls: 'is-ok' };
        } else {
          const hp = String(S.form.hasPII || '').trim();
          if (_isPiiYes(hp)) piiLamp = { text: '機敏資料(含個資)：有', cls: 'is-danger' };
          else if (_isPiiNo(hp)) piiLamp = { text: '機敏資料(含個資)：無', cls: 'is-ok' };
        }

        const userScaleText = isOcrRes && S.ocr.isExpansion === '是' && S.ocr.hasNewFte === '否'
          ? '本次無新增評估人員'
          : (S.form.allBankStaff ? '全行人員' : (totC.totalCount ? `${totC.totalCount} 位使用者` : '未載明人數'));
        const uiChannelVal = isKmRes ? (S.form.kmInterface || '') : String(S.form.channel || '').trim();
        const qualNoteText = (S.form.benefit || '').trim()
          ? `${S.form.benefit.trim().slice(0, 44)}${S.form.benefit.trim().length > 44 ? '…' : ''}`
          : '';

        return `
          <section class="v5-slide-preview-card" aria-label="主管 3 秒決策摘要卡">
            <div class="v5-slide-preview-head">
              <div class="v5-slide-preview-title">
                <span class="v5-sp-badge">主管 3 秒摘要</span>
                <strong>${esc(S.form.projectName || '未命名專案')}</strong>
                ${d.route ? `<span class="v5-sp-route">${esc(d.route)}</span>` : ''}
              </div>
              <div class="v5-slide-preview-links">
                <button type="button" class="btn-link" data-act="v3-jump-edit" data-target="start">修改封面</button>
                <span class="v5-stat-sep">｜</span>
                <button type="button" class="btn-link" data-act="v3-jump-edit" data-target="${workEditNode}">修改需求</button>
              </div>
            </div>
            <div class="v5-exec-kpi-strip" aria-label="主管決策核心指標">
              <div class="v5-exec-kpi-item">
                <div class="v5-exec-kpi-label">預估年省效益</div>
                <div class="v5-exec-kpi-val">${esc(execBenVal)}</div>
                <div class="v5-exec-kpi-sub">${esc(execBenSub)}</div>
              </div>
              <div class="v5-exec-kpi-item">
                <div class="v5-exec-kpi-label">預估費用／成本</div>
                <div class="v5-exec-kpi-val">${esc(execCostVal)}</div>
                <div class="v5-exec-kpi-sub">${esc(execCostSub)}</div>
              </div>
              <div class="v5-exec-kpi-item">
                <div class="v5-exec-kpi-label">系統串接與機敏資料風險</div>
                <div class="v5-risk-pills">
                  <span class="v5-risk-pill ${sysLamp.cls}">${esc(sysLamp.text)}</span>
                  <span class="v5-risk-pill ${piiLamp.cls}">${esc(piiLamp.text)}</span>
                </div>
                <div class="v5-exec-kpi-sub">${pendingList.length ? `待確認：${esc(pendingList.join('、'))}` : '關鍵風險與串接資訊已填妥'}</div>
              </div>
            </div>
            <div class="v5-slide-preview-grid">
              <div class="v5-sp-col">
                <div class="v5-sp-col-label">提案背景與對象</div>
                <div class="v5-sp-line"><strong>單位：</strong>${esc(unitLabel)}</div>
                <div class="v5-sp-line"><strong>窗口：</strong>${esc(S.form.name || '未填')}${S.form.ext ? `(${esc(S.form.ext)})` : ''}</div>
                <div class="v5-sp-line"><strong>對象：</strong>${esc(targetUsersLabel)}</div>
                ${(S.form.projectGoal || '').trim() ? `<div class="v5-sp-line v5-sp-goal"><strong>目標：</strong>${esc(S.form.projectGoal.trim())}</div>` : ''}
              </div>
              <div class="v5-sp-col">
                <div class="v5-sp-col-label">${isOcrRes ? 'OCR 辨識範圍' : (S.history.includes('km_benefit') ? '知識檢索範圍' : (isExclMentorRes ? 'AI Mentor 4 階段與課程' : '核心流程與 AI 介入'))}</div>
                ${scopePreviewHtml}
              </div>
              <div class="v5-sp-col is-kpi">
                <div class="v5-sp-col-label">使用規模與補充</div>
                <div class="v5-sp-line"><strong>規模：</strong>${esc(userScaleText)}</div>
                ${uiChannelVal ? `<div class="v5-sp-line"><strong>使用者操作介面：</strong>${esc(uiChannelVal)}</div>` : ''}
                ${qualNoteText ? `<div class="v5-sp-line v5-sp-goal"><strong>質化：</strong>${esc(qualNoteText)}</div>` : `<div class="v5-sp-empty">${pendingList.length ? `簡報將標示 ${pendingList.length} 項待確認` : '可直接下載簡報與主管確認'}</div>`}
              </div>
            </div>
          </section>`;
      })()}

      <!-- 第 2 層｜兩步送案動線(Step 1 下載提案檔 → Step 2 開啟 Outlook 寄送) -->
      ${twoStepActionBarHtml}

      <!-- 第 3 層｜次要資訊全部折疊 -->
      <div class="result-flow">
        ${stepsCardHtml}
        <div class="v5-result-accordions" id="v5ResultAccordions">
          <details class="result-record result-filled">
            <summary>${isDirectReferral ? '剛剛填寫的評估紀錄(點擊展開查閱)' : '您填寫的內容核對(點擊展開，需調整可點「修改」)'}</summary>
            <div class="result-record-body">
              ${confirmRowsHtml}
              ${ocrDetailHtml}
              ${contacts.length ? `<h4 class="result-record-subtitle">提案單位與窗口</h4><dl class="kv">${contacts.map(r => `<dt>${esc(r[0])}</dt><dd>${esc(r[1])}</dd>`).join('')}</dl>` : ''}
              ${isDirectReferral ? '' : '<h4 class="result-record-subtitle">評估紀錄</h4>'}
              <table class="trail">
                <thead><tr><th>評估問題</th><th>我送出的回答</th></tr></thead>
                <tbody>${tr.map(t => `<tr><td>${esc(t.q)}</td><td>${nl2br(t.a)}</td></tr>`).join('')}</tbody>
              </table>
              ${node.kind === 'FULL_PROPOSAL' && d.w ? `<h4 class="result-record-subtitle">人事時地物彙整</h4>${wTableHtml()}` : ''}
              ${otherRows.length ? `<h4 class="result-record-subtitle">系統、機敏資料與預算</h4><dl class="kv">${otherRows.map(r => `<dt>${esc(r[0])}</dt><dd>${esc(r[1])}</dd>`).join('')}</dl>` : ''}
            </div>
          </details>
          ${flowDetails}
        </div>
      </div>

      <div class="nav result-nav">
        ${id === 'out_unclear' && d.w ? '<span></span>' : '<button class="btn btn-ghost" data-act="back" type="button">← 返回修改</button>'}
        <button class="btn btn-secondary" data-act="new-proposal" type="button" title="保留本案草稿於草稿匣，直接開始填寫另一筆新提案">＋ 開始新提案</button>
      </div>
    </div>`;
  }

  function ocrTableHtml(e) {
    const pending = e.docs.filter(doc => !e.pass.includes(doc));
    const costInfo = totalOcrCost();
    const hasCost = costInfo.hasData;
    return `<div class="table-wrap"><table class="ocr-table"><thead><tr style="background:#f7f6f3"><th>順序</th><th>文件名稱</th><th>串接系統與儲存位置(A ➔ B1/B2 ➔ C ➔ D)</th><th>每月件數</th><th>每份辨識參考成本</th><th>預計辨識秒數</th><th>擷取欄位字體</th><th>文件清晰</th><th>複雜度</th><th>初篩判定</th></tr></thead><tbody>
      ${e.pass.map(x => {
        const u = ocrDocUnitCost(x);
        const secTxt = String(x.expectedSeconds ?? '').trim() !== '' && Number.isFinite(Number(x.expectedSeconds))
          ? `${fmtN(Number(x.expectedSeconds), 1)} 秒／份`
          : '—';
        return `<tr><td>${S.ocr.docs.indexOf(x) + 1}</td><td>${esc(x.name)}</td><td style="font-size:12px;line-height:1.45">${esc(ocrDocSystemSummary(x))}</td><td>${esc(x.volume)} 件/月</td><td>${u > 0 ? `$${fmtN(u, 0)} 元／份(月估 $${fmtN(Math.round(u * Number(x.volume)), 0)} 元)` : '待驗測評估(未填頁數／單價)'}</td><td>${esc(secTxt)}</td><td>${esc(x.printed)}</td><td>${esc(x.clear)}</td><td>${esc(x.complexity)}</td><td>✓ 符合適用</td></tr>`;
      }).join('')}
      </tbody></table></div>
      <div class="notice info" style="margin-top:8px;font-size:12.5px"><b>辨識成本涵蓋範圍說明：</b>${esc(ocrCostCoverageText(costInfo))}｜系統 API 串接費用：${esc(ocrApiCostSummaryText())}</div>
      ${pending.length ? `<div class="notice warn" role="alert"><b>未列入本次 OCR 快速申請表與成本試算之項目(共 ${pending.length} 種)：</b><ul>${pending.map(x => `<li>第 ${S.ocr.docs.indexOf(x) + 1} 項「${esc(x.name)}」：${x.isOcr === '否' ? '非文件辨識，請另案提案(未計入本次成本)' : '未符合快速驗測條件，請改善文件品質或另案提案(未計入本次成本)'}</li>`).join('')}</ul></div>` : ''}`;
  }

  function ocrExpansionSummaryHtml() {
    const isCross = S.ocr.expansionMode === 'cross_unit';
    const costInfo = totalOcrCost();
    const excludedNew = (S.ocr.newDocuments || []).filter(d => (String(d.name || '').trim() || d.isOcr) && !docPass(d));
    return `<dl class="kv ocr-expansion-summary">
      <dt>擴充情境類型</dt><dd>${isCross ? '跨單位共用既有文件擴充' : '本單位既有案件擴充'}</dd>
      ${isCross ? `<dt>原上線單位名稱</dt><dd>${esc(S.ocr.sourceOwnerUnit || '未填')}</dd>` : ''}
      <dt>${isCross ? '原上線案件編號或名稱' : '案件編號或名稱'}</dt><dd>${esc(S.ocr.previousCaseNo)}</dd>
      <dt>${isCross ? '欲共用之已上線文件' : '前次辨識文件'}</dt><dd>${esc(expansionDocsText(S.ocr.previousDocuments, 'previous'))}</dd>
      <dt>本次新增文件</dt><dd>${esc(expansionDocsText(S.ocr.newDocuments, 'new') || '無')}</dd>
      <dt>新增文件成本與串接費</dt><dd>${esc(ocrCostCoverageText(costInfo))}｜API 串接費用：${esc(ocrApiCostSummaryText())}</dd>
      <dt>FTE 效益</dt><dd>${esc(ocrExpansionFteText())}</dd>
    </dl>${excludedNew.length ? `<div class="notice warn" style="margin-top:8px" role="alert"><b>未列入本次擴充申請表之新增文件(共 ${excludedNew.length} 種)：</b><ul>${excludedNew.map(x => `<li>「${esc(x.name || '未命名')}」：${x.isOcr === '否' ? '非文件辨識(已排除於本次擴充申請表與成本試算外)' : '未符合成熟 OCR 快篩標準(已排除於本次擴充申請表與成本試算外)'}</li>`).join('')}</ul></div>` : ''}`;
  }

  function wTableHtml() {
    const isExclMentor = _isMentorExcl(S);
    const isMentor = _hasMentor(S);
    const m = S.mentor || {};
    const courseText = isMentor
      ? `主題：${m.courseTopic || '未填'}｜堂數：${m.courseCount || '—'} 堂｜教材：${_formatMentorMats(m) || '未填'}`
      : '';
    return `<table class="trail"><tbody>${N.wwwww.sections.map(sec => {
      if (sec.key === 'who') {
        const uText = S.form.allBankStaff
          ? '全行人員（全行各單位同仁皆適用，免逐一填寫角色明細）'
          : S.users.map(u => {
              const t = String(u.task || '').trim();
              return `${u.unit ? `${esc(u.unit)}／` : ''}${esc(u.role)} (${esc(u.count)}人)${t ? `: ${esc(t)}` : ''}`;
            }).join('<br>');
        return `<tr><td style="width:72px;font-weight:700;background:#f7f6f3;color:var(--ink)">${esc(sec.label)}｜${esc(sec.title)}</td>
          <td style="width:28%;background:#faf9f6">使用者與工作職掌</td><td>${uText || '(未載明)'}</td></tr>`;
      }
      if (sec.key === 'what' && isExclMentor) {
        const mentorRows = [
          ['① 訓練目的', m.stage1Goal || ''],
          ['② 課程素材與準備', m.stage2Materials || ''],
          ['③ AI 學員對話訓練', m.stage3Training || ''],
          ['④ 訓練結果檢視與追蹤', m.stage4Review || ''],
          ['期望上線課程資料', courseText]
        ];
        return mentorRows.map(([lbl, val], j) => `<tr>
          ${j === 0 ? `<td rowspan="${mentorRows.length}" style="width:72px;font-weight:700;background:#f7f6f3;color:var(--ink)">${esc(sec.label)}｜AI Mentor 專屬架構</td>` : ''}
          <td style="width:28%;background:#faf9f6">${esc(lbl)}</td><td>${nl2br(val)}</td></tr>`).join('');
      }
      if (sec.key === 'when') {
        return `<tr><td style="width:72px;font-weight:700;background:#f7f6f3;color:var(--ink)">${esc(sec.label)}｜${esc(sec.title)}</td>
          <td style="width:28%;background:#faf9f6">發生情境與頻率</td><td>${nl2br(situationsSummaryText())}</td></tr>`;
      }
      if (sec.key === 'where') {
        return `<tr><td rowspan="2" style="width:72px;font-weight:700;background:#f7f6f3;color:var(--ink)">${esc(sec.label)}｜${esc(sec.title)}</td>
          <td style="width:28%;background:#faf9f6">使用者操作介面（選填）</td><td>${nl2br(S.form.channel || '')}</td></tr>
          <tr><td style="width:28%;background:#faf9f6">資料源清單</td><td>${esc(dataSourcesSummaryText() || '(未載明)')}</td></tr>`;
      }
      const fieldRows = sec.fields.map((f, j) => {
        const val = (f.key === 'output' && !(S.form.output || '').trim())
          ? (S.form.aiPoint || '')
          : (S.form[f.key] || '');
        const rSpan = (sec.key === 'what' && isMentor && !isExclMentor) ? sec.fields.length + 1 : sec.fields.length;
        return `<tr>
        ${j === 0 ? `<td rowspan="${rSpan}" style="width:72px;font-weight:700;background:#f7f6f3;color:var(--ink)">${esc(sec.label)}｜${esc(sec.title)}</td>` : ''}
        <td style="width:28%;background:#faf9f6">${esc(f.label)}</td><td>${nl2br(val)}</td></tr>`;
      }).join('');
      if (sec.key === 'what' && isMentor && !isExclMentor) {
        return fieldRows + `<tr><td style="width:28%;background:#faf9f6">期望上線課程資料</td><td>${esc(courseText)}</td></tr>`;
      }
      return fieldRows;
    }).join('')}</tbody></table>`;
  }

    return { trail, resultRows, viewOutcome, wTableHtml };
  };
})(window);
