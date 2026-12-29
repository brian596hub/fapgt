/* ==========================================================================
   FAPGT — PPTX 簡報產生核心模組（免建置純靜態，支援 file:// 直接開啟）
   涵蓋：OCR 3 大表單動態投影片、4 大型別橫式簡報引擎、動態列高自動分頁、圖片嵌入與下載
   ========================================================================== */
(function (global) {
  'use strict';
  global.FAPGT_MODS = global.FAPGT_MODS || {};
  global.FAPGT_MODS.createPptxExport = function (ctx) {
    const {
      F, N, xmlEscape, fmtN, blankOcrField, getImage, blobDataUrl,
      isBranchEnabled, computeWorkflowPainMap, flattenWorkflowSteps, current, derived,
      MAX_OCR_DOC_VOL, MAX_OCR_PAGES, MAX_FTE_UNIT_COST, MAX_API_COST, MAX_PRIOR_FTE,
      isStrictPositiveIntStr, isFiniteNonNeg, isFinitePositive,
      benefitCalc, benefitPptRowTexts, totalUserFte,
      ocrDocUnitCost, totalOcrCost, ocrCostCoverageText,
      totalExternalSystemCost, totalMonthlyCases, ocrApiCostSummaryText,
      fteImpactText, docPass, kmSourceLabel, kmDocumentsValid,
      systemSummaryText, piiSummaryText, ocrExpansionFteText, toast,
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
  /* ================= OCR 3大表單 PPTX 動態生成核心 ================= */
  function makePptCell(text, bold = false, sz = 1000, align = 'l', bgColor = null, gridSpan = null, textColor = '000000') {
    let tcPr = '<a:tcPr';
    if (gridSpan && gridSpan > 1) tcPr += ` gridSpan="${gridSpan}"`;
    tcPr += '>';
    if (bgColor) tcPr += `<a:solidFill><a:srgbClr val="${bgColor}"/></a:solidFill>`;
    tcPr += '</a:tcPr>';

    const bAttr = bold ? ' b="1"' : '';
    const algnAttr = align !== 'l' ? ` algn="${align}"` : '';
    const lines = String(text || '').split(/\r?\n/).filter(Boolean);
    const paras = lines.length ? lines.map(line => `
      <a:p>
        <a:pPr${algnAttr}/>
        <a:r>
          <a:rPr lang="zh-TW" altLang="en-US" sz="${sz}"${bAttr}>
            <a:solidFill><a:srgbClr val="${textColor}"/></a:solidFill>
            <a:latin typeface="微軟正黑體"/>
            <a:ea typeface="微軟正黑體"/>
          </a:rPr>
          <a:t>${xmlEscape(line)}</a:t>
        </a:r>
      </a:p>
    `).join('') : `<a:p><a:pPr${algnAttr}/><a:endParaRPr lang="zh-TW" altLang="en-US" sz="${sz}"/></a:p>`;

    return `<a:tc><a:txBody><a:bodyPr vert="horz" anchor="ctr"/><a:lstStyle/>${paras}</a:txBody>${tcPr}</a:tc>`;
  }

  function buildPptTableSlideXml(title, subtitle, cols, rows) {
    const colXml = cols.map(w => `<a:gridCol w="${w}"/>`).join('');
    const rowXml = rows.map(r => `<a:tr h="0">${r.join('')}</a:tr>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld>
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
<p:sp>
  <p:nvSpPr><p:cNvPr id="2" name="投影片標題"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="610000" y="250000"/><a:ext cx="10972000" cy="720000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr vert="horz" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    <a:p>
      <a:r><a:rPr lang="zh-TW" altLang="en-US" sz="2200" b="1"><a:solidFill><a:srgbClr val="083F75"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(title)}</a:t></a:r>
    </a:p>
    <a:p>
      <a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1050"><a:solidFill><a:srgbClr val="555555"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(subtitle)}</a:t></a:r>
    </a:p>
  </p:txBody>
</p:sp>
<p:graphicFrame>
  <p:nvGraphicFramePr><p:cNvPr id="3" name="表單表格"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
  <p:xfrm><a:off x="610000" y="1050000"/><a:ext cx="10972000" cy="5400000"/></p:xfrm>
  <a:graphic>
    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
      <a:tbl>
        <a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5940675A-B579-460E-94D1-54222C63F5DA}</a:tableStyleId></a:tblPr>
        <a:tblGrid>${colXml}</a:tblGrid>
        ${rowXml}
      </a:tbl>
    </a:graphicData>
  </a:graphic>
</p:graphicFrame>
</p:spTree>
</p:cSld>
<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
  }

  async function appendOcrSlides(zip, ocr, fm) {
    let presentation = await zip.file('ppt/presentation.xml').async('text');
    let presentationRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
    let contentTypes = await zip.file('[Content_Types].xml').async('text');

    let slideId = Math.max(...Array.from(presentation.matchAll(/<p:sldId id="(\d+)"/g), match => Number(match[1]))) + 1;
    let relationId = Math.max(...Array.from(presentationRels.matchAll(/Id="rId(\d+)"/g), match => Number(match[1]))) + 1;
    let slideNumber = Math.max(3, ...Array.from(presentationRels.matchAll(/Target="slides\/slide(\d+)\.xml"/g), match => Number(match[1]))) + 1;

    function addXmlSlide(slideXml, relsXml) {
      const relation = `rId${relationId++}`;
      zip.file(`ppt/slides/slide${slideNumber}.xml`, slideXml);
      zip.file(`ppt/slides/_rels/slide${slideNumber}.xml.rels`, relsXml || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout8.xml"/></Relationships>`);
      presentation = presentation.replace('</p:sldIdLst>', `<p:sldId id="${slideId++}" r:id="${relation}"/></p:sldIdLst>`);
      presentationRels = presentationRels.replace('</Relationships>', `<Relationship Id="${relation}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNumber}.xml"/></Relationships>`);
      contentTypes = contentTypes.replace('</Types>', `<Override PartName="/ppt/slides/slide${slideNumber}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
      slideNumber++;
    }

    const today = new Date();
    const dateStr = `${today.getFullYear()}／${String(today.getMonth() + 1).padStart(2, '0')}／${String(today.getDate()).padStart(2, '0')}`;
    const pName = String(fm.projectName || '').trim() || '未命名專案';
    const deptFull = [fm.division, fm.dept, fm.section].filter(Boolean).join(' ') || '未填寫需求單位';

    const isExp = ocr.isExpansion === '是';
    let allDocs = ocr.docs || [];
    let ocrDocs = allDocs.filter(d => d.isOcr === '是');
    let passDocs = ocrDocs.filter(docPass);
    let lowDocs = passDocs.filter(d => d.complexity === '低');
    let midDocs = passDocs.filter(d => d.complexity === '中');
    let highDocs = passDocs.filter(d => d.complexity === '高');

    let targetDocs = passDocs.length ? passDocs : allDocs;

    if (isExp) {
      const expNew = (ocr.newDocuments || []).filter(d => (d.name && d.name.trim()) || (d.targetFields && d.targetFields.some(f => f.name && f.name.trim())) || (d.layoutImages && d.layoutImages.length) || (d.fieldItems && d.fieldItems.some(f => f.name && f.name.trim())));
      const expPrev = (ocr.previousDocuments || []).filter(d => (d.name && d.name.trim()) && ((d.targetFields && d.targetFields.some(f => f.name && f.name.trim())) || (d.layoutImages && d.layoutImages.length) || (d.fieldItems && d.fieldItems.some(f => f.name && f.name.trim()))));
      targetDocs = expNew.concat(expPrev);
      if (!targetDocs.length) {
        targetDocs = (ocr.newDocuments || []).filter(d => d.name && d.name.trim());
        if (!targetDocs.length) targetDocs = (ocr.previousDocuments || []).filter(d => d.name && d.name.trim());
        if (!targetDocs.length) targetDocs = [{ name: '既有案件擴充文件', targetFields: [blankOcrField()], layoutImages: [] }];
      }
      allDocs = targetDocs;
      ocrDocs = targetDocs;
      passDocs = targetDocs;
      lowDocs = passDocs.filter(d => d.complexity === '低');
      midDocs = passDocs.filter(d => d.complexity !== '低' && d.complexity !== '高');
      highDocs = passDocs.filter(d => d.complexity === '高');
    }

    /* ----- Slide 4: 1、OCR自我檢核表 ----- */
    const cols1 = [1350000, 2000000, 3122000, 1600000, 1100000, 1800000];
    const h1 = [
      makePptCell("檢核項目", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("判斷標準", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("檢核項目說明", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("是否符合", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("適用文件數", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("備註說明", true, 1200, 'ctr', '083F75', null, 'FFFFFF')
    ];
    const r1_1 = [
      makePptCell("① 技術適用性", true, 1100),
      makePptCell("是否僅需辨識文件欄位", false, 1050),
      makePptCell("辨識需求以擷取文件中文字或欄位內容為主，不含生成或檢索", false, 1000),
      makePptCell(allDocs.length === ocrDocs.length ? "是" : "否，部分為文件辨識", false, 1100, 'ctr'),
      makePptCell(`${ocrDocs.length} 種`, false, 1100, 'ctr'),
      makePptCell(allDocs.length === ocrDocs.length ? "無須填寫" : `非辨識：${allDocs.filter(d => d.isOcr === '否').map(d => d.name).join('、')}`, false, 1000)
    ];
    const prevCount = (ocr.previousDocuments || []).length;
    const newCount = (ocr.newDocuments || []).length;

    const r1_2 = [
      makePptCell("② 文件類型", true, 1100),
      makePptCell("是否皆以印刷體為主", false, 1050),
      makePptCell("所有文件內容以印刷體為主；僅含少量手寫文字", false, 1000),
      makePptCell(isExp ? "待確認" : (passDocs.every(d => d.printed !== '否') ? "是" : "部分含手寫"), false, 1100, 'ctr'),
      makePptCell(`${passDocs.length} 種`, false, 1100, 'ctr'),
      makePptCell(isExp ? "擴充案件待送樣張確認印刷體比例" : "以印刷體為主", false, 1000)
    ];
    const r1_3 = [
      makePptCell("③ 文件品質", true, 1100),
      makePptCell("文件是否皆清晰且完整", false, 1050),
      makePptCell("文字與欄位清楚可辨 (解析度建議 ≥300dpi)", false, 1000),
      makePptCell(isExp ? "待確認" : (passDocs.every(d => d.clear !== '否') ? "是" : "部分模糊"), false, 1100, 'ctr'),
      makePptCell(`${passDocs.length} 種`, false, 1100, 'ctr'),
      makePptCell(isExp ? "擴充案件送驗測樣本時核對清晰度" : "清晰完整無反光遮蔽", false, 1000)
    ];
    const r1_4 = [
      makePptCell("④ 辨識文件數", true, 1100),
      makePptCell("依判斷標準確認適用文件", false, 1050),
      makePptCell("每一種文件依上述逐項確認皆符合標準", false, 1000),
      makePptCell(isExp ? `擴充案(前${prevCount}+新${newCount})` : (allDocs.length === passDocs.length ? "全部文件適用" : "部分文件適用"), false, 1100, 'ctr'),
      makePptCell(`${passDocs.length} 種`, false, 1100, 'ctr'),
      makePptCell(isExp ? `前案 ${prevCount} 種、本次新增 ${newCount} 種合併驗測` : (passDocs.map(d => d.name).join('、') || "無符合文件"), false, 1000)
    ];
    const r1_5 = [
      makePptCell("⑤ 文件複雜度", true, 1100),
      makePptCell("難度等級分布", false, 1050),
      makePptCell(isExp ? `擴充文件共 ${passDocs.length} 種` : `低難度：${lowDocs.length}種；中難度：${midDocs.length}種；高難度：${highDocs.length}種`, false, 1000),
      makePptCell(isExp ? "待確認" : "符合規範", false, 1100, 'ctr'),
      makePptCell(`${passDocs.length} 種`, false, 1100, 'ctr'),
      makePptCell(isExp ? "由技術團隊依新增文件樣本評估難度等級" : `低：${lowDocs.map(d => d.name).join('、') || '無'}；中：${midDocs.map(d => d.name).join('、') || '無'}；高：${highDocs.map(d => d.name).join('、') || '無'}`, false, 1000)
    ];
    const hasAnySamples = targetDocs.some(d => (d.layoutImages && d.layoutImages.length > 0));
    const allHaveSamples = targetDocs.length > 0 && targetDocs.every(d => (d.layoutImages && d.layoutImages.length > 0));
    const sampleCount = targetDocs.filter(d => (d.layoutImages && d.layoutImages.length > 0)).length;
    let s6Pass = "待確認";
    let s6Count = "待備妥";
    let s6Note = isExp
      ? "表單已產出；填表時至少需先備妥5份樣本寄交窗口，核准後備齊30份"
      : "表單已產出；填表時至少需先備妥5份樣本寄交窗口，核准後備齊30份";
    if (allHaveSamples) {
      s6Pass = "是";
      s6Count = "全備妥";
      s6Note = "需求說明表、檢核表、驗測表與示意圖已附（填表至少先備5份樣本，核准後備齊30份）";
    } else if (hasAnySamples) {
      s6Pass = "部分備妥";
      s6Count = `${sampleCount} 種已附`;
      s6Note = "表單已產出；填表時每種文件至少先備5份樣本寄交窗口，核准後備齊30份";
    }

    const r1_6 = [
      makePptCell("⑥ 送案資料", true, 1100),
      makePptCell("需求說明表與驗測表", false, 1050),
      makePptCell("填表至少先備妥5份樣本寄交窗口檢核；核准後備齊30份", false, 1000),
      makePptCell(s6Pass, false, 1100, 'ctr'),
      makePptCell(s6Count, false, 1100, 'ctr'),
      makePptCell(s6Note, false, 1000)
    ];
    const r1_7 = [
      makePptCell("需求單位 簽核處：[ 核章：                          日期：     年   月   日 ]", false, 1050, 'l', 'F8FAFC', 3),
      makePptCell("主責單位 簽核處：[ 智金處核章：                      日期：     年   月   日 ]", false, 1050, 'l', 'F8FAFC', 3)
    ];
    const expModeSub = isExp
      ? (ocr.expansionMode === 'cross_unit' ? `跨單位共用擴充（原單位：${ocr.sourceOwnerUnit || '未填'}）` : '本單位既有案件擴充')
      : '';
    const slide4Xml = buildPptTableSlideXml(
      "1、OCR自我檢核表",
      isExp
        ? `專案名稱：${pName} ｜ 需求單位：${deptFull} ｜ ${expModeSub} ｜ 提案日期：${dateStr} ｜ 擴充文件總計 ${passDocs.length} 種`
        : `專案名稱：${pName} ｜ 需求單位：${deptFull} ｜ 提案日期：${dateStr} ｜ 文件總計 ${allDocs.length} 種（${ocrDocs.length} 項文件辨識，${allDocs.length - ocrDocs.length} 項非文件辨識）`,
      cols1,
      [h1, r1_1, r1_2, r1_3, r1_4, r1_5, r1_6, r1_7]
    );
    addXmlSlide(slide4Xml);

    /* ----- Slide 5: 2-1、OCR驗測表 (支援分頁) ----- */
    const cols2 = [600000, 1600000, 1700000, 2272000, 1800000, 1600000, 1400000];
    const h2 = [
      makePptCell("序號", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("文件類型", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("檔名範例", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("擷取固定欄位名稱", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("正確答案範例", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("是否含機敏資料(含個資)／遮蔽需求", true, 1200, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("備註說明", true, 1200, 'ctr', '083F75', null, 'FFFFFF')
    ];
    let seq = 1;
    const allFieldRows = [];
    targetDocs.forEach(doc => {
      let validFields = (doc.targetFields || []).filter(f => f.name && f.name.trim());
      if (!validFields.length && Array.isArray(doc.fieldItems)) {
        validFields = doc.fieldItems
          .filter(f => f.name && f.name.trim() && f.change !== '刪除')
          .map(f => ({
            name: f.change === '修改' && f.newName ? f.newName : f.name,
            hasPii: '無',
            maskedContent: '',
            exampleAnswer: '',
            notes: f.change ? `（${f.change}）` : ''
          }));
      }
      if (validFields.length) {
        validFields.forEach(f => {
          const piiDisplay = f.hasPii === '有'
            ? `有機敏資料(含個資)（須遮蔽${f.maskedContent ? '：' + f.maskedContent : ''}）`
            : (f.hasPii === '有_不需遮蔽'
                ? '有機敏資料(含個資)（不需遮蔽）'
                : (f.hasPii === '無' ? '無機敏資料(含個資)' : '未選擇'));
          allFieldRows.push([
            makePptCell(String(seq++), false, 1050, 'ctr'),
            makePptCell(doc.name || '未命名文件', false, 1050),
            makePptCell(`${doc.name || '文件'}_樣本01.pdf`, false, 1000),
            makePptCell(f.name, true, 1050),
            makePptCell(f.exampleAnswer || f.sampleAnswer || '－', false, 1000),
            makePptCell(piiDisplay, false, 1050, 'l', null, null, f.hasPii === '有' ? 'B91C1C' : '000000'),
            makePptCell(f.notes || f.note || '－', false, 1000)
          ]);
        });
      } else {
        allFieldRows.push([
          makePptCell(String(seq++), false, 1050, 'ctr'),
          makePptCell(doc.name || '未命名文件', false, 1050),
          makePptCell(`${doc.name || '文件'}_樣本01.pdf`, false, 1000),
          makePptCell('固定欄位（請填寫）', false, 1050),
          makePptCell('標準答案範例', false, 1000),
          makePptCell('未選擇', false, 1000),
          makePptCell('填表先備5份樣本，核准後備齊30份', false, 1000)
        ]);
      }
    });

    const s5PageSize = 8;
    const totalS5Pages = Math.max(1, Math.ceil(allFieldRows.length / s5PageSize));
    for (let p = 0; p < totalS5Pages; p++) {
      const pageBatch = allFieldRows.slice(p * s5PageSize, (p + 1) * s5PageSize);
      const titleSuffix = totalS5Pages > 1 ? ` (第 ${p + 1} 頁，共 ${totalS5Pages} 頁)` : '';
      const slide5Xml = buildPptTableSlideXml(
        `2-1、OCR驗測表 (驗測所需欄位清單)${titleSuffix}`,
        `專案名稱：${pName} ｜ 需求單位：${deptFull} ｜ 送件前先備妥 5 份代表性樣本（派案後寄交負責窗口）；全案核准後補齊 30 份`,
        cols2,
        [h2, ...pageBatch]
      );
      addXmlSlide(slide5Xml);
    }

    /* ----- Slide 6+: 2-2、擷取欄位位置示意 ----- */
    for (const doc of targetDocs) {
      const docName = doc.name || '文件辨識';
      const rulesText = `請標註「${docName}」欲擷取欄位之座標位置與框選範圍；建議附上圖文標籤指示各欄位對應關係。`;
      const hasPii = (doc.targetFields || []).some(f => f.hasPii === '有');
      const hasUnmaskedPii = !hasPii && (doc.targetFields || []).some(f => f.hasPii === '有_不需遮蔽');
      const piiText = hasPii
        ? `⚠ 本文件涉及需遮蔽之機敏資料(含個資)，送驗樣本請務必先行遮蔽去識別化處理！`
        : (hasUnmaskedPii ? `本文件含機敏資料(含個資)但註記不需遮蔽，請依行內機敏資料與個資安全規範提供代表性樣本。` : `本文件無特殊遮蔽限制，請提供完整清晰之代表性樣本。`);
      const subtitle = `文件類型：${docName} ｜ 每月件數：${doc.volume || '－'} 件 ｜ 版面複雜度：${doc.complexity || '－'}難度`;

      const images = doc.layoutImages || [];
      if (images.length) {
        for (const img of images) {
          const blob = await getImage(img.id);
          if (!blob) continue;
          const extension = img.type === 'image/png' ? 'png' : 'jpeg';
          const mediaName = `ocr-layout-${img.id.replace(/[^a-zA-Z0-9-]/g, '')}.${extension}`;
          const box = { x: 610000, y: 1800000, w: 10972000, h: 4700000 };
          const ratio = Math.min(box.w / Math.max(1, img.width), box.h / Math.max(1, img.height));
          const imageWidth = Math.round(img.width * ratio);
          const imageHeight = Math.round(img.height * ratio);
          const imageX = box.x + Math.round((box.w - imageWidth) / 2);
          const imageY = box.y + Math.round((box.h - imageHeight) / 2);

          const layoutSlideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld><p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
<p:sp>
  <p:nvSpPr><p:cNvPr id="2" name="投影片標題"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="610000" y="250000"/><a:ext cx="10972000" cy="720000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr vert="horz" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="2200" b="1"><a:solidFill><a:srgbClr val="083F75"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(`2-2、擷取欄位位置示意 — ${docName}`)}</a:t></a:r></a:p>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1050"><a:solidFill><a:srgbClr val="555555"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(subtitle)}</a:t></a:r></a:p>
  </p:txBody>
</p:sp>
<p:sp>
  <p:nvSpPr><p:cNvPr id="3" name="規則指引"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="610000" y="1050000"/><a:ext cx="10972000" cy="650000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F0F4F8"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr vert="horz" lIns="100000" tIns="80000" rIns="100000" bIns="80000" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1000" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>• 欄位規則說明：${xmlEscape(rulesText)}</a:t></a:r></a:p>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1000"><a:solidFill><a:srgbClr val="${hasPii ? 'B91C1C' : '475569'}"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>• 機敏資料(含個資)遮蔽指引：${xmlEscape(piiText)}</a:t></a:r></a:p>
  </p:txBody>
</p:sp>
<p:pic>
  <p:nvPicPr><p:cNvPr id="4" name="${xmlEscape(img.name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
  <p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
  <p:spPr><a:xfrm><a:off x="${imageX}" y="${imageY}"/><a:ext cx="${imageWidth}" cy="${imageHeight}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
</p:pic>
</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

          const layoutSlideRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout8.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/></Relationships>`;
          zip.file(`ppt/media/${mediaName}`, blob);
          addXmlSlide(layoutSlideXml, layoutSlideRels);
        }
      } else {
        const placeholderSlideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld><p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
<p:sp>
  <p:nvSpPr><p:cNvPr id="2" name="投影片標題"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="610000" y="250000"/><a:ext cx="10972000" cy="720000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr vert="horz" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="2200" b="1"><a:solidFill><a:srgbClr val="083F75"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(`2-2、擷取欄位位置示意 — ${docName}`)}</a:t></a:r></a:p>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1050"><a:solidFill><a:srgbClr val="555555"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(subtitle)}</a:t></a:r></a:p>
  </p:txBody>
</p:sp>
<p:sp>
  <p:nvSpPr><p:cNvPr id="3" name="規則指引"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="610000" y="1050000"/><a:ext cx="10972000" cy="650000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F0F4F8"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr vert="horz" lIns="100000" tIns="80000" rIns="100000" bIns="80000" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1000" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>• 欄位規則說明：${xmlEscape(rulesText)}</a:t></a:r></a:p>
    <a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1000"><a:solidFill><a:srgbClr val="${hasPii ? 'B91C1C' : '475569'}"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>• 機敏資料(含個資)遮蔽指引：${xmlEscape(piiText)}</a:t></a:r></a:p>
  </p:txBody>
</p:sp>
<p:sp>
  <p:nvSpPr><p:cNvPr id="4" name="示意區占位框"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="610000" y="1800000"/><a:ext cx="10972000" cy="4700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill><a:prstDash val="dash"/></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr vert="horz" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1600" b="1"><a:solidFill><a:srgbClr val="64748B"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>【文件截圖示意區】</a:t></a:r></a:p>
    <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="1200"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>送審前可於此處直接貼上「${xmlEscape(docName)}」已標註目標欄位之文件截圖（含紅色框線與欄位名稱標籤）</a:t></a:r></a:p>
  </p:txBody>
</p:sp>
</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
        addXmlSlide(placeholderSlideXml);
      }
    }

    zip.file('ppt/presentation.xml', presentation);
    zip.file('ppt/_rels/presentation.xml.rels', presentationRels);
    zip.file('[Content_Types].xml', contentTypes);
  }

  async function appendKmSlides(zip, S, fm) {
    let presentation = await zip.file('ppt/presentation.xml').async('text');
    let presentationRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
    let contentTypes = await zip.file('[Content_Types].xml').async('text');

    let slideId = Math.max(...Array.from(presentation.matchAll(/<p:sldId id="(\d+)"/g), match => Number(match[1]))) + 1;
    let relationId = Math.max(...Array.from(presentationRels.matchAll(/Id="rId(\d+)"/g), match => Number(match[1]))) + 1;
    let slideNumber = Math.max(3, ...Array.from(presentationRels.matchAll(/Target="slides\/slide(\d+)\.xml"/g), match => Number(match[1]))) + 1;

    function addXmlSlide(slideXml, relsXml) {
      const relation = `rId${relationId++}`;
      zip.file(`ppt/slides/slide${slideNumber}.xml`, slideXml);
      zip.file(`ppt/slides/_rels/slide${slideNumber}.xml.rels`, relsXml || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout8.xml"/></Relationships>`);
      presentation = presentation.replace('</p:sldIdLst>', `<p:sldId id="${slideId++}" r:id="${relation}"/></p:sldIdLst>`);
      presentationRels = presentationRels.replace('</Relationships>', `<Relationship Id="${relation}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNumber}.xml"/></Relationships>`);
      contentTypes = contentTypes.replace('</Types>', `<Override PartName="/ppt/slides/slide${slideNumber}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
      slideNumber++;
    }

    const today = new Date();
    const dateStr = `${today.getFullYear()}/${String(today.getMonth() + 1).padStart(2, '0')}/${String(today.getDate()).padStart(2, '0')}`;
    const pName = String(fm.projectName || '').trim() || '知識檢索專案';
    const deptFull = [fm.division, fm.dept, fm.section].filter(Boolean).join(' ') || '未填寫需求單位';
    const tot = totalUserFte();

    // Slide 4+: 1、檢索文件清單與授權規格表 (支援分頁)
    const docs = S.kmDocuments || [];
    const docCols = [600000, 2100000, 1300000, 2100000, 900000, 1800000, 2172000];
    const docHeader = [
      makePptCell("序號", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("文件名稱", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("資料來源", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("存放位置／網址", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("份數/頁數", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("文件管理者／權限", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("誰可以看到與更新頻率", true, 1100, 'ctr', '083F75', null, 'FFFFFF')
    ];

    const pageSize = 6;
    const totalDocPages = Math.max(1, Math.ceil(docs.length / pageSize));
    for (let p = 0; p < totalDocPages; p++) {
      const pageDocs = docs.slice(p * pageSize, (p + 1) * pageSize);
      const rows = [docHeader];
      pageDocs.forEach((d, idx) => {
        const seq = p * pageSize + idx + 1;
        const isPriv = d.source === 'dept_private';
        const isWeb = d.source === 'external_web';
        const ownerDesc = isPriv ? (d.owner || '待確認') : (isWeb ? '外部網站（需評估擷取）' : '全行共用／統一管理');
        const audFreq = isPriv ? `可查閱:${d.audience || '未載明'} / 頻率:${d.frequency || '定期'}` : (isWeb ? '依網頁公開／權限規範' : '一般行內同仁查閱');
        rows.push([
          makePptCell(String(seq), false, 1050, 'ctr'),
          makePptCell(d.name || '未命名文件', true, 1050),
          makePptCell(kmSourceLabel(d.source) || '其他', false, 1000),
          makePptCell(d.location || '未填', false, 1000),
          makePptCell(d.count ? `${d.count}` : (isWeb ? '外部網站' : '未填'), false, 1050, 'ctr'),
          makePptCell(ownerDesc, false, 1000),
          makePptCell(audFreq, false, 1000)
        ]);
      });
      const titleSuffix = totalDocPages > 1 ? ` (第 ${p + 1} 頁，共 ${totalDocPages} 頁)` : '';
      const docXml = buildPptTableSlideXml(
        `1、檢索文件清單與授權規格表${titleSuffix}`,
        `專案名稱：${pName} ｜ 需求單位：${deptFull} ｜ 預計介面：${fm.kmInterface || 'KM 知識檢索平台'} ｜ 評估日期：${dateStr} ｜ 文件總計 ${docs.length} 種`,
        docCols,
        rows
      );
      addXmlSlide(docXml);
    }

    // Slide 5: 2、人員規模與量化效益試算明細表
    const benefitCols = [600000, 2400000, 1100000, 1400000, 1200000, 1200000, 1500000, 1572000];
    const benefitHeader = [
      makePptCell("序號", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("評估作業項目", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("參與人數", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("執行頻率", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("現行耗時", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("預計耗時", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("每月節省工時", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("年度差額 / FTE", true, 1100, 'ctr', '083F75', null, 'FFFFFF')
    ];
    const bRows = [benefitHeader];
    const validBenefits = (S.benefits || []).filter(b => benefitCalc(b));
    if (validBenefits.length) {
      validBenefits.forEach((b, idx) => {
        const r = benefitCalc(b);
        const bt = benefitPptRowTexts(b, r);
        bRows.push([
          makePptCell(String(idx + 1), false, 1050, 'ctr'),
          makePptCell(b.task || '作業項目', true, 1050),
          makePptCell(bt.people, false, 1050, 'ctr'),
          makePptCell(bt.freq, false, 1000, 'ctr'),
          makePptCell(bt.current, false, 1000, 'ctr'),
          makePptCell(bt.future, false, 1000, 'ctr'),
          makePptCell(`${fmtN(r.savedMonthly)} 小時`, true, 1050, 'ctr', null, null, '083F75'),
          makePptCell(`${fmtN(r.savedYearly, 1)}h (${fmtN(r.fte, 2)} FTE)`, true, 1050, 'ctr', null, null, '0284C7')
        ]);
      });
      // 合計列
      bRows.push([
        makePptCell("合計", true, 1100, 'ctr', 'F1F5F9', null, '083F75', 2),
        makePptCell(`${tot.totalCount} 人`, true, 1100, 'ctr', 'F1F5F9'),
        makePptCell("－", false, 1050, 'ctr', 'F1F5F9'),
        makePptCell("－", false, 1050, 'ctr', 'F1F5F9'),
        makePptCell("－", false, 1050, 'ctr', 'F1F5F9'),
        makePptCell(`${fmtN(tot.totalMonthly)} 小時`, true, 1100, 'ctr', 'F1F5F9', null, '083F75'),
        makePptCell(`${fmtN(tot.totalYearly, 1)}h (${fteImpactText(tot.totalFte)})`, true, 1100, 'ctr', 'F1F5F9', null, '0284C7')
      ]);
    } else {
      bRows.push([
        makePptCell("1", false, 1050, 'ctr'),
        makePptCell(fm.benefit || '作業效益評估', false, 1050),
        makePptCell(`${tot.totalCount || '未載明'}`, false, 1050, 'ctr'),
        makePptCell("定期", false, 1050, 'ctr'),
        makePptCell("－", false, 1050, 'ctr'),
        makePptCell("－", false, 1050, 'ctr'),
        makePptCell("質化評估", false, 1050, 'ctr'),
        makePptCell("待進一步評估", false, 1050, 'ctr')
      ]);
    }

    const benefitXml = buildPptTableSlideXml(
      "2、人員規模與量化效益試算明細表",
      `專案名稱：${pName} ｜ 需求單位：${deptFull} ｜ 每月節省 ${fmtN(tot.totalMonthly)} 小時，每年差額 ${fmtN(tot.totalYearly, 1)} 小時，約當 ${fteImpactText(tot.totalFte)}`,
      benefitCols,
      bRows
    );
    addXmlSlide(benefitXml);

    zip.file('ppt/presentation.xml', presentation);
    zip.file('ppt/_rels/presentation.xml.rels', presentationRels);
    zip.file('[Content_Types].xml', contentTypes);
  }

  async function appendGeneralDetailSlides(zip, S, fm) {
    let presentation = await zip.file('ppt/presentation.xml').async('text');
    let presentationRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
    let contentTypes = await zip.file('[Content_Types].xml').async('text');

    let slideId = Math.max(...Array.from(presentation.matchAll(/<p:sldId id="(\d+)"/g), match => Number(match[1]))) + 1;
    let relationId = Math.max(...Array.from(presentationRels.matchAll(/Id="rId(\d+)"/g), match => Number(match[1]))) + 1;
    let slideNumber = Math.max(3, ...Array.from(presentationRels.matchAll(/Target="slides\/slide(\d+)\.xml"/g), match => Number(match[1]))) + 1;

    function addXmlSlide(slideXml, relsXml) {
      const relation = `rId${relationId++}`;
      zip.file(`ppt/slides/slide${slideNumber}.xml`, slideXml);
      zip.file(`ppt/slides/_rels/slide${slideNumber}.xml.rels`, relsXml || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout8.xml"/></Relationships>`);
      presentation = presentation.replace('</p:sldIdLst>', `<p:sldId id="${slideId++}" r:id="${relation}"/></p:sldIdLst>`);
      presentationRels = presentationRels.replace('</Relationships>', `<Relationship Id="${relation}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNumber}.xml"/></Relationships>`);
      contentTypes = contentTypes.replace('</Types>', `<Override PartName="/ppt/slides/slide${slideNumber}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
      slideNumber++;
    }

    const today = new Date();
    const dateStr = `${today.getFullYear()}/${String(today.getMonth() + 1).padStart(2, '0')}/${String(today.getDate()).padStart(2, '0')}`;
    const pName = String(fm.projectName || '').trim() || 'AI專案需求';
    const deptFull = [fm.division, fm.dept, fm.section].filter(Boolean).join(' ') || '未填寫需求單位';
    const tot = totalUserFte();

    const benefitCols = [600000, 2400000, 1100000, 1400000, 1200000, 1200000, 1500000, 1572000];
    const benefitHeader = [
      makePptCell("序號", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("評估作業項目", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("參與人數", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("執行頻率", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("現行耗時", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("預計耗時", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("每月節省工時", true, 1100, 'ctr', '083F75', null, 'FFFFFF'),
      makePptCell("年度差額 / FTE", true, 1100, 'ctr', '083F75', null, 'FFFFFF')
    ];
    const bRows = [benefitHeader];
    const validBenefits = (S.benefits || []).filter(b => benefitCalc(b));
    const isMentor = _hasMentor(S);
    const stuBen = isMentor ? _mentorStudentBen(S) : null;
    const m = S.mentor || {};
    const instFte = tot.validRows ? tot.totalFte : 0;
    const stuFte = stuBen?.isValid ? stuBen.fte : 0;
    const combinedMonthly = (tot.validRows ? tot.totalMonthly : 0) + (stuBen?.isValid ? stuBen.monthlyHours : 0);
    const combinedYearly = (tot.validRows ? tot.totalYearly : 0) + (stuBen?.isValid ? stuBen.yearlyHours : 0);
    const combinedFte = instFte + stuFte;

    if (validBenefits.length || (isMentor && stuBen?.isValid)) {
      validBenefits.forEach((b, idx) => {
        const r = benefitCalc(b);
        const bt = benefitPptRowTexts(b, r);
        bRows.push([
          makePptCell(String(idx + 1), false, 1050, 'ctr'),
          makePptCell(b.task || '作業項目', true, 1050),
          makePptCell(bt.people, false, 1050, 'ctr'),
          makePptCell(bt.freq, false, 1000, 'ctr'),
          makePptCell(bt.current, false, 1000, 'ctr'),
          makePptCell(bt.future, false, 1000, 'ctr'),
          makePptCell(`${fmtN(r.savedMonthly)} 小時`, true, 1050, 'ctr', null, null, '083F75'),
          makePptCell(`${fmtN(r.savedYearly, 1)}h (${fmtN(r.fte, 2)} FTE)`, true, 1050, 'ctr', null, null, '0284C7')
        ]);
      });
      if (isMentor && stuBen?.isValid) {
        bRows.push([
          makePptCell(String(validBenefits.length + 1), false, 1050, 'ctr'),
          makePptCell('面向二：AI 協助學員提升訓練時數', true, 1050),
          makePptCell(`${m.trainPeoplePerPeriod} 人`, false, 1050, 'ctr'),
          makePptCell(`年 ${m.trainFreqYearly} 次×每人 ${m.trainTimesPerPerson} 次`, false, 1000, 'ctr'),
          makePptCell('—', false, 1000, 'ctr'),
          makePptCell(`${m.trainAvgMinutes} 分/次`, false, 1000, 'ctr'),
          makePptCell(`${fmtN(stuBen.monthlyHours)} 小時`, true, 1050, 'ctr', null, null, '083F75'),
          makePptCell(`${fmtN(stuBen.yearlyHours, 1)}h (${fmtN(stuBen.fte, 2)} FTE)`, true, 1050, 'ctr', null, null, '0284C7')
        ]);
      }
      bRows.push([
        makePptCell("合計", true, 1100, 'ctr', 'F1F5F9', null, '083F75', 2),
        makePptCell(fm.allBankStaff ? '全行人員' : `${tot.totalCount} 人`, true, 1100, 'ctr', 'F1F5F9'),
        makePptCell("－", false, 1050, 'ctr', 'F1F5F9'),
        makePptCell("－", false, 1050, 'ctr', 'F1F5F9'),
        makePptCell("－", false, 1050, 'ctr', 'F1F5F9'),
        makePptCell(`${fmtN(combinedMonthly)} 小時`, true, 1100, 'ctr', 'F1F5F9', null, '083F75'),
        makePptCell(`${fmtN(combinedYearly, 1)}h (${fteImpactText(combinedFte)})`, true, 1100, 'ctr', 'F1F5F9', null, '0284C7')
      ]);
    }

    const detailXml = buildPptTableSlideXml(
      "附表、人員規模與量化效益試算明細表",
      `專案名稱：${pName} ｜ 需求單位：${deptFull} ｜ 評估日期：${dateStr} ｜ 每月節省 ${fmtN(combinedMonthly)} 小時，約當 ${fteImpactText(combinedFte)}`,
      benefitCols,
      bRows
    );
    addXmlSlide(detailXml);

    zip.file('ppt/presentation.xml', presentation);
    zip.file('ppt/_rels/presentation.xml.rels', presentationRels);
    zip.file('[Content_Types].xml', contentTypes);
  }

  async function appendAttachmentSlides(zip, typeId) {
    const generalPages = (S.attachments || []).flatMap(item => (item.images || []).map(img => ({ title: (item.title || '附件圖片').trim(), img })));
    const ocrPages = [];
    if (S.ocr) {
      if (typeId === 4 || (S.ocr.isExpansion === '是')) {
        // 僅產出擴充案合格範圍之示意圖 (D03)
        (S.ocr.newDocuments || []).filter(docPass).forEach(d => {
          (d.layoutImages || []).forEach(img => {
            ocrPages.push({ title: `[新增文件] ${d.name || '辨識文件'}－欄位位置示意圖`, img });
          });
        });
        (S.ocr.previousDocuments || []).forEach(d => {
          (d.layoutImages || []).forEach(img => {
            ocrPages.push({ title: `[前案文件] ${d.name || '辨識文件'}－欄位位置示意圖`, img });
          });
        });
      } else if (typeId === 3 || (S.ocr.isExpansion !== '是')) {
        // 僅產出全新案合格文件之示意圖 (D03, D14)
        (S.ocr.docs || []).filter(docPass).forEach(d => {
          (d.layoutImages || []).forEach(img => {
            ocrPages.push({ title: `${d.name || '辨識文件'}－欄位位置示意圖`, img });
          });
        });
      }
    }
    // 嚴格隔離案件類型：一般案與 KM 案僅包含一般附件圖片，不混入 OCR 示意圖 (Issue 3)
    const pages = (typeId === 1 || typeId === 2) ? generalPages : [...ocrPages, ...generalPages];
    if (!pages.length) return;
    let presentation = await zip.file('ppt/presentation.xml').async('text');
    let presentationRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
    let contentTypes = await zip.file('[Content_Types].xml').async('text');
    let slideNumber = Math.max(3, ...Array.from(presentationRels.matchAll(/Target="slides\/slide(\d+)\.xml"/g), match => Number(match[1]))) + 1;
    let slideId = Math.max(...Array.from(presentation.matchAll(/<p:sldId id="(\d+)"/g), match => Number(match[1]))) + 1;
    let relationId = Math.max(...Array.from(presentationRels.matchAll(/Id="rId(\d+)"/g), match => Number(match[1]))) + 1;
    for (const page of pages) {
      const blob = await getImage(page.img.id);
      if (!blob) throw new Error(`附件圖片「${page.img.name}」已遺失，請返回重新插入`);
      const extension = page.img.type === 'image/png' ? 'png' : 'jpeg';
      const mediaName = `ai-attachment-${page.img.id.replace(/[^a-zA-Z0-9-]/g, '')}.${extension}`;
      const relation = `rId${relationId++}`;
      const box = { x: 610000, y: 1150000, w: 10972000, h: 5300000 };
      const ratio = Math.min(box.w / Math.max(1, page.img.width), box.h / Math.max(1, page.img.height));
      const imageWidth = Math.round(page.img.width * ratio);
      const imageHeight = Math.round(page.img.height * ratio);
      const imageX = box.x + Math.round((box.w - imageWidth) / 2);
      const imageY = box.y + Math.round((box.h - imageHeight) / 2);
      const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="附件標題"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="610000" y="250000"/><a:ext cx="10972000" cy="720000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:normAutofit/></a:bodyPr><a:lstStyle><a:lvl1pPr algn="l"><a:buNone/><a:defRPr sz="2400" b="1"><a:solidFill><a:srgbClr val="083F75"/></a:solidFill><a:latin typeface="微軟正黑體" charset="-120"/><a:ea typeface="微軟正黑體" charset="-120"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="2400" dirty="0"><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(`附件－${page.title}`)}</a:t></a:r><a:endParaRPr lang="zh-TW"/></a:p></p:txBody></p:sp>
<p:pic><p:nvPicPr><p:cNvPr id="3" name="${xmlEscape(page.img.name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${imageX}" y="${imageY}"/><a:ext cx="${imageWidth}" cy="${imageHeight}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>
</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
      const slideRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout8.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/></Relationships>`;
      zip.file(`ppt/slides/slide${slideNumber}.xml`, slideXml);
      zip.file(`ppt/slides/_rels/slide${slideNumber}.xml.rels`, slideRels);
      zip.file(`ppt/media/${mediaName}`, blob);
      presentation = presentation.replace('</p:sldIdLst>', `<p:sldId id="${slideId++}" r:id="${relation}"/></p:sldIdLst>`);
      presentationRels = presentationRels.replace('</Relationships>', `<Relationship Id="${relation}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNumber}.xml"/></Relationships>`);
      contentTypes = contentTypes.replace('</Types>', `<Override PartName="/ppt/slides/slide${slideNumber}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
      slideNumber++;
    }
    zip.file('ppt/presentation.xml', presentation);
    zip.file('ppt/_rels/presentation.xml.rels', presentationRels);
    zip.file('[Content_Types].xml', contentTypes);
  }

  /* ================= 橫式 PPTX 產生核心 (完全對齊 2026/07 模版) ================= */
  function makeXmlParagraphs(text, sz = 1050, bold = false) {
    const lines = String(text || '').split(/\r?\n/).filter(Boolean);
    if (!lines.length) return `<a:p><a:endParaRPr lang="zh-TW" altLang="en-US" sz="${sz}"/></a:p>`;
    return lines.map(line => `
      <a:p>
        <a:pPr marL="0" indent="0">
          <a:lnSpc><a:spcPct val="95000"/></a:lnSpc>
          <a:spcBef><a:spcPts val="0"/></a:spcBef>
          <a:spcAft><a:spcPts val="0"/></a:spcAft>
        </a:pPr>
        <a:r>
          <a:rPr lang="zh-TW" altLang="en-US" sz="${sz}" b="${bold ? 1 : 0}">
            <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
          </a:rPr>
          <a:t>${xmlEscape(line)}</a:t>
        </a:r>
      </a:p>
    `).join('');
  }

  /* ================= 橫式 PPTX 產生核心 (4 大型別精緻化範本引擎) ================= */
  const SLIDE_CONFIG = {
    1: { name: '一般評估案', slides: [1, 2, 3], rIds: ['rId6', 'rId7', 'rId8'], formType: '一般需求申請表', sub: '一般評估案' },
    2: { name: 'KM知識檢索案', slides: [4, 7], rIds: ['rId15', 'rId18'], formType: 'KM2.0需求評估表', sub: 'KM 2.0 需求評估案' },
    3: { name: 'OCR成熟型全新案', slides: [8, 10], rIds: ['rId19', 'rId21'], formType: 'OCR案件申請表', sub: 'OCR 成熟型別案' },
    4: { name: 'OCR既有案件擴充案', slides: [11, 12], rIds: ['rId22', 'rId23'], formType: 'OCR既有案件擴充申請表', sub: 'OCR 既有案件擴充' }
  };

  const SLIDE_IDS = {
    1: '2147483482', 2: '2147482663', 3: '2147483479',
    4: '2147483483', 5: '2147483484', 6: '2147483485', 7: '2147483486',
    8: '2147483487', 9: '2147483488', 10: '2147483489',
    11: '2147483490', 12: '2147483491'
  };

  function fillPptxProjectName(xml, projectName, subtitle) {
    const clean = xmlEscape(projectName || '未命名專案');
    xml = xml.replace(/(<a:t>[^<]*?專案名稱[：:][^<]*?)(?:待填寫專案名稱|照會審查智能輔助專案|理專信託商品知識查詢|企金401申報書自動辨識|信用卡申請憑證辨識擴充案|XXXXXXXX)([^<]*?<\/a:t>)/g, (_, p1, p2) => `${p1}${clean}${p2}`);
    xml = xml.replace(/(<a:t>)(?:待填寫專案名稱|照會審查智能輔助專案|理專信託商品知識查詢|企金401申報書自動辨識|信用卡申請憑證辨識擴充案)[^<]*?<\/a:t>/g, (m, p1) => {
      return p1 + clean + (subtitle ? ` ｜ ${xmlEscape(subtitle)}` : '') + '</a:t>';
    });
    if (subtitle) {
      const subEsc = xmlEscape(subtitle);
      xml = xml.replace(/KM 2\.0 擴充案/g, () => subEsc);
    }
    return xml;
  }

  function replacePptxPlaceholderCell(xml, placeholder, parasHtml) {
    const idx = xml.indexOf(placeholder);
    if (idx === -1) return xml;
    const tcStart = xml.lastIndexOf('<a:tc', idx);
    const tcEnd = xml.indexOf('</a:tc>', idx);
    if (tcStart === -1 || tcEnd === -1) return xml;
    const origTc = xml.substring(tcStart, tcEnd + 7);
    const newTc = origTc.replace(/<a:txBody>[\s\S]*?<\/a:txBody>/, `<a:txBody><a:bodyPr/><a:lstStyle/>${parasHtml}</a:txBody>`);
    return xml.substring(0, tcStart) + newTc + xml.substring(tcEnd + 7);
  }

  function makePptxPara(text, sz = '1000', bold = '0', clr = '1F2937', spcBef = '') {
    return `<a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="108000"/></a:lnSpc>${spcBef}</a:pPr><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="${sz}" b="${bold}"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(text)}</a:t></a:r></a:p>`;
  }

  /* ================= 全站表格防破版溢出追蹤與兩階段頁碼回填引擎 ================= */
  function createOverflowTracker() {
    const entries = [];
    const keyMap = new Map();

    const register = (sourceLabel, fullText) => {
      const lbl = String(sourceLabel || '補充說明').trim();
      const txt = String(fullText || '').replace(/\r\n?/g, '\n').trim();
      if (!txt) return null;
      const dedupKey = `${lbl}\0${txt}`;
      if (keyMap.has(dedupKey)) return keyMap.get(dedupKey);
      const seq = entries.length + 1;
      const entry = {
        seq,
        sourceLabel: lbl,
        fullText: txt,
        token: `__OVF_PAGE_${seq}__`,
        pageNum: null
      };
      entries.push(entry);
      keyMap.set(dedupKey, entry);
      return entry;
    };

    const makeRedRefPara = (entry, sz = '800', align = 'l') => {
      if (!entry) return '';
      const msg = `※ 完整說明請見 P.${entry.token}（補充-${entry.seq}）`;
      return `<a:p><a:pPr algn="${align}"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc><a:spcBef><a:spcPts val="100"/></a:spcBef></a:pPr><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="${sz}" b="1"><a:solidFill><a:srgbClr val="DC2626"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(msg)}</a:t></a:r></a:p>`;
    };

    const fitText = (rawText, opts = {}) => {
      const {
        maxChars = 140,
        maxLines = 4,
        colW = 3600000,
        sz = 900,
        sourceLabel = '補充說明',
        fullTextOverride = ''
      } = opts;
      const s = String(rawText || '').replace(/\r\n?/g, '\n').trim();
      if (!s) return { text: '', entry: null };
      const estLines = estimatePptCellLines(s, colW, sz);
      if (s.length <= maxChars && estLines <= maxLines) {
        return { text: s, entry: null };
      }
      const entry = register(sourceLabel, fullTextOverride || s);
      const targetLines = Math.max(1, maxLines - 1);
      const charCap = Math.max(12, maxChars - 8);
      let lo = 1;
      let hi = Math.min(s.length, charCap);
      let best = s.slice(0, Math.min(12, s.length));
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const cand = s.slice(0, mid).trimEnd();
        if (estimatePptCellLines(`${cand}…`, colW, sz) <= targetLines) {
          best = cand;
          lo = mid + 1;
        } else {
          hi = mid - 1;
        }
      }
      return { text: `${best.trimEnd()}…`, entry };
    };

    const fitLines = (linesArr, opts = {}) => {
      const {
        maxLines = 8,
        colW = 3800000,
        sz = 850,
        sourceLabel = '補充說明',
        fullTextOverride = ''
      } = opts;
      const list = (Array.isArray(linesArr) ? linesArr : []).map(x => String(x || '').trim()).filter(Boolean);
      if (!list.length) return { lines: [], entry: null };
      const totalVisual = list.reduce((sum, l) => sum + estimatePptCellLines(l, colW, sz), 0);
      if (totalVisual <= maxLines) {
        return { lines: list, entry: null };
      }
      const entry = register(sourceLabel, fullTextOverride || list.join('\n'));
      const budget = Math.max(1, maxLines - 1);
      const kept = [];
      let used = 0;
      for (const line of list) {
        const lnCost = estimatePptCellLines(line, colW, sz);
        if (used + lnCost <= budget) {
          kept.push(line);
          used += lnCost;
        } else {
          const remain = budget - used;
          if (remain >= 1) {
            let lo = 1;
            let hi = line.length;
            let best = line.slice(0, Math.min(10, line.length));
            while (lo <= hi) {
              const mid = (lo + hi) >> 1;
              const cand = line.slice(0, mid).trimEnd();
              if (estimatePptCellLines(`${cand}…`, colW, sz) <= remain) {
                best = cand;
                lo = mid + 1;
              } else {
                hi = mid - 1;
              }
            }
            kept.push(`${best.trimEnd()}…`);
          }
          break;
        }
      }
      return { lines: kept, entry };
    };

    return { entries, register, makeRedRefPara, fitText, fitLines };
  }

  function fillPptxUnit(xml, proposerUnitText, useUnitInfo, ovfTracker = null) {
    const unitEsc = xmlEscape(proposerUnitText);
    xml = xml.replace(/(<a:t>)(?:（待填寫提案單位）|個人金融總處 徵審作業處 照會審查科|財富管理總處 信託作業處 業務支援科|法人金融總處 授信作業處 企金徵審科|個人金融總處 信用卡處 徵審作業科)(<\/a:t>)/g, (_, p1, p2) => `${p1}${unitEsc}${p2}`);
    if (xml.includes('（待填寫使用單位）')) {
      const mode = useUnitInfo?.useSameUnit || 'yes';
      let line1 = '☑ 使用單位即提案單位';
      let line2 = '☐ 跨單位提案';
      if (mode === 'no') {
        line1 = '☐ 使用單位即提案單位';
        line2 = `☑ 跨單位提案${useUnitInfo?.crossUnitsText ? `（${useUnitInfo.crossUnitsText}）` : ''}`;
      } else if (mode === 'all') {
        line1 = '☐ 使用單位即提案單位';
        line2 = '☑ 跨單位提案（全行使用）';
      }
      let paras = makePptxPara(line1, '950') + makePptxPara(line2, '950');
      if (ovfTracker && mode === 'no' && useUnitInfo?.crossUnitsText) {
        const fit = ovfTracker.fitText(line2, {
          maxChars: 70, maxLines: 3, colW: 3400000, sz: 950,
          sourceLabel: '使用單位（跨單位完整名單）',
          fullTextOverride: `跨單位使用名單：${useUnitInfo.crossUnitsText}`
        });
        paras = makePptxPara(line1, '950')
          + makePptxPara(fit.text, '950')
          + ovfTracker.makeRedRefPara(fit.entry, '780');
      }
      xml = replacePptxPlaceholderCell(xml, '（待填寫使用單位）', paras);
    }
    return xml;
  }

  function fillPptxWindow(xml, windowText, ovfTracker = null) {
    if (ovfTracker && xml.includes('（待填寫提案窗口）')) {
      const fit = ovfTracker.fitText(windowText, {
        maxChars: 75, maxLines: 3, colW: 3400000, sz: 950,
        sourceLabel: '提案窗口與驗測窗口完整名單',
        fullTextOverride: windowText
      });
      if (fit.entry) {
        const paras = makePptxPara(fit.text, '950') + ovfTracker.makeRedRefPara(fit.entry, '780');
        return replacePptxPlaceholderCell(xml, '（待填寫提案窗口）', paras);
      }
    }
    const winEsc = xmlEscape(windowText);
    return xml.replace(/(<a:t>)(?:（待填寫提案窗口）|王專員（分機 12345／wang.pj@fubon.com）|陳專員（分機 23456／chen.wm@fubon.com）|林專員（分機 34567／lin.corp@fubon.com）|張專員（分機 45678／chang.card@fubon.com）)(<\/a:t>)/g, (_, p1, p2) => `${p1}${winEsc}${p2}`);
  }

  function markPptxScenario(xml, scenarioCodes) {
    const labels = {
      '01': '知識檢索', '02': '內容生成', '03': '分析檢核',
      '04': '對練機器人', '05': '文件辨識', '06': '智能應答',
      '07': '智能外撥', '08': '數據查找', '09': '其他AI應用'
    };
    let codes = Array.isArray(scenarioCodes) ? scenarioCodes : [scenarioCodes].filter(Boolean);
    if (!codes.length) codes = ['09'];
    const codeSet = new Set(codes);
    if (xml.includes('（待填寫AI功能）')) {
      const checkedText = codes.map(c => `☑ ${c} ${labels[c] || ''}`.trim()).join('　');
      return replacePptxPlaceholderCell(xml, '（待填寫AI功能）', makePptxPara(checkedText, '950', '1', '11676F'));
    }
    for (const [code, label] of Object.entries(labels)) {
      const isChecked = codeSet.has(code);
      const targetBox = isChecked ? '☑' : '☐';
      const reg = new RegExp(`[☑☐]\\s*${code}\\s+${label}`, 'g');
      xml = xml.replace(reg, `${targetBox}  ${code} ${label}`);
    }
    return xml;
  }

  function truncatePptxText(text, maxLen = 50) {
    const s = String(text || '').replace(/\s+/g, ' ').trim();
    if (!s) return '';
    return s.length > maxLen ? s.slice(0, maxLen) + '…' : s;
  }

  function fillPptxResourceNotes(xml, hasSys, hasPii, notes, budgetObj, ovfTracker = null) {
    // 1. 預算規劃格（D16：未回答預算時不得自動勾選「☑ 無」，應顯示「☐ 無（待確認）」）
    if (xml.includes('（待填寫預算規劃）')) {
      const hb = String(budgetObj?.hasBudget || '').trim();
      const bInfo = String(budgetObj?.budgetInfo || '').trim();
      let bLine1 = '☐ 有  預算＿＿萬或資本支出＿＿＿';
      let bLine2 = '☐ 無（待確認）';
      let bOvfEntry = null;
      if (hb === '有預算' || hb === '是' || hb === '有') {
        if (ovfTracker && bInfo) {
          const fit = ovfTracker.fitText(bInfo, {
            maxChars: 36, maxLines: 2, colW: 3200000, sz: 900,
            sourceLabel: '預算規劃說明'
          });
          bLine1 = `☑ 有  ${fit.text || '（已編列預算）'}`;
          bOvfEntry = fit.entry;
        } else {
          bLine1 = `☑ 有  ${truncatePptxText(bInfo, 36) || '（已編列預算）'}`;
        }
        bLine2 = '☐ 無';
      } else if (hb === '無預算' || hb === '無' || hb === '否') {
        bLine1 = '☐ 有  預算＿＿萬或資本支出＿＿＿';
        bLine2 = '☑ 無';
      } else if (hb && hb.includes('不確定')) {
        bLine1 = '☐ 有  （待確認）';
        bLine2 = '☐ 無（待確認）';
      }
      xml = replacePptxPlaceholderCell(
        xml,
        '（待填寫預算規劃）',
        makePptxPara(bLine1, '950') + makePptxPara(bLine2, '950') + (bOvfEntry ? ovfTracker.makeRedRefPara(bOvfEntry, '760') : '')
      );
    }

    // 2. 個人資料／機敏資料格（保留模板查找鍵「（待填寫個人資料）」，更新勾選輸出文案）
    const isWideResource = typeof budgetObj?.isWideResource === 'boolean'
      ? budgetObj.isWideResource
      : (xml.includes('（待填寫AI功能）') || xml.includes('（待填寫既有案件關聯）'));
    const piiCap = isWideResource ? 80 : 48;
    const sysCap = isWideResource ? 85 : 52;
    const resColW = isWideResource ? 4815840 : 1763351;
    const notesColW = isWideResource ? 1911926 : 1325207;
    const notesMaxLines = isWideResource ? 9 : 11;
    if (xml.includes('（待填寫個人資料）')) {
      let pParas = '';
      const rawPii = String(budgetObj?.piiDesc || '').trim();
      if (hasPii === true) {
        const fit = ovfTracker && rawPii
          ? ovfTracker.fitText(rawPii, { maxChars: piiCap, maxLines: 3, colW: resColW, sz: 800, sourceLabel: '個人／機敏資料完整說明' })
          : { text: truncatePptxText(rawPii, piiCap), entry: null };
        pParas = makePptxPara('☑ 有機敏資料(含個資)　☐ 無', '950')
          + (fit.text ? makePptxPara(fit.text, '800', '0', '334155') : '')
          + (fit.entry ? ovfTracker.makeRedRefPara(fit.entry, '760') : '');
      } else if (hasPii === false) {
        pParas = makePptxPara('☐ 有機敏資料(含個資)　☑ 無機敏資料(含個資)', '950');
      } else {
        const fit = ovfTracker && rawPii
          ? ovfTracker.fitText(rawPii, { maxChars: piiCap - 8, maxLines: 3, colW: resColW, sz: 800, sourceLabel: '個人／機敏資料待確認說明' })
          : { text: truncatePptxText(rawPii, piiCap - 8), entry: null };
        pParas = makePptxPara('☐ 有機敏資料(含個資)　☐ 無（待確認）', '950')
          + (fit.text ? makePptxPara(fit.text, '800', '0', '64748B') : '')
          + (fit.entry ? ovfTracker.makeRedRefPara(fit.entry, '760') : '');
      }
      xml = replacePptxPlaceholderCell(xml, '（待填寫個人資料）', pParas);
    }

    // 3. 系統串接格（保留模板查找鍵「（待填寫系統串接）」，更新勾選輸出文案）
    if (xml.includes('（待填寫系統串接）')) {
      let sParas = '';
      if (hasSys === true) {
        const extCost = Number(budgetObj?.extSysCost || 0);
        const costTxt = extCost > 0 ? `（外部開發約 $${Math.round(extCost).toLocaleString('en-US')} 元）` : '';
        const rawSysDesc = String(budgetObj?.sysDesc || '').trim();
        const isDefaultLbl = rawSysDesc === '架設或串接現有系統' || rawSysDesc === '需要（新建或串接系統）';
        const fullSysTxt = (isDefaultLbl ? '' : rawSysDesc) + costTxt;
        const fit = ovfTracker && fullSysTxt
          ? ovfTracker.fitText(fullSysTxt, { maxChars: sysCap, maxLines: 3, colW: resColW, sz: 800, sourceLabel: '系統串接完整明細' })
          : { text: truncatePptxText(fullSysTxt, sysCap), entry: null };
        const appendixHint = budgetObj?.hasSystemAppendix
          ? makePptxPara('※ 完整逐件串接與儲存位置見附件明細表', '750', '1', '0E6F86')
          : '';
        sParas = makePptxPara('☑ 需要（新建或串接系統）', '950')
          + (fit.text ? makePptxPara(fit.text, '800', '0', '334155') : '')
          + (fit.entry ? ovfTracker.makeRedRefPara(fit.entry, '760') : '')
          + appendixHint;
      } else if (hasSys === false) {
        sParas = makePptxPara('☐ 需要（新建或串接系統）', '950') + makePptxPara('☑ 不需要', '950');
      } else {
        sParas = makePptxPara('☐ 需要（新建或串接系統）', '950') + makePptxPara('☐ 不需要（待確認）', '950');
      }
      xml = replacePptxPlaceholderCell(xml, '（待填寫系統串接）', sParas);
    }

    // 4. 補充說明格（僅顯示額外事項；自動去重；超長時自動截斷並於底行加粗體紅字指向附錄頁）
    const rawNoteList = (notes && notes.length) ? notes : [];
    const seenNotes = new Set();
    const noteList = rawNoteList.filter(line => {
      const key = String(line || '').trim();
      if (!key || seenNotes.has(key)) return false;
      seenNotes.add(key);
      return true;
    });
    let displayNotes = noteList;
    let notesOvfEntry = null;
    if (ovfTracker && noteList.length) {
      const fit = ovfTracker.fitLines(noteList, {
        maxLines: notesMaxLines,
        colW: notesColW,
        sz: 850,
        sourceLabel: '首頁「補充說明」完整內容'
      });
      displayNotes = fit.lines;
      notesOvfEntry = fit.entry;
    }
    const paras = displayNotes.length
      ? displayNotes.map((line, idx) => {
          const isHeading = line.startsWith('【');
          const b = isHeading ? '1' : '0';
          const clr = isHeading ? '11676F' : '1F2937';
          const spcBef = (idx > 0 && isHeading) ? '<a:spcBef><a:spcPts val="200"/></a:spcBef>' : '';
          return makePptxPara(line, '850', b, clr, spcBef);
        }).join('') + (notesOvfEntry ? ovfTracker.makeRedRefPara(notesOvfEntry, '780') : '')
      : makePptxPara('—', '900', '0', '94A3B8');
    if (xml.includes('（待填寫補充說明）')) {
      xml = replacePptxPlaceholderCell(xml, '（待填寫補充說明）', paras);
    }
    return xml;
  }

  function fillPptxFastTrackSlide(xml, data, ovfTracker = null) {
    if (xml.includes('（待填寫既有案件關聯）')) {
      const relParas = data.isExpansion
        ? makePptxPara('☐ 新案件', '950') + makePptxPara(`☑ 既有案件擴充  案件編號：${data.previousCaseNo || '（待填寫）'}`, '950', '1', '11676F')
        : makePptxPara('☑ 新案件', '950') + makePptxPara('☐ 既有案件擴充', '950');
      xml = replacePptxPlaceholderCell(xml, '（待填寫既有案件關聯）', relParas);
    }
    if (xml.includes('（待填寫影響人員）')) {
      const rawBreak = String(data.userBreakdown || '').trim();
      const fit = ovfTracker && rawBreak
        ? ovfTracker.fitText(rawBreak, { maxChars: 60, maxLines: 3, colW: 2600000, sz: 800, sourceLabel: '評估人員完整角色清單' })
        : { text: rawBreak, entry: null };
      const uParas = makePptxPara('評估人員', '900', '0', '64748B')
        + makePptxPara(data.userVal || '待評估', '1050', '1', '11676F')
        + (fit.text ? makePptxPara(fit.text, '800', '0', '334155') : '')
        + (fit.entry ? ovfTracker.makeRedRefPara(fit.entry, '750') : '');
      xml = replacePptxPlaceholderCell(xml, '（待填寫影響人員）', uParas);
    }
    if (xml.includes('（待填寫影響時間）')) {
      const rawTimeSub = String(data.timeSub || '').trim();
      const fit = ovfTracker && rawTimeSub
        ? ovfTracker.fitText(rawTimeSub, { maxChars: 70, maxLines: 3, colW: 2600000, sz: 850, sourceLabel: '作業時間節省說明' })
        : { text: rawTimeSub, entry: null };
      const tParas = makePptxPara('作業時間', '900', '0', '64748B')
        + makePptxPara(data.timeVal || '待評估', '1050', '1', '11676F')
        + (fit.text ? makePptxPara(fit.text, '850', '0', '134E55') : '')
        + (fit.entry ? ovfTracker.makeRedRefPara(fit.entry, '750') : '');
      xml = replacePptxPlaceholderCell(xml, '（待填寫影響時間）', tParas);
    }
    if (xml.includes('（待填寫影響效益）')) {
      const rawBenSub = String(data.benefitSub || '').trim();
      const rawQualFull = String(data.benefitQualFull || data.benefitQual || '').trim();
      const benLines = [];
      if (rawBenSub) benLines.push(rawBenSub);
      if (rawQualFull) benLines.push(rawQualFull.startsWith('質化效益：') ? rawQualFull : `質化效益：${rawQualFull}`);
      let subHtml = '';
      if (ovfTracker && benLines.length) {
        const fit = ovfTracker.fitLines(benLines, {
          maxLines: 4, colW: 3200000, sz: 800,
          sourceLabel: '預期效益與質化效益完整說明'
        });
        subHtml = fit.lines.map((ln, idx) =>
          makePptxPara(ln, idx === 0 && rawBenSub ? '830' : '780', '0', idx === 0 && rawBenSub ? '134E55' : '334155')
        ).join('') + (fit.entry ? ovfTracker.makeRedRefPara(fit.entry, '750') : '');
      } else {
        subHtml = (rawBenSub ? makePptxPara(rawBenSub, '850', '0', '134E55') : '')
          + (data.benefitQual ? makePptxPara(data.benefitQual, '780', '0', '334155') : '');
      }
      const bParas = makePptxPara('預期效益', '900', '0', '64748B')
        + makePptxPara(data.benefitVal || '待評估', '1050', '1', '11676F')
        + subHtml;
      xml = replacePptxPlaceholderCell(xml, '（待填寫影響效益）', bParas);
    }
    return xml;
  }

  /* ================= PPTX 原生可編輯 As-Is / To-Be 流程圖繪製引擎 (007-flowchart-upgrade) ================= */
  function buildNativePptxFlowchartXml(steps, entryBranch, painMap, branchOn) {
    let nextId = 500;
    const shortTxt = (str, maxLen, keepNewlines = false) => {
      const raw = String(str || '').replace(/\r\n?/g, '\n').replace(/\u000B/g, '\n');
      const s = keepNewlines
        ? raw.split('\n').map(l => l.replace(/[ \t]+/g, ' ').trim()).filter(Boolean).join('\n')
        : raw.replace(/\s+/g, ' ').trim();
      if (!s) return '';
      return s.length <= maxLen ? s : s.slice(0, Math.max(1, maxLen - 1)) + '…';
    };

    const makeBox = ({ x, y, cx, cy, geom = 'roundRect', fill = 'FFFFFF', line = '94A3B8', lineDash = 'solid', lineW = 12700, lines = [], anchor = 'ctr', cornerRadiusEmu = 45000 }) => {
      const id = nextId++;
      const rawLines = lines.length ? lines : [{ text: '', sz: 700, bold: false, clr: '1F2937', align: 'ctr' }];
      // 精算文字所需總高度：若內容超過方框可用高度，主動縮放字級與行距，確保開啟 PPT 當下即 100% 不溢出框線
      const padX = 56000;
      const padY = 24000;
      const usableW = Math.max(120000, cx - padX);
      const usableH = Math.max(60000, cy - padY);
      const estTotalH = (scale) => {
        let total = 0;
        rawLines.forEach(ln => {
          const sz = Math.max(440, Math.round((ln.sz || 700) * scale));
          const charW = sz * 135; // 中文字約 1pt = 12700 EMU，留些許寬裕
          const charsPerLine = Math.max(4, Math.floor(usableW / Math.max(1, charW)));
          const segs = String(ln.text || '').split('\n');
          segs.forEach(seg => {
            const visualLines = Math.max(1, Math.ceil(Math.max(1, seg.length) / charsPerLine));
            total += visualLines * (sz * 155);
          });
        });
        return total;
      };
      let fontScale = 1.0;
      const need0 = estTotalH(1.0);
      if (need0 > usableH) {
        fontScale = Math.max(0.62, Math.min(0.95, Math.sqrt(usableH / need0) * 0.94));
        while (fontScale > 0.56 && estTotalH(fontScale) > usableH * 1.02) {
          fontScale -= 0.04;
        }
      }
      const lnSpcPct = fontScale < 0.88 ? 94000 : 100000;
      const paras = rawLines.flatMap(ln => {
        const segs = String(ln.text || '').split('\n');
        const align = ln.align || (segs.length > 1 ? 'l' : 'ctr');
        const sz = Math.max(440, Math.round((ln.sz || 700) * fontScale));
        const b = ln.bold ? '1' : '0';
        const clr = ln.clr || '1F2937';
        return segs.map(seg =>
          `<a:p><a:pPr algn="${align}"><a:lnSpc><a:spcPct val="${lnSpcPct}"/></a:lnSpc></a:pPr><a:r><a:rPr lang="zh-TW" sz="${sz}" b="${b}"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(seg)}</a:t></a:r></a:p>`
        );
      }).join('');
      const fillXml = fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : '<a:noFill/>';
      const lineXml = line ? `<a:ln w="${lineW}"><a:solidFill><a:srgbClr val="${line}"/></a:solidFill><a:prstDash val="${lineDash}"/></a:ln>` : '<a:ln><a:noFill/></a:ln>';
      let avLstXml = '<a:avLst/>';
      if (geom === 'roundRect' && cornerRadiusEmu > 0) {
        const minSide = Math.max(1, Math.min(cx, cy));
        const adjVal = Math.min(50000, Math.max(1000, Math.round((cornerRadiusEmu / minSide) * 100000)));
        avLstXml = `<a:avLst><a:gd name="adj" fmla="val ${adjVal}"/></a:avLst>`;
      }
      const xml = `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="FlowShape ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(cx)}" cy="${Math.round(cy)}"/></a:xfrm><a:prstGeom prst="${geom}">${avLstXml}</a:prstGeom>${fillXml}${lineXml}</p:spPr><p:txBody><a:bodyPr wrap="square" lIns="28000" tIns="12000" rIns="28000" bIns="12000" anchor="${anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`;
      return { id, xml };
    };

    const pushBox = (opts) => {
      const res = makeBox(opts);
      out.push(res.xml);
      return res.id;
    };

    const makeArrow = ({ x, y1, y2, clr = '64748B', w = 12700, hasHead = true, fromId = null, toId = null, fromIdx = 2, toIdx = 0 }) => {
      const id = nextId++;
      const cy = Math.max(10000, Math.round(y2 - y1));
      const tail = hasHead ? '<a:tailEnd type="triangle" w="med" len="med"/>' : '';
      const cxnNodes = `${fromId != null ? `<a:stCxn id="${fromId}" idx="${fromIdx}"/>` : ''}${toId != null ? `<a:endCxn id="${toId}" idx="${toIdx}"/>` : ''}`;
      const cNvCxn = cxnNodes ? `<p:cNvCxnSpPr>${cxnNodes}</p:cNvCxnSpPr>` : '<p:cNvCxnSpPr/>';
      const prst = cxnNodes ? 'straightConnector1' : 'line';
      return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="FlowArrow ${id}"/>${cNvCxn}<p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y1)}"/><a:ext cx="0" cy="${cy}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:ln w="${w}"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill>${tail}</a:ln></p:spPr></p:cxnSp>`;
    };

    const makeHLine = ({ x1, x2, y, clr = '64748B', w = 12700 }) => {
      const id = nextId++;
      const lx = Math.min(x1, x2);
      const cxLen = Math.max(10000, Math.round(Math.abs(x2 - x1)));
      return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="FlowHLine ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="${Math.round(lx)}" y="${Math.round(y)}"/><a:ext cx="${cxLen}" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${w}"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`;
    };

    const out = [];
    const colW = 2940000;
    const asisX = 5800000;
    const tobeX = 8920000;
    const headerY = 1285000;
    const headerH = 270000;

    pushBox({
      x: asisX + 520000, y: headerY, cx: 1900000, cy: headerH,
      geom: 'roundRect', fill: 'C0504D', line: null,
      lines: [{ text: 'As-Is 現行流程', sz: 1000, bold: true, clr: 'FFFFFF' }]
    });
    pushBox({
      x: tobeX + 520000, y: headerY, cx: 1900000, cy: headerH,
      geom: 'roundRect', fill: '009E9A', line: null,
      lines: [{ text: 'To-Be AI 導入後', sz: 1000, bold: true, clr: 'FFFFFF' }]
    });

    out.push(`<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${nextId++}" name="FlowDivider"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="8830000" y="1310000"/><a:ext cx="0" cy="4920000"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill><a:prstDash val="dash"/></a:ln></p:spPr></p:cxnSp>`);

    const buildColumn = (kind, colX) => {
      const blocks = [{ type: 'pill', label: '開始', weight: 0.44, fill: 'E2E8F0', clr: '334155', line: '94A3B8' }];
      const entryAllEnded = Boolean(branchOn && entryBranch && Array.isArray(entryBranch.paths) && entryBranch.paths.length && entryBranch.paths.every(p => p.endsFlow));
      const activeMain = entryAllEnded
        ? (steps || []).filter(s => [s.name, s.action, s.pain, s.aiHelp].some(v => String(v || '').trim()))
        : (steps || []);

      const pushBranchBlock = (br, sIdx) => {
        if (!branchOn || !br || !Array.isArray(br.paths) || !br.paths.length) return false;
        const maxStepsInPath = Math.max(1, ...br.paths.map(p => {
          const allBs = p.steps || [];
          const subCount = allBs.filter(bs => bs.branch && Array.isArray(bs.branch.paths) && bs.branch.paths.length).length;
          return Math.max(1, allBs.length + subCount);
        }));
        const anyEnds = br.paths.some(p => p.endsFlow);
        const allEnds = br.paths.every(p => p.endsFlow);
        const weight = 0.72 + maxStepsInPath * 1.05 + (anyEnds ? 0.42 : 0);
        blocks.push({ type: 'branch', branch: br, sIdx, weight, allEnds });
        return allEnds;
      };

      let seq = 1;
      let lastEndedAll = false;
      if (branchOn && entryBranch && Array.isArray(entryBranch.paths) && entryBranch.paths.length) {
        seq += 1;
        lastEndedAll = pushBranchBlock(entryBranch, -1) && activeMain.length === 0;
      }

      activeMain.forEach((s, idx) => {
        const stepCode = `2.${seq++}`;
        const pNum = painMap?.byStep?.get(s) || 0;
        if (kind === 'asis' && s.stage === 'tobe_only') {
          blocks.push({ type: 'placeholder', code: stepCode, variant: 'asis_empty', painNum: 0, weight: 1.0 });
        } else if (kind === 'tobe' && s.stage === 'asis_only') {
          blocks.push({ type: 'placeholder', code: stepCode, variant: 'tobe_omitted', painNum: pNum, weight: 1.0 });
        } else {
          blocks.push({ type: 'step', step: s, code: stepCode, weight: 1.0 });
        }
        lastEndedAll = false;
        if (branchOn && s.branch && Array.isArray(s.branch.paths) && s.branch.paths.length) {
          seq += 1;
          lastEndedAll = pushBranchBlock(s.branch, idx);
        }
      });

      if (!lastEndedAll) {
        blocks.push({ type: 'pill', label: '完成', weight: 0.44, fill: kind === 'tobe' ? '0F766E' : '64748B', clr: 'FFFFFF', line: null });
      }

      const yStart = 1615000;
      const yEnd = 6215000;
      const availH = yEnd - yStart;
      const arrowSlots = blocks.slice(0, -1).filter(b => !(b.type === 'branch' && b.allEnds) && b.type !== 'note').length;
      const rawWeight = blocks.reduce((acc, b) => acc + b.weight, 0);
      const arrowH = Math.min(145000, Math.max(65000, Math.floor((availH * 0.14) / Math.max(1, arrowSlots))));
      const unitH = Math.min(780000, Math.floor((availH - arrowSlots * arrowH) / Math.max(1, rawWeight)));
      const titleSz = unitH >= 520000 ? 740 : (unitH >= 380000 ? 700 : 660);
      const subSz = Math.max(560, titleSz - 100);

      let curY = yStart;
      const cx = colX + colW / 2;
      const blockMeta = [];
      blocks.forEach((blk, bi) => {
        const h = Math.max(180000, Math.round(blk.weight * unitH));
        let topId = null;
        let bottomId = null;
        let branchMeta = null;

        if (blk.type === 'pill') {
          const pillW = 1120000;
          const id = pushBox({
            x: cx - pillW / 2, y: curY, cx: pillW, cy: h,
            geom: 'roundRect', fill: blk.fill, line: blk.line,
            lines: [{ text: blk.label, sz: Math.min(900, titleSz), bold: true, clr: blk.clr }]
          });
          topId = id;
          bottomId = id;
        } else if (blk.type === 'placeholder') {
          // 省略或現行不存在的步驟不畫方框，僅保留等高空白以維持左右嚴格對齊，箭頭將直接貫穿連接至下一個真實步驟
          topId = null;
          bottomId = null;
        } else if (blk.type === 'note') {
          const id = pushBox({
            x: colX + 120000, y: curY, cx: colW - 240000, cy: h,
            geom: 'roundRect', fill: 'F0FDFA', line: '5EEAD4', lineW: 9525,
            lines: [{ text: blk.label, sz: subSz, bold: true, clr: '0F766E' }]
          });
          topId = id;
          bottomId = id;
        } else if (blk.type === 'step') {
          const s = blk.step;
          const pNum = painMap?.byStep?.get(s) || 0;
          const isTobeNew = (kind === 'tobe' && s.stage === 'tobe_only');
          const isTobeNewAi = isTobeNew && !!s.isAiAssisted;
          const isTobeNewManual = isTobeNew && !s.isAiAssisted;
          const isAi = (kind === 'tobe' && !!s.isAiAssisted && !isTobeNew);
          const isAsIsOmit = (kind === 'asis' && s.stage === 'asis_only');
          const fill = isTobeNewAi ? 'DBEAFE' : (isTobeNewManual ? 'F8FAFC' : (isAi ? 'D6F8EC' : (kind === 'asis' && pNum ? 'FFF7F7' : 'FFFFFF')));
          const line = isTobeNewAi ? '2563EB' : (isTobeNewManual ? '64748B' : (isAi ? '009E9A' : (kind === 'asis' && pNum ? 'E11D48' : '94A3B8')));
          const sysTag = s.system ? ` [${shortTxt(s.system, 10)}]` : '';
          const titlePrefix = isAsIsOmit
            ? '[AI後省略] '
            : (isTobeNewAi ? '[AI新增] ' : (isTobeNewManual ? '[新增] ' : (isAi ? '[AI] ' : '')));
          const primaryText = (kind === 'tobe' && (isAi || isTobeNew) && (s.aiHelp || '').trim())
            ? shortTxt(s.aiHelp, 60, true)
            : shortTxt(s.name || `步驟 ${blk.code}`, 60, true);
          const lines = [{
            text: `${blk.code} ${titlePrefix}${primaryText}${sysTag}`,
            sz: titleSz, bold: true, clr: isTobeNewAi ? '1E3A8A' : (isAi ? '0F5156' : '0F172A')
          }];
          if (kind === 'asis') {
            if (pNum) {
              lines.push({ text: `▲痛點${pNum}：${shortTxt(s.pain, 32)}`, sz: subSz, bold: true, clr: 'B91C1C' });
            }
            if (s.asIsReview) {
              lines.push({ text: `現行覆核：${shortTxt(s.asIsReview, 28)}`, sz: Math.max(540, subSz - 30), bold: false, clr: '475569' });
            } else if (!pNum && s.frequency) {
              lines.push({ text: `頻率：${shortTxt(s.frequency, 22)}`, sz: subSz, bold: false, clr: '475569' });
            }
          } else {
            if (isAi && pNum) {
              lines.push({ text: `✓ 改善痛點 ${pNum}`, sz: subSz, bold: true, clr: '0F766E' });
            }
            if ((isAi || isTobeNew) && s.manualWork && s.manualWork !== '無須人工') {
              lines.push({ text: `覆核：${shortTxt(s.manualWork, 28)}`, sz: Math.max(540, subSz - 20), bold: false, clr: '475569' });
            } else if (!isAi && !isTobeNew && s.asIsReview) {
              lines.push({ text: `覆核：${shortTxt(s.asIsReview, 28)}`, sz: Math.max(540, subSz - 20), bold: false, clr: '475569' });
            }
          }
          const id = pushBox({ x: colX + 70000, y: curY, cx: colW - 140000, cy: h, geom: 'roundRect', fill, line, lines });
          topId = id;
          bottomId = id;
        } else if (blk.type === 'branch') {
          const br = blk.branch;
          const isParallel = br.kind === 'parallel';
          const paths = br.paths || [];
          const pCount = paths.length;
          const hasCustomCond = Boolean((br.condition || '').trim());
          const isCleanParallel = !hasCustomCond;
          let condId = null;
          let condBottomY = curY;
          let innerTop = curY + 70000;
          let innerH = Math.max(160000, h - 140000);

          if (!isCleanParallel) {
            const condH = Math.max(165000, Math.min(205000, Math.round(h * 0.19)));
            const condTxt = (isParallel ? '∥ ' : '◇ ') + shortTxt(br.condition || (isParallel ? '同時進行' : '依條件分流'), 28);
            condId = pushBox({
              x: colX + 120000, y: curY, cx: colW - 240000, cy: condH,
              geom: 'roundRect', fill: isParallel ? 'E0E7FF' : 'E0F2FE',
              line: isParallel ? '6366F1' : '38BDF8', lineW: 9525,
              lines: [{ text: condTxt, sz: Math.min(760, subSz + 40), bold: true, clr: isParallel ? '3730A3' : '0369A1' }]
            });
            condBottomY = curY + condH;
            innerTop = condBottomY + 95000;
            innerH = Math.max(160000, h - condH - 165000);
          }

          const forkY = isCleanParallel ? (curY + 15000) : (condBottomY + 42000);
          const mergeY = curY + h - 25000;
          const trackTops = [];
          const trackBottoms = [];
          topId = condId || -1;
          bottomId = -1;

          const subGap = 55000;
          const subW = Math.floor((colW - 110000 - subGap * (pCount - 1)) / pCount);
          const lblMax = pCount === 3 ? 12 : 18;
          const stepMax = pCount === 3 ? 18 : 28;
          paths.forEach((p, pi) => {
            const sx = colX + 55000 + pi * (subW + subGap);
            const scx = sx + subW / 2;
            const letter = String.fromCharCode(65 + pi);
            if (p.skipPath) {
              const rawLblSkip = (p.label || '').trim();
              if (rawLblSkip) {
                const lblHSkip = Math.max(145000, Math.min(170000, Math.round(innerH * 0.2)));
                pushBox({
                  x: sx, y: innerTop, cx: subW, cy: lblHSkip,
                  geom: 'roundRect', fill: isParallel ? 'C7D2FE' : 'CCFBF1', line: null,
                  lines: [{ text: shortTxt(`${letter}:${rawLblSkip}`, lblMax), sz: Math.max(600, subSz - 20), bold: true, clr: isParallel ? '312E81' : '0F766E' }]
                });
                trackTops.push({ scx, topY: innerTop });
                if (!p.endsFlow) trackBottoms.push({ scx, bottomY: innerTop + lblHSkip });
              } else {
                // 無額外步驟且無標籤：從分叉橫線一路直線貫穿至匯流橫線
                trackTops.push({ scx, topY: forkY, isSkip: true });
                if (!p.endsFlow) trackBottoms.push({ scx, bottomY: forkY, isSkip: true });
              }
              return;
            }
            const visSteps = (p.steps || []).filter(bs => kind === 'asis' ? bs.stage !== 'tobe_only' : bs.stage !== 'asis_only');
            const rawLbl = (p.label || '').trim();
            const firstStepName = (visSteps[0]?.name || '').trim();
            const firstStepAiHelp = (visSteps[0]?.aiHelp || '').trim();
            const promoteLabelToStep = Boolean(rawLbl && visSteps.length === 1 && !firstStepName && !firstStepAiHelp);
            const skipParallelLbl = !rawLbl || promoteLabelToStep || (firstStepName && rawLbl === firstStepName);
            const lblH = skipParallelLbl ? 0 : Math.max(155000, Math.min(180000, Math.round(innerH * 0.22)));
            if (!skipParallelLbl) {
              pushBox({
                x: sx, y: innerTop, cx: subW, cy: lblH,
                geom: 'roundRect', fill: isParallel ? 'C7D2FE' : 'CCFBF1', line: null,
                lines: [{ text: shortTxt(`${letter}:${rawLbl || letter}`, lblMax), sz: Math.max(600, subSz - 20), bold: true, clr: isParallel ? '312E81' : '0F766E' }]
              });
            }
            const renderItems = [];
            visSteps.forEach((bs, bi) => {
              const effBs = (promoteLabelToStep && bi === 0) ? Object.assign({}, bs, { name: rawLbl }) : bs;
              renderItems.push({ kind: 'step', bs: effBs, bi });
              if (bs.branch && Array.isArray(bs.branch.paths) && bs.branch.paths.length) {
                renderItems.push({ kind: 'subbranch', subBr: bs.branch });
              }
            });
            const endSlotH = p.endsFlow ? Math.min(165000, Math.round(innerH * 0.16)) : 0;
            const endArrowH = p.endsFlow ? 60000 : 0;
            const lblGap = skipParallelLbl ? 0 : 26000;
            const stepsAreaH = Math.max(100000, innerH - lblH - lblGap - endSlotH - endArrowH);
            const sCount = Math.max(1, renderItems.length);
            const sGap = sCount > 1 ? 45000 : 0;
            const usableH = Math.max(95000, stepsAreaH - sGap * (sCount - 1));
            const estBranchItemWeight = (item) => {
              if (item.kind === 'subbranch') return 1.5;
              const bs = item.bs || {};
              const txtAsIs = [bs.name, bs.action].filter(Boolean).join('\n');
              const txtToBe = (bs.aiHelp || bs.name || '');
              const refTxt = txtToBe.length >= txtAsIs.length ? txtToBe : txtAsIs;
              const explicitLines = String(refTxt || '').split('\n').reduce((acc, l) => acc + Math.max(1, Math.ceil(l.length / 11)), 0);
              const extraLines = (bs.pain && bs.pain !== '無明顯痛點' ? 1 : 0) + (bs.manualWork && bs.manualWork !== '無須人工' ? 1 : 0);
              return Math.max(1.0, Math.min(4.5, (explicitLines + extraLines) * 0.52));
            };
            const itemWeights = renderItems.map(estBranchItemWeight);
            const totalItemW = itemWeights.reduce((a, b) => a + b, 0) || 1;
            const itemHeights = itemWeights.map(w => Math.max(115000, Math.floor((usableH * w) / totalItemW)));
            const sBoxH = Math.max(95000, Math.floor(usableH / sCount));
            let sy = innerTop + lblH + lblGap;
            let lastSubId = null;
            let lastSubBottomY = sy;
            if (!renderItems.length) {
              lastSubId = pushBox({
                x: sx, y: sy, cx: subW, cy: sBoxH,
                geom: 'roundRect', fill: 'F1F5F9', line: 'CBD5E1', lineDash: 'dash', lineW: 9525,
                lines: [{ text: kind === 'asis' ? '現行無此步' : 'AI後省略', sz: subSz, bold: false, clr: '64748B' }]
              });
              sy += sBoxH;
              lastSubBottomY = sy;
            } else {
              const subNodes = [];
              renderItems.forEach((item, ri) => {
                const curBoxH = itemHeights[ri] || sBoxH;
                if (item.kind === 'subbranch') {
                  const subBr = item.subBr;
                  const subPar = subBr.kind === 'parallel';
                  const subCond = shortTxt(subBr.condition || (subPar ? '同時進行' : '依條件分流'), stepMax);
                  const subLines = [{
                    text: `↳ ${subPar ? '∥ ' : '◇ '}${subCond}`,
                    sz: subSz, bold: true, clr: subPar ? '3730A3' : '0369A1'
                  }];
                  (subBr.paths || []).forEach((sp, spi) => {
                    const sLet = String.fromCharCode(65 + spi);
                    const sLbl = (sp.label || (subPar ? `項目${sLet}` : `情境${sLet}`)).trim();
                    const sNames = (sp.steps || [])
                      .filter(sbs => kind === 'asis' ? sbs.stage !== 'tobe_only' : sbs.stage !== 'asis_only')
                      .map(sbs => ((kind === 'tobe' && sbs.isAiAssisted && (sbs.aiHelp || '').trim()) ? sbs.aiHelp : sbs.name) || '')
                      .filter(Boolean).join('→');
                    subLines.push({
                      text: shortTxt(`${sLet}:${sLbl}${sNames ? '→' + sNames : ''}`, stepMax + 4),
                      sz: subSz, bold: false, clr: '334155'
                    });
                  });
                  const subId = pushBox({
                    x: sx + 14000, y: sy, cx: Math.max(60000, subW - 28000), cy: curBoxH,
                    geom: 'roundRect', fill: subPar ? 'EEF2FF' : 'F0F9FF',
                    line: subPar ? '818CF8' : '38BDF8', lineDash: 'dash', lineW: 9525, lines: subLines
                  });
                  subNodes.push({ id: subId, topY: sy, bottomY: sy + curBoxH });
                  sy += curBoxH + (ri < renderItems.length - 1 ? sGap : 0);
                  return;
                }
                const { bs, bi } = item;
                const pn = painMap?.byStep?.get(bs) || 0;
                const bNew = (kind === 'tobe' && bs.stage === 'tobe_only');
                const bAi = (kind === 'tobe' && !!bs.isAiAssisted);
                const bFill = (bNew && bAi) ? 'DBEAFE' : (bAi ? 'D6F8EC' : (kind === 'asis' && pn ? 'FFF7F7' : 'FFFFFF'));
                const bLine = (bNew && bAi) ? '2563EB' : (bAi ? '009E9A' : (kind === 'asis' && pn ? 'E11D48' : '94A3B8'));
                const rawAsIsText = (() => {
                  const nm = (bs.name || '').trim();
                  const ac = (bs.action || '').trim();
                  if (ac && ac !== nm) return ac.startsWith(nm) ? ac : (nm ? `${nm}\n${ac}` : ac);
                  return nm || `步驟${bi + 1}`;
                })();
                const bPrefix = (bNew && bAi) ? '[AI新增] ' : (bNew ? '[新增] ' : (bAi ? '[AI] ' : ''));
                const bPrimary = (bAi && (bs.aiHelp || '').trim())
                  ? shortTxt(bs.aiHelp, 120, true)
                  : shortTxt(rawAsIsText, 120, true);
                const bSys = (bs.system && bPrimary.length < 40) ? ` [${shortTxt(bs.system, 10)}]` : '';
                const bLines = [{
                  text: bPrefix + bPrimary + bSys,
                  sz: titleSz, bold: true, clr: (bNew && bAi) ? '1E3A8A' : (bAi ? '0F5156' : '0F172A')
                }];
                if (kind === 'asis' && pn) {
                  bLines.push({ text: `▲痛點${pn}`, sz: subSz, bold: true, clr: 'B91C1C' });
                } else if (bAi && pn) {
                  bLines.push({ text: `✓ 改善痛點 ${pn}`, sz: subSz, bold: true, clr: '0F766E' });
                }
                if (bAi && bs.manualWork && bs.manualWork !== '無須人工' && curBoxH >= 220000) {
                  bLines.push({ text: `覆核：${shortTxt(bs.manualWork, 20)}`, sz: subSz, bold: false, clr: '475569' });
                }
                const subId = pushBox({ x: sx, y: sy, cx: subW, cy: curBoxH, geom: 'roundRect', fill: bFill, line: bLine, lineW: 9525, lines: bLines });
                subNodes.push({ id: subId, topY: sy, bottomY: sy + curBoxH });
                sy += curBoxH + (ri < renderItems.length - 1 ? sGap : 0);
              });
              for (let si = 0; si < subNodes.length - 1; si++) {
                out.push(makeArrow({
                  x: scx,
                  y1: subNodes[si].bottomY,
                  y2: subNodes[si + 1].topY,
                  w: 9525,
                  fromId: subNodes[si].id,
                  toId: subNodes[si + 1].id
                }));
              }
              lastSubId = subNodes[subNodes.length - 1].id;
              lastSubBottomY = subNodes[subNodes.length - 1].bottomY;
            }
            if (p.endsFlow && endSlotH) {
              const endY = innerTop + innerH - endSlotH;
              const endPillId = pushBox({
                x: sx + subW * 0.15, y: endY, cx: subW * 0.7, cy: endSlotH,
                geom: 'roundRect', fill: '0F766E', line: null,
                lines: [{ text: '完成', sz: 620, bold: true, clr: 'FFFFFF' }]
              });
              if (endY - lastSubBottomY > 22000 && lastSubId != null) {
                out.push(makeArrow({
                  x: scx,
                  y1: lastSubBottomY,
                  y2: endY,
                  w: 9525,
                  fromId: lastSubId,
                  toId: endPillId
                }));
              }
            }
            trackTops.push({ scx, topY: innerTop });
            if (!p.endsFlow) {
              trackBottoms.push({ scx, bottomY: lastSubBottomY });
            }
          });
          branchMeta = {
            isCleanParallel,
            condId,
            condTopY: curY,
            condBottomY,
            forkY,
            mergeY,
            trackTops,
            trackBottoms
          };
        }

        const hasNextArrow = (bi < blocks.length - 1 && !(blk.type === 'branch' && blk.allEnds) && blk.type !== 'note');
        blockMeta.push({ topId, bottomId, topY: curY, bottomY: curY + h, hasNextArrow, branchMeta });
        curY += h + (hasNextArrow ? arrowH : 0);
      });

      // 繪製有條件盒的分支內部分叉線（條件盒底部 → 各軌頂部）
      blockMeta.forEach((m) => {
        const bm = m.branchMeta;
        if (!bm || bm.isCleanParallel || !bm.trackTops.length) return;
        const xs = bm.trackTops.map(t => t.scx);
        const minX = Math.min(...xs);
        const maxX = Math.max(...xs);
        out.push(makeArrow({ x: cx, y1: bm.condBottomY, y2: bm.forkY, hasHead: false }));
        if (maxX - minX > 10000) {
          out.push(makeHLine({ x1: minX, x2: maxX, y: bm.forkY }));
        }
        bm.trackTops.forEach(t => {
          if (t.isSkip) return;
          out.push(makeArrow({ x: t.scx, y1: bm.forkY, y2: t.topY, hasHead: true }));
        });
      });

      for (let bi = 0; bi < blockMeta.length - 1; bi++) {
        const curM = blockMeta[bi];
        if (!curM.hasNextArrow || curM.bottomId == null) continue;
        let nextIdx = bi + 1;
        while (nextIdx < blockMeta.length && blockMeta[nextIdx].topId == null) {
          nextIdx += 1;
        }
        const nextM = blockMeta[nextIdx];
        if (!nextM || nextM.topId == null) continue;

        const curBm = curM.branchMeta;
        const nextBm = nextM.branchMeta;

        // 計算起點 (fromY)：若上一塊是分支，先將各未結束軌道以正交線匯流至 mergeY
        let stemStartY = curM.bottomY;
        let stemFromId = curM.bottomId > 0 ? curM.bottomId : null;
        if (curBm) {
          if (!curBm.trackBottoms.length) continue;
          const bxs = curBm.trackBottoms.map(t => t.scx);
          const minBx = Math.min(...bxs);
          const maxBx = Math.max(...bxs);
          curBm.trackBottoms.forEach(t => {
            out.push(makeArrow({ x: t.scx, y1: t.bottomY, y2: curBm.mergeY, hasHead: false }));
          });
          if (maxBx - minBx > 10000) {
            out.push(makeHLine({ x1: minBx, x2: maxBx, y: curBm.mergeY }));
          }
          stemStartY = curBm.mergeY;
          stemFromId = null;
        }

        // 連接至下一塊：若下一塊是無條件盒的分支，畫正交分叉箭頭至各軌頂部
        if (nextBm && nextBm.isCleanParallel && nextBm.trackTops.length) {
          const txs = nextBm.trackTops.map(t => t.scx);
          const minTx = Math.min(...txs);
          const maxTx = Math.max(...txs);
          out.push(makeArrow({ x: cx, y1: stemStartY, y2: nextBm.forkY, hasHead: false }));
          if (maxTx - minTx > 10000) {
            out.push(makeHLine({ x1: minTx, x2: maxTx, y: nextBm.forkY }));
          }
          nextBm.trackTops.forEach(t => {
            if (t.isSkip) return;
            out.push(makeArrow({ x: t.scx, y1: nextBm.forkY, y2: t.topY, hasHead: true }));
          });
        } else {
          out.push(makeArrow({
            x: cx,
            y1: stemStartY,
            y2: nextM.topY,
            fromId: stemFromId,
            toId: nextM.topId > 0 ? nextM.topId : null
          }));
        }
      }
    };

    buildColumn('asis', asisX);
    buildColumn('tobe', tobeX);

    pushBox({
      x: 5760000, y: 6260000, cx: 6145200, cy: 210000,
      geom: 'rect', fill: null, line: null,
      lines: [{ text: '※ 以上流程圖為可編輯原生物件，複雜跨線或迴圈可直接於 PowerPoint 拖曳微調', sz: 720, bold: false, clr: '64748B', align: 'ctr' }]
    });

    return out.join('');
  }

  function buildMentorPptxFlowchartXml(mentor) {
    const m = mentor || {};
    let nextId = 500;
    const shortTxt = (str, maxLen) => {
      const s = String(str || '').replace(/\r\n?/g, '\n').replace(/\u000B/g, '\n').replace(/\s+/g, ' ').trim();
      if (!s) return '';
      return s.length <= maxLen ? s : s.slice(0, Math.max(1, maxLen - 1)) + '…';
    };
    const pushBox = ({ x, y, cx, cy, fill = 'FFFFFF', line = '94A3B8', lineW = 12700, lines = [], anchor = 'ctr' }) => {
      const id = nextId++;
      const padX = 64000;
      const padY = 24000;
      const usableW = Math.max(120000, cx - padX);
      const usableH = Math.max(60000, cy - padY);
      const estTotalH = (scale) => {
        let total = 0;
        lines.forEach(ln => {
          const sz = Math.max(520, Math.round((ln.sz || 820) * scale));
          const charW = sz * 135;
          const charsPerLine = Math.max(4, Math.floor(usableW / Math.max(1, charW)));
          const segs = String(ln.text || '').split('\n');
          segs.forEach(seg => {
            total += Math.max(1, Math.ceil(Math.max(1, seg.length) / charsPerLine)) * (sz * 155);
          });
        });
        return total;
      };
      let scale = 1.0;
      while (scale > 0.62 && estTotalH(scale) > usableH) scale -= 0.06;
      const paras = lines.map(ln => {
        const sz = Math.max(520, Math.round((ln.sz || 820) * scale));
        const b = ln.bold ? '1' : '0';
        const clr = ln.clr || '1F2937';
        const align = ln.align || 'l';
        return `<a:p><a:pPr algn="${align}"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="zh-TW" altLang="en-US" sz="${sz}" b="${b}"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(ln.text)}</a:t></a:r></a:p>`;
      }).join('');
      const fillXml = fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : '<a:noFill/>';
      const lnXml = line ? `<a:ln w="${lineW}"><a:solidFill><a:srgbClr val="${line}"/></a:solidFill></a:ln>` : '<a:ln><a:noFill/></a:ln>';
      out.push(`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="MentorNode ${id}"/><p:cNvSpPr txBox="0"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(cx)}" cy="${Math.round(cy)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst></a:prstGeom>${fillXml}${lnXml}</p:spPr><p:txBody><a:bodyPr vert="horz" wrap="square" lIns="56000" tIns="28000" rIns="56000" bIns="28000" anchor="${anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`);
      return id;
    };
    const pushArrow = (x, y1, y2, fromId, toId) => {
      const id = nextId++;
      const cy = Math.max(10000, Math.round(y2 - y1));
      out.push(`<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="MentorArrow ${id}"/><p:cNvCxnSpPr><a:stCxn id="${fromId}" idx="2"/><a:endCxn id="${toId}" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y1)}"/><a:ext cx="0" cy="${cy}"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="14000"><a:solidFill><a:srgbClr val="0F766E"/></a:solidFill><a:tailEnd type="triangle" w="med" len="med"/></a:ln></p:spPr></p:cxnSp>`);
    };

    const out = [];
    const x = 5840000;
    const cx = 5980000;
    const centerX = x + cx / 2;

    pushBox({
      x, y: 1285000, cx, cy: 270000,
      fill: '0F766E', line: null,
      lines: [{ text: 'AI Mentor 對練機器人｜4 階段專屬架構', sz: 980, bold: true, clr: 'FFFFFF', align: 'ctr' }]
    });

    const stages = [
      { title: '① 訓練目的', desc: shortTxt(m.stage1Goal, 110) || '（待填寫訓練目的）', fill: 'F0FDFA', line: '0D9488', titleClr: '0F766E' },
      { title: '② 課程素材準備', desc: shortTxt(m.stage2Materials, 110) || '（待填寫課程素材準備）', fill: 'FFFFFF', line: '94A3B8', titleClr: '0F172A' },
      { title: '③ AI 學員對話訓練', desc: shortTxt(m.stage3Training, 110) || '（待填寫 AI 學員對話訓練情境）', fill: 'D6F8EC', line: '009E9A', titleClr: '0F5156' },
      { title: '④ 訓練結果檢視與追蹤', desc: shortTxt(m.stage4Review, 110) || '（待填寫訓練結果檢視與追蹤）', fill: 'EFF6FF', line: '2563EB', titleClr: '1E3A8A' }
    ];

    const boxH = 680000;
    const gapH = 125000;
    let curY = 1645000;
    const boxIds = [];
    stages.forEach((st, idx) => {
      const id = pushBox({
        x, y: curY, cx, cy: boxH,
        fill: st.fill, line: st.line, lineW: 12700,
        lines: [
          { text: st.title, sz: 880, bold: true, clr: st.titleClr, align: 'l' },
          { text: st.desc, sz: 760, bold: false, clr: '334155', align: 'l' }
        ]
      });
      boxIds.push(id);
      if (idx > 0) {
        pushArrow(centerX, curY - gapH, curY, boxIds[idx - 1], id);
      }
      curY += boxH + (idx < stages.length - 1 ? gapH : 0);
    });

    const topic = shortTxt(m.courseTopic, 60) || '（待填寫課程主題）';
    const cnt = String(m.courseCount ?? '').trim() ? `${String(m.courseCount).trim()} 堂` : '待填';
    const mats = _formatMentorMats(m) || '（待勾選教材形式）';
    pushBox({
      x, y: 4920000, cx, cy: 1240000,
      fill: 'F8FAFC', line: 'CBD5E1', lineW: 12700,
      lines: [
        { text: '【期望上線課程資料】', sz: 880, bold: true, clr: '0E6F86', align: 'l' },
        { text: `• 課程主題：${topic}`, sz: 780, bold: false, clr: '1F2937', align: 'l' },
        { text: `• 預計建課堂數：${cnt}`, sz: 780, bold: false, clr: '1F2937', align: 'l' },
        { text: `• 現有教材形式：${shortTxt(mats, 80)}`, sz: 780, bold: false, clr: '1F2937', align: 'l' }
      ]
    });

    pushBox({
      x: 5760000, y: 6260000, cx: 6145200, cy: 210000,
      fill: null, line: null,
      lines: [{ text: '※ 以上 4 階段架構與課程摘要為可編輯原生物件，可直接於 PowerPoint 拖曳微調', sz: 720, bold: false, clr: '64748B', align: 'ctr' }]
    });

    return out.join('');
  }

  function stripOldBusinessFlowShapes(xml) {
    const isFlowRegion = (tagXml) => {
      const m = tagXml.match(/<a:off\s+x="(\d+)"\s+y="(\d+)"/);
      if (!m) return false;
      const x = Number(m[1]);
      const y = Number(m[2]);
      return x >= 5760000 && y >= 1250000 && y < 6500000;
    };
    xml = xml.replace(/<p:sp\b[\s\S]*?<\/p:sp>/g, (blk) => (isFlowRegion(blk) ? '' : blk));
    xml = xml.replace(/<p:cxnSp\b[\s\S]*?<\/p:cxnSp>/g, (blk) => (isFlowRegion(blk) ? '' : blk));
    return xml;
  }

  function fillPptxBusinessSlide(xml, data, ovfTracker = null) {
    const steps = (data.workflowSteps && data.workflowSteps.length) ? data.workflowSteps : [];
    const entryBranch = data.workflowEntryBranch || null;
    const hasCustomFlow = steps.length > 0 || Boolean(entryBranch);
    const isExclMentor = _isMentorExcl(S);

    if (isExclMentor) {
      xml = xml.replace('流程說明（現行 Asis ／ 導入後 Tobe）', 'AI Mentor 對練機器人｜4 階段專屬架構與課程資料');
    } else if (!hasCustomFlow) {
      xml = xml.replace('流程說明（現行 Asis ／ 導入後 Tobe）', '流程說明（現行 Asis ／ 導入後 Tobe｜架構示意圖）');
    }

    // 業務現況說明 Table: 工作職掌 (Row 1) - 頂端自動帶出【單位】與選填【目標】
    const rawUserText = data.isSplitRoles ? data.summaryRoles : (data.usersDesc || '（待填寫使用者工作職掌）');
    const headLines = [];
    if (data.unitFull) headLines.push(`【單位】${data.unitFull}`);
    if (data.projectGoal) headLines.push(`【目標】${data.projectGoal}`);
    const fullRow1Lines = headLines.concat(rawUserText.split('\n')).filter(Boolean);
    let uLines = fullRow1Lines;
    let uOvfEntry = null;
    if (ovfTracker && fullRow1Lines.length) {
      const fullDutyForAppendix = [
        data.unitFull ? `【單位】${data.unitFull}` : '',
        data.projectGoal ? `【專案目標】${data.projectGoal}` : '',
        data.usersDesc || ''
      ].filter(Boolean).join('\n');
      const fit = ovfTracker.fitLines(fullRow1Lines, {
        maxLines: 7, colW: 3400000, sz: 920,
        sourceLabel: '業務現況「工作職掌與目標」完整說明',
        fullTextOverride: fullDutyForAppendix
      });
      uLines = fit.lines;
      uOvfEntry = fit.entry;
    }
    const uParas = uLines.map(line => {
      const isHead = line.startsWith('【單位】') || line.startsWith('【目標】') || line.includes('各角色詳細職掌已自動拆分');
      const sz = (line.startsWith('【單位】') || line.startsWith('【目標】')) ? '930' : (isHead ? '880' : '920');
      const clr = isHead ? '0E6F86' : '1F2937';
      const b = isHead ? '1' : '0';
      return `<a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="${sz}" b="${b}"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(line)}</a:t></a:r></a:p>`;
    }).join('') + (uOvfEntry ? ovfTracker.makeRedRefPara(uOvfEntry, '780') : '');
    xml = xml.replace(/(<a:tc\b[^>]*>(?:(?!<a:tc\b)[\s\S])*?<a:t>工作職掌<\/a:t>[\s\S]*?<\/a:tc>\s*<a:tc\b[^>]*>[\s\S]*?<a:txBody>)([\s\S]*?)(<\/a:txBody>)/, (m, p1, oldBody, p3) => {
      return `${p1}<a:bodyPr/><a:lstStyle/>${uParas}${p3}`;
    });

    // 現行工作流程 (Row 2) - 支援多行防破版與紅字附錄頁碼
    if (data.flowDesc) {
      const flowFit = ovfTracker
        ? ovfTracker.fitText(data.flowDesc, {
            maxChars: 170, maxLines: 6, colW: 3400000, sz: 920,
            sourceLabel: '現行工作流程完整說明',
            fullTextOverride: data.flowDescFull || data.flowDesc
          })
        : { text: data.flowDesc, entry: null };
      if (flowFit.entry && xml.includes('（待填寫現行作業流程）')) {
        const fParas = flowFit.text.split('\n').map(l => makePptxPara(l, '920')).join('')
          + ovfTracker.makeRedRefPara(flowFit.entry, '780');
        xml = replacePptxPlaceholderCell(xml, '（待填寫現行作業流程）', fParas);
      } else {
        const flowEsc = xmlEscape(flowFit.text);
        xml = xml.replace(/(<a:t>)(?:（待填寫現行作業流程）|接收進件照會名單 → 人工登入多套徵審核心主機比對歷史紀錄與跨行通報 → 手動比對並撰寫照會檢核摘要與異常註記。|理專臨櫃服務客戶時，需頻繁翻查數十份內部 PDF 規章與信託問答集 ➔ 透過 KM 2.0 知識助理秒級搜尋正確法規條文與業務流程。)(<\/a:t>)/, (_, p1, p2) => `${p1}${flowEsc}${p2}`);
        xml = xml.replace('（待填寫現行作業流程）', () => flowEsc);
      }
    }

    // 現行作業痛點 (Row 3) - 支援多行防破版與紅字附錄頁碼
    const painText = data.painDesc || '（待填寫現行作業痛點）';
    const painFit = ovfTracker
      ? ovfTracker.fitText(painText, {
          maxChars: 170, maxLines: 6, colW: 3400000, sz: 920,
          sourceLabel: '現行作業痛點完整說明',
          fullTextOverride: data.painDescFull || painText
        })
      : { text: painText, entry: null };
    if (painFit.entry && xml.includes('（待填寫現行作業痛點）')) {
      const pParas = painFit.text.split('\n').map(l => makePptxPara(l, '920')).join('')
        + ovfTracker.makeRedRefPara(painFit.entry, '780');
      xml = replacePptxPlaceholderCell(xml, '（待填寫現行作業痛點）', pParas);
    } else {
      const painEsc = xmlEscape(painFit.text);
      xml = xml.replace(/(<a:t>)(?:（待填寫現行作業痛點）|1\. 多系統切換繁瑣，單筆照會需人工耗費 25 分鐘。)(<\/a:t>)/, (_, p1, p2) => `${p1}${painEsc}${p2}`);
      xml = xml.replace('（待填寫現行作業痛點）', () => painEsc);
    }

    // 調整左表起始高度與 FTE 基準註腳間距，避免長文時表格底緣碰到註腳
    xml = xml.replace(/(<a:off x="287999" y=")1267200(")/, '$11245000$2');
    xml = xml.replace(/(<a:off x="288000" y=")6390000(")/, '$16485000$2');

    // 影響範圍（新版直式 3 列：人員 / 時間 / 效益）
    const timeVal = data.timeVal || '待評估';
    const timeSub = data.timeSub || '';
    const benVal = data.benefitVal || '待評估';
    const benSub = data.benefitSub || '';
    const benQualFull = data.benefitQualFull || data.benefitQual || '';
    if (xml.includes('（待填寫影響人員）')) {
      const uVal = data.userVal || '待評估';
      const uSub = data.userBreakdown || '';
      const uFit = ovfTracker && uSub
        ? ovfTracker.fitText(uSub, { maxChars: 60, maxLines: 3, colW: 2600000, sz: 800, sourceLabel: '影響人員完整角色清單' })
        : { text: uSub, entry: null };
      const uCellParas = makePptxPara(uVal, '1020', '1', '11676F')
        + (uFit.text ? makePptxPara(uFit.text, '800', '0', '334155') : '')
        + (uFit.entry ? ovfTracker.makeRedRefPara(uFit.entry, '750') : '');
      xml = replacePptxPlaceholderCell(xml, '（待填寫影響人員）', uCellParas);
    }
    if (xml.includes('（待填寫影響時間）')) {
      const tFit = ovfTracker && timeSub
        ? ovfTracker.fitText(timeSub, { maxChars: 65, maxLines: 3, colW: 2600000, sz: 820, sourceLabel: '作業時間節省說明' })
        : { text: timeSub, entry: null };
      const tParas = makePptxPara('作業時間 每月總工時', '820', '0', '64748B')
        + makePptxPara(timeVal, '1020', '1', '11676F')
        + (tFit.text ? makePptxPara(tFit.text, '820', '0', '134E55') : '')
        + (tFit.entry ? ovfTracker.makeRedRefPara(tFit.entry, '750') : '');
      xml = replacePptxPlaceholderCell(xml, '（待填寫影響時間）', tParas);
    }
    if (xml.includes('（待填寫影響效益）')) {
      const benLines = [];
      if (benSub) benLines.push(benSub);
      if (benQualFull) benLines.push(benQualFull.startsWith('質化效益：') ? benQualFull : `質化效益：${benQualFull}`);
      let subHtml = '';
      if (ovfTracker && benLines.length) {
        const bFit = ovfTracker.fitLines(benLines, {
          maxLines: 4, colW: 2800000, sz: 800,
          sourceLabel: '預期效益與質化效益完整說明'
        });
        subHtml = bFit.lines.map((ln, idx) =>
          makePptxPara(ln, idx === 0 && benSub ? '820' : '780', '0', idx === 0 && benSub ? '134E55' : '334155')
        ).join('') + (bFit.entry ? ovfTracker.makeRedRefPara(bFit.entry, '750') : '');
      } else {
        subHtml = (benSub ? makePptxPara(benSub, '820', '0', '134E55') : '')
          + (data.benefitQual ? makePptxPara(data.benefitQual, '780', '0', '334155') : '');
      }
      const bParas = makePptxPara('預期效益 每年預估節省', '820', '0', '64748B')
        + makePptxPara(benVal, '1020', '1', '11676F')
        + subHtml;
      xml = replacePptxPlaceholderCell(xml, '（待填寫影響效益）', bParas);
    }

    const shortBox = (str, maxLen) => {
      const s = String(str || '').trim();
      if (!s) return '';
      return s.length <= maxLen ? s : s.slice(0, Math.max(1, maxLen - 1)) + '…';
    };

    if (isExclMentor) {
      const stripped = stripOldBusinessFlowShapes(xml);
      const mentorFlowXml = buildMentorPptxFlowchartXml(S.mentor || {});
      return stripped.replace('</p:spTree>', `${mentorFlowXml}</p:spTree>`);
    }

    if (!hasCustomFlow) {
      xml = xml.replace('<a:t>現行：待確認</a:t>', '<a:t>現行作業（示意｜待需求單位確認）</a:t>');
      xml = xml.replace('<a:t>AI 導入後：待確認</a:t>', '<a:t>AI 導入後（示意｜以實際評估為準）</a:t>');
      xml = xml.replace(/<a:t>臨櫃諮詢進件<\/a:t>/g, '<a:t>業務進件（示意）</a:t>');
      xml = xml.replace('<a:t>翻查規章手冊</a:t>', '<a:t>現行作業（待確認）</a:t>');
      xml = xml.replace('<a:t>多版本人工比對</a:t>', '<a:t>人工檢索整理（示意）</a:t>');
      xml = xml.replace('<a:t>手動回覆條文</a:t>', '<a:t>人工回覆（示意）</a:t>');
      xml = xml.replace('<a:t>人工處理</a:t>', '<a:t>現行作業（待確認）</a:t>');
      xml = xml.replace('<a:t>人工比對</a:t>', '<a:t>人工處理（待確認）</a:t>');
      xml = xml.replace('<a:t>手動回覆</a:t>', '<a:t>人工完成（示意）</a:t>');
      xml = xml.replace(/徵審系統/g, '知識庫／現行系統');
      xml = xml.replace('現行作業痛點說明', xmlEscape(shortBox(data.painDesc || '待需求單位確認現行痛點', 36)));
      xml = xml.replace('規章繁多分佈多處', xmlEscape(shortBox(data.painDesc || '待需求單位確認現行痛點', 36)));
      xml = xml.replace('<a:t>KM 2.0 語意檢索</a:t>', '<a:t>KM 2.0 檢索（示意）</a:t>');
      xml = xml.replace('<a:t>規章步驟秒級呈現</a:t>', '<a:t>輔助彙整條文（示意）</a:t>');
      xml = xml.replace('<a:t>快速專業答覆</a:t>', '<a:t>人員確認回覆（示意）</a:t>');
      xml = xml.replace('<a:t>AI 智能輔助</a:t>', '<a:t>AI 輔助（示意）</a:t>');
      xml = xml.replace('<a:t>系統自動比對</a:t>', '<a:t>AI 處理（示意）</a:t>');
      xml = xml.replace('<a:t>快速完成</a:t>', '<a:t>人員確認（示意）</a:t>');
      return xml;
    }

    const painMap = typeof computeWorkflowPainMap === 'function'
      ? computeWorkflowPainMap(steps, entryBranch)
      : { byStep: new Map(), byCode: {}, count: 0 };
    const branchOn = typeof isBranchEnabled === 'function' ? isBranchEnabled() : true;
    const stripped = stripOldBusinessFlowShapes(xml);
    const flowXml = buildNativePptxFlowchartXml(steps, entryBranch, painMap, branchOn);
    return stripped.replace('</p:spTree>', `${flowXml}</p:spTree>`);
  }

  function makeKmCell(text, bold, sz, align, bgHex, textHex, gridSpan, ovf) {
    const sp = gridSpan ? ` gridSpan="${gridSpan}"` : '';
    const b = bold ? '1' : '0';
    let finalText = String(text ?? '');
    let ovfEntry = null;
    if (ovf && ovf.tracker && finalText.trim() && finalText.trim() !== '—') {
      const fit = ovf.tracker.fitText(finalText, {
        maxChars: ovf.maxChars || 200,
        maxLines: ovf.maxLines || 8,
        colW: ovf.colW || 2400000,
        sz: Number(sz) || 950,
        sourceLabel: ovf.sourceLabel || '附件明細表欄位'
      });
      finalText = fit.text;
      ovfEntry = fit.entry;
    }
    const rawLines = finalText.split(/\r?\n/);
    const lines = rawLines.length ? rawLines : [''];
    const paras = lines.map(line =>
      `<a:p><a:pPr algn="${align}"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="${sz}" b="${b}"><a:solidFill><a:srgbClr val="${textHex}"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(line)}</a:t></a:r></a:p>`
    ).join('') + (ovfEntry ? ovf.tracker.makeRedRefPara(ovfEntry, String(Math.min(820, Number(sz) || 850)), align) : '');
    return `<a:tc${sp}><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody><a:tcPr marL="64800" marR="64800" marT="21600" marB="21600" anchor="ctr"><a:lnL w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="9FBFC3"/></a:solidFill><a:prstDash val="solid"/></a:lnL><a:lnR w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="9FBFC3"/></a:solidFill><a:prstDash val="solid"/></a:lnR><a:lnT w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="9FBFC3"/></a:solidFill><a:prstDash val="solid"/></a:lnT><a:lnB w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="9FBFC3"/></a:solidFill><a:prstDash val="solid"/></a:lnB><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill></a:tcPr></a:tc>`;
  }

  /* ================= 動態列高估算與自動分頁引擎 (D04, D05, D06) ================= */
  const PPT_OCR_TABLE_MAX_BODY_H = 4550000; // 投影片總高 6,858,000 EMU，表頭起點 972,000 + 表頭 340,000 + 內容 4,550,000 = 5,862,000（距頁尾色帶保留 > 35pt 緩衝）

  function safePptCellText(text, maxChars = 260) {
    const s = String(text ?? '').trim();
    if (!s) return '—';
    return s.length > maxChars ? s.slice(0, maxChars - 1) + '…' : s;
  }

  function estimatePptCellLines(text, colW, sz = 950) {
    const pt = sz / 100;
    const emuPerPt = 12700;
    const usableW = Math.max(140000, colW - 140000);
    const paragraphs = String(text ?? '').split(/\r?\n/);
    let totalLines = 0;
    paragraphs.forEach(p => {
      if (!p) { totalLines += 1; return; }
      let widthEmu = 0;
      for (let i = 0; i < p.length; i++) {
        const code = p.charCodeAt(i);
        widthEmu += (code > 0x7f ? 1.08 : 0.6) * pt * emuPerPt;
      }
      totalLines += Math.max(1, Math.ceil(widthEmu / usableW));
    });
    return Math.max(1, totalLines);
  }

  function estimatePptRowHeight(cellsWithMeta, minRowH = 380000) {
    let maxH = minRowH;
    cellsWithMeta.forEach(({ text, colW, sz = 950 }) => {
      const lines = estimatePptCellLines(text, colW, sz);
      const lineH = Math.round((sz / 100) * 12700 * 1.42);
      const h = lines * lineH + 76000;
      if (h > maxH) maxH = h;
    });
    return Math.min(maxH, PPT_OCR_TABLE_MAX_BODY_H);
  }

  function paginatePptRowsByHeight(items, getRowHeightFn, maxBodyH = PPT_OCR_TABLE_MAX_BODY_H, reserveLastPageH = 0) {
    if (!Array.isArray(items) || !items.length) return [];
    const pages = [];
    let cur = [];
    let curH = 0;
    let startIdx = 0;
    items.forEach((item, idx) => {
      const rowH = getRowHeightFn(item, idx);
      if (cur.length > 0 && curH + rowH > maxBodyH) {
        pages.push({ rows: cur, startIdx, bodyH: curH });
        cur = [{ item, rowH }];
        curH = rowH;
        startIdx = idx;
      } else {
        cur.push({ item, rowH });
        curH += rowH;
      }
    });
    if (cur.length) pages.push({ rows: cur, startIdx, bodyH: curH });
    if (reserveLastPageH > 0 && pages.length) {
      const last = pages[pages.length - 1];
      if (last.bodyH + reserveLastPageH > maxBodyH && last.rows.length > 1) {
        const moved = last.rows.pop();
        last.bodyH -= moved.rowH;
        pages.push({ rows: [moved], startIdx: last.startIdx + last.rows.length, bodyH: moved.rowH });
      }
    }
    return pages;
  }

  function replaceSlide7Table(xml, projectName, subLabel, mainTitle, kickerLabel, descLine, newTblXml) {
    xml = fillPptxProjectName(xml, projectName, subLabel);
    xml = xml.replace(/附件一、檢索文件清單與授權規格表(?:（[^）]+）)?/g, xmlEscape(mainTitle));
    xml = xml.replace(/附件｜KM 知識檢索/g, xmlEscape(kickerLabel));
    xml = xml.replace(/檢索文件清單與權限規格說明/g, xmlEscape(descLine));
    xml = xml.replace(/(<a:xfrm><a:off x="288000" y="216000"\s*\/><a:ext cx=")5400000(" cy="413999"\s*\/><\/a:xfrm>)/, '$18200000$2');
    xml = xml.replace(/(<a:xfrm><a:off x="1818000" y="666000"\s*\/><a:ext cx=")3833999(" cy="198000"\s*\/><\/a:xfrm>)/, '$19800000$2');
    xml = xml.replace(/(<a:rPr[^>]* sz=")2200(")/g, '$11700$2');

    const tIdx = xml.indexOf('文件名稱');
    if (tIdx === -1) return xml;
    let tblStart = xml.lastIndexOf('<a:tbl>', tIdx);
    if (tblStart === -1) tblStart = xml.lastIndexOf('<a:tbl ', tIdx);
    const tblEnd = xml.indexOf('</a:tbl>', tIdx) + 8;
    if (tblStart === -1 || tblEnd === -1) return xml;
    return xml.substring(0, tblStart) + newTblXml + xml.substring(tblEnd);
  }

  function buildOcrDocSpecTableSlide(xml, projectName, attachPrefix, pageObj, pageIndex, totalPages, costSummaryLine, ovfTracker = null) {
    const pageNote = totalPages > 1 ? `（第 ${pageIndex + 1}／${totalPages} 頁）` : '';
    const title = `${attachPrefix}、辨識文件規格與串接儲存位置明細表${pageNote}`;
    const colWidths = [520000, 1920000, 1460000, 1420000, 3200000, 3096000];
    const cols = `<a:tblGrid>${colWidths.map(w => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>`;
    const headerRow = `<a:tr h="340000">
      ${makeKmCell('序號', true, 950, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('文件名稱', true, 950, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('月件數與規格', true, 950, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('單面頁數／參考成本', true, 950, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('提供端與分流（A ➔ B1 / B2）', true, 950, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('OCR 傳送與取回（B2 ➔ C ➔ D）', true, 950, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const bodyRows = pageObj.rows.map(({ item: d, rowH }, idx) => {
      const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
      const seq = String(pageObj.startIdx + idx + 1);
      const rawSec = String(d.expectedSeconds ?? '').trim();
      const secNum = Number(rawSec);
      const secLine = (rawSec !== '' && Number.isFinite(secNum) && secNum >= 0) ? `\n預計辨識秒數：${secNum} 秒／份` : '';
      const specText = `${d.volume || '—'} 件/月\n字體:${d.printed || '—'}｜清晰:${d.clear || '—'}｜複雜:${d.complexity || '—'}${secLine}`;
      const uc = ocrDocUnitCost(d);
      const costText = uc > 0 && isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL)
        ? `${d.avgPages}頁×$${d.unitCostPerPage}＝$${fmtN(uc, 0)}/份\n月估 $${fmtN(Math.round(uc * Number(d.volume)), 0)} 元`
        : (d.avgPages ? `${d.avgPages} 單面頁／待選單價` : '待驗測評估');
      const entryLine = String(d.entrySystem || '').trim() ? `\n登打系統:${String(d.entrySystem).trim()}` : '';
      const tempLine = (d.hasTempStorage && String(d.tempStorage || '').trim()) ? `\n中繼暫存:${String(d.tempStorage).trim()}` : '';
      const stage1Text = `A來源:${d.sourceA || d.inputSystem || '未填'}\nA→B:${d.transferAB2 || '未填'}｜B儲存:${d.storageB2 || '未填'}${entryLine}${tempLine}`;
      const stage2Text = `B→C取得:${d.transferB2C || '未填'}\nC→D輸出:${d.transferCD || '未填'}\nD結果儲存:${d.storageD || d.outputSystem || '未填'}`;
      return `<a:tr h="${rowH}">
        ${makeKmCell(seq, false, 900, 'ctr', bg, '1F2937')}
        ${makeKmCell(d.name || '—', true, 900, 'l', bg, '11676F', null, { tracker: ovfTracker, maxChars: 90, maxLines: 5, colW: colWidths[1], sourceLabel: `OCR 文件 #${seq} 名稱` })}
        ${makeKmCell(specText, false, 850, 'l', bg, '1F2937')}
        ${makeKmCell(costText, false, 850, 'l', bg, uc > 0 ? '134E55' : '64748B')}
        ${makeKmCell(stage1Text, false, 850, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 180, maxLines: 7, colW: colWidths[4], sourceLabel: `OCR 文件「${d.name || seq}」A→B 串接明細` })}
        ${makeKmCell(stage2Text, false, 850, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 180, maxLines: 7, colW: colWidths[5], sourceLabel: `OCR 文件「${d.name || seq}」B2→C→D 串接明細` })}
      </a:tr>`;
    }).join('');

    const isLast = pageIndex === totalPages - 1;
    const hMerge4 = '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>'.repeat(4);
    const footerRow = (isLast && costSummaryLine) ? `<a:tr h="420000">
      ${makeKmCell('成本彙總', true, 900, 'ctr', 'E6F2F3', '134E55')}
      ${makeKmCell(costSummaryLine, true, 850, 'l', 'E6F2F3', '134E55', '5', { tracker: ovfTracker, maxChars: 220, maxLines: 3, colW: 11096000, sourceLabel: 'OCR 成本與 API 串接費彙總' })}${hMerge4}
    </a:tr>` : '';

    const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${bodyRows}${footerRow}</a:tbl>`;
    return replaceSlide7Table(xml, projectName, '辨識文件規格與輸入輸出明細', title, '附件｜OCR 文件規格', '逐文件完整列出 OCR 適用規格、單面頁數成本與辨識文件輸入輸出（A ➔ B ➔ C ➔ D）', newTbl);
  }

  function buildOcrFieldChangeSlide(xml, projectName, attachPrefix, pageObj, pageIndex, totalPages, isCrossUnit, ovfTracker = null) {
    const pageNote = totalPages > 1 ? `（第 ${pageIndex + 1}／${totalPages} 頁）` : '';
    const title = `${attachPrefix}、${isCrossUnit ? '共用文件欄位設定明細表' : '既有文件欄位異動明細表'}${pageNote}`;
    const colWidths = [580000, 2500000, 2600000, 1400000, 4536000];
    const cols = `<a:tblGrid>${colWidths.map(w => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>`;
    const headerRow = `<a:tr h="340000">
      ${makeKmCell('序號', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell(isCrossUnit ? '共用已上線文件名稱' : '既有文件名稱', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('原辨識欄位名稱', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('本次異動類型', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('異動後欄位名稱／說明', true, 1000, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const bodyRows = pageObj.rows.map(({ item: ch, rowH }, idx) => {
      const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
      const seq = String(pageObj.startIdx + idx + 1);
      const changeClr = ch.change === '修改' ? 'B45309' : (ch.change === '新增' ? '0F766E' : (ch.change === '刪除' ? 'B91C1C' : '334155'));
      return `<a:tr h="${rowH}">
        ${makeKmCell(seq, false, 950, 'ctr', bg, '1F2937')}
        ${makeKmCell(ch.docName || '—', true, 950, 'l', bg, '11676F', null, { tracker: ovfTracker, maxChars: 90, maxLines: 5, colW: colWidths[1], sourceLabel: `欄位異動 #${seq} 文件名稱` })}
        ${makeKmCell(ch.origName || '—', true, 950, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 90, maxLines: 5, colW: colWidths[2], sourceLabel: `欄位異動 #${seq} 原欄位名稱` })}
        ${makeKmCell(ch.change || '保留', true, 950, 'ctr', bg, changeClr)}
        ${makeKmCell(ch.detail || '—', false, 950, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 150, maxLines: 6, colW: colWidths[4], sourceLabel: `欄位異動「${ch.origName || seq}」詳細說明` })}
      </a:tr>`;
    }).join('');

    const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${bodyRows}</a:tbl>`;
    return replaceSlide7Table(xml, projectName, '欄位異動明細表', title, '附件｜欄位異動明細', '完整紀錄前次／共用文件各辨識欄位之保留、新增、修改（含修改後新名稱）與刪除明細', newTbl);
  }

  function buildOcrVerificationPageSlide(xml, projectName, subtitle, pageObj, pageIndex = 0, totalPages = 1, attachPrefix = '附件二', ovfTracker = null) {
    const pageNote = totalPages > 1 ? `（第 ${pageIndex + 1}／${totalPages} 頁）` : '';
    const title = `${attachPrefix}、OCR 驗測所需欄位清單表${pageNote}`;
    const colWidths = [560000, 2100000, 2400000, 2450000, 1250000, 1450000, 1406000];
    const cols = `<a:tblGrid>${colWidths.map(w => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>`;
    const headerRow = `<a:tr h="340000">
      ${makeKmCell('序號', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('文件類型', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('欲擷取欄位名稱', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('正確答案範例', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('是否含機敏資料(含個資)', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('需遮蔽內容', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('備註', true, 1000, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const rowsList = Array.isArray(pageObj?.rows) ? pageObj.rows : [];
    const startIdx = Number(pageObj?.startIdx || 0);
    const docRows = rowsList.map(({ item: f, rowH }, idx) => {
      const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
      const piiClr = f.hasPii === '有' ? '991B1B' : '1F2937';
      const piiText = f.hasPii === '有' ? '有機敏資料(含個資)(需遮蔽)' : (f.hasPii === '有_不需遮蔽' ? '有機敏資料(含個資)(不需遮蔽)' : (f.hasPii === '無' ? '無機敏資料(含個資)' : '待確認'));
      const ans = f.exampleAnswer || f.sampleAnswer || '（待送案時檢附）';
      const mask = f.hasPii === '有' ? (f.maskedContent || '需去識別化') : (f.hasPii === '有_不需遮蔽' ? '不需遮蔽' : '—');
      const noteText = f.notes || f.note || '—';
      const seq = String(startIdx + idx + 1);
      return `<a:tr h="${rowH || 420000}">
        ${makeKmCell(seq, false, 950, 'ctr', bg, '1F2937')}
        ${makeKmCell(f.docName || '—', true, 950, 'l', bg, '11676F', null, { tracker: ovfTracker, maxChars: 80, maxLines: 5, colW: colWidths[1], sourceLabel: `OCR 驗測 #${seq} 文件類型` })}
        ${makeKmCell(f.name || '—', true, 950, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 80, maxLines: 5, colW: colWidths[2], sourceLabel: `OCR 驗測 #${seq} 欄位名稱` })}
        ${makeKmCell(ans, false, 950, 'l', bg, '4B5563', null, { tracker: ovfTracker, maxChars: 100, maxLines: 6, colW: colWidths[3], sourceLabel: `OCR 驗測「${f.name || seq}」正確答案範例` })}
        ${makeKmCell(piiText, false, 900, 'ctr', bg, piiClr)}
        ${makeKmCell(mask, false, 950, 'l', bg, '4B5563', null, { tracker: ovfTracker, maxChars: 80, maxLines: 5, colW: colWidths[5], sourceLabel: `OCR 驗測「${f.name || seq}」需遮蔽內容` })}
        ${makeKmCell(noteText, false, 950, 'l', bg, '4B5563', null, { tracker: ovfTracker, maxChars: 100, maxLines: 6, colW: colWidths[6], sourceLabel: `OCR 驗測「${f.name || seq}」備註` })}
      </a:tr>`;
    }).join('');

    const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${docRows}</a:tbl>`;
    return replaceSlide7Table(xml, projectName, 'OCR 驗測欄位清單', title, '附件｜OCR 驗測清單', '辨識文件之欲擷取欄位名稱、正確答案範例與機敏資料(含個資)遮蔽規格說明', newTbl);
  }

  
  /* ================= 動態續頁與清單表產生器 (Issue 1, 3, 4, 11) ================= */
  function buildRolesContinuationSlide(xml, projectName, subtitle, roles, pageIndex = 0, totalPages = 1, startIdx = 0, ovfTracker = null) {
    const pageNote = (totalPages > 1) ? `（第 ${pageIndex + 1}/${totalPages} 頁）` : '';
    xml = fillPptxProjectName(xml, projectName, '業務現況與角色職掌明細表');
    xml = xml.replace(/附件一、檢索文件清單與授權規格表(?:\（[^）]+\）)?/g, `附件、業務現況與角色職掌明細表 ${pageNote}`.trim());
    xml = xml.replace(/附件｜KM 知識檢索/g, '業務現況說明');
    xml = xml.replace(/檢索文件清單與權限規格說明/g, '各參與角色之日常工作職掌、作業流程與痛點分析明細');

    // 拓寬標題方塊與微調字體大小 (Issue 4: 拓寬至 7200000 EMU，字體 18pt，確保單行不折行且與下方標籤保留 > 15pt 間距)
    xml = xml.replace(/(<a:xfrm><a:off x="288000" y="216000"\s*\/><a:ext cx=")5400000(" cy="413999"\s*\/><\/a:xfrm>)/, '$17200000$2');
    xml = xml.replace(/(<a:rPr[^>]*sz=")2200(")/g, '$11800$2');

    const tIdx = xml.indexOf('文件名稱');
    if (tIdx === -1) return xml;
    let tblStart = xml.lastIndexOf('<a:tbl>', tIdx);
    if (tblStart === -1) tblStart = xml.lastIndexOf('<a:tbl ', tIdx);
    const tblEnd = xml.indexOf('</a:tbl>', tIdx) + 8;
    if (tblStart === -1 || tblEnd === -1) return xml;

    const cols = '<a:tblGrid><a:gridCol w="648000"/><a:gridCol w="2736000"/><a:gridCol w="1152000"/><a:gridCol w="5040000"/><a:gridCol w="2040000"/></a:tblGrid>';
    const headerRow = `<a:tr h="340000">
      ${makeKmCell('序號', true, 1100, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('參與單位／角色名稱', true, 1100, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('評估人數', true, 1100, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('工作職掌與日常業務內容', true, 1100, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('備註／涉及作業', true, 1100, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const docRows = roles.map((r, idx) => {
      const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
      const unitRole = [r.unit, r.role].filter(Boolean).join('／') || `角色 ${startIdx + idx + 1}`;
      const cnt = `${r.count || 1} 人`;
      const duty = String(r.task || r.job || '').trim() || '—';
      const note = r.note || '現行人工日常作業';
      return `<a:tr h="750000">
        ${makeKmCell(String(startIdx + idx + 1), false, 1050, 'ctr', bg, '1F2937')}
        ${makeKmCell(unitRole, true, 1050, 'l', bg, '11676F', null, { tracker: ovfTracker, maxChars: 70, maxLines: 4, colW: 2736000, sourceLabel: `角色 #${startIdx + idx + 1} 單位／角色名稱` })}
        ${makeKmCell(cnt, false, 1050, 'ctr', bg, '1F2937')}
        ${makeKmCell(duty, false, 1000, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 240, maxLines: 7, colW: 5040000, sourceLabel: `角色「${unitRole}」完整工作職掌` })}
        ${makeKmCell(note, false, 1000, 'l', bg, '4B5563', null, { tracker: ovfTracker, maxChars: 90, maxLines: 5, colW: 2040000, sourceLabel: `角色「${unitRole}」備註` })}
      </a:tr>`;
    }).join('');

    const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${docRows}</a:tbl>`;
    return xml.substring(0, tblStart) + newTbl + xml.substring(tblEnd);
  }

  function formatWorkflowStepRoles(s) {
    const list = []
      .concat(Array.isArray(s?.roles) ? s.roles : [])
      .concat(s?.roleCustom ? [s.roleCustom] : [])
      .map(x => String(x || '').trim())
      .filter(Boolean);
    return Array.from(new Set(list)).join('、');
  }

  /* ================= 流程步驟自動分頁與完整痛點明細對照表產生器 ================= */
  function estimateWorkflowStepRowHeight(s) {
    const isOmit = s.stage === 'asis_only';
    const isTobeNew = s.stage === 'tobe_only';
    const roleStr = formatWorkflowStepRoles(s);
    const stepTitle = (s._displayName || s.name || '') + (roleStr ? `\n執行角色：${roleStr}` : '');
    const actionText = isTobeNew
      ? '—（現行無此步｜導入 AI 後新增）'
      : (s.action ? `• 作業：${s.action}` : '• 作業：（未填寫）');
    const painText = (!isTobeNew && s.pain) ? `• 痛點：${s.pain}` : '';
    const asIsReviewText = (!isTobeNew && s.asIsReview) ? `• 現行覆核：${s.asIsReview}` : '';
    const combinedActionPain = [actionText, painText, asIsReviewText].filter(Boolean).join('\n');
    const isAi = !isOmit && !!s.isAiAssisted;
    const aiText = isOmit
      ? '導入 AI 後省略／整併'
      : (isAi ? (String(s.aiHelp || '').trim() || 'AI 輔助處理（待補充）') : '維持現況做法（不使用 AI）');
    const manualText = isOmit
      ? '無（已省略）'
      : (isAi ? (String(s.manualWork || '').trim() || '人員確認／覆核') : (String(s.manualWork || s.asIsReview || '').trim() || '維持現況做法'));
    return estimatePptRowHeight([
      { text: safePptCellText(stepTitle, 110), colW: 1560000, sz: 1000 },
      { text: isTobeNew ? '—' : (s.frequency || '未填'), colW: 960000, sz: 950 },
      { text: safePptCellText(s.system || '無／未填', 70), colW: 1260000, sz: 950 },
      { text: safePptCellText(combinedActionPain, 240), colW: 3420000, sz: 950 },
      { text: safePptCellText(aiText, 180), colW: 2088000, sz: 950 },
      { text: safePptCellText(manualText, 160), colW: 1800000, sz: 950 }
    ], 460000);
  }

  function paginateWorkflowSteps(steps, reserveLastPageH = 0) {
    const list = (steps && steps.length > 0) ? steps : [];
    if (!list.length) return [[]];
    const pageObjs = paginatePptRowsByHeight(
      list,
      (s) => estimateWorkflowStepRowHeight(s),
      4450000,
      reserveLastPageH
    );
    return pageObjs.map(p => p.rows.map(r => ({ ...r.item, _rowH: r.rowH })));
  }

  function buildWorkflowContinuationSlide(xml, projectName, subtitle, workflowSteps, fullPainDesc, pageIndex = 0, totalPages = 1, startStepIdx = 0, extraMeta = {}, ovfTracker = null) {
    const pageNote = (totalPages > 1) ? `（第 ${pageIndex + 1}/${totalPages} 頁）` : '';
    const isLastPage = (pageIndex === totalPages - 1);
    xml = fillPptxProjectName(xml, projectName, '現行流程步驟與 AI 改善方案明細表');
    xml = xml.replace(/附件一、檢索文件清單與授權規格表(?:\（[^）]+\）)?/g, `附件、現行流程步驟與 AI 改善方案明細表 ${pageNote}`.trim());
    xml = xml.replace(/附件｜KM 知識檢索/g, '業務現況說明');
    xml = xml.replace(/檢索文件清單與權限規格說明/g, '現行作業步驟、發生頻率、涉及系統、痛點分析與 AI 輔助明細對照');

    xml = xml.replace(/(<a:xfrm><a:off x="288000" y="216000"\s*\/><a:ext cx=")5400000(" cy="413999"\s*\/><\/a:xfrm>)/, '$17200000$2');
    xml = xml.replace(/(<a:xfrm><a:off x="1818000" y="666000"\s*\/><a:ext cx=")3833999(" cy="198000"\s*\/><\/a:xfrm>)/, '$19800000$2');
    xml = xml.replace(/(<a:rPr[^>]* sz=")2200(")/g, '$11800$2');

    const tIdx = xml.indexOf('文件名稱');
    if (tIdx === -1) return xml;
    let tblStart = xml.lastIndexOf('<a:tbl>', tIdx);
    if (tblStart === -1) tblStart = xml.lastIndexOf('<a:tbl ', tIdx);
    const tblEnd = xml.indexOf('</a:tbl>', tIdx) + 8;
    if (tblStart === -1 || tblEnd === -1) return xml;

    const cols = '<a:tblGrid><a:gridCol w="540000"/><a:gridCol w="1560000"/><a:gridCol w="960000"/><a:gridCol w="1260000"/><a:gridCol w="3420000"/><a:gridCol w="2088000"/><a:gridCol w="1800000"/></a:tblGrid>';
    const headerRow = `<a:tr h="340000">
      ${makeKmCell('序號', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('步驟名稱／角色', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('發生頻率', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('涉及系統', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('現行作業與痛點／新增說明', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('AI 智能輔助方式', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('人員作業／覆核說明', true, 1000, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const steps = (workflowSteps && workflowSteps.length > 0) ? workflowSteps : [];
    const stepRows = steps.map((s, idx) => {
      const isOmit = s.stage === 'asis_only';
      const isTobeNew = s.stage === 'tobe_only';
      const bg = isTobeNew ? 'EFF6FF' : (s._isBranch ? 'F0F9FF' : (idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF'));
      const stepNum = s._code || String(startStepIdx + idx + 1);
      const roleStr = formatWorkflowStepRoles(s);
      const stepTitle = (s._displayName || s.name || `步驟 ${stepNum}`) + (roleStr ? `\n執行角色：${roleStr}` : '');
      const actionText = isTobeNew
        ? '—（現行無此步｜導入 AI 後新增）'
        : (s.action ? `• 作業：${s.action}` : '• 作業：（未填寫）');
      const painText = (!isTobeNew && s.pain) ? `• 痛點：${s.pain}` : '';
      const asIsReviewText = (!isTobeNew && s.asIsReview) ? `• 現行覆核：${s.asIsReview}` : '';
      const combinedActionPain = [actionText, painText, asIsReviewText].filter(Boolean).join('\n');
      const isAi = !isOmit && !!s.isAiAssisted;
      const aiText = isOmit
        ? '導入 AI 後省略／整併'
        : (isAi
          ? (String(s.aiHelp || '').trim() || 'AI 輔助處理（待補充）')
          : '維持現況做法（不使用 AI）');
      const aiColor = isOmit ? '0F766E' : (isAi ? '0E6F86' : '64748B');
      const manualText = isOmit
        ? '無（已省略）'
        : (isAi
          ? (String(s.manualWork || '').trim() || '人員確認／覆核')
          : (String(s.manualWork || s.asIsReview || '').trim() || '維持現況做法'));
      const rowH = s._rowH || estimateWorkflowStepRowHeight(s);
      return `<a:tr h="${rowH}">
        ${makeKmCell(String(stepNum), false, 1000, 'ctr', bg, '1F2937')}
        ${makeKmCell(stepTitle, true, 950, 'l', bg, isTobeNew ? '1E3A8A' : '11676F', null, { tracker: ovfTracker, maxChars: 110, maxLines: 7, colW: 1560000, sourceLabel: `流程步驟 ${stepNum} 名稱與角色` })}
        ${makeKmCell(isTobeNew ? '—' : (s.frequency || '未填'), false, 950, 'ctr', bg, isTobeNew ? '64748B' : '1F2937')}
        ${makeKmCell(s.system || '無／未填', false, 950, 'ctr', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 70, maxLines: 5, colW: 1260000, sourceLabel: `流程步驟 ${stepNum} 涉及系統` })}
        ${makeKmCell(combinedActionPain, false, 950, 'l', bg, isTobeNew ? '475569' : '1F2937', null, { tracker: ovfTracker, maxChars: 240, maxLines: 10, colW: 3420000, sourceLabel: `流程步驟 ${stepNum} 現行作業與痛點` })}
        ${makeKmCell(aiText, false, 950, 'l', bg, aiColor, null, { tracker: ovfTracker, maxChars: 180, maxLines: 9, colW: 2088000, sourceLabel: `流程步驟 ${stepNum} AI 輔助方式` })}
        ${makeKmCell(manualText, false, 950, 'l', bg, '4B5563', null, { tracker: ovfTracker, maxChars: 160, maxLines: 8, colW: 1800000, sourceLabel: `流程步驟 ${stepNum} 人員作業／覆核` })}
      </a:tr>`;
    }).join('');

    let metaRow = '';
    const metaLines = [];
    if (extraMeta.channel) metaLines.push(`• 使用者操作介面：${extraMeta.channel}`);
    if (extraMeta.output) metaLines.push(`• 整體預期 AI 產出格式與內容：${extraMeta.output}`);
    if (extraMeta.fullBenefit) metaLines.push(`• 完整質化效益說明：${extraMeta.fullBenefit}`);
    const hMerge5 = '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>'.repeat(5);
    if (isLastPage && metaLines.length) {
      let dispMetaLines = metaLines;
      let metaOvfEntry = null;
      if (ovfTracker) {
        const fit = ovfTracker.fitLines(metaLines, {
          maxLines: 6, colW: 10900000, sz: 950,
          sourceLabel: '流程明細表「補充說明」（操作介面／產出／質化效益）'
        });
        dispMetaLines = fit.lines;
        metaOvfEntry = fit.entry;
      }
      const metaEstLines = dispMetaLines.reduce((sum, l) => sum + estimatePptCellLines(l, 10900000, 950), 0) + (metaOvfEntry ? 1 : 0);
      const metaRowH = Math.min(1800000, Math.max(560000, metaEstLines * 220000 + 180000));
      metaRow = `<a:tr h="${metaRowH}">
        ${makeKmCell('補充說明', true, 950, 'ctr', 'EFF6FF', '1E3A8A')}
        <a:tc gridSpan="6"><a:txBody><a:bodyPr/><a:lstStyle/>${dispMetaLines.map(line =>
          `<a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="950" b="0"><a:solidFill><a:srgbClr val="1F2937"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(line)}</a:t></a:r></a:p>`
        ).join('')}${metaOvfEntry ? ovfTracker.makeRedRefPara(metaOvfEntry, '820', 'l') : ''}</a:txBody><a:tcPr marL="64800" marR="64800" marT="21600" marB="21600" anchor="ctr"><a:lnL w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="93C5FD"/></a:solidFill><a:prstDash val="solid"/></a:lnL><a:lnR w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="93C5FD"/></a:solidFill><a:prstDash val="solid"/></a:lnR><a:lnT w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="93C5FD"/></a:solidFill><a:prstDash val="solid"/></a:lnT><a:lnB w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="93C5FD"/></a:solidFill><a:prstDash val="solid"/></a:lnB><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill></a:tcPr></a:tc>${hMerge5}
      </a:tr>`;
    }

    let painRow = '';
    if (isLastPage && fullPainDesc && steps.length === 0) {
      const pFit = ovfTracker
        ? ovfTracker.fitText(fullPainDesc, { maxChars: 240, maxLines: 5, colW: 10900000, sz: 950, sourceLabel: '現行作業痛點完整分析與說明' })
        : { text: fullPainDesc, entry: null };
      painRow = `<a:tr h="650000">
        ${makeKmCell('痛點說明', true, 1000, 'ctr', 'FEF2F2', '991B1B')}
        <a:tc gridSpan="6"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="1000" b="1"><a:solidFill><a:srgbClr val="991B1B"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>【現行作業痛點完整分析與說明】</a:t></a:r></a:p><a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="950" b="0"><a:solidFill><a:srgbClr val="1F2937"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/><a:cs typeface="微軟正黑體"/></a:rPr><a:t>${xmlEscape(pFit.text)}</a:t></a:r></a:p>${pFit.entry ? ovfTracker.makeRedRefPara(pFit.entry, '820', 'l') : ''}</a:txBody><a:tcPr marL="64800" marR="64800" marT="21600" marB="21600" anchor="ctr"><a:lnL w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="FCA5A5"/></a:solidFill><a:prstDash val="solid"/></a:lnL><a:lnR w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="FCA5A5"/></a:solidFill><a:prstDash val="solid"/></a:lnR><a:lnT w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="FCA5A5"/></a:solidFill><a:prstDash val="solid"/></a:lnT><a:lnB w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="FCA5A5"/></a:solidFill><a:prstDash val="solid"/></a:lnB><a:solidFill><a:srgbClr val="FFF5F5"/></a:solidFill></a:tcPr></a:tc>${hMerge5}
      </a:tr>`;
    }

    const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${stepRows}${metaRow}${painRow}</a:tbl>`;
    return xml.substring(0, tblStart) + newTbl + xml.substring(tblEnd);
  }

  function buildOcrVerificationTableSlide(xml, projectName, subtitle, fields) {
    xml = fillPptxProjectName(xml, projectName, 'OCR 驗測欄位清單');
    xml = xml.replace(/附件一、檢索文件清單與授權規格表(?:\（[^）]+\）)?/g, '附件二、OCR 驗測所需欄位清單表');
    xml = xml.replace(/附件｜KM 知識檢索/g, '附件｜OCR 驗測清單');
    xml = xml.replace(/檢索文件清單與權限規格說明/g, '辨識文件之欲擷取欄位名稱、正確答案範例與機敏資料(含個資)遮蔽規格說明');

    // 拓寬標題方塊與微調字體大小 (Issue 4)
    xml = xml.replace(/(<a:xfrm><a:off x="288000" y="216000"\s*\/><a:ext cx=")5400000(" cy="413999"\s*\/><\/a:xfrm>)/, '$17200000$2');
    xml = xml.replace(/(<a:rPr[^>]*sz=")2200(")/g, '$11800$2');

    const tIdx = xml.indexOf('文件名稱');
    if (tIdx === -1) return xml;
    let tblStart = xml.lastIndexOf('<a:tbl>', tIdx);
    if (tblStart === -1) tblStart = xml.lastIndexOf('<a:tbl ', tIdx);
    const tblEnd = xml.indexOf('</a:tbl>', tIdx) + 8;
    if (tblStart === -1 || tblEnd === -1) return xml;

    const cols = '<a:tblGrid><a:gridCol w="576000"/><a:gridCol w="2160000"/><a:gridCol w="2520000"/><a:gridCol w="2520000"/><a:gridCol w="1152000"/><a:gridCol w="1440000"/><a:gridCol w="1248000"/></a:tblGrid>';
    const headerRow = `<a:tr h="340000">
      ${makeKmCell('序號', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('文件類型', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('欲擷取欄位名稱', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('正確答案範例', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('是否含機敏資料(含個資)', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('需遮蔽內容', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('備註', true, 1050, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const docRows = fields.map((f, idx) => {
      const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
      const piiClr = f.hasPii === '有' ? '991B1B' : '1F2937';
      const piiText = f.hasPii === '有' ? '有機敏資料(含個資)(需遮蔽)' : (f.hasPii === '有_不需遮蔽' ? '有機敏資料(含個資)(不需遮蔽)' : (f.hasPii === '無' ? '無機敏資料(含個資)' : '未選擇'));
      const ans = f.exampleAnswer || f.sampleAnswer || '（待送案時檢附）';
      const mask = f.hasPii === '有' ? (f.maskedContent || '需去識別化') : (f.hasPii === '有_不需遮蔽' ? '不需遮蔽' : '—');
      const noteText = f.notes || f.note || '印刷體辨識';
      return `<a:tr h="550000">
        ${makeKmCell(String(idx + 1), false, 1000, 'ctr', bg, '1F2937')}
        ${makeKmCell(f.docName, true, 1000, 'l', bg, '11676F')}
        ${makeKmCell(f.name, true, 1000, 'l', bg, '1F2937')}
        ${makeKmCell(ans, false, 1000, 'l', bg, '4B5563')}
        ${makeKmCell(piiText, false, 1000, 'ctr', bg, piiClr)}
        ${makeKmCell(mask, false, 1000, 'l', bg, '4B5563')}
        ${makeKmCell(noteText, false, 1000, 'l', bg, '4B5563')}
      </a:tr>`;
    }).join('');

    const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${docRows}</a:tbl>`;
    return xml.substring(0, tblStart) + newTbl + xml.substring(tblEnd);
  }

  function fillPptxKmTable(xml, docs, isLastPage = true, pageIndex = 0, totalPages = 1, totalSumCount = null, _pName = '', _sub = '', ovfTracker = null) {
    const list = Array.isArray(docs) ? docs : [];
    const pageNote = (totalPages > 1) ? `（第 ${pageIndex + 1} 頁／共 ${totalPages} 頁）` : '';
    xml = xml.replace(/附件一、檢索文件清單與授權規格表(?:（[^）]+）)?/g, `附件一、檢索文件清單與授權規格表${pageNote}`);

    const tIdx = xml.indexOf('文件名稱');
    if (tIdx === -1) return xml;
    let tblStart = xml.lastIndexOf('<a:tbl>', tIdx);
    if (tblStart === -1) tblStart = xml.lastIndexOf('<a:tbl ', tIdx);
    const tblEnd = xml.indexOf('</a:tbl>', tIdx) + 8;
    if (tblStart === -1 || tblEnd === -1) return xml;

    const cols = '<a:tblGrid><a:gridCol w="648000"/><a:gridCol w="2736000"/><a:gridCol w="1224000"/><a:gridCol w="2808000"/><a:gridCol w="936000"/><a:gridCol w="1584000"/><a:gridCol w="2084000"/></a:tblGrid>';

    const headerRow = `<a:tr h="340000">
      ${makeKmCell('序號', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('文件名稱', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('資料來源', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('存放位置／授權限制', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('預估文件數／筆數', true, 1050, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('權責單位／業務窗口', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('適用對象｜更新頻率', true, 1000, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const startIdx = pageIndex * 7;
    let pageSumPages = 0;
    const docRows = list.length ? list.map((doc, idx) => {
      const p = Number(doc.pages || doc.count) || 0;
      pageSumPages += p;
      const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
      const seq = String(startIdx + idx + 1);
      const locBase = String(doc.location || '').trim();
      const authNote = String(doc.authNote || '').trim();
      const locText = [locBase, authNote ? `授權限制：${authNote}` : ''].filter(Boolean).join('\n') || '—';
      const audFreq = [doc.audience, doc.frequency].filter(Boolean).join('｜') || '—';
      return `<a:tr h="480000">
        ${makeKmCell(seq, false, 1050, 'ctr', bg, '1F2937')}
        ${makeKmCell(doc.name || '未命名文件', true, 1050, 'l', bg, '11676F', null, { tracker: ovfTracker, maxChars: 60, maxLines: 3, colW: 2736000, sourceLabel: `KM 文件 #${seq} 名稱` })}
        ${makeKmCell(kmSourceLabel(doc.source) || doc.source || '—', false, 1000, 'ctr', bg, '1F2937')}
        ${makeKmCell(locText, false, 1000, 'l', bg, '374151', null, { tracker: ovfTracker, maxChars: 75, maxLines: 3, colW: 2808000, sourceLabel: `KM 文件「${doc.name || seq}」存放位置與授權限制` })}
        ${makeKmCell(String(p), true, 1050, 'ctr', bg, '11676F')}
        ${makeKmCell(doc.owner || '—', false, 1000, 'l', bg, '374151', null, { tracker: ovfTracker, maxChars: 45, maxLines: 3, colW: 1584000, sourceLabel: `KM 文件「${doc.name || seq}」權責單位` })}
        ${makeKmCell(audFreq, false, 1000, 'l', bg, '374151', null, { tracker: ovfTracker, maxChars: 55, maxLines: 3, colW: 2084000, sourceLabel: `KM 文件「${doc.name || seq}」適用對象與更新頻率` })}
      </a:tr>`;
    }).join('') : `<a:tr h="480000">
      ${makeKmCell('1', false, 1000, 'ctr', 'FFFFFF', '6B7280')}
      ${makeKmCell('（尚未填寫檢索文件，請至系統填入）', false, 1000, 'l', 'FFFFFF', '6B7280')}
      ${makeKmCell('—', false, 1000, 'ctr', 'FFFFFF', '6B7280')}
      ${makeKmCell('—', false, 1000, 'l', 'FFFFFF', '6B7280')}
      ${makeKmCell('0', false, 1000, 'ctr', 'FFFFFF', '6B7280')}
      ${makeKmCell('—', false, 1000, 'l', 'FFFFFF', '6B7280')}
      ${makeKmCell('—', false, 1000, 'l', 'FFFFFF', '6B7280')}
    </a:tr>`;

    const grandTotal = totalSumCount !== null ? totalSumCount : pageSumPages;
    const hMerge1 = '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>';
    const hMerge2 = hMerge1.repeat(2);
    const totalRow = isLastPage ? `<a:tr h="450000">
      ${makeKmCell('合計', true, 1050, 'ctr', 'E6F2F3', '134E55')}
      ${makeKmCell(`共 ${docs._fullTotalDocs || list.length} 種文件類型`, true, 1050, 'l', 'E6F2F3', '134E55', '3')}${hMerge2}
      ${makeKmCell(`${grandTotal} 筆/份`, true, 1100, 'ctr', 'E6F2F3', '11676F')}
      ${makeKmCell(`合計預估 ${grandTotal} 筆`, true, 1050, 'ctr', 'E6F2F3', '134E55', '2')}${hMerge1}
    </a:tr>` : '';

    const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${docRows}${totalRow}</a:tbl>`;
    return xml.substring(0, tblStart) + newTbl + xml.substring(tblEnd);
  }

  function summarizeDocNamesForChecklist(names, maxShow = 5) {
    const clean = (names || []).map(n => truncatePptxText(n, 22)).filter(Boolean);
    if (!clean.length) return '無符合項目';
    if (clean.length <= maxShow) return clean.join('、');
    return `${clean.slice(0, maxShow).join('、')} 等共 ${clean.length} 種（完整清單詳見附件明細表）`;
  }

  function fillPptxOcrChecklist(xml, ocr, isExpansion) {
    if (!xml || !ocr) return xml;

    let rowValues;
    if (isExpansion) {
      const prevDocs = (ocr.previousDocuments || []).filter(d => d && String(d.name || '').trim());
      const rawNewDocs = (ocr.newDocuments || []).filter(d => d && (String(d.name || '').trim() || d.isOcr));
      const passNewDocs = rawNewDocs.filter(docPass);
      const excludedNewDocs = rawNewDocs.filter(d => !docPass(d));
      const includedDocs = [...prevDocs, ...passNewDocs];
      const totalIncluded = includedDocs.length;
      const totalAll = prevDocs.length + rawNewDocs.length;
      const docNames = summarizeDocNamesForChecklist(includedDocs.map(d => d.name), 5);
      const expNote = ocr.expansionMode === 'cross_unit'
        ? `跨單位共用擴充（原單位：${ocr.sourceOwnerUnit || '未填'}｜原案：${ocr.previousCaseNo || '未填'}）`
        : `既有案件擴充（前案：${ocr.previousCaseNo || '未填'}）`;
      const exclSuffix = excludedNewDocs.length > 0
        ? `；另有 ${excludedNewDocs.length} 種不適用／非 OCR 新件已排除`
        : '';
      rowValues = [
        [excludedNewDocs.length > 0 ? '部分符合' : '符合', `${totalIncluded} / ${totalAll} 種`, `${expNote}${exclSuffix}`],
        [excludedNewDocs.length > 0 ? '部分符合' : '沿用／符合標準', `${totalIncluded} 種`, `${ocr.expansionMode === 'cross_unit' ? '共用文件' : '既有文件'} ${prevDocs.length} 種、合格新增文件 ${passNewDocs.length} 種${exclSuffix}`],
        [excludedNewDocs.length > 0 ? '部分符合' : '沿用／符合標準', `${totalIncluded} 種`, '既有文件沿用前案標準；新增文件已通過清晰度快篩（建議 ≥ 300dpi）'],
        [excludedNewDocs.length > 0 ? '部分符合' : '符合', `${totalIncluded} 種`, docNames],
        ['依擴充規格', `${totalIncluded} 種`, `是否新增 FTE：${ocr.hasNewFte || '未填'}（詳細欄位異動見附件）`],
        ['請備齊送案', `${totalIncluded} 種樣本`, '填表先備5份樣本寄交窗口，核准後備齊30份']
      ];
    } else {
      const docs = (ocr.docs || []).filter(d => d && String(d.name || '').trim());
      const total = docs.length;
      const ocrDocs = docs.filter(d => d.isOcr === '是');
      const printedOk = ocrDocs.filter(d => d.printed === '是' || d.printed === '少量手寫');
      const clearOk = ocrDocs.filter(d => d.clear === '是');
      const passDocs = ocrDocs.filter(docPass);
      const compMap = { 低: 0, 中: 0, 高: 0 };
      passDocs.forEach(d => { if (compMap[d.complexity] != null) compMap[d.complexity]++; });
      const compText = Object.entries(compMap).filter(([, c]) => c > 0).map(([k, c]) => `${k}：${c}種`).join('／') || '未填';
      rowValues = [
        [ocrDocs.length === total && total > 0 ? '符合' : '部分符合', `${ocrDocs.length} / ${total} 種`, ocrDocs.length === total ? '全數屬 OCR 文件辨識範疇' : '含非 OCR 項目已排除（需另案評估）'],
        [printedOk.length === ocrDocs.length && ocrDocs.length > 0 ? '符合' : '部分符合', `${printedOk.length} / ${ocrDocs.length} 種`, printedOk.length === ocrDocs.length ? '擷取欄位皆以印刷體或少量手寫為主' : '擷取欄位含大量手寫'],
        [clearOk.length === ocrDocs.length && ocrDocs.length > 0 ? '符合' : '部分符合', `${clearOk.length} / ${ocrDocs.length} 種`, clearOk.length === ocrDocs.length ? '文件文字皆清晰可辨' : '含模糊或品質待改善文件'],
        [passDocs.length > 0 ? (passDocs.length === ocrDocs.length && ocrDocs.length === total ? '全部符合' : '部分符合') : '未符合', `${passDocs.length} / ${total} 種`, summarizeDocNamesForChecklist(passDocs.map(d => d.name), 5)],
        ['已評估', `${passDocs.length} 種`, compText],
        ['請備齊送案', `${passDocs.length} 種樣本`, '填表先備5份樣本寄交窗口；核准後每種備齊30份']
      ];
    }

    let checkIdx = 0;
    return xml.replace(/<a:tr\b[^>]*>[\s\S]*?<\/a:tr>/g, trXml => {
      if (!trXml.includes('待評定') || checkIdx >= rowValues.length) return trXml;
      const [statusTxt, countTxt, noteTxt] = rowValues[checkIdx++];
      let cellIdx = 0;
      return trXml.replace(/<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/g, tcXml => {
        const idx = cellIdx++;
        if (idx === 3) return tcXml.replace(/<a:t>[^<]*<\/a:t>/, () => `<a:t>${xmlEscape(statusTxt)}</a:t>`);
        if (idx === 4) return tcXml.replace(/<a:t>[^<]*<\/a:t>/, () => `<a:t>${xmlEscape(countTxt)}</a:t>`);
        if (idx === 5) return tcXml.replace(/<a:t>[^<]*<\/a:t>/, () => `<a:t>${xmlEscape(noteTxt)}</a:t>`);
        return tcXml;
      });
    });
  }

  function detectPiiInState() {
    const curId = current();
    const activeNode = N[curId] || {};
    const isOcr = curId === 'ocr' || curId === 'out_ocr_fast' || activeNode.kind === 'FAST_OCR';
    if (!isOcr) {
      const hp = String(S.form.hasPII || '').trim();
      if (_isPiiYes(hp)) return { hasPii: true, desc: piiSummaryText() || '包含機敏資料(含個資)' };
      if (_isPiiNo(hp)) return { hasPii: false, desc: '' };
      return { hasPii: null, desc: hp.includes('不確定') ? '待確認（需協助評估是否包含機敏資料(含個資)）' : '待確認（尚未選擇是否包含機敏資料(含個資)）' };
    }

    const ocrDocs = S.ocr.isExpansion === '是'
      ? [...(S.ocr.newDocuments || []).filter(docPass), ...(S.ocr.previousDocuments || [])]
      : (S.ocr.docs || []).filter(docPass);
    const maskedPiiFields = [];
    const unmaskedPiiFields = [];
    let hasUncertainPii = false;
    let explicitNoPiiCount = 0;
    ocrDocs.forEach(doc => {
      (doc.targetFields || []).forEach(f => {
        if (f.hasPii === '有') {
          const mask = f.maskedContent ? `遮蔽:${f.maskedContent}` : '需遮蔽';
          maskedPiiFields.push(`${doc.name || '文件'}-${f.name || '欄位'}[${mask}]`);
        } else if (f.hasPii === '有_不需遮蔽') {
          unmaskedPiiFields.push(`${doc.name || '文件'}-${f.name || '欄位'}[不需遮蔽]`);
        } else if (f.hasPii === '無') {
          explicitNoPiiCount++;
        } else if (f.name && f.name.trim()) {
          hasUncertainPii = true;
        }
      });
    });
    if (maskedPiiFields.length > 0 || unmaskedPiiFields.length > 0) {
      const combined = [...maskedPiiFields, ...unmaskedPiiFields];
      const maskReminder = maskedPiiFields.length > 0
        ? '需遮蔽欄位送驗樣本請先行脫敏處理。'
        : '均標註為不需遮蔽，請依行內機敏資料與個資規範提供樣本。';
      return {
        hasPii: true,
        desc: `辨識欄位包含機敏資料(含個資)（${combined.slice(0, 3).join('、')}${combined.length > 3 ? '等' : ''}），${maskReminder}`
      };
    }
    if (_isPiiYes(S.form.hasPII)) return { hasPii: true, desc: piiSummaryText() || '包含機敏資料(含個資)' };
    if (hasUncertainPii) return { hasPii: null, desc: '待確認（部分驗測欄位尚未選擇是否包含機敏資料(含個資)）' };
    if (explicitNoPiiCount > 0 || _isPiiNo(S.form.hasPII)) return { hasPii: false, desc: '' };
    return { hasPii: null, desc: '待確認（尚未填寫欲擷取欄位之機敏資料(含個資)屬性，驗測前須再確認）' };
  }

  function detectSystemsInState() {
    const curId = current();
    const activeNode = N[curId] || {};
    const isOcr = curId === 'ocr' || curId === 'out_ocr_fast' || activeNode.kind === 'FAST_OCR';
    const isKm = curId.includes('km') || activeNode.kind === 'KM_EVALUATION' || S.history.includes('km_benefit');
    if (isKm && S.form.kmInterface && S.form.kmInterface !== '行內知識檢索引擎' && S.form.kmInterface !== '尚未決定') {
      return {
        hasSys: true,
        desc: `預計使用/介接系統：${S.form.kmInterface}（介面建置、串接及資料權限將由智金處評估確認）`
      };
    }
    if (!isOcr) {
      const hs = String(S.form.hasSys || '').trim();
      if (_isSysNeeded(hs)) {
        return { hasSys: true, desc: systemSummaryText() || '需要（新建或串接系統）' };
      }
      if (_isSysNone(hs)) {
        return { hasSys: false, desc: '' };
      }
      return {
        hasSys: null,
        desc: hs.includes('不確定') ? '待確認（需協助評估是否需要新建或串接系統）' : '待確認（尚未選擇是否需要新建或串接系統）'
      };
    }

    const ocrDocs = S.ocr.isExpansion === '是'
      ? [...(S.ocr.newDocuments || []).filter(docPass), ...(S.ocr.previousDocuments || [])]
      : (S.ocr.docs || []).filter(docPass);
    const uniq = (fn) => [...new Set(ocrDocs.map(fn).map(v => String(v || '').trim()).filter(Boolean))];
    const srcA = uniq(d => d.sourceA || d.inputSystem);
    const b2 = uniq(d => d.storageB2);
    const b2c = uniq(d => d.transferB2C);
    const cd = uniq(d => d.transferCD);
    const dstD = uniq(d => d.storageD || d.outputSystem);
    if (srcA.length > 0 || b2.length > 0 || dstD.length > 0) {
      const parts = [
        `來源(A)[${srcA.join('、') || '未填'}]`,
        b2.length ? `送辨識儲存(B2)[${b2.join('、')}]` : '',
        b2c.length ? `送入OCR(B2→C)[${b2c.join('、')}]` : '',
        cd.length ? `回傳(C→D)[${cd.join('、')}]` : '',
        `接收位置(D)[${dstD.join('、') || '未填'}]`
      ].filter(Boolean);
      return {
        hasSys: true,
        desc: parts.join(' ➔ ')
      };
    }
    if (_isSysNeeded(S.form.hasSys)) {
      return { hasSys: true, desc: systemSummaryText() || '需要（新建或串接系統）' };
    }
    if (_isSysNone(S.form.hasSys)) {
      return { hasSys: false, desc: '' };
    }
    return { hasSys: null, desc: '待確認（舊案擴充沿用既有系統架構，若有異動將於評估時確認）' };
  }

  function getNormalizedBenefitSummary(isOcrContext = false) {
    const fm = S.form || {};
    const isOcrNoNewFte = Boolean(isOcrContext && S.ocr?.isExpansion === '是' && S.ocr?.hasNewFte === '否');
    const priorStr = String(S.ocr?.previousFte ?? '').trim();
    const priorValid = isFiniteNonNeg(priorStr, MAX_PRIOR_FTE);
    const priorNum = priorValid ? Number(priorStr) : null;

    if (isOcrNoNewFte) {
      return {
        noNewFte: true,
        effectiveValidRows: 0,
        effectiveFte: 0,
        userVal: '沿用前案',
        timeVal: '沿用前案（本次無新增）',
        timeSub: '',
        benefitVal: '本次無新增 FTE',
        benefitSub: priorValid ? `前案 ${fmtN(priorNum, 2)} FTE（全案合計不變）` : '前案 FTE 未提供',
        priorFteText: priorValid ? `${fmtN(priorNum, 2)} FTE` : '未提供',
        newFteText: '0 FTE（本次無新增）',
        sumFteText: priorValid ? `${fmtN(priorNum, 2)} FTE` : '未提供前案數據',
        webSummaryText: ocrExpansionFteText()
      };
    }

    const tot = totalUserFte();
    const isMentor = !isOcrContext && _hasMentor(S);
    const stuBen = isMentor ? _mentorStudentBen(S) : null;
    const isAllBank = Boolean(fm.allBankStaff);
    const validUsersForBreak = (S.users || []).filter(u => (u.role || '').trim());
    const userBreakdown = isAllBank
      ? ''
      : (validUsersForBreak.length
        ? validUsersForBreak.slice(0, 4).map(u => `${u.role.trim()}${u.count ? ` ${u.count}人` : ''}`).join('、')
          + (validUsersForBreak.length > 4 ? ` 等 ${validUsersForBreak.length} 類（完整見附件）` : '')
        : '');
    const userVal = isAllBank
      ? '全行人員'
      : (tot.totalCount ? `共 ${tot.totalCount} 人` : (fm.userCount ? `共 ${fm.userCount} 人` : '待評估'));

    const instFte = tot.validRows ? tot.totalFte : 0;
    const stuFte = (isMentor && stuBen?.isValid) ? stuBen.fte : 0;
    const combinedFte = instFte + stuFte;
    const combinedYearly = (tot.validRows ? tot.totalYearly : 0) + (stuBen?.isValid ? stuBen.yearlyHours : 0);
    const effectiveValidRows = tot.validRows + (stuBen?.isValid ? 1 : 0);

    const curM = Number.isFinite(tot.currentMonthly) ? tot.currentMonthly : 0;
    const futM = Number.isFinite(tot.futureMonthly) ? tot.futureMonthly : 0;
    const hasCurFut = (curM > 0 || futM > 0);
    const timeVal = tot.validRows
      ? (hasCurFut ? `${fmtN(curM)}h ➔ ${fmtN(futM)}h` : `每月省 ${fmtN(tot.totalMonthly)}h`)
      : (isMentor && stuBen?.isValid ? `學員月增 ${fmtN(stuBen.monthlyHours, 1)}h` : '待評估');
    const validBenRows = (S.benefits || []).filter(b => benefitCalc(b));
    const singleBasis = (validBenRows.length === 1 && validBenRows[0].currentMinutes && validBenRows[0].futureMinutes)
      ? `（${validBenRows[0].currentMinutes}分→${validBenRows[0].futureMinutes}分／案）`
      : (validBenRows.length > 1 ? `（共 ${validBenRows.length} 項作業合計）` : '');
    let timeSub = tot.validRows ? `每月節省 ${fmtN(tot.totalMonthly)}h${singleBasis}` : '';
    if (isMentor && stuBen?.isValid) {
      const stuTimeTxt = `學員訓練年增 ${fmtN(stuBen.yearlyHours, 1)}h`;
      timeSub = timeSub ? `${timeSub}；${stuTimeTxt}` : stuTimeTxt;
    }

    const oCost = Number(fm.outsourceUnitCost) || 0;
    const oCases = Number(fm.outsourceMonthlyCases) || 0;
    const oYearly = (oCost > 0 && oCases > 0) ? (oCost * oCases * 12) : 0;
    const oLabel = String(fm.outsourceLabel || '').trim();
    const oPrefix = oLabel ? `【${oLabel}】` : '委外';

    const benefitVal = effectiveValidRows > 0
      ? `${fmtN(combinedYearly, 1)} 小時`
      : (oYearly > 0 ? `${oLabel ? `${truncatePptxText(oLabel, 14)} ` : '委外'}年省 $${Math.round(oYearly).toLocaleString('en-US')} 元` : '待評估');
    const rawUnitCost = isOcrContext ? (S.ocr?.ocrAnnualFteCost ?? fm.annualFteCost) : fm.annualFteCost;
    const unitCostValid = isFinitePositive(rawUnitCost, MAX_FTE_UNIT_COST);
    const annualFteCostPpt = unitCostValid ? Number(rawUnitCost) : 0;
    const mcPpt = totalMonthlyCases();
    const perCaseCostPpt = (annualFteCostPpt > 0 && tot.validRows && mcPpt > 0)
      ? (tot.currentMonthly * (annualFteCostPpt / F.meta.fteBase)) / mcPpt
      : null;
    const yrAmt = annualFteCostPpt > 0 ? combinedFte * annualFteCostPpt : 0;
    const subParts = [];
    if (isMentor && (tot.validRows || stuBen?.isValid)) {
      subParts.push(`合計 ${fmtN(combinedFte, 2)} FTE（面向一講師 ${fmtN(instFte, 2)} FTE ＋ 面向二學員 ${fmtN(stuFte, 2)} FTE）${(annualFteCostPpt > 0 && Number.isFinite(yrAmt)) ? `（約 $${Math.round(yrAmt).toLocaleString('en-US')} 元/年）` : ''}`);
    } else if (tot.validRows) {
      subParts.push(`約當 ${fteImpactText(tot.totalFte)}${(annualFteCostPpt > 0 && Number.isFinite(yrAmt)) ? `（約 $${Math.round(yrAmt).toLocaleString('en-US')} 元/年${perCaseCostPpt != null && Number.isFinite(perCaseCostPpt) ? `；現行每案約 $${Math.round(perCaseCostPpt).toLocaleString('en-US')}` : ''}）` : ''}`);
    }
    if (oYearly > 0 && effectiveValidRows > 0) {
      subParts.push(`${oPrefix}年省約 $${Math.round(oYearly).toLocaleString('en-US')} 元（${oCost}元×${oCases.toLocaleString('en-US')}件/月）`);
    }
    const benefitSub = subParts.join('；');
    const qualTxt = String(fm.benefit || '').replace(/\s+/g, ' ').trim();
    const benefitQual = qualTxt ? `質化效益：${truncatePptxText(qualTxt, 58)}` : '';
    const benefitQualFull = qualTxt ? `質化效益：${qualTxt}` : '';

    const priorFteText = priorValid ? `${fmtN(priorNum, 2)} FTE` : '未提供';
    const newFteText = tot.validRows ? `${fmtN(tot.totalFte, 2)} FTE` : '待評估';
    const sumFteText = (priorValid && tot.validRows) ? `${fmtN(priorNum + tot.totalFte, 2)} FTE` : '待評估';
    let webSummaryText = (isOcrContext && S.ocr?.isExpansion === '是')
      ? ocrExpansionFteText()
      : (tot.validRows ? `每月省約 ${fmtN(tot.totalMonthly)} 小時（年約 ${fmtN(tot.totalYearly, 0)} 小時，約 ${fmtN(tot.totalFte, 2)} FTE）` : '');
    if (isMentor && (tot.validRows || stuBen?.isValid)) {
      webSummaryText = `合計 ${fmtN(combinedFte, 2)} FTE（面向一講師節省 ${fmtN(instFte, 2)} FTE／年省 ${fmtN(tot.validRows ? tot.totalYearly : 0, 0)}h；面向二學員提升 ${fmtN(stuFte, 2)} FTE／年增 ${fmtN(stuBen?.isValid ? stuBen.yearlyHours : 0, 0)}h）`;
    }

    return {
      noNewFte: false,
      effectiveValidRows,
      effectiveFte: isMentor ? combinedFte : tot.totalFte,
      userVal,
      userBreakdown,
      timeVal,
      timeSub,
      benefitVal,
      benefitSub,
      benefitQual,
      benefitQualFull,
      priorFteText,
      newFteText,
      sumFteText,
      webSummaryText
    };
  }

  /* ================= Slide 2 左表共用組裝引擎（PPTX 與右側即時預覽 100% 同步） ================= */
  function buildAsIsFlowDesc(stepsArr, entryBr) {
    const branchOn = typeof isBranchEnabled === 'function' ? isBranchEnabled() : true;
    const lines = [];
    const oneLine = (str) => String(str || '').replace(/\s+/g, ' ').trim();
    const pushBrLines = (br, code) => {
      if (!branchOn || !br || !Array.isArray(br.paths) || !br.paths.length) return;
      let hasSkipped = false;
      const trackStrs = [];
      br.paths.forEach((p) => {
        if (p.skipPath) { hasSkipped = true; return; }
        const rawLbl = oneLine(p.label || '');
        const segs = [];
        (p.steps || []).filter(bs => bs.stage !== 'tobe_only').forEach(bs => {
          const nm = oneLine(bs.name || '');
          if (nm) segs.push(nm);
        });
        if (!segs.length) return;
        const joined = segs.join(' → ');
        if (rawLbl && rawLbl !== joined && !joined.startsWith(rawLbl)) {
          trackStrs.push(`${rawLbl}：${joined}`);
        } else {
          trackStrs.push(joined);
        }
      });
      if (!trackStrs.length) return;
      const condTxt = oneLine(br.condition || '');
      if (trackStrs.length === 1) {
        const suffix = hasSkipped ? '（其餘案件直接略過）' : '';
        lines.push(`${code} ${condTxt ? `${condTxt}：` : ''}${trackStrs[0]}${suffix}`);
      } else {
        const head = condTxt || (br.kind === 'parallel' ? '並行作業' : '分流作業');
        lines.push(`${code} ${head}：`);
        trackStrs.forEach(t => lines.push(`  • ${t}`));
        if (hasSkipped) lines.push('  • 其餘案件直接略過');
      }
    };
    let seq = 1;
    if (branchOn && entryBr && Array.isArray(entryBr.paths) && entryBr.paths.length) {
      pushBrLines(entryBr, `2.${seq++}`);
    }
    (stepsArr || []).forEach(s => {
      const code = `2.${seq++}`;
      const nm = oneLine(s.name || '');
      if (s.stage !== 'tobe_only' && nm) {
        lines.push(`${code} ${nm}`);
      }
      if (branchOn && s.branch && Array.isArray(s.branch.paths) && s.branch.paths.length) {
        pushBrLines(s.branch, `2.${seq++}`);
      }
    });
    return lines.join('\n');
  }

  function buildSlide2LeftSummary(typeId = 1) {
    const fm = S.form || {};
    const isOcrType = (typeId === 3 || typeId === 4);
    const isExclMentor = typeId === 1 && _isMentorExcl(S);
    const benOut = getNormalizedBenefitSummary(isOcrType);
    const noNewOcrFte = benOut.noNewFte;
    const unitFull = [fm.division, fm.dept, fm.section].filter(Boolean).join(' ') || '';
    const projectGoal = String(fm.projectGoal || '').trim();

    let usersDesc = '待填寫使用者工作職掌';
    if (noNewOcrFte) {
      usersDesc = '舊案擴充：本次未新增 FTE，沿用前案使用人員資料。';
    } else if (fm.allBankStaff) {
      usersDesc = '全行人員（全行各單位同仁皆適用，免逐一填寫角色明細）';
    } else if (S.users && S.users.length > 0) {
      const validUsers = S.users.filter(u => u.unit || u.role || u.task || u.job);
      if (validUsers.length > 0) {
        usersDesc = validUsers.map((u, i) => {
          const t = String(u.task || u.job || '').trim();
          return `[角色${i + 1}] ${[u.unit, u.role].filter(Boolean).join('／')}${u.count ? ` (${u.count}人)` : ''}${t ? `：${t}` : ''}`;
        }).join('\n');
      }
    } else if (fm.jobTitle) {
      const jd = String(fm.jobDuty || '').trim();
      usersDesc = `${fm.jobTitle}${jd ? `：${jd}` : ''}`;
    }

    const fullPainDesc = fm.pain ? fm.pain.trim() : '';
    const hasLongPain = fullPainDesc.length > 130;
    const workflowSteps = (S.workflowSteps && S.workflowSteps.length > 0) ? S.workflowSteps : [];
    const hasDetailedSteps = !isExclMentor && workflowSteps.length > 0 && workflowSteps.some(s =>
      (s.action && s.action.length > 10) || (s.pain && s.pain.length > 15) ||
      (s.aiHelp && s.aiHelp.length > 10) || (s.manualWork && s.manualWork.length > 8)
    );

    const validRolesList = fm.allBankStaff ? [] : (S.users || []).filter(u => u.unit || u.role || u.task || u.job);
    const isSplitRoles = !fm.allBankStaff && (typeId === 1 || typeId === 2) && (validRolesList.length > 3 || usersDesc.length > 260);
    let summaryRoles = '';
    if (isSplitRoles) {
      const briefLines = validRolesList.slice(0, 3).map((u, i) => {
        const who = [u.unit, u.role].filter(Boolean).join('／') || `角色${i + 1}`;
        const cnt = u.count ? `(${u.count}人)` : '';
        const rawDuty = String(u.task || u.job || '').trim();
        const duty = rawDuty ? `：${truncatePptxText(rawDuty, 34)}` : '';
        return `• ${who}${cnt}${duty}`;
      });
      summaryRoles = `${briefLines.join('\n')}\n（※ 共 ${validRolesList.length} 類角色，完整職掌見附件《業務現況與角色職掌明細表》）`;
    }

    const hasLongBenefit = String(fm.benefit || '').replace(/\s+/g, ' ').trim().length > 58;
    const needsRolesSlide = isSplitRoles;
    const needsWorkflowSlide = typeId === 1 && (hasDetailedSteps || (!isExclMentor && hasLongPain) || hasLongBenefit);

    let flowDesc = '';
    if (isExclMentor) {
      const m = S.mentor || {};
      const parts = [
        m.stage1Goal ? `① 訓練目的：${truncatePptxText(m.stage1Goal, 36)}` : '',
        m.stage2Materials ? `② 課程素材：${truncatePptxText(m.stage2Materials, 36)}` : '',
        m.stage3Training ? `③ 對話訓練：${truncatePptxText(m.stage3Training, 36)}` : '',
        m.stage4Review ? `④ 結果追蹤：${truncatePptxText(m.stage4Review, 36)}` : ''
      ].filter(Boolean);
      flowDesc = parts.join('\n') || 'AI Mentor 4 階段專屬訓練流程';
    } else {
      flowDesc = buildAsIsFlowDesc(S.workflowSteps, S.workflowEntryBranch);
      if (!flowDesc && fm.flow) flowDesc = fm.flow;
      if (!flowDesc) flowDesc = '待確認現行作業流程（待填寫）';
      if (flowDesc.length > 180) {
        flowDesc = truncatePptxText(flowDesc, 165) + '\n（※ 完整步驟詳見附件《現行流程步驟與 AI 改善方案明細表》）';
      }
    }

    const painMapForLeft = typeof computeWorkflowPainMap === 'function'
      ? computeWorkflowPainMap(S.workflowSteps || [], S.workflowEntryBranch)
      : { byStep: new Map() };
    const flatAsIsForPain = isExclMentor
      ? []
      : flattenWorkflowSteps(S.workflowSteps || [], S.workflowEntryBranch)
          .filter(({ step: s }) => s.stage !== 'tobe_only' && s.pain && s.pain.trim() && s.pain.trim() !== '無明顯痛點');
    const painBulletList = flatAsIsForPain.length
      ? flatAsIsForPain.map(({ step: s, code }) => {
          const pn = painMapForLeft.byStep.get(s);
          return `${pn ? `痛點 ${pn}` : `步驟 ${code}`}（${s.name || '未命名'}）：${s.pain.trim()}`;
        })
      : (fullPainDesc ? fullPainDesc.split('\n').filter(Boolean) : []);

    let displayPain = isExclMentor
      ? (String(S.mentor?.stage1Goal || '').trim() ? `【訓練目的】${truncatePptxText(S.mentor.stage1Goal, 140)}` : 'AI Mentor 對練機器人專案需求')
      : '待填寫現行作業痛點';
    let painDropped = 0;
    let painTruncated = false;
    if (painBulletList.length) {
      const kept = [];
      let len = 0;
      for (const rawItem of painBulletList) {
        const item = rawItem.length > 90 ? (painTruncated = true, truncatePptxText(rawItem, 90)) : rawItem;
        if (kept.length > 0 && len + item.length > 180) break;
        kept.push(item);
        len += item.length + 1;
      }
      painDropped = painBulletList.length - kept.length;
      displayPain = kept.join('\n');
      if (painDropped > 0 || painTruncated) {
        const targetContName = needsWorkflowSlide ? '附件《現行流程步驟與 AI 改善方案明細表》' : '附件《業務現況與角色職掌明細表》';
        displayPain += painDropped > 0
          ? `\n（※ 其餘 ${painDropped} 項痛點詳見${targetContName}）`
          : `\n（※ 完整痛點全文詳見${targetContName}）`;
      }
    }

    return {
      benOut,
      unitFull,
      projectGoal,
      usersDesc,
      validRolesList,
      isSplitRoles,
      summaryRoles,
      needsRolesSlide,
      needsWorkflowSlide,
      fullPainDesc,
      workflowSteps,
      flowDesc,
      painBulletList,
      displayPain,
      painDropped,
      userVal: benOut.userVal,
      userBreakdown: benOut.userBreakdown,
      timeVal: benOut.timeVal,
      timeSub: benOut.timeSub,
      benefitVal: benOut.benefitVal,
      benefitSub: benOut.benefitSub,
      benefitQual: benOut.benefitQual,
      benefitQualFull: benOut.benefitQualFull || benOut.benefitQual || ''
    };
  }

  function validateStateBeforePptxExport(activeNode) {
    const isOcr = activeNode.kind === 'FAST_OCR';
    const isExpansion = isOcr && S.ocr?.isExpansion === '是';
    const noNewFte = isExpansion && S.ocr?.hasNewFte === '否';

    if (!noNewFte) {
      const tot = totalUserFte();
      if (tot.hasOverflow || tot.invalidNumericRows > 0) {
        return '效益試算表含有不合法或超出合理上限的極端數值（例如負數或 1e308），請返回上一步修正後再下載簡報';
      }
      if (!isOcr && _hasMentor(S) && _mentorStudentBen(S).isPartial) {
        return 'AI Mentor 學員訓練時數 (A)(B)(C)(D) 須填寫完整有效正數，請返回上一步修正後再下載簡報';
      }
      const unitCostStr = String(isOcr ? (S.ocr?.ocrAnnualFteCost ?? '') : (S.form?.annualFteCost ?? '')).trim();
      if (unitCostStr !== '' && !isFinitePositive(unitCostStr, MAX_FTE_UNIT_COST)) {
        return '單一人力成本費用須為大於 0 的合理數值（或留白），請返回上一步修正後再下載簡報';
      }
    }
    if (isOcr) {
      if (isExpansion) {
        const pf = String(S.ocr?.previousFte ?? '').trim();
        if (pf !== '' && !isFiniteNonNeg(pf, MAX_PRIOR_FTE)) {
          return '前案效益 FTE 數值不合法（不得為負數或極端數值），請返回上一步修正後再下載簡報';
        }
      }
      if (S.ocr?.apiCostStatus === 'amount' && !isFiniteNonNeg(S.ocr?.apiCostAmount, MAX_API_COST)) {
        return '系統 API 串接預估金額不合法，請返回上一步修正後再下載簡報';
      }
      const checkDocs = isExpansion ? (S.ocr?.newDocuments || []) : (S.ocr?.docs || []);
      for (const d of checkDocs) {
        if (d.isOcr === '是' && !isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL)) {
          return `文件「${d.name || '未命名'}」每月文件數量須為大於 0 的正整數，請返回修正後再下載簡報`;
        }
        const ps = String(d.avgPages ?? '').trim();
        if (ps !== '' && !isStrictPositiveIntStr(ps, MAX_OCR_PAGES)) {
          return `文件「${d.name || '未命名'}」每份平均頁數須為大於 0 的正整數（不可為小數或負數），請返回修正後再下載簡報`;
        }
      }
    }
    return '';
  }

  function appendSlidesToZip(zip, slidesXmlArr, origSlide7Rels) {
    if (!Array.isArray(slidesXmlArr) || !slidesXmlArr.length) return [];
    return (async () => {
      let presXml = await zip.file('ppt/presentation.xml').async('text');
      let presRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
      let ctXml = await zip.file('[Content_Types].xml').async('text');
      let maxSldId = Math.max(2147483500, ...Array.from(presXml.matchAll(/<p:sldId id="(\d+)"/g), m => Number(m[1])));
      let maxRelId = Math.max(30, ...Array.from(presRels.matchAll(/Id="rId(\d+)"/g), m => Number(m[1])));
      let maxSlideNum = Math.max(12, ...Array.from(presRels.matchAll(/Target="slides\/slide(\d+)\.xml"/g), m => Number(m[1])));
      const baseSlideCount = (presXml.match(/<p:sldId\b/g) || []).length;
      const pageNumbers = [];
      slidesXmlArr.forEach((slideXml, idx) => {
        const sNum = ++maxSlideNum;
        const rId = `rId${++maxRelId}`;
        const sldId = `${++maxSldId}`;
        zip.file(`ppt/slides/slide${sNum}.xml`, slideXml);
        zip.file(`ppt/slides/_rels/slide${sNum}.xml.rels`, origSlide7Rels);
        ctXml = ctXml.replace('</Types>', `<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
        presRels = presRels.replace('</Relationships>', `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/></Relationships>`);
        presXml = presXml.replace('</p:sldIdLst>', `<p:sldId id="${sldId}" r:id="${rId}"/></p:sldIdLst>`);
        pageNumbers.push(baseSlideCount + idx + 1);
      });
      zip.file('[Content_Types].xml', ctXml);
      zip.file('ppt/_rels/presentation.xml.rels', presRels);
      zip.file('ppt/presentation.xml', presXml);
      return pageNumbers;
    })();
  }

  /* ================= 量化效益拆算明細與資料來源附錄頁產生器 ================= */
  function buildBenefitAndDataSourceSlides(origSlide7Xml, pName, typeId, benOut, ovfTracker) {
    const outSlides = [];
    const fm = S.form || {};
    const isOcrType = (typeId === 3 || typeId === 4);
    const tot = totalUserFte();
    const isMentor = !isOcrType && _hasMentor(S);
    const stuBen = isMentor ? _mentorStudentBen(S) : null;
    const oCost = Number(fm.outsourceUnitCost) || 0;
    const oCases = Number(fm.outsourceMonthlyCases) || 0;
    const oYearly = (oCost > 0 && oCases > 0) ? (oCost * oCases * 12) : 0;
    const oLabel = String(fm.outsourceLabel || '').trim();

    const rawBenRows = benOut.noNewFte
      ? []
      : (S.benefits || []).map(b => ({ b, r: benefitCalc(b) })).filter(x => x.r);

    const calcRows = rawBenRows.map(({ b, r }) => {
      const bt = benefitPptRowTexts(b, r);
      return {
        task: String(b.task || '未命名作業').trim(),
        peopleFreq: `${bt.people}｜${bt.freq}`,
        timeDiff: `${bt.current} ➔ ${bt.future}`,
        saved: `月省 ${fmtN(r.savedMonthly, 1)}h\n年省 ${fmtN(r.savedYearly, 1)}h`,
        fte: `${fmtN(r.fte, 2)} FTE`
      };
    });
    if (!benOut.noNewFte && isMentor && stuBen?.isValid) {
      const m = S.mentor || {};
      calcRows.push({
        task: 'AI Mentor 學員對話訓練（面向二）',
        peopleFreq: `年辦 ${m.trainFreqYearly} 次 × ${m.trainPeoplePerPeriod} 人 × ${m.trainTimesPerPerson} 次/人`,
        timeDiff: `每次 ${m.trainAvgMinutes} 分鐘（增量學習）`,
        saved: `月增 ${fmtN(stuBen.monthlyHours, 1)}h\n年增 ${fmtN(stuBen.yearlyHours, 1)}h`,
        fte: `${fmtN(stuBen.fte, 2)} FTE`
      });
    }
    if (!benOut.noNewFte && oYearly > 0) {
      calcRows.push({
        task: oLabel || '委外按件計酬費用節省',
        peopleFreq: `${fmtN(oCases, 0)} 件／月 × 12 月`,
        timeDiff: `單價 $${fmtN(oCost, 0)} 元／件`,
        saved: `月省 $${fmtN(Math.round(oCost * oCases), 0)} 元\n年省 $${fmtN(Math.round(oYearly), 0)} 元`,
        fte: '委外省費'
      });
    }

    if (calcRows.length > 0) {
      const colWidths = [540000, 2500000, 2100000, 2360000, 2300000, 1816000];
      const fteBase = Number(F?.meta?.fteBase || 1612.8);
      const fteBaseDesc = String(F?.meta?.fteBaseText || `${fteBase.toLocaleString('en-US')} 小時／年`).trim();
      const rawUnitCost = isOcrType ? (S.ocr?.ocrAnnualFteCost ?? fm.annualFteCost) : fm.annualFteCost;
      const annualFteCostPpt = isFinitePositive(rawUnitCost, MAX_FTE_UNIT_COST) ? Number(rawUnitCost) : 0;
      const mcPpt = totalMonthlyCases();
      const perCaseCostPpt = (annualFteCostPpt > 0 && tot.validRows && mcPpt > 0)
        ? (tot.currentMonthly * (annualFteCostPpt / fteBase)) / mcPpt
        : null;
      const combinedFte = (tot.validRows ? tot.totalFte : 0) + ((isMentor && stuBen?.isValid) ? stuBen.fte : 0);
      const combinedYearly = (tot.validRows ? tot.totalYearly : 0) + ((isMentor && stuBen?.isValid) ? stuBen.yearlyHours : 0);
      const combinedMonthly = (tot.validRows ? tot.totalMonthly : 0) + ((isMentor && stuBen?.isValid) ? stuBen.monthlyHours : 0);
      const yrAmt = annualFteCostPpt > 0 ? combinedFte * annualFteCostPpt : 0;

      const formulaLines = [
        `• 換算基準：1 FTE ＝ ${fteBaseDesc}；年省時數 ＝ 月省時數 × 12；約當 FTE ＝ 年省時數 ÷ ${fteBase.toLocaleString('en-US')}`
      ];
      if (annualFteCostPpt > 0 && combinedFte > 0 && Number.isFinite(yrAmt)) {
        formulaLines.push(`• 人力成本換算：年省人力價值 ＝ ${fmtN(combinedFte, 2)} FTE × $${Math.round(annualFteCostPpt).toLocaleString('en-US')} 元／FTE ＝ 約 $${Math.round(yrAmt).toLocaleString('en-US')} 元／年`);
      }
      if (perCaseCostPpt != null && Number.isFinite(perCaseCostPpt)) {
        formulaLines.push(`• 單案成本換算：現行月工時(${fmtN(tot.currentMonthly, 1)}h) × 每小時費率 ÷ 月案量(${fmtN(mcPpt, 0)}件) ≈ $${Math.round(perCaseCostPpt).toLocaleString('en-US')} 元／案`);
      }
      if (typeId === 4) {
        formulaLines.push(`• 擴充案累計：前案 ${benOut.priorFteText} ＋ 本次 ${benOut.newFteText} ＝ 合計 ${benOut.sumFteText}`);
      }
      const formulaText = formulaLines.join('\n');
      const formulaEstH = Math.min(1300000, Math.max(520000, formulaLines.length * 240000 + 180000));
      const reserveLastH = 440000 + formulaEstH;

      const pages = paginatePptRowsByHeight(calcRows, (row) => estimatePptRowHeight([
        { text: safePptCellText(row.task, 90), colW: colWidths[1], sz: 950 },
        { text: safePptCellText(row.peopleFreq, 80), colW: colWidths[2], sz: 900 },
        { text: row.timeDiff, colW: colWidths[3], sz: 900 },
        { text: row.saved, colW: colWidths[4], sz: 900 },
        { text: row.fte, colW: colWidths[5], sz: 950 }
      ], 420000), PPT_OCR_TABLE_MAX_BODY_H, reserveLastH);

      const cols = `<a:tblGrid>${colWidths.map(w => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>`;
      const headerRow = `<a:tr h="340000">
        ${makeKmCell('序號', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('作業項目', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('人數與頻率', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('現行 ➔ AI 後耗時', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('月省／年省時數', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('約當 FTE', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      </a:tr>`;
      const hMerge4 = '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>'.repeat(4);

      pages.forEach((pObj, pIdx) => {
        const isLast = pIdx === pages.length - 1;
        const pageNote = pages.length > 1 ? `（第 ${pIdx + 1}／${pages.length} 頁）` : '';
        const title = `附件、量化效益拆算明細與計算邏輯${pageNote}`;
        const bodyRows = pObj.rows.map(({ item: row, rowH }, idx) => {
          const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
          const seq = String(pObj.startIdx + idx + 1);
          return `<a:tr h="${rowH}">
            ${makeKmCell(seq, false, 950, 'ctr', bg, '1F2937')}
            ${makeKmCell(row.task, true, 950, 'l', bg, '11676F', null, { tracker: ovfTracker, maxChars: 90, maxLines: 5, colW: colWidths[1], sourceLabel: `量化效益 #${seq} 作業項目` })}
            ${makeKmCell(row.peopleFreq, false, 900, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 80, maxLines: 4, colW: colWidths[2], sourceLabel: `量化效益「${row.task}」人數與頻率` })}
            ${makeKmCell(row.timeDiff, false, 900, 'l', bg, '1F2937')}
            ${makeKmCell(row.saved, false, 900, 'ctr', bg, '134E55')}
            ${makeKmCell(row.fte, true, 950, 'ctr', bg, '11676F')}
          </a:tr>`;
        }).join('');

        let footerRows = '';
        if (isLast) {
          const sumTimeDiff = tot.validRows ? `現行 ${fmtN(tot.currentMonthly, 1)}h ➔ ${fmtN(tot.futureMonthly, 1)}h／月` : '—';
          const sumSaved = combinedYearly > 0
            ? `月省 ${fmtN(combinedMonthly, 1)}h／年省 ${fmtN(combinedYearly, 1)}h`
            : (oYearly > 0 ? `委外年省 $${fmtN(Math.round(oYearly), 0)} 元` : '—');
          const sumFteTxt = combinedFte > 0
            ? `${fmtN(combinedFte, 2)} FTE${yrAmt > 0 ? `\n(約 $${Math.round(yrAmt).toLocaleString('en-US')} 元/年)` : ''}`
            : (oYearly > 0 ? `$${Math.round(oYearly).toLocaleString('en-US')} 元/年` : '—');
          footerRows = `<a:tr h="440000">
            ${makeKmCell('合計', true, 950, 'ctr', 'E6F2F3', '134E55')}
            ${makeKmCell(`共 ${calcRows.length} 項效益項目`, true, 950, 'l', 'E6F2F3', '134E55', '2')}<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>
            ${makeKmCell(sumTimeDiff, false, 900, 'ctr', 'E6F2F3', '134E55')}
            ${makeKmCell(sumSaved, true, 900, 'ctr', 'E6F2F3', '134E55')}
            ${makeKmCell(sumFteTxt, true, 900, 'ctr', 'E6F2F3', '11676F')}
          </a:tr>
          <a:tr h="${formulaEstH}">
            ${makeKmCell('計算邏輯', true, 950, 'ctr', 'EFF6FF', '1E3A8A')}
            ${makeKmCell(formulaText, false, 880, 'l', 'F8FAFC', '1F2937', '5')}${hMerge4}
          </a:tr>`;
        }

        const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${bodyRows}${footerRows}</a:tbl>`;
        outSlides.push(replaceSlide7Table(origSlide7Xml, pName, '量化效益拆算明細表', title, '附件｜量化效益拆算', '完整呈現各項作業人數、頻率、工時變化與 FTE／人力成本換算公式，便於離線覆核驗算', newTbl));
      });
    }

    // 資料來源明細表（只要有填寫即自動產出）
    const validDs = (S.dataSources || []).filter(r => r && Object.values(r).some(v => String(v || '').trim()));
    if (validDs.length > 0) {
      const dsColW = [600000, 2900000, 1800000, 4116000, 2200000];
      const dsPages = paginatePptRowsByHeight(validDs, (ds) => estimatePptRowHeight([
        { text: safePptCellText(ds.name || '—', 90), colW: dsColW[1], sz: 950 },
        { text: ds.format || '—', colW: dsColW[2], sz: 950 },
        { text: safePptCellText(ds.location || '—', 160), colW: dsColW[3], sz: 950 },
        { text: safePptCellText(ds.quantity || '—', 80), colW: dsColW[4], sz: 950 }
      ], 420000));
      const dsCols = `<a:tblGrid>${dsColW.map(w => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>`;
      const dsHeader = `<a:tr h="340000">
        ${makeKmCell('序號', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('資料源名稱', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('檔案格式', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('存放位置', true, 1000, 'ctr', '11676F', 'FFFFFF')}
        ${makeKmCell('數量／規模', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      </a:tr>`;
      dsPages.forEach((pObj, pIdx) => {
        const pageNote = dsPages.length > 1 ? `（第 ${pIdx + 1}／${dsPages.length} 頁）` : '';
        const title = `附件、專案資料來源明細表${pageNote}`;
        const rowsHtml = pObj.rows.map(({ item: ds, rowH }, idx) => {
          const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
          const seq = String(pObj.startIdx + idx + 1);
          return `<a:tr h="${rowH}">
            ${makeKmCell(seq, false, 950, 'ctr', bg, '1F2937')}
            ${makeKmCell(ds.name || '—', true, 950, 'l', bg, '11676F', null, { tracker: ovfTracker, maxChars: 90, maxLines: 5, colW: dsColW[1], sourceLabel: `資料來源 #${seq} 名稱` })}
            ${makeKmCell(ds.format || '—', false, 950, 'ctr', bg, '1F2937')}
            ${makeKmCell(ds.location || '—', false, 950, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 160, maxLines: 6, colW: dsColW[3], sourceLabel: `資料來源「${ds.name || seq}」存放位置` })}
            ${makeKmCell(ds.quantity || '—', false, 950, 'l', bg, '1F2937', null, { tracker: ovfTracker, maxChars: 80, maxLines: 4, colW: dsColW[4], sourceLabel: `資料來源「${ds.name || seq}」數量規模` })}
          </a:tr>`;
        }).join('');
        const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${dsCols}${dsHeader}${rowsHtml}</a:tbl>`;
        outSlides.push(replaceSlide7Table(origSlide7Xml, pName, '資料來源明細表', title, '附件｜資料來源', '完整列出專案所需資料源名稱、格式、存放位置與規模', newTbl));
      });
    }

    return outSlides;
  }

  /* ================= 超長欄位自動附錄頁《詳細補充說明》產生器 ================= */
  function splitLongOverflowText(text, maxChunkChars = 560, maxChunkLines = 16) {
    const s = String(text || '').replace(/\r\n?/g, '\n').trim();
    if (!s) return [''];
    const rawLines = s.split('\n');
    if (s.length <= maxChunkChars && rawLines.length <= maxChunkLines) return [s];
    const chunks = [];
    let buf = [];
    let bufChars = 0;
    const flush = () => {
      if (buf.length) {
        chunks.push(buf.join('\n').trim());
        buf = [];
        bufChars = 0;
      }
    };
    for (const line of rawLines) {
      if (line.length <= maxChunkChars) {
        if (buf.length >= maxChunkLines || (buf.length > 0 && bufChars + line.length + 1 > maxChunkChars)) {
          flush();
        }
        buf.push(line);
        bufChars += line.length + 1;
      } else {
        flush();
        let remain = line;
        while (remain.length > maxChunkChars) {
          let cut = remain.lastIndexOf('。', maxChunkChars);
          if (cut < Math.floor(maxChunkChars * 0.45)) cut = remain.lastIndexOf('；', maxChunkChars);
          if (cut < Math.floor(maxChunkChars * 0.45)) cut = maxChunkChars;
          else cut += 1;
          chunks.push(remain.slice(0, cut).trim());
          remain = remain.slice(cut).trim();
        }
        if (remain) {
          buf.push(remain);
          bufChars = remain.length;
        }
      }
    }
    flush();
    return chunks.length ? chunks : [''];
  }

  function buildOverflowAppendixSlides(origSlide7Xml, pName, ovfTracker) {
    if (!ovfTracker || !ovfTracker.entries.length) return { slidesXml: [], entryPageIdxMap: new Map() };
    const colWidths = [1100000, 2600000, 7916000];
    const rowItems = [];
    ovfTracker.entries.forEach(e => {
      const parts = splitLongOverflowText(e.fullText, 560);
      parts.forEach((partText, pIdx) => {
        rowItems.push({
          seq: e.seq,
          code: parts.length > 1 ? `補充-${e.seq}\n(${pIdx + 1}/${parts.length})` : `補充-${e.seq}`,
          sourceLabel: parts.length > 1 ? `${e.sourceLabel}（續 ${pIdx + 1}）` : e.sourceLabel,
          text: partText,
          isFirstPart: pIdx === 0
        });
      });
    });

    const pages = paginatePptRowsByHeight(rowItems, (it) => estimatePptRowHeight([
      { text: it.code, colW: colWidths[0], sz: 950 },
      { text: it.sourceLabel, colW: colWidths[1], sz: 950 },
      { text: it.text, colW: colWidths[2], sz: 920 }
    ], 420000), PPT_OCR_TABLE_MAX_BODY_H);

    const cols = `<a:tblGrid>${colWidths.map(w => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>`;
    const headerRow = `<a:tr h="340000">
      ${makeKmCell('補充編號', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('來源欄位', true, 1000, 'ctr', '11676F', 'FFFFFF')}
      ${makeKmCell('完整說明內容', true, 1000, 'ctr', '11676F', 'FFFFFF')}
    </a:tr>`;

    const entryPageIdxMap = new Map();
    const slidesXml = pages.map((pObj, pIdx) => {
      const pageNote = pages.length > 1 ? `（第 ${pIdx + 1}／${pages.length} 頁）` : '';
      const title = `附件、詳細補充說明（完整原文對照）${pageNote}`;
      const bodyRows = pObj.rows.map(({ item: it, rowH }, idx) => {
        if (it.isFirstPart && !entryPageIdxMap.has(it.seq)) {
          entryPageIdxMap.set(it.seq, pIdx);
        }
        const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
        return `<a:tr h="${rowH}">
          ${makeKmCell(it.code, true, 950, 'ctr', bg, 'DC2626')}
          ${makeKmCell(it.sourceLabel, true, 950, 'l', bg, '11676F')}
          ${makeKmCell(it.text, false, 920, 'l', bg, '1F2937')}
        </a:tr>`;
      }).join('');
      const newTbl = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr>${cols}${headerRow}${bodyRows}</a:tbl>`;
      return replaceSlide7Table(origSlide7Xml, pName, '詳細補充說明', title, '附件｜詳細補充說明', '收錄前頁表格因版面篇幅限制未完整顯示之欄位全文，請依補充編號對照查閱', newTbl);
    });

    return { slidesXml, entryPageIdxMap };
  }

  async function generatePptxBlob(opts = {}) {
    const noPptOutcomes = new Set([
      'out_call', 'out_faq', 'out_it_rpa', 'out_ds_bi',
      'out_contact', 'out_contact_ai',
      'out_not_ocr', 'out_ocr_improve', 'out_unclear'
    ]);
    if (noPptOutcomes.has(current())) {
      if (!opts.silent) toast('此場景由專責單位受理，無須下載本系統之申請表');
      return null;
    }
    if ((!window.JSZip || !window.PPTX_TEMPLATE_B64) && typeof window.FAPGT_LOAD_SCRIPT === 'function') {
      if (!opts.silent) toast('正在載入簡報產生元件，請稍候...');
      try {
        const loads = [];
        if (!window.JSZip) loads.push(window.FAPGT_LOAD_SCRIPT('js/jszip.min.js', false));
        if (!window.PPTX_TEMPLATE_B64) loads.push(window.FAPGT_LOAD_SCRIPT('js/pptx_template.js', false));
        await Promise.all(loads);
      } catch (_) {}
    }
    if (!window.JSZip || !window.PPTX_TEMPLATE_B64) {
      if (!opts.silent) alert('簡報產生器元件載入中，請稍候重試！');
      return null;
    }

    const activeNode = N[current()] || {};
    const skipStrictCheck = Boolean(opts.draftPreview || opts.blankTemplate);
    if (!skipStrictCheck) {
      if (activeNode.kind === 'KM_EVALUATION' && !kmDocumentsValid()) {
        if (!opts.silent) toast('檢索文件資料尚未填寫完整，請返回上一步補齊後再下載');
        return null;
      }
      const preExportErr = validateStateBeforePptxExport(activeNode);
      if (preExportErr) {
        if (!opts.silent) toast(preExportErr);
        return null;
      }
    }

    try {
      if (!opts.silent) toast('正在產生橫式 PPT 簡報檔，請稍候...');
      const zip = new JSZip();
      await zip.loadAsync(window.PPTX_TEMPLATE_B64, { base64: true });

      const fm = S.form;
      const d = derived();
      const id = current();
      const node = N[id] || {};
      const tot = totalUserFte();
      const pName = String(fm.projectName || '').trim() || 'AI專案需求評估';
      const deptFull = [fm.division, fm.dept, fm.section].filter(Boolean).join(' ') || '未填寫需求單位';
      const useDeptFull = (fm.useSameUnit === 'no')
        ? [fm.useDivision, fm.useDept].filter(Boolean).join(' ')
        : deptFull;
      const testerFull = (fm.useSameUnit === 'no')
        ? `預計驗測人員類別：${fm.useTesterName || '未填'}`
        : `${fm.name || '未填'} (${fm.ext || '未填'})`;

      let unitText = deptFull;
      if (fm.useSameUnit === 'all') {
        unitText = `提案:${deptFull} (使用:全行使用)`;
      } else if (fm.useSameUnit === 'no') {
        const uList = (fm.useUnits && fm.useUnits.length)
          ? fm.useUnits.map(u => [u.division, u.dept, u.section].filter(Boolean).join(' ')).filter(Boolean)
          : [useDeptFull].filter(Boolean);
        const uStr = uList.length > 1 ? uList.map((u, i) => `[單位${i + 1}] ${u}`).join('； ') : (uList[0] || '未填');
        unitText = `提案:${deptFull} (使用:${uStr})`;
      }

      const emailPart = fm.email ? ` / ${fm.email}` : '';
      let windowText = `${fm.name || '未填'}(${fm.ext || '未填'}${emailPart})`;
      if (fm.useSameUnit === 'no') {
        const tList = (fm.useUnits && fm.useUnits.length)
          ? fm.useUnits.map(u => {
              const mail = u.testerEmail ? ` / ${u.testerEmail}` : '';
              const ext = u.testerExt ? `(${u.testerExt}${mail})` : (mail ? `(${mail.slice(3)})` : '');
              return `${u.testerName || '未填'}${ext}`;
            }).filter(Boolean)
          : [testerFull].filter(Boolean);
        const tStr = tList.length > 1 ? tList.map((t, i) => `[單位${i + 1}] ${t}`).join('； ') : (tList[0] || '未填');
        windowText = `提案:${fm.name || '未填'}(${fm.ext || '未填'}${emailPart}) / 驗測窗口:${tStr}`;
      }

      // 判定 4 大型別
      let typeId = 1;
      if (node.kind === 'FAST_OCR') {
        typeId = S.ocr && S.ocr.isExpansion === '是' ? 4 : 3;
      } else if (node.kind === 'KM_EVALUATION' || id === 'out_km2g' || id === 'out_km_interview' || S.history.includes('km_benefit')) {
        typeId = 2;
      } else {
        typeId = 1;
      }

      const cfg = SLIDE_CONFIG[typeId];

      // 收集 OCR 合格文件、欄位異動明細與驗測欄位清單 (D03, D04, D05, D06, D14)
      const isOcrType = (typeId === 3 || typeId === 4);
      const ocrQualifiedSpecDocs = typeId === 4
        ? (S.ocr?.newDocuments || []).filter(docPass)
        : (typeId === 3 ? (S.ocr?.docs || []).filter(docPass) : []);
      const ocrFieldChangeRows = [];
      if (typeId === 4) {
        (S.ocr?.previousDocuments || []).forEach(doc => {
          const dName = String(doc?.name || '').trim() || '未命名既有文件';
          (doc.fieldItems || []).forEach(fi => {
            const orig = String(fi?.name || '').trim();
            if (!orig) return;
            const ch = fi.change || '保留';
            const detail = ch === '修改'
              ? `修改後新名稱：${String(fi.newName || '').trim() || '（待補填）'}`
              : (ch === '新增'
                  ? `本次新增擷取欄位：${orig}`
                  : (ch === '刪除' ? '本次取消擷取此欄位' : `沿用既有欄位：${orig}`));
            ocrFieldChangeRows.push({ docName: dName, origName: orig, change: ch, detail });
          });
        });
      }

      const targetOcrDocs = typeId === 4
        ? [...(S.ocr?.previousDocuments || []), ...ocrQualifiedSpecDocs]
        : (typeId === 3 ? ocrQualifiedSpecDocs : []);
      const allOcrFields = [];
      targetOcrDocs.forEach(doc => {
        const dName = String(doc?.name || '').trim() || '未命名文件';
        const explicitTargets = (doc.targetFields || []).filter(f => f && String(f.name || '').trim());
        if (explicitTargets.length) {
          explicitTargets.forEach(f => {
            allOcrFields.push({
              docName: dName,
              name: f.name.trim(),
              exampleAnswer: f.exampleAnswer || f.sampleAnswer || f.expected || '',
              sampleAnswer: f.exampleAnswer || f.sampleAnswer || f.expected || '',
              hasPii: f.hasPii || '',
              maskedContent: f.maskedContent || '',
              notes: f.notes || f.note || '',
              note: f.notes || f.note || ''
            });
          });
        } else if (typeId === 4 && Array.isArray(doc.fieldItems)) {
          // 若既有／共用文件未額外填寫下方驗測表，自動由欄位異動清單帶入非刪除欄位以保一致性 (D04)
          doc.fieldItems.filter(fi => String(fi?.name || '').trim() && fi.change !== '刪除').forEach(fi => {
            const finalName = (fi.change === '修改' && String(fi.newName || '').trim()) ? String(fi.newName).trim() : String(fi.name).trim();
            const chNote = fi.change === '修改' ? `原「${String(fi.name).trim()}」修改為「${finalName}」` : `欄位狀態：${fi.change || '保留'}`;
            allOcrFields.push({
              docName: dName,
              name: finalName,
              exampleAnswer: '',
              sampleAnswer: '',
              hasPii: '',
              maskedContent: '',
              notes: chNote,
              note: chNote
            });
          });
        }
      });

      const leftSum = buildSlide2LeftSummary(typeId);
      const {
        benOut, usersDesc, validRolesList, isSplitRoles, summaryRoles,
        needsRolesSlide, needsWorkflowSlide, fullPainDesc, workflowSteps,
        flowDesc, displayPain, userVal, userBreakdown, timeVal, timeSub,
        benefitVal, benefitSub, benefitQual, benefitQualFull
      } = leftSum;
      const ovfTracker = createOverflowTracker();
      const ROLES_PAGE_SIZE = 3;
      const rolesTotalPages = isSplitRoles ? Math.max(1, Math.ceil(validRolesList.length / ROLES_PAGE_SIZE)) : 0;

      const KM_PAGE_SIZE = 7;
      const kmDocs = S.kmDocuments || [];
      const kmTotalPages = (typeId === 2) ? Math.max(1, Math.ceil(kmDocs.length / KM_PAGE_SIZE)) : 1;
      let kmGrandTotalPages = 0;
      kmDocs.forEach(d => { kmGrandTotalPages += (Number(d.pages || d.count) || 0); });
      kmDocs._fullTotalDocs = kmDocs.length;

      const needsOcrTableSlide = (typeId === 3 || typeId === 4) && allOcrFields.length > 0;

      // 預先快取未修改的 slide7 範本（避免續頁覆寫後遺失基礎結構）
      const origSlide7Xml = await zip.file('ppt/slides/slide7.xml').async('text');
      const origSlide7Rels = await zip.file('ppt/slides/_rels/slide7.xml.rels').async('uint8array');

      // 決定投影片清單 (Type 3/4 之所有 OCR 附件表改於下方動態分頁追加，確保 60 欄／500 文件不溢出)
      const activeSlides = [...cfg.slides];
      const activeRids = [...cfg.rIds];
      if ((needsRolesSlide || needsWorkflowSlide) && !activeSlides.includes(7)) {
        activeSlides.push(7);
        activeRids.push('rId18');
      }

      // 1. 調整 presentation.xml 投影片清單
      let presXml = await zip.file('ppt/presentation.xml').async('text');
      const newSldList = activeSlides.map((s, idx) => `<p:sldId id="${SLIDE_IDS[s]}" r:id="${activeRids[idx]}"/>`).join('');
      presXml = presXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${newSldList}</p:sldIdLst>`);
      zip.file('ppt/presentation.xml', presXml);

      // AI 功能勾選代碼
      const scenarioFromChoice = S.choices.scenario
        ? (Array.isArray(S.choices.scenario)
            ? S.choices.scenario.map(cId => N.scenario?.options?.find(o => o.id === cId)?.set?.scenarioCode).filter(Boolean)
            : [N.scenario?.options?.find(o => o.id === S.choices.scenario)?.set?.scenarioCode].filter(Boolean))
        : [];
      const curScenario = (d.scenarioCodes && d.scenarioCodes.length)
        ? d.scenarioCodes
        : (d.scenarioCode || (node.kind === 'FAST_OCR' ? ['05'] : node.kind === 'KM_EVALUATION' ? ['01'] : (scenarioFromChoice.length ? scenarioFromChoice : ['09'])));

      // 系統、機敏資料與預算（左側直接顯示摘要；右側補充說明僅放額外事項，超長交由 ovfTracker 導向附錄頁）
      const sysCheck = detectSystemsInState();
      const piiCheck = detectPiiInState();
      const extSysCostPpt = totalExternalSystemCost();
      const detailNotes = [];
      if (typeId !== 1 && String(fm.projectGoal || '').trim()) {
        detailNotes.push(`【專案目標】${String(fm.projectGoal).trim()}`);
      }
      if (typeId === 1) {
        if (String(fm.channel || '').trim()) detailNotes.push(`【使用者操作介面】${String(fm.channel).trim()}`);
        if (String(fm.output || '').trim()) detailNotes.push(`【整體預期 AI 產出】${String(fm.output).trim()}`);
        if (_hasMentor(S)) {
          const m = S.mentor || {};
          const mats = _formatMentorMats(m) || '未填';
          detailNotes.push(`【期望上線課程資料】主題：${String(m.courseTopic || '未填').trim()}（${m.courseCount || '—'} 堂）｜教材：${mats}`);
          const stuBen = _mentorStudentBen(S);
          const instFte = tot.validRows ? tot.totalFte : 0;
          const stuFte = stuBen.isValid ? stuBen.fte : 0;
          if (tot.validRows || stuBen.isValid) {
            detailNotes.push(`【AI Mentor 雙面向效益】面向一講師 ${fmtN(instFte, 2)} FTE ＋ 面向二學員 ${fmtN(stuFte, 2)} FTE ＝ 合計 ${fmtN(instFte + stuFte, 2)} FTE`);
          }
        }
      }
      if (typeId === 2) {
        const kmChanParts = [String(fm.channel || '').trim(), String(fm.kmPlatformOther || '').trim()].filter(Boolean);
        const kmChanText = Array.from(new Set(kmChanParts)).join('／');
        if (kmChanText) detailNotes.push(`【使用者操作介面】${kmChanText}`);
        if (String(fm.kmCurrentPain || '').trim()) detailNotes.push(`【現行查找方式與痛點】${String(fm.kmCurrentPain).trim()}`);
      }
      const ocrCostPpt = (typeId === 3 || typeId === 4) ? totalOcrCost() : null;
      if (typeId === 3 || typeId === 4) {
        if (String(fm.channel || '').trim()) detailNotes.push(`【使用者操作介面】${String(fm.channel).trim()}`);
        detailNotes.push(`【OCR 辨識參考成本】${ocrCostCoverageText(ocrCostPpt)}`);
        detailNotes.push(`【系統 API 串接費】${ocrApiCostSummaryText()}`);
        const secDocs = typeId === 4
          ? [
              ...(S.ocr?.previousDocuments || []).map(d => ({ ...d, _tag: '(既有)' })),
              ...ocrQualifiedSpecDocs.map(d => ({ ...d, _tag: '(新增)' }))
            ]
          : ocrQualifiedSpecDocs.map(d => ({ ...d, _tag: '' }));
        const secItems = secDocs
          .filter(d => String(d.expectedSeconds ?? '').trim() !== '' && Number.isFinite(Number(d.expectedSeconds)) && Number(d.expectedSeconds) >= 0)
          .map(d => `${d._tag}${d.name || '文件'} ${Number(d.expectedSeconds)} 秒／份`);
        if (secItems.length) {
          detailNotes.push(`【預計辨識秒數】${secItems.join('；')}`);
        }
      }

      // OCR 擴充案資訊補充 (D02 + 跨單位共用擴充)
      if (typeId === 4 && S.ocr) {
        const expHead = S.ocr.expansionMode === 'cross_unit'
          ? `【跨單位共用擴充】原單位：${S.ocr.sourceOwnerUnit || '未填'}｜原案：${S.ocr.previousCaseNo || '未填'}`
          : `【既有案件擴充】前案：${S.ocr.previousCaseNo || '未填'}`;
        detailNotes.push(`${expHead}（前案 ${benOut.priorFteText}）；本次：${benOut.newFteText}；合計：${benOut.sumFteText}`);
      }

      // KM 2.0 與 OCR 案皆於首頁補充各角色工作職掌（不截斷，若首頁塞不下由 ovfTracker 自動加紅字導向附錄頁）
      if (typeId === 2 || typeId === 3 || typeId === 4) {
        if (usersDesc && usersDesc !== '待填寫使用者工作職掌') {
          detailNotes.push('【使用者工作職掌】' + usersDesc.replace(/\n/g, '； '));
        }
      }

      const bizData = {
        usersDesc, flowDesc, painDesc: displayPain,
        flowDescFull: buildAsIsFlowDesc(S.workflowSteps, S.workflowEntryBranch) || fm.flow || flowDesc,
        painDescFull: leftSum.painBulletList?.length ? leftSum.painBulletList.join('\n') : (fullPainDesc || displayPain),
        userVal, userBreakdown, timeVal, timeSub, benefitVal, benefitSub, benefitQual, benefitQualFull,
        unitFull: unitText, projectGoal: leftSum.projectGoal,
        isSplitRoles, summaryRoles,
        workflowSteps: S.workflowSteps || [],
        workflowEntryBranch: S.workflowEntryBranch || null
      };

      const flatWfForPptx = flattenWorkflowSteps(workflowSteps, S.workflowEntryBranch).map(({ step, code, isBranch, branchCondition, branchLabel, branchKind, endsFlow }) => {
        const normCode = String(code || '').startsWith('2.') ? String(code) : `2.${code}`;
        return {
          ...step,
          _code: normCode,
          _isBranch: isBranch,
          _displayName: isBranch
            ? `[${branchKind === 'parallel' ? '同時進行:' : ''}${branchCondition ? branchCondition + '→' : ''}${branchLabel}] ${step.name || `支線步驟 ${normCode}`}${endsFlow ? '（直接結束）' : ''}`
            : `${step.name || `步驟 ${normCode}`}${step.stage === 'tobe_only' ? '（AI後新增）' : (step.stage === 'asis_only' ? '（AI後省略）' : '')}`
        };
      });
      const fullQualBenefit = String(fm.benefit || '').replace(/\s+/g, ' ').trim();
      const wfExtraMeta = {
        channel: String(fm.channel || '').trim(),
        output: String(fm.output || '').trim(),
        fullBenefit: fullQualBenefit.length > 58 ? fullQualBenefit : ''
      };
      const wfExtraReserve = (wfExtraMeta.channel || wfExtraMeta.output || wfExtraMeta.fullBenefit) ? 900000 : 0;
      const wfPages = paginateWorkflowSteps(flatWfForPptx, wfExtraReserve);

      // 2. 處理保留的投影片
      for (let i = 0; i < activeSlides.length; i++) {
        const sNum = activeSlides[i];
        const path = `ppt/slides/slide${sNum}.xml`;
        let xml = await zip.file(path).async('text');

        // 專案名稱與頁尾
        xml = fillPptxProjectName(xml, pName, cfg.sub);

        // 首頁 (提案基本資料)
        if (i === 0) {
          const crossUnitsText = fm.useSameUnit === 'no'
            ? ((fm.useUnits && fm.useUnits.length)
                ? fm.useUnits.map(u => [u.division, u.dept, u.section].filter(Boolean).join(' ')).filter(Boolean).join('、')
                : useDeptFull)
            : '';
          xml = fillPptxUnit(xml, deptFull, { useSameUnit: fm.useSameUnit, crossUnitsText }, ovfTracker);
          xml = fillPptxWindow(xml, windowText, ovfTracker);
          xml = markPptxScenario(xml, curScenario);
          xml = fillPptxResourceNotes(xml, sysCheck.hasSys, piiCheck.hasPii, detailNotes, {
            hasBudget: fm.hasBudget,
            budgetInfo: fm.budgetInfo,
            piiDesc: piiCheck.desc,
            sysDesc: sysCheck.desc,
            extSysCost: extSysCostPpt,
            hasSystemAppendix: ocrQualifiedSpecDocs.length > 0,
            isWideResource: typeId !== 1
          }, ovfTracker);
          if (typeId !== 1) {
            xml = fillPptxFastTrackSlide(xml, {
              isExpansion: typeId === 4,
              previousCaseNo: S.ocr?.previousCaseNo || '',
              userVal,
              userBreakdown,
              timeVal,
              timeSub,
              benefitVal,
              benefitSub,
              benefitQual,
              benefitQualFull
            }, ovfTracker);
          }
        }

        // 第二頁 (業務說明頁，僅型別一一般評估案有；型別二 KM 2.0 已改為快速案件單頁＋附件表)
        if (typeId === 1 && i === 1) {
          xml = fillPptxBusinessSlide(xml, bizData, ovfTracker);
        }

        // 附件頁 (KM 附件清單 / 業務現況續頁 / 流程步驟明細 / OCR 驗測欄位清單)
        if (sNum === 7) {
          if (typeId === 2) {
            const chunk0 = kmDocs.slice(0, KM_PAGE_SIZE);
            chunk0._fullTotalDocs = kmDocs.length;
            xml = fillPptxKmTable(xml, chunk0, kmTotalPages === 1, 0, kmTotalPages, kmGrandTotalPages, pName, cfg.sub, ovfTracker);
          } else if (needsRolesSlide) {
            const chunk0 = validRolesList.slice(0, ROLES_PAGE_SIZE);
            xml = buildRolesContinuationSlide(xml, pName, cfg.sub, chunk0, 0, rolesTotalPages, 0, ovfTracker);
          } else if (needsWorkflowSlide) {
            xml = buildWorkflowContinuationSlide(xml, pName, cfg.sub, wfPages[0], fullPainDesc, 0, wfPages.length, 0, wfExtraMeta, ovfTracker);
          }
        }

        // OCR 檢核表 (Slide 10 或 Slide 12)
        if ((sNum === 10 || sNum === 12) && S.ocr) {
          xml = fillPptxOcrChecklist(xml, S.ocr, typeId === 4);
        }

        zip.file(path, xml);
      }

      // 2-1. 自動產生多頁續頁投影片 (Issue 3, 4: KM 多文件續頁與多角色續頁)
      let maxSlideNum = 12;
      let maxRelId = 30;
      let maxSldId = 2147483500;

      // Type 2: KM 續頁處理 (Issue 3: 20 筆文件自動拆頁，合計放最後一頁)
      if (typeId === 2 && kmTotalPages > 1) {
        const s7XmlBase = origSlide7Xml;
        const s7Rels = origSlide7Rels;
        let presXml = await zip.file('ppt/presentation.xml').async('text');
        let presRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
        let ctXml = await zip.file('[Content_Types].xml').async('text');

        for (let pIdx = 1; pIdx < kmTotalPages; pIdx++) {
          const chunk = kmDocs.slice(pIdx * KM_PAGE_SIZE, (pIdx + 1) * KM_PAGE_SIZE);
          chunk._fullTotalDocs = kmDocs.length;
          const isLast = (pIdx === kmTotalPages - 1);
          let pageXml = fillPptxKmTable(s7XmlBase, chunk, isLast, pIdx, kmTotalPages, kmGrandTotalPages, pName, cfg.sub, ovfTracker);
          pageXml = fillPptxProjectName(pageXml, pName, cfg.sub);

          const sNum = ++maxSlideNum;
          const rId = `rId${++maxRelId}`;
          const sldId = `${++maxSldId}`;

          zip.file(`ppt/slides/slide${sNum}.xml`, pageXml);
          zip.file(`ppt/slides/_rels/slide${sNum}.xml.rels`, s7Rels);

          ctXml = ctXml.replace('</Types>', `<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
          presRels = presRels.replace('</Relationships>', `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/></Relationships>`);
          presXml = presXml.replace('</p:sldIdLst>', `<p:sldId id="${sldId}" r:id="${rId}"/></p:sldIdLst>`);
        }

        zip.file('[Content_Types].xml', ctXml);
        zip.file('ppt/_rels/presentation.xml.rels', presRels);
        zip.file('ppt/presentation.xml', presXml);
      }

      // Type 1 / Type 2: 角色職掌續頁處理 (Issue 4: Type 2 的 Slide 7 已放文件清單，故角色明細需從 pIdx=0 開始獨立建立)
      if (((typeId === 1 && rolesTotalPages > 1) || typeId === 2) && needsRolesSlide) {
        const roleStartIdx = (typeId === 1) ? 1 : 0;
        const s7XmlBase = origSlide7Xml;
        const s7Rels = origSlide7Rels;
        let presXml = await zip.file('ppt/presentation.xml').async('text');
        let presRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
        let ctXml = await zip.file('[Content_Types].xml').async('text');

        for (let pIdx = roleStartIdx; pIdx < rolesTotalPages; pIdx++) {
          const chunk = validRolesList.slice(pIdx * ROLES_PAGE_SIZE, (pIdx + 1) * ROLES_PAGE_SIZE);
          let pageXml = buildRolesContinuationSlide(s7XmlBase, pName, cfg.sub, chunk, pIdx, rolesTotalPages, pIdx * ROLES_PAGE_SIZE, ovfTracker);
          pageXml = fillPptxProjectName(pageXml, pName, cfg.sub);

          const sNum = ++maxSlideNum;
          const rId = `rId${++maxRelId}`;
          const sldId = `${++maxSldId}`;

          zip.file(`ppt/slides/slide${sNum}.xml`, pageXml);
          zip.file(`ppt/slides/_rels/slide${sNum}.xml.rels`, s7Rels);

          ctXml = ctXml.replace('</Types>', `<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
          presRels = presRels.replace('</Relationships>', `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/></Relationships>`);
          presXml = presXml.replace('</p:sldIdLst>', `<p:sldId id="${sldId}" r:id="${rId}"/></p:sldIdLst>`);
        }

        zip.file('[Content_Types].xml', ctXml);
        zip.file('ppt/_rels/presentation.xml.rels', presRels);
        zip.file('ppt/presentation.xml', presXml);
      }

      // Type 1: 流程步驟明細表自動分頁續頁（無論有無角色拆頁，只要有後續頁皆自動建立）
      if (typeId === 1 && needsWorkflowSlide) {
        const wfStartPage = needsRolesSlide ? 0 : 1;
        if (wfStartPage < wfPages.length) {
          const s7XmlBase = origSlide7Xml;
          const s7Rels = origSlide7Rels;
          let presXml = await zip.file('ppt/presentation.xml').async('text');
          let presRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
          let ctXml = await zip.file('[Content_Types].xml').async('text');

          let stepOffset = 0;
          for (let k = 0; k < wfStartPage; k++) stepOffset += wfPages[k].length;

          for (let pIdx = wfStartPage; pIdx < wfPages.length; pIdx++) {
            let wfSlideXml = buildWorkflowContinuationSlide(s7XmlBase, pName, cfg.sub, wfPages[pIdx], fullPainDesc, pIdx, wfPages.length, stepOffset, wfExtraMeta, ovfTracker);
            wfSlideXml = fillPptxProjectName(wfSlideXml, pName, cfg.sub);
            stepOffset += wfPages[pIdx].length;

            const sNum = ++maxSlideNum;
            const rId = `rId${++maxRelId}`;
            const sldId = `${++maxSldId}`;

            zip.file(`ppt/slides/slide${sNum}.xml`, wfSlideXml);
            zip.file(`ppt/slides/_rels/slide${sNum}.xml.rels`, s7Rels);

            ctXml = ctXml.replace('</Types>', `<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
            presRels = presRels.replace('</Relationships>', `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/></Relationships>`);
            presXml = presXml.replace('</p:sldIdLst>', `<p:sldId id="${sldId}" r:id="${rId}"/></p:sldIdLst>`);
          }

          zip.file('[Content_Types].xml', ctXml);
          zip.file('ppt/_rels/presentation.xml.rels', presRels);
          zip.file('ppt/presentation.xml', presXml);
        }
      }

      // Type 3 / Type 4: OCR 動態分頁附件表（D04 欄位異動明細、D05 逐文件串接規格、D06 驗測欄位自動分頁）
      if (typeId === 3 || typeId === 4) {
        const ocrAppendixSlidesXml = [];
        const zhAttachNums = ['一', '二', '三', '四', '五'];
        let attachSeq = 0;
        const nextAttachPrefix = () => `附件${zhAttachNums[attachSeq++] || String(attachSeq)}`;

        // (A) Type 4 擴充案：既有／共用文件欄位異動明細表 (D04)
        if (typeId === 4 && ocrFieldChangeRows.length > 0) {
          const pref = nextAttachPrefix();
          const chColW = [580000, 2500000, 2600000, 1400000, 4536000];
          const chPages = paginatePptRowsByHeight(ocrFieldChangeRows, (ch) => estimatePptRowHeight([
            { text: safePptCellText(ch.docName, 90), colW: chColW[1], sz: 950 },
            { text: safePptCellText(ch.origName, 90), colW: chColW[2], sz: 950 },
            { text: ch.change || '保留', colW: chColW[3], sz: 950 },
            { text: safePptCellText(ch.detail, 150), colW: chColW[4], sz: 950 }
          ], 380000));
          chPages.forEach((pObj, pIdx) => {
            ocrAppendixSlidesXml.push(buildOcrFieldChangeSlide(origSlide7Xml, pName, pref, pObj, pIdx, chPages.length, S.ocr?.expansionMode === 'cross_unit', ovfTracker));
          });
        }

        // (B) Type 3 全新案 / Type 4 含合格新增文件：辨識文件規格與串接儲存位置明細表 (D05, D06, D14)
        if (ocrQualifiedSpecDocs.length > 0) {
          const pref = nextAttachPrefix();
          const spColW = [520000, 1920000, 1460000, 1420000, 3200000, 3096000];
          const specPages = paginatePptRowsByHeight(ocrQualifiedSpecDocs, (d) => {
            const entryLine = String(d.entrySystem || '').trim() ? `\n登打系統:${String(d.entrySystem).trim()}` : '';
            const tempLine = (d.hasTempStorage && String(d.tempStorage || '').trim()) ? `\n中繼暫存:${String(d.tempStorage).trim()}` : '';
            const stage1 = `A來源:${d.sourceA || d.inputSystem || '未填'}\nA→B:${d.transferAB2 || '未填'}｜B儲存:${d.storageB2 || '未填'}${entryLine}${tempLine}`;
            const stage2 = `B→C取得:${d.transferB2C || '未填'}\nC→D輸出:${d.transferCD || '未填'}\nD結果儲存:${d.storageD || d.outputSystem || '未填'}`;
            const rawSec = String(d.expectedSeconds ?? '').trim();
            const secLine = (rawSec !== '' && Number.isFinite(Number(rawSec)) && Number(rawSec) >= 0) ? `\n預計辨識秒數：${Number(rawSec)} 秒／份` : '';
            return estimatePptRowHeight([
              { text: safePptCellText(d.name, 90), colW: spColW[1], sz: 900 },
              { text: `${d.volume || '—'} 件/月\n字體:${d.printed || '—'}｜清晰:${d.clear || '—'}｜複雜:${d.complexity || '—'}${secLine}`, colW: spColW[2], sz: 850 },
              { text: '2頁×$1＝$2/份\n月估 $1,000 元', colW: spColW[3], sz: 850 },
              { text: safePptCellText(stage1, 180), colW: spColW[4], sz: 850 },
              { text: safePptCellText(stage2, 180), colW: spColW[5], sz: 850 }
            ], 560000);
          }, PPT_OCR_TABLE_MAX_BODY_H, 460000);
          const costFooterLine = `${ocrCostCoverageText(ocrCostPpt)}｜API 串接費：${ocrApiCostSummaryText()}`;
          specPages.forEach((pObj, pIdx) => {
            ocrAppendixSlidesXml.push(buildOcrDocSpecTableSlide(origSlide7Xml, pName, pref, pObj, pIdx, specPages.length, costFooterLine, ovfTracker));
          });
        }

        // (C) OCR 驗測所需欄位清單表（依內容列高動態分頁，60 欄以上不溢出投影片）(D06, D14)
        if (allOcrFields.length > 0) {
          const pref = nextAttachPrefix();
          const vfColW = [560000, 2100000, 2400000, 2450000, 1250000, 1450000, 1406000];
          const vfPages = paginatePptRowsByHeight(allOcrFields, (f) => {
            const piiText = f.hasPii === '有' ? '有機敏資料(含個資)(需遮蔽)' : (f.hasPii === '有_不需遮蔽' ? '有機敏資料(含個資)(不需遮蔽)' : (f.hasPii === '無' ? '無機敏資料(含個資)' : '待確認'));
            const mask = f.hasPii === '有' ? (f.maskedContent || '需去識別化') : (f.hasPii === '有_不需遮蔽' ? '不需遮蔽' : '—');
            return estimatePptRowHeight([
              { text: safePptCellText(f.docName, 80), colW: vfColW[1], sz: 950 },
              { text: safePptCellText(f.name, 80), colW: vfColW[2], sz: 950 },
              { text: safePptCellText(f.exampleAnswer || f.sampleAnswer || '（待送案時檢附）', 100), colW: vfColW[3], sz: 950 },
              { text: piiText, colW: vfColW[4], sz: 900 },
              { text: safePptCellText(mask, 80), colW: vfColW[5], sz: 950 },
              { text: safePptCellText(f.notes || f.note || '—', 100), colW: vfColW[6], sz: 950 }
            ], 380000);
          });
          vfPages.forEach((pObj, pIdx) => {
            ocrAppendixSlidesXml.push(buildOcrVerificationPageSlide(origSlide7Xml, pName, cfg.sub, pObj, pIdx, vfPages.length, pref, ovfTracker));
          });
        }

        if (ocrAppendixSlidesXml.length > 0) {
          let presXml = await zip.file('ppt/presentation.xml').async('text');
          let presRels = await zip.file('ppt/_rels/presentation.xml.rels').async('text');
          let ctXml = await zip.file('[Content_Types].xml').async('text');

          ocrAppendixSlidesXml.forEach(slideXml => {
            const sNum = ++maxSlideNum;
            const rId = `rId${++maxRelId}`;
            const sldId = `${++maxSldId}`;
            zip.file(`ppt/slides/slide${sNum}.xml`, slideXml);
            zip.file(`ppt/slides/_rels/slide${sNum}.xml.rels`, origSlide7Rels);
            ctXml = ctXml.replace('</Types>', `<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
            presRels = presRels.replace('</Relationships>', `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/></Relationships>`);
            presXml = presXml.replace('</p:sldIdLst>', `<p:sldId id="${sldId}" r:id="${rId}"/></p:sldIdLst>`);
          });

          zip.file('[Content_Types].xml', ctXml);
          zip.file('ppt/_rels/presentation.xml.rels', presRels);
          zip.file('ppt/presentation.xml', presXml);
        }
      }

      // 2-2. 量化效益拆算明細與資料來源附錄頁（只要有填寫效益或資料來源即自動產出，呈現完整計算邏輯）
      const benefitAndDsSlides = buildBenefitAndDataSourceSlides(origSlide7Xml, pName, typeId, benOut, ovfTracker);
      if (benefitAndDsSlides.length > 0) {
        await appendSlidesToZip(zip, benefitAndDsSlides, origSlide7Rels);
      }

      // 3. 處理使用者上傳的附件圖片
      await appendAttachmentSlides(zip, typeId);

      // 3-1. 超長欄位自動附錄頁《詳細補充說明》與全簡報精準頁碼回填（僅於有欄位放不下時產生）
      if (ovfTracker.entries.length > 0) {
        const { slidesXml: ovfSlidesXml, entryPageIdxMap } = buildOverflowAppendixSlides(origSlide7Xml, pName, ovfTracker);
        const appendedPageNums = await appendSlidesToZip(zip, ovfSlidesXml, origSlide7Rels);
        ovfTracker.entries.forEach(e => {
          const idx = entryPageIdxMap.has(e.seq) ? entryPageIdxMap.get(e.seq) : 0;
          e.pageNum = appendedPageNums[idx] || appendedPageNums[0] || 1;
        });
      }

      // 4. 全投影片 XML 最後防線淨化（回填溢出頁碼、清除非法控制字元、修正殘留字型屬性與 tableStyleId 結構）並打包回傳
      const slidePaths = Object.keys(zip.files).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k));
      for (const sp of slidePaths) {
        let sXml = await zip.file(sp).async('text');
        if (ovfTracker.entries.length > 0 && sXml.includes('__OVF_PAGE_')) {
          ovfTracker.entries.forEach(e => {
            sXml = sXml.split(e.token).join(String(e.pageNum || ''));
          });
        }
        sXml = sXml
          .replace(/\u000B/g, '\n')
          .replace(/[\x00-\x08\x0C\x0E-\x1F\x7F]/g, '')
          .replace(/<a:rPr([^>]*?)\s+a:ea="([^"]+)"\s+a:cs="([^"]+)"([^>]*)>([\s\S]*?)<\/a:rPr>/g,
            '<a:rPr$1$4>$5<a:ea typeface="$2"/><a:cs typeface="$3"/></a:rPr>')
          .replace(/<a:tblPr([^>]*?)\/>\s*<a:tableStyleId>([^<]+)<\/a:tableStyleId>/g,
            '<a:tblPr$1><a:tableStyleId>$2</a:tableStyleId></a:tblPr>');
        zip.file(sp, sXml);
      }
      const blob = await zip.generateAsync({ type: 'blob' });
      const cleanPName = (String(pName || '').trim() || 'AI專案需求')
        .replace(/[\\/:*?"<>|]/g, '_')
        .replace(/\s+/g, ' ')
        .trim()
        .replace(/^_+|_+$/g, '') || 'AI專案需求';
      const filename = opts.blankTemplate
        ? `AI專案提案申請表_空白範本.pptx`
        : (opts.draftPreview ? `${cleanPName}_${cfg.formType}_草稿預覽.pptx` : `${cleanPName}_${cfg.formType}.pptx`);
      return { blob, filename, formType: cfg.formType, cleanPName };
    } catch (err) {
      console.error(err);
      if (!opts.silent) alert('產生 PPT 簡報時發生錯誤：' + (err.message || err));
      return null;
    }
  }

  async function downloadPptx(opts = {}) {
    const res = await generatePptxBlob(opts);
    if (!res) return;
    const a = document.createElement('a');
    a.href = URL.createObjectURL(res.blob);
    a.download = res.filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
    if (opts.blankTemplate) {
      toast('空白 PPT 提案範本已下載，可直接於 PowerPoint 離線填寫！');
    } else if (opts.draftPreview) {
      toast('已依目前填寫進度產出 PPT 草稿預覽，方便檢視成品版面！');
    } else {
      toast(`《${res.formType}》橫式 PPT 下載成功！`);
    }
  }
    return {
      getNormalizedBenefitSummary,
      buildSlide2LeftSummary,
      validateStateBeforePptxExport,
      generatePptxBlob,
      downloadPptx
    };
  };
})(window);
